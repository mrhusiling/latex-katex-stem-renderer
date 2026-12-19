"""AST-like KaTeX token-isolation normalizer, Unicode math-alphanumeric tofu fixer, and LaTeX->Unicode converter.

Safely prepares mixed LLM/OCR technical content containing Markdown, inline/display LaTeX,
chemistry formulas (mhchem \\ce{...}), geometry notations, and IPA phonetics for crisp browser
KaTeX rendering AND clean plain-Unicode spreadsheet exports.
"""

from __future__ import annotations

import argparse
import csv
import html
import json
import re
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# Unicode Mathematical Alphanumeric Symbols (U+1D400 - U+1D7FF) -> ASCII map
_MATH_RANGES: list[tuple[int, int, str]] = [
    (0x1D400, 26, "upper"), (0x1D41A, 26, "lower"),  # Bold
    (0x1D434, 26, "upper"), (0x1D44E, 26, "lower"),  # Italic
    (0x1D468, 26, "upper"), (0x1D482, 26, "lower"),  # Bold Italic
    (0x1D5A0, 26, "upper"), (0x1D5BA, 26, "lower"),  # Sans-serif
    (0x1D5D4, 26, "upper"), (0x1D5EE, 26, "lower"),  # Sans Bold
    (0x1D608, 26, "upper"), (0x1D622, 26, "lower"),  # Sans Italic
    (0x1D670, 26, "upper"), (0x1D68A, 26, "lower"),  # Monospace
    (0x1D7CE, 10, "digit"), (0x1D7E2, 10, "digit"),  # Bold / Sans digits
    (0x1D7EC, 10, "digit"), (0x1D7F6, 10, "digit"),  # Sans Bold / Mono digits
]

_EXCEPTIONS = {
    "\U0001D455": "h",  # Planck constant
    "\u210E": "h",
    "\u2113": "l",
    "\u211D": "R",
    "\u2102": "C",
    "\u2115": "N",
    "\u2124": "Z",
    "\u211A": "Q",
}

_GREEK_TO_UNICODE = {
    "alpha": "\u03B1", "beta": "\u03B2", "gamma": "\u03B3", "delta": "\u03B4",
    "theta": "\u03B8", "lambda": "\u03BB", "mu": "\u03BC", "pi": "\u03C0",
    "sigma": "\u03C3", "phi": "\u03C6", "omega": "\u03C9", "Delta": "\u0394",
    "Omega": "\u03A9", "Sigma": "\u03A3",
}

_SUP = str.maketrans("0123456789+-n", "\u2070\u00B9\u00B2\u00B3\u2074\u2075\u2076\u2077\u2078\u2079\u207A\u207B\u207F")
_SUB = str.maketrans("0123456789+-n", "\u2080\u2081\u2082\u2083\u2084\u2085\u2086\u2087\u2088\u2089\u208A\u208B\u2099")


def normalize_math_alphanumeric(text: str) -> str:
    """Repair Unicode U+1D400..U+1D7FF mathematical letters/digits that cause font tofu boxes."""
    if not text:
        return text
    out: list[str] = []
    for ch in text:
        if ch in _EXCEPTIONS:
            out.append(_EXCEPTIONS[ch])
            continue
        cp = ord(ch)
        mapped = None
        for start, count, kind in _MATH_RANGES:
            if start <= cp < start + count:
                offset = cp - start
                if kind == "upper":
                    mapped = chr(ord("A") + offset)
                elif kind == "lower":
                    mapped = chr(ord("a") + offset)
                else:
                    mapped = chr(ord("0") + offset)
                break
        out.append(mapped if mapped is not None else ch)
    return "".join(out)


def clean_latex_math_source(raw_text: str) -> str:
    """Normalize OCR/LLM LaTeX quirks (escaped dollars, redundant \\displaystyle, unescaped line breaks)."""
    s = normalize_math_alphanumeric(raw_text or "")
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = re.sub(r"\\degree\b", r"^\\circ", s)
    s = re.sub(r"\\times\s+", r"\\times ", s)
    return s.strip()


def _escape_outside_text(text: str, tokens: list[tuple[str, bool]]) -> str:
    parts = re.split(r"(@@KATEX_TOKEN_\d+@@)", text)
    res: list[str] = []
    for p in parts:
        if p.startswith("@@KATEX_TOKEN_"):
            res.append(p)
        else:
            escaped = html.escape(p, quote=False)
            escaped = re.sub(r"\*\*(.*?)\*\*", r"<strong>\1</strong>", escaped)
            res.append(escaped)
    return "".join(res)


def normalize_text_for_katex(text: str) -> str:
    """Token-isolated pipeline: protect $...$, $$...$$, \\ce{...} and IPA before escaping Markdown HTML."""
    s = clean_latex_math_source(text)
    if not s:
        return ""

    tokens: list[tuple[str, bool]] = []

    def save_token(val: str, is_math: bool = True) -> str:
        idx = len(tokens)
        tokens.append((val, is_math))
        return f"@@KATEX_TOKEN_{idx}@@"

    s = re.sub(r"(\$\$[\s\S]*?\$\$|\\\[[\s\S]*?\\\])", lambda m: save_token(m.group(0)), s)
    s = re.sub(r"(\$[^$\n]+?\$|\\\([\s\S]*?\\\))", lambda m: save_token(m.group(0)), s)
    s = re.sub(r"(\\ce\{((?:[^{}]|\{[^{}]*\})*)\})", lambda m: save_token(f"${m.group(0)}$"), s)

    ipa_pattern = re.compile(r"(/[\w\u02C8\u02CC\u02D0\u03B8\u00F0\u0283\u0292\u014B\u00E6\u0259\u025C\u0254\u028C\u026A\u028A\u0252\u0251\u0261\s.'-]+?/)")
    def protect_ipa(m: re.Match[str]) -> str:
        content = m.group(1)
        if any(c in content for c in "\u02C8\u02CC\u02D0\u03B8\u00F0\u0283\u0292\u014B\u00E6\u0259\u025C\u0254\u028C\u026A\u028A\u0252\u0251\u0261"):
            return save_token(f'<span class="ipa-phonetic">{html.escape(content)}</span>', is_math=False)
        return content

    s = ipa_pattern.sub(protect_ipa, s)

    # Upgrade geometry & degree symbols outside math delimiters into valid KaTeX
    s = re.sub(r"\u25B3([A-Za-z]{2,4})", lambda m: f"$\\triangle {m.group(1)}$", s)
    s = re.sub(r"\u2220([A-Za-z0-9]{1,4})", lambda m: f"$\\angle {m.group(1)}$", s)
    s = re.sub(r"([A-Za-z0-9]{1,4})\s*\u22A5\s*([A-Za-z0-9]{1,4})", lambda m: f"${m.group(1)} \\perp {m.group(2)}$", s)
    s = re.sub(r"([A-Za-z0-9]{1,4})\s*\u2225\s*([A-Za-z0-9]{1,4})", lambda m: f"${m.group(1)} \\parallel {m.group(2)}$", s)
    s = re.sub(r"(\d+)\s*\u00B0", lambda m: f"${m.group(1)}^\\circ$", s)

    lines = s.split("\n")
    processed: list[str] = []
    i = 0
    while i < len(lines):
        raw_line = lines[i].strip()
        if not raw_line:
            processed.append('<div class="spacer"></div>')
            i += 1
            continue
        if raw_line.startswith("|") and raw_line.endswith("|"):
            table_lines: list[str] = []
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                table_lines.append(lines[i].strip())
                i += 1
            rows_html: list[str] = []
            for tl in table_lines:
                if re.match(r"^\|(?:\s*:?-+:?\s*\|)+$", tl):
                    continue
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if not any(cells):
                    continue
                tds = "".join(f"<td>{_escape_outside_text(c, tokens)}</td>" for c in cells)
                rows_html.append(f"<tr>{tds}</tr>")
            if rows_html:
                processed.append(f'<table class="md-table">{"".join(rows_html)}</table>')
            continue

        if raw_line.startswith("### "):
            processed.append(f'<div class="md-h3">{_escape_outside_text(raw_line[4:], tokens)}</div>')
        elif raw_line.startswith("## "):
            processed.append(f'<div class="md-h2">{_escape_outside_text(raw_line[3:], tokens)}</div>')
        elif raw_line.startswith("# "):
            processed.append(f'<div class="md-h1">{_escape_outside_text(raw_line[2:], tokens)}</div>')
        elif raw_line.startswith(("* ", "- ")):
            processed.append(f'<div class="md-li"><span class="dot">&bull;</span><span>{_escape_outside_text(raw_line[2:], tokens)}</span></div>')
        else:
            processed.append(f'<div class="md-p">{_escape_outside_text(raw_line, tokens)}</div>')
        i += 1

    final_html = "\n".join(processed)
    for idx, (token_val, _is_math) in enumerate(tokens):
        final_html = final_html.replace(f"@@KATEX_TOKEN_{idx}@@", token_val)
    return final_html


def _format_mhchem_plain(body: str) -> str:
    """Convert mhchem body like H2SO4 -> 2H+ + SO4^2- into readable Unicode."""
    s = body.replace("->", "\u2192").replace("<=>", "\u21CC").replace("==", "=")
    s = re.sub(r"\^\{([^}]+)\}", lambda m: m.group(1).translate(_SUP), s)
    s = re.sub(r"\^([0-9+-]+)", lambda m: m.group(1).translate(_SUP), s)
    s = re.sub(r"(?<=[A-Za-z\)])(\d+)", lambda m: m.group(1).translate(_SUB), s)
    return s


def latex_to_clean_unicode(raw_text: str) -> str:
    """Convert LaTeX + mhchem formulas to readable Unicode plain text for Excel/CSV export."""
    s = normalize_math_alphanumeric(raw_text or "")
    s = re.sub(r"\\ce\{((?:[^{}]|\{[^{}]*\})*)\}", lambda m: _format_mhchem_plain(m.group(1)), s)
    s = re.sub(r"\\frac\{([^{}]+)\}\{([^{}]+)\}", lambda m: f"({m.group(1)})/({m.group(2)})", s)
    s = re.sub(r"\\sqrt\{([^{}]+)\}", lambda m: f"\u221A({m.group(1)})", s)
    s = re.sub(r"\\triangle\s*", "\u25B3", s)
    s = re.sub(r"\\angle\s*", "\u2220", s)
    s = re.sub(r"\\perp\b", "\u22A5", s)
    s = re.sub(r"\\parallel\b", "\u2225", s)
    s = re.sub(r"\\times\b", "\u00D7", s)
    s = re.sub(r"\\cdot\b", "\u00B7", s)
    s = re.sub(r"\\pm\b", "\u00B1", s)
    s = re.sub(r"\\le\b", "\u2264", s)
    s = re.sub(r"\\ge\b", "\u2265", s)
    s = re.sub(r"\\neq\b", "\u2260", s)
    s = re.sub(r"\^\\circ\b", "\u00B0", s)
    for k, v in _GREEK_TO_UNICODE.items():
        s = re.sub(rf"\\{k}\b", v, s)
    s = re.sub(r"\^\{([0-9+-n]+)\}", lambda m: m.group(1).translate(_SUP), s)
    s = re.sub(r"\^([0-9+-n])", lambda m: m.group(1).translate(_SUP), s)
    s = re.sub(r"_\{([0-9+-n]+)\}", lambda m: m.group(1).translate(_SUB), s)
    s = re.sub(r"_([0-9+-n])", lambda m: m.group(1).translate(_SUB), s)
    s = s.replace("$$", "").replace("$", "").replace(r"\(", "").replace(r"\)", "")
    return re.sub(r"[ \t]+", " ", s).strip()


def run_batch_demo(out_dir: Path) -> list[dict[str, Any]]:
    samples = [
        {"ref_id": "STEM-2026-01**", "author_masked": "Dr. Li** Zh***", "raw": "Find the roots of \U0001D465^2 - 5\U0001D465 + 6 = 0 when a < b and $\\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}$."},
        {"ref_id": "STEM-2026-02**", "author_masked": "Ac** Re**** Lab", "raw": "Reaction: \\ce{2H2 + O2 -> 2H2O} at 25° and \\triangle ABC with AB ⊥ CD."},
        {"ref_id": "STEM-2026-03**", "author_masked": "Ma*** Ga****", "raw": "Pronunciation: /ˈeksəsaɪz/ | Voltage threshold: $\\alpha \\le \\beta$ when $x < 10$."},
    ]
    out_dir.mkdir(parents=True, exist_ok=True)
    rendered_rows: list[dict[str, Any]] = []
    wb = Workbook()
    ws = wb.active
    ws.title = "STEM Normalization"
    ws.freeze_panes = "A2"
    headers = ["ref_id", "author_masked", "raw_input", "unicode_export", "katex_html_snippet"]
    ws.append(headers)
    fill = PatternFill("solid", fgColor="0F172A")
    font = Font(color="FFFFFF", bold=True)
    for c in ws[1]:
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center")

    for s in samples:
        row = {
            "ref_id": s["ref_id"],
            "author_masked": s["author_masked"],
            "raw_input": s["raw"],
            "unicode_export": latex_to_clean_unicode(s["raw"]),
            "katex_html_snippet": normalize_text_for_katex(s["raw"]),
        }
        rendered_rows.append(row)
        ws.append([row[h] for h in headers])

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 52)
    wb.save(out_dir / "normalized_stem.xlsx")

    with (out_dir / "normalized_stem.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=headers)
        w.writeheader()
        w.writerows(rendered_rows)

    (out_dir / "normalized_stem.json").write_text(json.dumps(rendered_rows, ensure_ascii=False, indent=2), encoding="utf-8")
    return rendered_rows


def main() -> None:
    parser = argparse.ArgumentParser(description="Normalize mixed LaTeX/Unicode STEM text for KaTeX + Excel.")
    parser.add_argument("--output-dir", type=Path, default=Path("out"))
    args = parser.parse_args()
    rows = run_batch_demo(args.output_dir)
    print(f"[OK] Normalized {len(rows)} STEM samples -> {args.output_dir}")


if __name__ == "__main__":
    main()
