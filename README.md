[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

# AST Token-Isolated LaTeX, KaTeX & mhchem STEM Normalizer

[![CI](https://github.com/mrhusiling/latex-katex-stem-renderer/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/latex-katex-stem-renderer/actions/workflows/ci.yml)
[![Live Portfolio](https://img.shields.io/badge/Interactive_Portfolio-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io)
[![NDA Privacy](https://img.shields.io/badge/Privacy-NDA_Masked_(**)-0B132B?style=flat-square)](https://github.com/mrhusiling)

> **Eliminate Unicode math-alphanumeric tofu boxes (`U+1D400`–`U+1D7FF`), protect inline inequalities (`$a < b$`) during HTML escaping, render crisp KaTeX + `mhchem` web previews, and convert equations into readable Unicode for Excel/CSV.**

---

## Live Execution & Deliverable Preview

![Live Execution Demo](assets/demo.gif)

### Before → After Verified Deliverable

![Before and After Preview](assets/preview.png)

> **NDA Privacy Notice:** All sample client names, reference numbers, domains, and emails use `**` masking to protect client confidentiality. No source credentials or private endpoints are included.

---

## Who Needs This & Client Pain Points

| Typical Client | Manual Bottleneck | Automated Outcome |
| :--- | :--- | :--- |
| **EdTech & Exam Platforms** | Copy-pasted `𝒙²` (`U+1D465`) renders as empty square tofu boxes on mobile WebViews & PDFs | Deterministic lookup normalizes all math-alphanumeric blocks into clean ASCII/LaTeX |
| **Full-Stack Web Engineers** | Running `html.escape()` over Markdown destroys math expressions like `$x < y$` into `$x &lt; y$` | 4-phase token isolation stashes math/chemistry tokens before escaping prose |
| **Curriculum Data Teams** | Raw `\ce{2H2 + O2 -> 2H2O}` formulas are unreadable inside client-facing Excel spreadsheets | `latex_to_clean_unicode` translates formulas into clean `2H₂ + O₂ → 2H₂O` cells |

---

## Features & Pipeline Architecture

```mermaid
flowchart LR
    A["Messy OCR / LLM Math + mhchem Text"] --> B["Unicode Math-Alphanumeric Tofu Repair"]
    B --> C["Token Isolation ($$, $, \ce, IPA)"]
    C --> D["Safe Markdown + HTML Escape Outside Tokens"]
    D --> E["Browser KaTeX Preview + Plain-Unicode .xlsx"]
```

- **Math-Alphanumeric Tofu Fixer:** Maps bold, italic, sans-serif, and monospace Unicode math ranges (`U+1D400`–`U+1D7FF`) back to ASCII.
- **4-Phase Token Isolation:** Protects `$$...$$`, `$...$`, `\ce{...}`, and `/IPA/` phonetics from HTML entity corruption.
- **Geometry Auto-Upgrade:** Converts standalone `△ABC`, `∠1`, `AB ⊥ CD`, `AB ∥ CD`, and `25°` into valid KaTeX expressions.
- **Dual Output (`demo/index.html` + `.xlsx`):** Live browser KaTeX previewer alongside readable Unicode Excel workbooks.

---

## Core Code Highlights

```python
s = re.sub(r"(\$\$[\s\S]*?\$\$|\\\[[\s\S]*?\\\])", lambda m: save_token(m.group(0)), s)
s = re.sub(r"(\$[^$\n]+?\$|\\\([\s\S]*?\\\))", lambda m: save_token(m.group(0)), s)
s = re.sub(r"(\\ce\{((?:[^{}]|\{[^{}]*\})*)\})", lambda m: save_token(f"${m.group(0)}$"), s)
# Escape outside Markdown prose/tables, then detokenize untouched math payloads
```

---

## Quick Start & Automated Tests

```bash
pip install -r requirements.txt
python stem_normalizer.py --output-dir out
# Run unit test suite:
python -m unittest discover -s tests -v
```

---

## Want a Custom Automation Pipeline?

Send 1–2 representative sample files or requirements via [mrhusiling.github.io](https://mrhusiling.github.io#estimator) (or email `mr.husiling@gmail.com`) to get a **free 20-row sample preview** before ordering.
