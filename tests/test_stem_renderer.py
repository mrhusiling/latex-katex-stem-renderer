import tempfile
import unittest
from pathlib import Path

from stem_normalizer import (
    latex_to_clean_unicode,
    normalize_math_alphanumeric,
    normalize_text_for_katex,
    run_batch_demo,
)


class TestStemNormalizer(unittest.TestCase):
    def test_math_alphanumeric_tofu_repair(self):
        messy = "\U0001D465\u00B2 + \U0001D466\u00B2 = \U0001D45F\u00B2 | bold \U0001D400\U0001D401"
        fixed = normalize_math_alphanumeric(messy)
        self.assertEqual(fixed, "x\u00B2 + y\u00B2 = r\u00B2 | bold AB")

    def test_token_isolation_preserves_less_than_inside_math(self):
        raw = "Check edge $x < y$ and a & b outside, plus \\ce{H2SO4 -> 2H+ + SO4^2-}."
        html_out = normalize_text_for_katex(raw)
        # Math token keeps unescaped < inside KaTeX span while outside & is escaped safely
        self.assertIn("$x < y$", html_out)
        self.assertIn("a &amp; b outside", html_out)
        self.assertIn("$\\ce{H2SO4 -> 2H+ + SO4^2-}$", html_out)

    def test_latex_to_clean_unicode_converts_fractions_and_mhchem(self):
        raw = r"Yield: \ce{2H2 + O2 -> 2H2O} and $x = \frac{-b}{2a}$"
        plain = latex_to_clean_unicode(raw)
        self.assertIn("2H\u2082 + O\u2082 \u2192 2H\u2082O", plain)
        self.assertIn("(-b)/(2a)", plain)

    def test_batch_export(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp)
            rows = run_batch_demo(out)
            self.assertEqual(len(rows), 3)
            self.assertTrue((out / "normalized_stem.xlsx").exists())
            self.assertTrue((out / "normalized_stem.csv").exists())


if __name__ == "__main__":
    unittest.main()
