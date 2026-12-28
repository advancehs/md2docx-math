"""Regression: one-line bracket display math must not consume later lines."""
import contextlib
import importlib.util
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "md2docx.py"
spec = importlib.util.spec_from_file_location("md2docx", SCRIPT)
converter = importlib.util.module_from_spec(spec)
spec.loader.exec_module(converter)


class DisplayMathRegression(unittest.TestCase):
    def test_bracket_and_dollar_delimiters_preserve_following_text(self):
        for opener, closer in ((r"\[", r"\]"), ("$$", "$$")):
            with self.subTest(opener=opener), tempfile.TemporaryDirectory() as work:
                source = Path(work) / "input.md"
                output = Path(work) / "output.docx"
                formula = r"\frac{x}{y}"
                source.write_text(
                    opener + formula + closer + "\n\nText after the equation.\n\n"
                    + r"Second inline: $\alpha+\beta$." + "\n",
                    encoding="utf-8",
                )
                calls = []
                def fake_transform(latex, _):
                    calls.append(latex)
                    equation = OxmlElement("m:oMath")
                    run = OxmlElement("m:r")
                    text = OxmlElement("m:t")
                    text.text = latex
                    run.append(text)
                    equation.append(run)
                    return equation

                with patch.object(converter, "find_xslt", return_value="unused"), \
                     patch.object(converter, "latex_to_omml", side_effect=fake_transform), \
                     contextlib.redirect_stdout(io.StringIO()):
                    converter.convert(str(source), str(output))
                doc = Document(output)
                self.assertEqual(calls, [formula, r"\alpha+\beta"])
                self.assertIn("Text after the equation.", [p.text for p in doc.paragraphs])
                self.assertEqual(len(doc.element.findall(".//" + qn("m:oMath"))), 2)


if __name__ == "__main__":
    unittest.main()
