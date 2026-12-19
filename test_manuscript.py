"""Exercise the same round trip as an author, using the real conference files."""
import io
import tempfile
import unittest
from pathlib import Path
import zipfile
import xml.etree.ElementTree as ET

from batch_convert_archives import convert_archive
from conference_templates import CONFERENCE_PRESETS, CATALOG, ROOT, latex_archive, word_template
from latex_to_word import NS, qn
from manuscript import convert_manuscript, default_tex_choice, visible_tex_members


class ManuscriptTests(unittest.TestCase):
    def test_all_downloads_round_trip(self):
        self.assertTrue({"escape-37-2027", "pse-2027", "focapo-cpc-2027", "efce-ai-pse-2027"} <= CATALOG.keys())
        self.assertFalse({"custom", "latex"} & CATALOG.keys())
        for key, venue in CATALOG.items():
            with self.subTest(conference=key):
                data = latex_archive(key)
                with zipfile.ZipFile(io.BytesIO(data)) as project:
                    self.assertEqual(project.read("PSEkeywords.txt"), (ROOT / "PSEkeywords.txt").read_bytes())
                    self.assertIn(venue["name"], project.read("main.tex").decode())
                    self.assertIn(venue["location"], project.read("main.tex").decode())
                    self.assertFalse(any(name.endswith(".zip") for name in project.namelist()))
                source = default_tex_choice(visible_tex_members(data))
                self.assertEqual(source, "main.tex")
                output, name = convert_manuscript(data, source, ["Digital Twins"], key)
                self.assertEqual(name, "main-from-latex.docx")
                with zipfile.ZipFile(io.BytesIO(output)) as doc, zipfile.ZipFile(word_template(key)) as original:
                    self.assertEqual(doc.read("word/header2.xml"), original.read("word/header2.xml"))
                    self.assertEqual(doc.read("word/styles.xml"), original.read("word/styles.xml"))
                    header = ET.fromstring(doc.read("word/header2.xml"))
                    title = "".join(node.text or "" for node in header.iter(qn("w", "t")))
                    self.assertIn(venue["name"], title)
                    self.assertIn(venue["location"], title)
                    root = ET.fromstring(doc.read("word/document.xml"))
                    styles = ET.fromstring(doc.read("word/styles.xml"))
                self.assertIn("Digital Twins", "".join(root.itertext()))
                style_ids = {s.get(qn("w", "styleId")) for s in styles.findall("w:style", NS)}
                self.assertTrue(all(node.get(qn("w", "val")) in style_ids
                                    for node in root.findall(".//w:pStyle", NS)))
                body = next(p for p in root.findall("w:body/w:p", NS) if "Regular text" in "".join(p.itertext()))
                style = body.find("w:pPr/w:pStyle", NS).get(qn("w", "val"))
                definition = styles.find(f"w:style[@w:styleId='{style}']", NS)
                self.assertEqual(definition.find("w:name", NS).get(qn("w", "val")), "PSE_Text")
                self.assertEqual(definition.find("w:rPr/w:sz", NS).get(qn("w", "val")), "18")
                self.assertEqual(len(root.findall("w:body/w:tbl", NS)), 1)
                self.assertEqual(len(root.findall(".//w:txbxContent/w:tbl", NS)), 1)
                self.assertEqual(len(root.findall(".//w:sectPr", NS)), 2)

    def test_offline_batch_uses_approved_template(self):
        key = "efce-ai-pse-2027"
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            source = folder / "article.zip"
            source.write_bytes(latex_archive(key))
            result = convert_archive(source, word_template(key), folder / "article.docx",
                                     folder / "work", CONFERENCE_PRESETS[key])
            self.assertEqual(result.status, "ok", result.error)
            with zipfile.ZipFile(result.output) as doc, zipfile.ZipFile(word_template(key)) as original:
                self.assertEqual(doc.read("word/header2.xml"), original.read("word/header2.xml"))

    def test_upload_references_stay_in_project(self):
        for command in [r"\input{../notes}", r"\addbibresource{../refs.bib}"]:
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w") as project:
                project.writestr("main.tex", command + r"\begin{document}Hello\end{document}")
            with self.assertRaisesRegex(ValueError, "inside the uploaded project"):
                convert_manuscript(buf.getvalue(), "main.tex")

    def test_nested_projects_and_multiple_boxes(self):
        buf = io.BytesIO()
        table = r"""
\begin{table*}
\caption{Data}
\begin{tabular}{ll}
Sample & Result \\
\end{tabular}
\end{table*}
"""
        with zipfile.ZipFile(buf, "w") as project:
            project.writestr("paper/main.tex", r"\begin{document}" + "\n" + table * 2 + r"\end{document}")
            project.writestr("paper/refs.bib", "")
            project.writestr("__MACOSX/._main.tex", "")
        tex = default_tex_choice(visible_tex_members(buf.getvalue()))
        self.assertEqual(tex, "paper/main.tex")
        data, _ = convert_manuscript(buf.getvalue(), tex)
        with zipfile.ZipFile(io.BytesIO(data)) as output:
            root = ET.fromstring(output.read("word/document.xml"))
        ids = [node.get("id") for node in root.findall(".//wp:anchor/wp:docPr", NS)]
        self.assertEqual(len(set(ids)), 2)
        self.assertEqual(len(root.findall(".//w:sectPr", NS)), 2)
