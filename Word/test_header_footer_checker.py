import base64
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from Word.test_border_checker import set_border
from Word.word_checker import compare_documents, write_report


class HeaderFooterTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)

    def tearDown(self):
        self.temporary.cleanup()

    def compare(self, reference, student):
        model = self.root / "model.docx"
        learner = self.root / "leerling.docx"
        reference.save(model)
        student.save(learner)
        return compare_documents(model, learner)

    def test_manually_formatted_header_and_footer(self):
        reference, student = Document(), Document()
        for doc, text, alignment, size, color in (
            (reference, "School", WD_ALIGN_PARAGRAPH.LEFT, 12, "FF0000"),
            (student, "Klas", WD_ALIGN_PARAGRAPH.RIGHT, 14, "0000FF"),
        ):
            header = doc.sections[0].header.paragraphs[0]
            header.alignment = alignment
            run = header.add_run(text)
            run.font.name = "Arial" if doc is reference else "Calibri"
            run.font.size = Pt(size)
            set_border(header._p.get_or_add_pPr(), "pBdr", "bottom", color)
            doc.sections[0].footer.paragraphs[0].text = "Voet"
        result = self.compare(reference, student)
        findings = result.sections["Kop- en voetteksten"]
        items = [item.item for item in findings]
        self.assertTrue(any("Koptekst" in item and "tekst" in item for item in items))
        self.assertTrue(any("uitlijning" in item for item in items))
        self.assertTrue(any("tekenopmaak" in item for item in items))
        self.assertTrue(any("onderrand" in item for item in items))
        self.assertTrue(any("onderrand" in item.item for item in result.sections["Directe alinearanden"]))
        report = self.root / "rapport.html"
        write_report(result, report, {"Kop- en voetteksten": 2})
        section = report.read_text(encoding="utf-8").split(
            "<section><h2>Kop- en voetteksten", 1
        )[1].split("</section>", 1)[0]
        self.assertIn("Verwacht", section)
        self.assertIn("Werkelijk", section)
        self.assertNotIn('data-auto-award="true"', section)

    def test_page_fields_and_picture_contents(self):
        image = self.root / "image.png"
        image.write_bytes(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUB"
            "AScY42YAAAAASUVORK5CYII="
        ))
        reference, student = Document(), Document()
        for doc, field in ((reference, " PAGE "), (student, " NUMPAGES ")):
            footer = doc.sections[0].footer.paragraphs[0]
            simple = OxmlElement("w:fldSimple")
            simple.set(qn("w:instr"), field)
            footer._p.append(simple)
        reference.sections[0].footer.paragraphs[0].add_run().add_picture(str(image))
        result = self.compare(reference, student)
        findings = result.sections["Kop- en voetteksten"]
        self.assertTrue(any(f.item.endswith(" — velden") and
                            (f.expected, f.actual) == ("PAGE", "NUMPAGES")
                            for f in findings))
        self.assertTrue(any("afbeelding 1" in f.item and f.actual == "Geen" for f in findings))

    def test_builtin_header_style_differences_are_reported(self):
        reference, student = Document(), Document()
        for doc, size in ((reference, 10), (student, 18)):
            doc.sections[0].header.paragraphs[0].text = "Identiek"
            doc.styles["Header"].font.size = Pt(size)
        result = self.compare(reference, student)
        self.assertTrue(any(
            "stijl: Grootte" in finding.item and finding.actual == "18 pt"
            for finding in result.sections["Kop- en voetteksten"]
        ))
        self.assertTrue(any(
            finding.item == "Stijldefinitie — Grootte"
            for finding in result.sections["Stijl: Koptekst"]
        ))

    def test_formatting_is_checked_when_text_is_split_into_multiple_runs(self):
        reference, student = Document(), Document()
        reference.sections[0].header.paragraphs[0].add_run("Tekst")
        paragraph = student.sections[0].header.paragraphs[0]
        paragraph.add_run("Te")
        paragraph.add_run("kst").bold = True
        result = self.compare(reference, student)
        self.assertTrue(any(
            "tekenopmaak" in finding.item
            for finding in result.sections["Kop- en voetteksten"]
        ))

    def test_page_field_and_image_dimensions_are_compared(self):
        image = self.root / "image.png"
        image.write_bytes(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUB"
            "AScY42YAAAAASUVORK5CYII="
        ))
        reference, student = Document(), Document()
        for doc, width in ((reference, 127000), (student, 254000)):
            paragraph = doc.sections[0].footer.paragraphs[0]
            paragraph.add_run().add_picture(str(image), width=width)
            for kind, instruction in (("begin", None), (None, " PAGE "), ("end", None)):
                node = OxmlElement("w:fldChar" if kind else "w:instrText")
                if kind:
                    node.set(qn("w:fldCharType"), kind)
                else:
                    node.text = instruction
                paragraph.add_run()._r.append(node)
        result = self.compare(reference, student)
        self.assertTrue(any("positie en afmetingen" in finding.item
                            for finding in result.sections["Kop- en voetteksten"]))
        self.assertFalse(any(f.item.endswith(" — velden")
                             for f in result.sections["Kop- en voetteksten"]))

    def test_identical_header_and_footer_get_full_score(self):
        reference, student = Document(), Document()
        for doc in (reference, student):
            doc.sections[0].header.paragraphs[0].text = "Zelfde"
            doc.sections[0].footer.paragraphs[0].text = "Zelfde"
        result = self.compare(reference, student)
        self.assertEqual(result.sections["Kop- en voetteksten"], [])
        report = self.root / "rapport.html"
        write_report(result, report, {"Kop- en voetteksten": 2})
        self.assertIn('data-auto-award="true"', report.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
