import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from Word.word_checker import compare_documents, reference_style_names, scoring_part_names, write_report


def set_border(properties, container_name, side, color="FF0000", size="8", kind="single", **extra):
    container = properties.find(qn("w:" + container_name))
    if container is None:
        container = OxmlElement("w:" + container_name)
        properties.append(container)
    border = OxmlElement("w:" + side)
    for key, value in {"val": kind, "color": color, "sz": size, **extra}.items():
        border.set(qn("w:" + key), value)
    container.append(border)


class BorderCheckerTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.reference = self.root / "model.docx"
        self.student = self.root / "student.docx"

    def tearDown(self):
        self.temporary.cleanup()

    def compare(self, reference, student):
        reference.save(self.reference)
        student.save(self.student)
        return compare_documents(self.reference, self.student)

    def test_heading_style_border_and_direct_override(self):
        reference, student = Document(), Document()
        for doc, color, size in ((reference, "FF0000", "8"), (student, "0000FF", "16")):
            set_border(doc.styles["Heading 1"]._element.get_or_add_pPr(), "pBdr", "bottom", color, size)
            doc.add_paragraph("Kop", style="Heading 1")
        result = self.compare(reference, student)
        finding = next(f for f in result.sections["Stijl: Kop 1"] if f.item == "Stijldefinitie — Onderrand")
        self.assertEqual(finding.expected, "single, #FF0000, 1 pt")
        self.assertEqual(finding.actual, "single, #0000FF, 2 pt")
        report = self.root / "report.html"
        self.assertIn("Stijldefinitie — Onderrand", [f.item for f in result.sections["Stijl: Kop 1"]])
        self.assertEqual(result.sections["Directe alinearanden"], [])
        self.assertEqual(result.sections["Tabelranden"], [])
        write_report(result, report, {"Stijl: Kop 1": 2, "Tabelranden": 3})
        html = report.read_text(encoding="utf-8")
        self.assertIn("<th>Onderdeel</th><th>Verwacht</th><th>Werkelijk</th>", html)
        self.assertIn("#0000FF, 2 pt", html)
        style_section = html[html.index("<section><h2>Stijl: Kop 1"):].split("</section>", 1)[0]
        self.assertNotIn('data-auto-award="true"', style_section)
        self.assertIn("<th>Onderrand</th>", style_section)

    def test_header_footer_and_empty_paragraph_borders(self):
        reference, student = Document(), Document()
        for doc in (reference, student):
            doc.add_paragraph("")
            doc.sections[0].header.paragraphs[0].text = "Kop"
            doc.sections[0].footer.paragraphs[0].text = "Voet"
        set_border(student.paragraphs[0]._p.get_or_add_pPr(), "pBdr", "top")
        set_border(student.sections[0].header.paragraphs[0]._p.get_or_add_pPr(), "pBdr", "bottom")
        set_border(student.sections[0].footer.paragraphs[0]._p.get_or_add_pPr(), "pBdr", "left")
        result = self.compare(reference, student)
        items = [item.item for item in result.sections["Directe alinearanden"]]
        self.assertTrue(any("Document, alinea 1 — bovenrand" in item for item in items))
        self.assertTrue(any("Koptekst (standaard), alinea 1 — onderrand" in item for item in items))
        self.assertTrue(any("Voettekst (standaard), alinea 1 — linkerrand" in item for item in items))
        self.assertIn("Stijl: Koptekst", scoring_part_names(reference_style_names(self.reference)))
        self.assertIn("Stijl: Voettekst", scoring_part_names(reference_style_names(self.reference)))

    def test_table_and_cell_borders_and_theme_color(self):
        reference, student = Document(), Document()
        for doc, color in ((reference, "FF0000"), (student, "0000FF")):
            table = doc.add_table(rows=1, cols=1)
            set_border(table._tbl.tblPr, "tblBorders", "insideH", color)
            set_border(table.cell(0, 0)._tc.get_or_add_tcPr(), "tcBorders", "bottom",
                       color, themeColor="accent1", themeTint="99" if doc is reference else "CC")
        findings = self.compare(reference, student).sections["Tabelranden"]
        self.assertTrue(any("horizontale binnenrand" in finding.item for finding in findings))
        cell = next(f for f in findings if "cel 1 — onderrand" in f.item)
        self.assertIn("thema accent1, tint 99", cell.expected)
        self.assertIn("thema accent1, tint CC", cell.actual)
        self.assertIn("Tabelranden", scoring_part_names(reference_style_names(self.reference)))
        report = self.root / "table.html"
        write_report(self.compare(reference, student), report, {"Tabelranden": 3})
        section = report.read_text(encoding="utf-8").split(
            "<section><h2>Tabelranden", 1
        )[1].split("</section>", 1)[0]
        self.assertNotIn('data-auto-award="true"', section)
        self.assertIn("horizontale binnenrand", section)

    def test_inherited_paragraph_border_can_be_cancelled(self):
        reference, student = Document(), Document()
        for doc in (reference, student):
            set_border(doc.styles["Normal"]._element.get_or_add_pPr(), "pBdr", "bottom")
            doc.add_paragraph("Kop", style="Heading 1")
        set_border(student.paragraphs[0]._p.get_or_add_pPr(), "pBdr", "bottom", kind="nil")
        result = self.compare(reference, student)
        findings = result.sections["Directe alinearanden"]
        border = next(f for f in findings if f.item.startswith("Rand —"))
        self.assertEqual(border.actual, "Geen")
        self.assertEqual(border.expected, "Niet ingesteld")
        self.assertEqual(result.sections["Stijl: Kop 1"], [])

    def test_table_style_in_header_and_inherited_conditional_rule(self):
        reference, student = Document(), Document()
        for doc, color in ((reference, "112233"), (student, "445566")):
            base = doc.styles.add_style("Basis tabel", WD_STYLE_TYPE.TABLE)
            conditional = OxmlElement("w:tblStylePr")
            conditional.set(qn("w:type"), "firstRow")
            properties = OxmlElement("w:tcPr")
            conditional.append(properties)
            set_border(properties, "tcBorders", "bottom", color)
            base._element.append(conditional)
            child = doc.styles.add_style("Tabel kind", WD_STYLE_TYPE.TABLE)
            child.base_style = base
            table = doc.sections[0].header.add_table(rows=1, cols=1, width=914400)
            table.style = child
        findings = self.compare(reference, student).sections["Tabelranden"]
        item = next(f for f in findings if "tabelstijl eerste rij, cel — onderrand" in f.item)
        self.assertIn("Koptekst (standaard)", item.item)
        self.assertIn("#112233", item.expected)
        self.assertIn("#445566", item.actual)

    def test_explicit_none_is_distinct_from_inheriting_style_border(self):
        reference, student = Document(), Document()
        for doc in (reference, student):
            paragraph = doc.add_paragraph("Tekst")
            if doc is student:
                set_border(paragraph._p.get_or_add_pPr(), "pBdr", "bottom", kind="nil")
        result = self.compare(reference, student)
        self.assertEqual(result.sections["Stijl: Standaard"], [])
        self.assertEqual(len(result.sections["Directe alinearanden"]), 1)
        self.assertEqual(result.sections["Directe alinearanden"][0].expected, "Niet ingesteld")
        self.assertEqual(result.sections["Directe alinearanden"][0].actual, "Geen")
        self.assertEqual(result.sections["Tabelranden"], [])

    def test_used_heading_style_border_checked_even_when_directly_overridden(self):
        reference, student = Document(), Document()
        for doc, color in ((reference, "112233"), (student, "445566")):
            set_border(doc.styles["Heading 1"]._element.get_or_add_pPr(), "pBdr", "bottom", color)
            paragraph = doc.add_paragraph("Kop", style="Heading 1")
            set_border(paragraph._p.get_or_add_pPr(), "pBdr", "bottom", kind="nil")
        findings = self.compare(reference, student).sections["Stijl: Kop 1"]
        self.assertEqual(len(findings), 1)
        self.assertEqual("Stijldefinitie — Onderrand", findings[0].item)
        self.assertIn("#112233", findings[0].expected)
        self.assertIn("#445566", findings[0].actual)

    def test_style_assignment_changes_do_not_create_style_border_differences(self):
        reference, student = Document(), Document()
        for doc in (reference, student):
            set_border(doc.styles["Heading 1"]._element.get_or_add_pPr(), "pBdr", "bottom")
            doc.add_paragraph("Kop", style="Heading 1" if doc is reference else "Normal")
        result = self.compare(reference, student)
        self.assertEqual(result.sections["Stijl: Kop 1"], [])
        self.assertEqual(result.sections["Directe alinearanden"], [])
        self.assertEqual(len(result.sections["Stijlen op juiste alinea's"]), 1)

    def test_matching_style_border_change_is_one_definition_finding(self):
        reference, student = Document(), Document()
        for doc, color in ((reference, "112233"), (student, "445566")):
            set_border(doc.styles["Heading 1"]._element.get_or_add_pPr(), "pBdr", "bottom", color)
            for text in ("Kop 1", "Kop 2", "Kop 3"):
                doc.add_paragraph(text, style="Heading 1")
        result = self.compare(reference, student)
        self.assertEqual([f.item for f in result.sections["Stijl: Kop 1"]],
                         ["Stijldefinitie — Onderrand"])
        self.assertEqual(result.sections["Directe alinearanden"], [])


if __name__ == "__main__":
    unittest.main()
