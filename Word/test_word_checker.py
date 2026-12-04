import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from Word.word_checker import (
    ComparisonResult,
    Finding,
    _format_length,
    check_folder,
    compare_documents,
    reference_style_names,
    scoring_part_names,
    write_report,
)


class WordCheckerTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary_directory.name)
        self.reference = self.root / "model.docx"
        self.student = self.root / "student.docx"
        self._make_document(self.reference)

    def tearDown(self):
        self.temporary_directory.cleanup()

    @staticmethod
    def _make_document(path, text="Een voorbeeld.", style="Normal", double=False, empty=False):
        document = Document()
        paragraph = document.add_paragraph(style=style)
        paragraph.add_run(text.replace(" ", "  ", 1) if double else text)
        if empty:
            document.add_paragraph("")
        document.save(path)

    def test_exact_document_match_has_no_differences_and_reports_every_style(self):
        self._make_document(self.student)
        result = compare_documents(self.reference, self.student)
        self.assertTrue(result.matches)
        self.assertEqual(reference_style_names(self.reference), ["Standaard"])
        report = self.root / "report.html"
        write_report(
            result,
            report,
            {
                name: 2 if name == "Stijl: Standaard" else 1
                for name in scoring_part_names(["Standaard"])
            },
        )
        content = report.read_text(encoding="utf-8")
        self.assertIn("Geen verschillen gevonden; alle ingestelde punten zijn toegekend.", content)
        self.assertIn("Stijl: Standaard", content)
        self.assertIn("<h2>Document opschonen <span class=\"score\">", content)
        self.assertNotIn("<h2>Punten</h2>", content)
        self.assertLess(
            content.index("Document opschonen"),
            content.index("Stijl: Standaard"),
        )
        self.assertIn(
            "Inhoudsopgave op basis van kopstijlen 1 en 2 (optioneel 3): "
            "model nee, leerling nee.",
            content,
        )
        self.assertIn('data-auto-award="true"', content)

    def test_document_cleanup_is_first_in_points_distribution(self):
        names = scoring_part_names(["Standaard", "Kop 1"])
        self.assertEqual(
            names,
            [
                "Document opschonen",
                "Stijlen op juiste alinea's",
                "Automatische nummering",
                "Stijl: Standaard",
                "Stijl: Kop 1",
                "Inhoudsopgave",
                "Pagina-eindes",
                "Directe alinearanden",
                "Tabelranden",
                "Kop- en voetteksten",
            ],
        )
        self.assertLess(
            names.index("Automatische nummering"),
            names.index("Stijl: Standaard"),
        )

    def test_style_definition_differences_use_three_columns_without_prefix(self):
        style_names = ["Titel", "Kop 1", "Kop 2", "Standaard"]
        sections = {
            f"Stijl: {name}": [
                Finding("Stijldefinitie — Grootte", "12 pt", "14 pt")
            ]
            for name in style_names
        }
        result = ComparisonResult(self.student, sections=sections)

        report = self.root / "style-report.html"
        write_report(result, report)
        content = report.read_text(encoding="utf-8")

        self.assertEqual(
            content.count(
                "<thead><tr><th>Onderdeel</th><th>Verwacht</th><th>Werkelijk</th></tr></thead>"
            ),
            len(style_names),
        )
        self.assertEqual(content.count("<th>Grootte</th>"), len(style_names))
        self.assertNotIn("Stijldefinitie", content)

    def test_builtin_style_names_are_shown_in_dutch(self):
        document = Document()
        document.add_paragraph("Titel", style="Title")
        document.add_paragraph("Kop", style="Heading 1")
        document.add_paragraph("Tekst", style="Normal")
        localized_heading = document.styles.add_style("Heading_1", 1)
        document.add_paragraph("Aangepaste kop", style=localized_heading)
        toc_style = document.styles.add_style("TOC 1", 1)
        document.add_paragraph("Inhoud", style=toc_style)
        document.save(self.reference)

        self.assertEqual(
            reference_style_names(self.reference),
            ["Titel", "Kop 1", "Standaard"],
        )

    def test_used_styles_are_ordered_by_heading_hierarchy(self):
        document = Document()
        document.add_paragraph("Tekst", style="Normal")
        document.add_paragraph("Kop 2", style="Heading 2")
        document.add_paragraph("Anders", style="Quote")
        document.add_paragraph("Kop 1", style="Heading 1")
        document.add_paragraph("Subtitel", style="Subtitle")
        document.add_paragraph("Titel", style="Title")
        document.add_paragraph("Kop 3", style="Heading 3")
        document.save(self.reference)

        self.assertEqual(
            reference_style_names(self.reference),
            [
                "Titel",
                "Ondertitel",
                "Kop 1",
                "Kop 2",
                "Kop 3",
                "Standaard",
                "Citaat",
            ],
        )

    def test_reports_character_changes_double_spaces_and_empty_paragraphs(self):
        self._make_document(self.student, text="Een voorbeeld?", double=True, empty=True)
        result = compare_documents(self.reference, self.student)
        findings = result.sections["Stijl: Standaard"]
        items = [finding.item for finding in findings]
        self.assertIn("Alinea 1 — tekenverschil", items)
        cleanup_items = [finding.item for finding in result.sections["Document opschonen"]]
        self.assertIn("Alinea 1 — dubbele spaties", cleanup_items)
        self.assertIn("Alinea 2 — lege alinea", cleanup_items)

    def test_cleanup_differences_do_not_reduce_style_scores(self):
        reference = Document()
        reference.add_paragraph("Eerste alinea.")
        reference.add_paragraph("Tweede alinea.")
        reference.save(self.reference)

        student = Document()
        student.add_paragraph("Eerste  alinea.")
        student.add_paragraph("")
        student.add_paragraph("Tweede alinea.")
        student.save(self.student)

        result = compare_documents(self.reference, self.student)
        self.assertTrue(result.sections["Stijl: Standaard"] == [])
        self.assertEqual(
            [finding.item for finding in result.sections["Document opschonen"]],
            ["Alinea 2 — lege alinea", "Alinea 1 — dubbele spaties"],
        )

    def test_compares_style_definitions_and_style_application(self):
        self._make_document(self.student)
        document = Document(self.student)
        document.styles["Normal"].font.size = Pt(18)
        document.paragraphs[0].style = "Title"
        document.save(self.student)
        result = compare_documents(self.reference, self.student)
        style_findings = result.sections["Stijl: Standaard"]
        self.assertIn("Stijldefinitie — Grootte", [finding.item for finding in style_findings])
        size_finding = next(
            finding for finding in style_findings
            if finding.item == "Stijldefinitie — Grootte"
        )
        self.assertEqual(size_finding.actual, "18 pt")
        self.assertIn(
            "Alinea 1 — toegepaste stijl",
            [f.item for f in result.sections["Stijlen op juiste alinea's"]],
        )
        self.assertNotIn(
            "Alinea 1 — toegepaste stijl",
            [f.item for f in result.sections["Stijl: Standaard"]],
        )

    def test_style_lengths_accept_plain_integer_values(self):
        self.assertEqual(_format_length(0, "cm"), "0 cm")
        self.assertEqual(_format_length(12700, "pt"), "1 pt")

    def test_cleanup_report_shows_only_locations_and_counts(self):
        self._make_document(self.student, text="Een  voorbeeld  tekst.")
        student = Document(self.student)
        student.add_paragraph("")
        student.save(self.student)
        result = compare_documents(self.reference, self.student)
        findings = result.sections["Document opschonen"]
        self.assertEqual(
            [finding.item for finding in findings],
            ["Alinea 2 — lege alinea", "Alinea 1 — dubbele spaties"],
        )
        self.assertEqual(
            [(finding.expected, finding.actual) for finding in findings],
            [("0", "1"), ("0", "2")],
        )

        report = self.root / "report.html"
        write_report(result, report)
        content = report.read_text(encoding="utf-8")
        cleanup_section = content[
            content.index("<section><h2>Document opschonen"):
            content.index("</section>", content.index("<section><h2>Document opschonen"))
        ]
        self.assertIn("Dubbele spaties (2 keer vergeten)", cleanup_section)
        self.assertIn("Alinea 1</strong></li>", cleanup_section)
        self.assertIn("Lege alinea&#x27;s (1 keer vergeten)", cleanup_section)
        self.assertIn("Alinea 2</strong></li>", cleanup_section)
        self.assertNotIn("Verwacht", cleanup_section)
        self.assertNotIn("Werkelijk", cleanup_section)
        self.assertNotIn("Een  voorbeeld", cleanup_section)
        self.assertNotIn("<del>", cleanup_section)
        self.assertNotIn("<ins>", cleanup_section)

    def test_wrong_paragraph_styles_show_both_styles_and_stacked_locations(self):
        result = ComparisonResult(
            self.student,
            sections={
                "Stijlen op juiste alinea's": [
                    Finding("Alinea 1 — toegepaste stijl", "Kop 1", "Standaard"),
                    Finding("Alinea 2 — toegepaste stijl", "Kop 1", "Standaard"),
                    Finding("Alinea 3 — toegepaste stijl", "Kop 2", "Standaard"),
                ]
            },
        )
        report = self.root / "style-assignment-report.html"
        write_report(result, report)
        content = report.read_text(encoding="utf-8")
        style_section = content[
            content.index("<section><h2>Stijlen op juiste alinea&#x27;s"):
            content.index("</section>", content.index("<section><h2>Stijlen op juiste alinea&#x27;s"))
        ]

        self.assertIn(
            "<thead><tr><th>Verwacht</th><th>Werkelijk</th><th>Alinea's</th></tr></thead>",
            style_section,
        )
        self.assertIn(
            "<td>Kop 1</td><td>Standaard</td><td>"
            '<div class="columns"><ul><li>Alinea 1</li><li>Alinea 2</li></ul></div></td>',
            style_section,
        )
        self.assertIn(
            '<td>Kop 2</td><td>Standaard</td><td><div class="columns"><ul><li>Alinea 3</li></ul></div></td>',
            style_section,
        )
        self.assertIn("<li>Alinea 1</li>", style_section)
        self.assertIn("<li>Alinea 2</li>", style_section)
        self.assertIn("<li>Alinea 3</li>", style_section)

    def test_scores_are_shown_in_their_report_sections(self):
        self._make_document(self.student)
        result = compare_documents(self.reference, self.student)
        report = self.root / "report.html"
        write_report(
            result,
            report,
            {"Document opschonen": 2, "Stijl: Standaard": 3},
        )
        content = report.read_text(encoding="utf-8")
        cleanup_section = content[
            content.index("<section><h2>Document opschonen"):
            content.index("</section>", content.index("<section><h2>Document opschonen"))
        ]
        style_section = content[
            content.index("<section><h2>Stijl: Standaard"):
            content.index("</section>", content.index("<section><h2>Stijl: Standaard"))
        ]
        self.assertIn('data-maximum="2"', cleanup_section)
        self.assertIn('data-maximum="3"', style_section)

    def test_title_style_hints_are_grouped_in_cleanup_report(self):
        reference = Document()
        reference.add_paragraph("Titel van document (1)", style="Heading 1")
        reference.add_paragraph("Tweede titel (2)", style="Heading 2")
        reference.save(self.reference)

        student = Document()
        student.add_paragraph("Titel van document", style="Heading 1")
        student.add_paragraph("Tweede titel (2)", style="Heading 2")
        student.save(self.student)

        result = compare_documents(self.reference, self.student)
        cleanup_findings = result.sections["Document opschonen"]
        self.assertEqual(
            [(finding.expected, finding.actual) for finding in cleanup_findings],
            [("(2)", "1")],
        )
        self.assertEqual(result.sections["Stijl: Kop 1"], [])
        self.assertEqual(result.sections["Stijl: Kop 2"], [])
        self.assertEqual(result.sections["Stijlen op juiste alinea's"], [])

        student = Document()
        student.add_paragraph("Titel van document (1)", style="Heading 1")
        student.add_paragraph("Tweede titel (2)", style="Heading 2")
        student.save(self.student)
        result = compare_documents(self.reference, self.student)
        cleanup_findings = result.sections["Document opschonen"]
        report = self.root / "style-hints-report.html"
        write_report(result, report)
        content = report.read_text(encoding="utf-8")
        cleanup_section = content[
            content.index("<section><h2>Document opschonen"):
            content.index("</section>", content.index("<section><h2>Document opschonen"))
        ]
        self.assertEqual(len(cleanup_findings), 2)
        self.assertIn("Stijlaanwijzingen (2 keer vergeten)", cleanup_section)
        self.assertIn("Alinea 1</strong> (1)</li>", cleanup_section)
        self.assertIn("Alinea 2</strong> (2)</li>", cleanup_section)
        self.assertNotIn("stijlaanwijzing (2) is niet verwijderd", cleanup_section)

    def test_style_assignment_is_reported_in_its_own_scoring_category(self):
        reference = Document()
        reference.add_paragraph("Hoofdtitel", style="Heading 1")
        reference.save(self.reference)
        student = Document()
        student.add_paragraph("Hoofdtitel", style="Normal")
        student.save(self.student)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(len(result.sections["Stijlen op juiste alinea's"]), 1)
        self.assertEqual(result.sections["Stijlen op juiste alinea's"][0].expected, "Kop 1")
        self.assertEqual(result.sections["Stijlen op juiste alinea's"][0].actual, "Standaard")
        self.assertEqual(result.sections["Stijl: Kop 1"], [])

    def test_reports_page_breaks_outside_toc_and_ignores_other_numbering(self):
        reference_doc = Document()
        reference_doc.add_paragraph("First")
        reference_doc.add_paragraph("Second").runs[0].add_break(WD_BREAK.PAGE)
        reference_doc.add_paragraph("Numbered", style="List Number")
        reference_doc.save(self.reference)

        student_doc = Document()
        student_doc.add_paragraph("First")
        student_doc.add_paragraph("Second")
        student_doc.add_paragraph("Numbered")
        student_doc.save(self.student)

        result = compare_documents(self.reference, self.student)
        self.assertIn("Pagina-eindes", result.sections)
        self.assertEqual(
            result.sections["Pagina-eindes"],
            [Finding("Overige handmatige pagina-eindes", "Alinea 2", "geen")],
        )
        self.assertEqual(
            result.summaries["Pagina-eindes"],
            "Handmatige pagina-eindes rond inhoudsopgave: model vóór nee, na nee; "
            "leerling vóór nee, na nee.",
        )
        self.assertIn("Automatische nummering", result.sections)
        self.assertEqual(result.sections["Automatische nummering"], [])
        self.assertEqual(
            result.summaries["Automatische nummering"],
            "Meer-niveaunummering op kopstijlen: model nee, leerling nee.",
        )

    def test_single_heading_style_numbering_is_not_a_multilevel_list(self):
        reference = Document()
        reference.add_paragraph("Titel", style="Heading 1")
        reference.save(self.reference)

        student = Document()
        student.add_paragraph("Titel", style="Heading 1")
        heading_style = student.styles["Heading 1"]
        numbering = heading_style._element.get_or_add_pPr().get_or_add_numPr()
        numbering.get_or_add_numId().val = 1
        student.save(self.student)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(result.sections["Automatische nummering"], [])
        self.assertEqual(
            result.summaries["Automatische nummering"],
            "Meer-niveaunummering op kopstijlen: model nee, leerling nee.",
        )

    def test_detects_multilevel_numbering_linked_to_heading_styles(self):
        def add_heading_numbering(document, levels):
            numbering = document.part.numbering_part.element
            abstract_ids = [
                int(item.get(qn("w:abstractNumId")))
                for item in numbering.findall(qn("w:abstractNum"))
            ]
            abstract_id = max(abstract_ids, default=0) + 1
            abstract = OxmlElement("w:abstractNum")
            abstract.set(qn("w:abstractNumId"), str(abstract_id))
            multilevel = OxmlElement("w:multiLevelType")
            multilevel.set(qn("w:val"), "multilevel")
            abstract.append(multilevel)

            for level, style_id, label in levels:
                definition = OxmlElement("w:lvl")
                definition.set(qn("w:ilvl"), str(level))
                number_format = OxmlElement("w:numFmt")
                number_format.set(qn("w:val"), "decimal")
                text = OxmlElement("w:lvlText")
                text.set(qn("w:val"), label)
                paragraph_style = OxmlElement("w:pStyle")
                paragraph_style.set(qn("w:val"), style_id)
                definition.extend((start := OxmlElement("w:start"), number_format,
                                  text, paragraph_style))
                start.set(qn("w:val"), "1")
                abstract.append(definition)
            numbering.append(abstract)

            number_ids = [
                int(item.get(qn("w:numId")))
                for item in numbering.findall(qn("w:num"))
            ]
            number_id = max(number_ids, default=0) + 1
            number = OxmlElement("w:num")
            number.set(qn("w:numId"), str(number_id))
            abstract_reference = OxmlElement("w:abstractNumId")
            abstract_reference.set(qn("w:val"), str(abstract_id))
            number.append(abstract_reference)
            numbering.append(number)

            for level, style_id, _label in levels:
                style = next(
                    style for style in document.styles if style.style_id == style_id
                )
                num_properties = style._element.get_or_add_pPr().get_or_add_numPr()
                num_properties.get_or_add_ilvl().val = level
                num_properties.get_or_add_numId().val = number_id

        reference = Document()
        add_heading_numbering(
            reference,
            [
                (0, "Heading1", "%1"),
                (1, "Heading2", "%1.%2"),
                (2, "Heading3", "%1.%2.%3"),
            ],
        )
        reference.save(self.reference)
        student = Document()
        student.save(self.student)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(
            [(finding.expected, finding.actual)
             for finding in result.sections["Automatische nummering"]],
            [("ja", "nee")],
        )

    def test_detects_generated_table_of_contents_field(self):
        reference_doc = Document()
        paragraph = reference_doc.add_paragraph()
        toc = OxmlElement("w:fldSimple")
        toc.set(qn("w:instr"), ' TOC \\o "1-3" ')
        paragraph._p.append(toc)
        reference_doc.save(self.reference)
        self._make_document(self.student)
        result = compare_documents(self.reference, self.student)
        self.assertEqual(
            result.sections["Inhoudsopgave"][0].expected,
            "ja",
        )

    def test_toc_check_ignores_entries_and_toc_style_differences(self):
        def add_toc(path, entries, font_size):
            document = Document()
            document.add_paragraph("Documenttitel", style="Heading 1")
            toc_style = document.styles.add_style("TOC 1", WD_STYLE_TYPE.PARAGRAPH)
            toc_style.font.size = Pt(font_size)
            paragraph = document.add_paragraph(style=toc_style)
            run = paragraph.add_run()
            begin = OxmlElement("w:fldChar")
            begin.set(qn("w:fldCharType"), "begin")
            instruction = OxmlElement("w:instrText")
            instruction.text = ' TOC \\o "1-3" '
            separate = OxmlElement("w:fldChar")
            separate.set(qn("w:fldCharType"), "separate")
            run._r.extend((begin, instruction, separate))
            for index, entry in enumerate(entries):
                entry_paragraph = paragraph if index == 0 else document.add_paragraph(style=toc_style)
                entry_paragraph.add_run(entry)
            end = OxmlElement("w:fldChar")
            end.set(qn("w:fldCharType"), "end")
            document.paragraphs[-1].add_run()._r.append(end)
            document.add_paragraph("Documenttekst")
            document.save(path)

        add_toc(self.reference, ["Hoofdstuk 1\t1", "Hoofdstuk 2\t2"], 10)
        add_toc(self.student, ["Hoofdstuk 1\t1", "Extra hoofdstuk\t3"], 18)
        result = compare_documents(self.reference, self.student)

        toc_findings = result.sections["Inhoudsopgave"]
        self.assertEqual(toc_findings, [])
        self.assertNotIn("Stijl: Inhoudsopgave 1", result.sections)
        self.assertNotIn(
            "Stijl: Inhoudsopgave 1",
            reference_style_names(self.reference),
        )
        self.assertNotIn("tekenverschil", [
            finding.item for findings in result.sections.values() for finding in findings
        ])

    def test_toc_page_break_check_excludes_recognized_breaks_from_other_locations(self):
        def make_document(path, before_break, after_break):
            document = Document()
            before = document.add_paragraph("Before")
            if before_break:
                before.runs[0].add_break(WD_BREAK.PAGE)
            toc_paragraph = document.add_paragraph()
            toc = OxmlElement("w:fldSimple")
            toc.set(qn("w:instr"), ' TOC \\o "1-2" ')
            run = OxmlElement("w:r")
            text = OxmlElement("w:t")
            text.text = "Generated contents"
            run.append(text)
            toc.append(run)
            toc_paragraph._p.append(toc)
            after = document.add_paragraph()
            if after_break:
                after.add_run().add_break(WD_BREAK.PAGE)
            after.add_run("After")
            document.save(path)

        make_document(self.reference, True, True)
        make_document(self.student, False, False)
        result = compare_documents(self.reference, self.student)

        self.assertEqual(
            [finding.item for finding in result.sections["Pagina-eindes"]],
            [
                "Handmatig pagina-einde vóór de inhoudsopgave",
                "Handmatig pagina-einde na de inhoudsopgave",
            ],
        )
        self.assertTrue(result.sections["Inhoudsopgave"] == [])
        self.assertEqual(result.other_page_breaks, ("geen", "geen"))

    def test_other_page_breaks_are_shown_in_report_and_affect_score(self):
        reference = Document()
        reference.add_paragraph("Eerste")
        reference.add_paragraph("Tweede")
        reference.add_paragraph("Derde")
        reference.save(self.reference)
        student = Document()
        student.add_paragraph("Eerste").runs[0].add_break(WD_BREAK.PAGE)
        student.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        student.add_paragraph("Tweede")
        student.add_paragraph("Derde").runs[0].add_break(WD_BREAK.PAGE)
        student.save(self.student)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(
            result.sections["Pagina-eindes"],
            [Finding("Overige handmatige pagina-eindes", "geen", "Alinea 1, Alinea 2, Alinea 4")],
        )
        report = self.root / "page-breaks.html"
        write_report(result, report, {"Pagina-eindes": 2})
        content = report.read_text(encoding="utf-8")
        self.assertIn(
            "<th>Overige handmatige pagina-eindes</th>"
            "<td>geen</td><td>Alinea 1, Alinea 2, Alinea 4</td>",
            content,
        )
        self.assertNotIn('data-auto-award="true"', content)

    def test_matching_other_page_breaks_remain_visible_without_penalty(self):
        for path, extra in ((self.reference, False), (self.student, True)):
            document = Document()
            if extra:
                document.add_paragraph("Extra")
            document.add_paragraph("Tekst").runs[0].add_break(WD_BREAK.PAGE)
            document.save(path)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(result.sections["Pagina-eindes"], [])
        self.assertEqual(result.other_page_breaks, ("Alinea 1", "Alinea 2"))
        report = self.root / "matching-page-breaks.html"
        write_report(result, report, {"Pagina-eindes": 2})
        content = report.read_text(encoding="utf-8")
        self.assertIn(
            "<th>Overige handmatige pagina-eindes</th>"
            "<td>Alinea 1</td><td>Alinea 2</td>",
            content,
        )
        self.assertIn('data-auto-award="true"', content)

    def test_additional_break_in_toc_boundary_paragraph_is_not_hidden(self):
        for path, extra in ((self.reference, False), (self.student, True)):
            document = Document()
            before = document.add_paragraph("Voor")
            before.runs[0].add_break(WD_BREAK.PAGE)
            if extra:
                before.runs[0].add_break(WD_BREAK.PAGE)
            paragraph = document.add_paragraph()
            toc = OxmlElement("w:fldSimple")
            toc.set(qn("w:instr"), ' TOC \\o "1-2" ')
            paragraph._p.append(toc)
            document.add_paragraph("Na").runs[0].add_break(WD_BREAK.PAGE)
            document.save(path)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(
            result.sections["Pagina-eindes"],
            [Finding("Overige handmatige pagina-eindes", "geen", "Alinea 1")],
        )

    def test_multiple_breaks_and_table_paragraphs_are_distinguishable(self):
        for path, count in ((self.reference, 1), (self.student, 2)):
            document = Document()
            document.add_paragraph("Inleiding")
            paragraph = document.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
            run = paragraph.add_run("Tabel")
            for _ in range(count):
                run.add_break(WD_BREAK.PAGE)
            run.add_break(WD_BREAK.LINE)
            document.save(path)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(
            result.sections["Pagina-eindes"],
            [Finding(
                "Overige handmatige pagina-eindes",
                "Alinea 2", "Alinea 2 (2 pagina-eindes)",
            )],
        )

    def test_two_breaks_in_single_toc_paragraph_are_not_reported_as_other(self):
        for path in (self.reference, self.student):
            document = Document()
            paragraph = document.add_paragraph()
            run = paragraph.add_run()
            run.add_break(WD_BREAK.PAGE)
            run.add_break(WD_BREAK.PAGE)
            toc = OxmlElement("w:fldSimple")
            toc.set(qn("w:instr"), ' TOC \\o "1-2" ')
            paragraph._p.append(toc)
            document.save(path)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(result.sections["Pagina-eindes"], [])
        self.assertEqual(result.other_page_breaks, ("geen", "geen"))
        self.assertIn("model vóór ja, na ja; leerling vóór ja, na ja", result.summaries["Pagina-eindes"])

    def test_toc_can_use_explicit_heading_style_mappings(self):
        reference = Document()
        paragraph = reference.add_paragraph()
        toc = OxmlElement("w:fldSimple")
        toc.set(
            qn("w:instr"),
            ' TOC \\t "Heading 1,1,Heading 2,2,Heading 3,3" ',
        )
        paragraph._p.append(toc)
        reference.save(self.reference)
        self._make_document(self.student)

        result = compare_documents(self.reference, self.student)
        self.assertEqual(result.sections["Inhoudsopgave"][0].expected, "ja")

    def test_check_folder_writes_reports_for_docx_files(self):
        students = self.root / "students"
        students.mkdir()
        self._make_document(students / "leerling.docx")
        reports = check_folder(
            self.reference, students, self.root / "reports", {"Stijl: Standaard": 2}
        )
        self.assertEqual([path.name for path in reports], ["leerling_rapport.html"])


if __name__ == "__main__":
    unittest.main()
