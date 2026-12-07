from __future__ import annotations

import difflib
import hashlib
import html
from itertools import zip_longest
import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from Shared.document_workflow import review_folder


_SIDES = {
    "top": "bovenrand", "bottom": "onderrand",
    "left": "linkerrand", "right": "rechterrand",
    "start": "beginrand", "end": "eindrand",
    "between": "tussenrand", "bar": "verticale rand",
    "insideH": "horizontale binnenrand", "insideV": "verticale binnenrand",
    "tl2br": "diagonaal linksboven-rechtsonder",
    "tr2bl": "diagonaal rechtsboven-linksonder",
}


def _borders(properties: Any, tag: str) -> dict[str, tuple[str, ...]]:
    if properties is None:
        return {}
    container = properties.find(qn(tag))
    if container is None:
        return {}
    result = {}
    for side in _SIDES:
        border = container.find(qn("w:" + side))
        if border is None:
            continue
        kind = border.get(qn("w:val"), "none")
        if kind in {"none", "nil"}:
            result[side] = ("Geen",)
            continue
        size = border.get(qn("w:sz"))
        color = border.get(qn("w:color"), "auto")
        theme = border.get(qn("w:themeColor"))
        shade = border.get(qn("w:themeShade"))
        tint = border.get(qn("w:themeTint"))
        if theme:
            color = "thema " + theme
            if shade:
                color += ", schaduw " + shade
            if tint:
                color += ", tint " + tint
        else:
            color = "automatisch" if color.lower() == "auto" else "#" + color.upper()
        try:
            thickness = f"{int(size) / 8:g} pt" if size is not None else "niet ingesteld"
        except ValueError:
            thickness = size
        result[side] = (kind, color, thickness)
    return result


def paragraph_style_border_settings(style: Any) -> dict[str, str | None]:
    borders = _borders(style._element.find(qn("w:pPr")), "w:pBdr")
    return {
        label.capitalize(): ", ".join(borders[side]) if side in borders else None
        for side, label in _SIDES.items()
        if side in {"top", "bottom", "left", "right", "start", "end", "between", "bar"}
    }


def _style_chain(style: Any) -> list[Any]:
    chain = []
    seen = set()
    while style is not None and style.style_id not in seen:
        chain.append(style)
        seen.add(style.style_id)
        style = style.base_style
    return list(reversed(chain))


def _style(document: Any, styles: dict[str, Any], style_id: str | None, style_type: Any) -> Any:
    if style_id:
        style = styles.get(style_id)
        return style if style is not None and style.type == style_type else None
    return document.styles.default(style_type)


def story_elements(document: Any) -> dict[str, Any]:
    stories = {"Document": document._element.body}
    previous: dict[tuple[str, str], Any] = {}
    for number, section in enumerate(document.sections, 1):
        for kind, label in (("header", "Koptekst"), ("footer", "Voettekst")):
            for variant, name in (("default", "standaard"), ("first", "eerste pagina"),
                                  ("even", "even pagina")):
                reference = next(
                    (item for item in section._sectPr.findall(qn(f"w:{kind}Reference"))
                     if item.get(qn("w:type")) == variant),
                    None,
                )
                key = (kind, variant)
                if reference is not None:
                    previous[key] = document.part.related_parts[reference.get(qn("r:id"))].element
                if key in previous:
                    stories[f"Sectie {number} — {label} ({name})"] = previous[key]
    return stories


def _paragraph_text(paragraph: Any) -> str:
    return " ".join("".join(element.text or "" for element in paragraph.iter(qn("w:t"))).split())


def _pairs(reference: list[Any], student: list[Any], key: Any) -> list[tuple[Any, Any, int]]:
    result = []
    matcher = difflib.SequenceMatcher(
        a=[key(element) for element in reference],
        b=[key(element) for element in student],
        autojunk=False,
    )
    for _, first, last, other_first, other_last in matcher.get_opcodes():
        for offset, (expected, actual) in enumerate(zip_longest(
            reference[first:last], student[other_first:other_last]
        )):
            result.append((expected, actual, other_first + offset + 1))
    return result


def _compare_borders(result: list[tuple[str, str, str]], location: str,
                     expected: dict[str, tuple[str, ...]],
                     actual: dict[str, tuple[str, ...]],
                     missing: tuple[str, ...] = ("Geen",)) -> None:
    for side, label in _SIDES.items():
        left, right = expected.get(side, missing), actual.get(side, missing)
        if left != right:
            result.append((f"{location} — {label}", ", ".join(left), ", ".join(right)))


def _table_style_rules(document: Any, styles: dict[str, Any], table: Any) -> dict[str, dict[str, tuple[str, ...]]]:
    properties = table.find(qn("w:tblPr"))
    style_element = properties.find(qn("w:tblStyle")) if properties is not None else None
    style_id = style_element.get(qn("w:val")) if style_element is not None else None
    rules: dict[str, dict[str, tuple[str, ...]]] = {}
    for style in _style_chain(_style(document, styles, style_id, WD_STYLE_TYPE.TABLE)):
        for container, tag in (("w:tblPr", "w:tblBorders"), ("w:tcPr", "w:tcBorders")):
            rules.setdefault(container, {}).update(_borders(style._element.find(qn(container)), tag))
        for conditional in style._element.findall(qn("w:tblStylePr")):
            condition = conditional.get(qn("w:type"), "")
            for container, tag in (("w:tblPr", "w:tblBorders"), ("w:tcPr", "w:tcBorders")):
                key = condition + " " + container
                rules.setdefault(key, {}).update(_borders(conditional.find(qn(container)), tag))
    return rules


def _table_rule_name(key: str) -> str:
    labels = {
        "w:tblPr": "tabel", "w:tcPr": "cel",
        "firstRow": "eerste rij", "lastRow": "laatste rij",
        "firstCol": "eerste kolom", "lastCol": "laatste kolom",
        "band1Horz": "eerste horizontale band", "band2Horz": "tweede horizontale band",
        "band1Vert": "eerste verticale band", "band2Vert": "tweede verticale band",
        "nwCell": "cel linksboven", "neCell": "cel rechtsboven",
        "swCell": "cel linksonder", "seCell": "cel rechtsonder",
        "wholeTable": "volledige tabel",
    }
    return ", ".join(labels.get(part, part) for part in key.split())


def _table_border_sets(table: Any) -> dict[str, dict[str, tuple[str, ...]]]:
    sets = {"Tabel": _borders(table.find(qn("w:tblPr")), "w:tblBorders")}
    for row_index, row in enumerate(table.findall(qn("w:tr")), 1):
        sets[f"Rij {row_index}"] = _borders(row.find(qn("w:tblPrEx")), "w:tblBorders")
        for cell_index, cell in enumerate(row.findall(qn("w:tc")), 1):
            sets[f"Rij {row_index}, cel {cell_index}"] = _borders(
                cell.find(qn("w:tcPr")), "w:tcBorders"
            )
    return sets


def compare_borders(reference: Any, student: Any) -> list[tuple[str, str, str, str]]:
    result: list[tuple[str, str, str, str]] = []
    reference_stories = story_elements(reference)
    student_stories = story_elements(student)
    reference_styles = {style.style_id: style for style in reference.styles}
    student_styles = {style.style_id: style for style in student.styles}
    for name in dict.fromkeys([*reference_stories, *student_stories]):
        left, right = reference_stories.get(name), student_stories.get(name)
        left_paragraphs = list(left.iter(qn("w:p"))) if left is not None else []
        right_paragraphs = list(right.iter(qn("w:p"))) if right is not None else []
        for expected, actual, number in _pairs(left_paragraphs, right_paragraphs, _paragraph_text):
            differences: list[tuple[str, str, str]] = []
            _compare_borders(
                differences, f"{name}, alinea {number}",
                _borders(expected.find(qn("w:pPr")), "w:pBdr") if expected is not None else {},
                _borders(actual.find(qn("w:pPr")), "w:pBdr") if actual is not None else {},
                missing=("Niet ingesteld",),
            )
            result.extend(("Directe alinearanden", location, left_value, right_value)
                          for location, left_value, right_value in differences)
        left_tables = list(left.iter(qn("w:tbl"))) if left is not None else []
        right_tables = list(right.iter(qn("w:tbl"))) if right is not None else []
        for index, (expected, actual) in enumerate(zip_longest(left_tables, right_tables), 1):
            left_sets = _table_border_sets(expected) if expected is not None else {}
            right_sets = _table_border_sets(actual) if actual is not None else {}
            left_rules = _table_style_rules(reference, reference_styles, expected) if expected is not None else {}
            right_rules = _table_style_rules(student, student_styles, actual) if actual is not None else {}
            differences = []
            for key in dict.fromkeys([*left_rules, *right_rules]):
                _compare_borders(differences, f"{name}, tabel {index}, tabelstijl {_table_rule_name(key)}",
                                 left_rules.get(key, {}), right_rules.get(key, {}))
            for key in dict.fromkeys([*left_sets, *right_sets]):
                _compare_borders(differences, f"{name}, tabel {index}, {key}",
                                 left_sets.get(key, {}), right_sets.get(key, {}))
            result.extend(("Tabelranden", location, left_value, right_value)
                          for location, left_value, right_value in differences)
    return result


def _xml_value(element: Any) -> str:
    if element is None:
        return "Niet ingesteld"

    def convert(node: Any) -> str:
        tag = node.tag.split("}")[-1]
        attributes = ", ".join(
            f"{name.split('}')[-1]}={value}"
            for name, value in sorted(node.attrib.items())
            if not name.split("}")[-1].startswith("rsid")
        )
        children = ", ".join(convert(child) for child in node)
        values = ", ".join(value for value in (attributes, children) if value)
        return f"{tag}({values})" if values else tag

    return convert(element)


def _fields(paragraph: Any) -> str:
    instructions = []
    stack: list[str] = []
    for element in paragraph.iter():
        if element.tag == qn("w:fldSimple"):
            instructions.append(element.get(qn("w:instr"), ""))
        elif element.tag == qn("w:fldChar"):
            kind = element.get(qn("w:fldCharType"))
            if kind == "begin":
                stack.append("")
            elif kind == "end" and stack:
                instructions.append(stack.pop())
        elif element.tag == qn("w:instrText") and stack:
            stack[-1] += element.text or ""
    instructions.extend(stack)
    return "; ".join(" ".join(item.split()) for item in instructions) or "Geen"


def _images(document: Any, story: Any) -> list[str]:
    result = []
    part = next((part for part in document.part.related_parts.values()
                 if getattr(part, "element", None) is story), None)
    if part is None:
        return result
    for element in story.iter():
        for attribute in (qn("r:embed"), qn("r:link"), qn("r:id")):
            relationship_id = element.get(attribute)
            if not relationship_id or relationship_id not in part.rels:
                continue
            relationship = part.rels[relationship_id]
            if not relationship.reltype.endswith("/image"):
                continue
            if relationship.is_external:
                result.append("Externe afbeelding: " + relationship.target_ref)
            else:
                digest = hashlib.sha256(relationship.target_part.blob).hexdigest()
                result.append("Afbeelding SHA-256: " + digest)
    return result


def _image_layouts(story: Any) -> list[str]:
    layouts = []
    for element in story.iter():
        if element.tag not in {qn("w:drawing"), qn("w:pict")}:
            continue
        parts = [
            _xml_value(child)
            for child in element.iter()
            if child.tag.split("}")[-1] in {
                "extent", "positionH", "positionV", "wrapNone",
                "wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom",
            }
        ]
        layouts.append(", ".join(parts) or "Niet ingesteld")
    return layouts


def compare_header_footers(
    reference: Any, student: Any,
    style_settings: Callable[[Any], dict[str, Any]],
    style_name: Callable[[Any], str],
) -> list[tuple[str, str, str]]:
    result: list[tuple[str, str, str]] = []
    left_stories, right_stories = story_elements(reference), story_elements(student)
    for name in dict.fromkeys([*left_stories, *right_stories]):
        if name == "Document":
            continue
        left, right = left_stories.get(name), right_stories.get(name)
        left_paragraphs = list(left.iter(qn("w:p"))) if left is not None else []
        right_paragraphs = list(right.iter(qn("w:p"))) if right is not None else []
        left_text = [Paragraph(element, reference).text for element in left_paragraphs]
        right_text = [Paragraph(element, student).text for element in right_paragraphs]
        matcher = difflib.SequenceMatcher(a=left_text, b=right_text, autojunk=False)

        def add(location: str, expected: Any, actual: Any) -> None:
            if expected != actual:
                result.append((location, str(expected), str(actual)))

        for _, first, last, other_first, other_last in matcher.get_opcodes():
            for offset, (expected, actual) in enumerate(zip_longest(
                left_paragraphs[first:last], right_paragraphs[other_first:other_last]
            )):
                location = f"{name}, alinea {other_first + offset + 1}"
                if expected is None or actual is None:
                    add(location, "aanwezig" if expected is not None else "ontbreekt",
                        "aanwezig" if actual is not None else "ontbreekt")
                    continue
                left_paragraph = Paragraph(expected, reference)
                right_paragraph = Paragraph(actual, student)
                add(location + " — tekst", left_paragraph.text, right_paragraph.text)
                add(location + " — velden", _fields(expected), _fields(actual))
                add(location + " — alineastijl", style_name(left_paragraph.style),
                    style_name(right_paragraph.style))
                left_settings = style_settings(left_paragraph.style)
                right_settings = style_settings(right_paragraph.style)
                for setting in dict.fromkeys([*left_settings, *right_settings]):
                    add(location + " — stijl: " + setting,
                        left_settings.get(setting), right_settings.get(setting))
                for label, tag in (
                    ("uitlijning", "w:jc"), ("inspringing", "w:ind"),
                    ("afstand", "w:spacing"), ("tabstops", "w:tabs"),
                    ("alineaopmaak", "w:rPr"),
                ):
                    left_ppr, right_ppr = expected.find(qn("w:pPr")), actual.find(qn("w:pPr"))
                    add(location + " — " + label,
                        _xml_value(left_ppr.find(qn(tag)) if left_ppr is not None else None),
                        _xml_value(right_ppr.find(qn(tag)) if right_ppr is not None else None))
                def characters(paragraph: Paragraph) -> tuple[str, list[Any]]:
                    text = ""
                    runs = []
                    for run in paragraph.runs:
                        text += run.text
                        runs.extend([run] * len(run.text))
                    return text, runs

                left_run_text, left_runs = characters(left_paragraph)
                right_run_text, right_runs = characters(right_paragraph)
                run_matcher = difflib.SequenceMatcher(
                    a=left_run_text, b=right_run_text, autojunk=False
                )
                compared_runs: set[tuple[int, int]] = set()
                for _, start, end, other_start, other_end in run_matcher.get_opcodes():
                    for left_run, right_run in zip(
                        left_runs[start:end], right_runs[other_start:other_end]
                    ):
                        pair = (id(left_run), id(right_run))
                        if pair in compared_runs:
                            continue
                        compared_runs.add(pair)
                        prefix = f"{location}, tekstdeel {other_start + 1}"
                        add(prefix + " — tekenopmaak",
                            _xml_value(left_run._r.rPr), _xml_value(right_run._r.rPr))
                        add(prefix + " — tekenstijl",
                            style_name(left_run.style), style_name(right_run.style))
                        left_run_settings = style_settings(left_run.style)
                        right_run_settings = style_settings(right_run.style)
                        for setting in dict.fromkeys([*left_run_settings, *right_run_settings]):
                            add(prefix + " — tekenstijl: " + setting,
                                left_run_settings.get(setting), right_run_settings.get(setting))

        left_images = _images(reference, left) if left is not None else []
        right_images = _images(student, right) if right is not None else []
        for index, (expected, actual) in enumerate(zip_longest(left_images, right_images), 1):
            add(f"{name}, afbeelding {index}", expected or "Geen", actual or "Geen")
        left_layouts = _image_layouts(left) if left is not None else []
        right_layouts = _image_layouts(right) if right is not None else []
        for index, (expected, actual) in enumerate(zip_longest(left_layouts, right_layouts), 1):
            if expected is not None and actual is not None:
                add(f"{name}, afbeelding {index} — positie en afmetingen", expected, actual)
    return result


GLOBAL_SCORING_PARTS = (
    "Document opschonen",
    "Stijlen op juiste alinea's",
    "Automatische nummering",
    "Inhoudsopgave",
    "Pagina-eindes",
    "Directe alinearanden",
    "Tabelranden",
    "Kop- en voetteksten",
)

_DUTCH_BUILTIN_STYLE_NAMES = {
    "Normal": "Standaard",
    "BodyText": "Hoofdtekst",
    "BodyText2": "Hoofdtekst 2",
    "BodyText3": "Hoofdtekst 3",
    "Title": "Titel",
    "Subtitle": "Ondertitel",
    "Heading1": "Kop 1",
    "Heading2": "Kop 2",
    "Heading3": "Kop 3",
    "Heading4": "Kop 4",
    "Heading5": "Kop 5",
    "Heading6": "Kop 6",
    "Heading7": "Kop 7",
    "Heading8": "Kop 8",
    "Heading9": "Kop 9",
    "Caption": "Bijschrift",
    "Quote": "Citaat",
    "IntenseQuote": "Intens citaat",
    "ListParagraph": "Lijstalinea",
    "NoSpacing": "Geen afstand",
    "Header": "Koptekst",
    "Footer": "Voettekst",
    "FootnoteText": "Voetnoottekst",
    "EndnoteText": "Eindnoottekst",
    "FootnoteReference": "Voetnootverwijzing",
    "EndnoteReference": "Eindnootverwijzing",
    "TOCHeading": "Inhoudsopgavekop",
    "TOC1": "Inhoudsopgave 1",
    "TOC2": "Inhoudsopgave 2",
    "TOC3": "Inhoudsopgave 3",
    "TOC4": "Inhoudsopgave 4",
    "TOC5": "Inhoudsopgave 5",
    "TOC6": "Inhoudsopgave 6",
    "TOC7": "Inhoudsopgave 7",
    "TOC8": "Inhoudsopgave 8",
    "TOC9": "Inhoudsopgave 9",
    "Hyperlink": "Hyperlink",
    "FollowedHyperlink": "Gevolgde hyperlink",
    "DefaultParagraphFont": "Standaardlettertype",
}
_DUTCH_BUILTIN_STYLE_NAMES_NORMALIZED = {
    re.sub(r"[\s_-]+", "", name).casefold(): dutch_name
    for name, dutch_name in _DUTCH_BUILTIN_STYLE_NAMES.items()
}


@dataclass(frozen=True)
class Finding:
    item: str
    expected: str
    actual: str


@dataclass
class ComparisonResult:
    student_file: Path
    sections: dict[str, list[Finding]] = field(default_factory=dict)
    summaries: dict[str, str] = field(default_factory=dict)
    other_page_breaks: tuple[str, str] | None = None
    error: str | None = None

    @property
    def matches(self) -> bool:
        return not any(self.sections.values()) and self.error is None


def _document_paragraphs(document: Any) -> list[Paragraph]:
    return [
        Paragraph(element, document)
        for element in document._element.body.iter(qn("w:p"))
    ]


def _style_name(style: Any) -> str:
    if style is None:
        return "Geen stijl"
    for name in (style.style_id, style.name):
        dutch_name = _DUTCH_BUILTIN_STYLE_NAMES.get(name)
        if dutch_name is None:
            normalized = re.sub(r"[\s_-]+", "", name).casefold()
            dutch_name = _DUTCH_BUILTIN_STYLE_NAMES_NORMALIZED.get(normalized)
        if dutch_name is not None:
            return dutch_name
    return style.name


def _paragraph_uses_style_on_text(paragraph: Paragraph, style: Any) -> bool:
    linked_style = style._element.find(qn("w:link"))
    if linked_style is None:
        return False
    linked_style_id = linked_style.get(qn("w:val"))
    if not linked_style_id:
        return False

    text_runs = []
    for run in paragraph._p.iter(qn("w:r")):
        if not any(text.text for text in run.iter(qn("w:t"))):
            continue
        properties = run.find(qn("w:rPr"))
        run_style = properties.find(qn("w:rStyle")) if properties is not None else None
        text_runs.append(
            run_style is not None and run_style.get(qn("w:val")) == linked_style_id
        )
    return bool(text_runs) and all(text_runs)


def _toc_paragraph_indexes(document: Any, paragraphs: list[Paragraph]) -> set[int]:
    indexes: set[int] = set()
    field_stack: list[dict[str, Any]] = []
    paragraph_indexes = {id(paragraph._p): index for index, paragraph in enumerate(paragraphs)}

    for paragraph in paragraphs:
        index = paragraph_indexes[id(paragraph._p)]
        if re.fullmatch(r"TOC\d+", paragraph.style.style_id, flags=re.IGNORECASE):
            indexes.add(index)
        if any(field["is_toc"] and field["separated"] for field in field_stack):
            indexes.add(index)

        for element in paragraph._p.iter():
            if element.tag == qn("w:fldChar"):
                field_type = element.get(qn("w:fldCharType"))
                if field_type == "begin":
                    field_stack.append({"instruction": "", "is_toc": False, "separated": False})
                elif field_type == "separate" and field_stack:
                    field = field_stack[-1]
                    field["is_toc"] = bool(
                        re.search(r"\bTOC\b", field["instruction"], flags=re.IGNORECASE)
                    )
                    field["separated"] = True
                    if field["is_toc"]:
                        indexes.add(index)
                elif field_type == "end" and field_stack:
                    field = field_stack.pop()
                    if field["is_toc"] and field["separated"]:
                        indexes.add(index)
            elif element.tag == qn("w:instrText") and field_stack:
                field_stack[-1]["instruction"] += element.text or ""

        simple_fields = paragraph._p.iter(qn("w:fldSimple"))
        if any(
            re.search(r"\bTOC\b", field.get(qn("w:instr")) or "", flags=re.IGNORECASE)
            for field in simple_fields
        ):
            indexes.add(index)

    return indexes


def _toc_field_instructions(document: Any) -> list[str]:
    instructions: list[str] = []
    field_stack: list[str] = []
    for element in document._element.body.iter():
        if element.tag == qn("w:fldChar"):
            field_type = element.get(qn("w:fldCharType"))
            if field_type == "begin":
                field_stack.append("")
            elif field_type == "end" and field_stack:
                instructions.append(field_stack.pop())
        elif element.tag == qn("w:instrText"):
            if field_stack:
                field_stack[-1] += element.text or ""
        elif element.tag == qn("w:fldSimple"):
            instruction = element.get(qn("w:instr"))
            if instruction:
                instructions.append(instruction)
    instructions.extend(field_stack)
    return [
        instruction for instruction in instructions
        if re.search(r"\bTOC\b", instruction, flags=re.IGNORECASE)
    ]


def _has_heading_style_toc(document: Any) -> bool:
    for instruction in _toc_field_instructions(document):
        outline_range = re.search(
            r'\\o\s+"(\d+)\s*-\s*(\d+)"', instruction, flags=re.IGNORECASE
        )
        if outline_range and int(outline_range.group(1)) <= 1 \
                and int(outline_range.group(2)) >= 2:
            return True

        style_switch = re.search(r'\\t\s+"([^"]+)"', instruction, flags=re.IGNORECASE)
        if style_switch is None:
            continue
        style_mappings = [
            item.strip() for item in style_switch.group(1).split(",")
        ]
        heading_levels = set()
        for index in range(0, len(style_mappings) - 1, 2):
            style_name = re.sub(r"[\s_-]+", "", style_mappings[index]).casefold()
            level = re.fullmatch(r"(?:heading|kop)([1-3])", style_name)
            if level and style_mappings[index + 1].isdigit():
                heading_levels.add(int(level.group(1)))
        if {1, 2}.issubset(heading_levels):
            return True
    return False


def _toc_page_breaks(
    paragraphs: list[Paragraph], toc_paragraphs: set[int]
) -> tuple[bool, bool]:
    if not toc_paragraphs:
        return False, False
    first = min(toc_paragraphs)
    last = max(toc_paragraphs)
    break_counts = {
        index: sum(
            1 for element in paragraph._p.iter(qn("w:br"))
            if element.get(qn("w:type")) == "page"
        )
        for index, paragraph in enumerate(paragraphs)
    }
    # De titel "Inhoudsopgave" staat tussen het pagina-einde en de eerste vermelding.
    before = any(break_counts.get(index, 0) > 0 for index in (first - 2, first - 1, first))
    after = (
        any(break_counts.get(index, 0) > 0 for index in (last + 1, last + 2))
        or break_counts.get(last, 0) > (1 if first == last else 0)
    )
    return before, after


def _other_page_break_counts(
    paragraphs: list[Paragraph], toc_paragraphs: set[int]
) -> list[int]:
    counts = [
        sum(
            1 for element in paragraph._p.iter(qn("w:br"))
            if element.get(qn("w:type")) == "page"
        )
        for paragraph in paragraphs
    ]
    if not toc_paragraphs:
        return counts

    first, last = min(toc_paragraphs), max(toc_paragraphs)
    original = counts.copy()
    before, after = _toc_page_breaks(paragraphs, toc_paragraphs)
    if before:
        for index in (first - 2, first - 1, first):
            if 0 <= index < len(counts) and counts[index]:
                counts[index] -= 1
                break
    if after:
        for index in (last + 1, last + 2, last):
            if (0 <= index < len(counts) and counts[index]
                    and (index != last or original[index] > (1 if first == last else 0))):
                counts[index] -= 1
                break
    return counts


def _page_break_locations(counts: list[int]) -> str:
    locations = [
        f"Alinea {index + 1}" + (f" ({count} pagina-eindes)" if count > 1 else "")
        for index, count in enumerate(counts) if count
    ]
    return ", ".join(locations) if locations else "geen"


def _style_sort_key(name: str) -> tuple[int, int]:
    priority = {
        "Titel": 0,
        "Ondertitel": 1,
        **{f"Kop {level}": level + 1 for level in range(1, 10)},
        "Standaard": 11,
    }
    return priority.get(name, 12), 0


def _used_style_names(
    document: Any, excluded_paragraphs: set[int] | None = None
) -> list[str]:
    names: list[str] = []
    excluded_paragraphs = excluded_paragraphs or set()
    for index, paragraph in enumerate(_document_paragraphs(document)):
        if index in excluded_paragraphs:
            continue
        run_style_names = [
            _style_name(run.style)
            for run in paragraph.runs
            if run._r.rPr is not None and run._r.rPr.rStyle is not None
        ]
        for name in [_style_name(paragraph.style), *run_style_names]:
            if name not in names:
                names.append(name)
    for location, element in story_elements(document).items():
        if location == "Document":
            continue
        for paragraph_element in element.iter(qn("w:p")):
            name = _style_name(Paragraph(paragraph_element, document).style)
            if name not in names:
                names.append(name)
    if not names and not excluded_paragraphs:
        return ["Standaard"]
    return sorted(names, key=_style_sort_key)


def reference_style_names(path: Path) -> list[str]:
    document = Document(path)
    paragraphs = _document_paragraphs(document)
    toc_paragraphs = _toc_paragraph_indexes(document, paragraphs)
    return _used_style_names(document, toc_paragraphs)


def scoring_part_names(style_names: list[str]) -> list[str]:
    return [
        GLOBAL_SCORING_PARTS[0],
        GLOBAL_SCORING_PARTS[1],
        GLOBAL_SCORING_PARTS[2],
        *(f"Stijl: {name}" for name in style_names),
        *GLOBAL_SCORING_PARTS[3:],
    ]


_STYLE_HINT_PATTERN = re.compile(r"\s*\(\s*(\d+)\s*\)")


def _style_hint(text: str) -> str | None:
    match = _STYLE_HINT_PATTERN.search(text)
    return match.group(1) if match else None


def _without_style_hint(text: str) -> str:
    return _STYLE_HINT_PATTERN.sub("", text)


def _heading_level_for_style(document: Any, style_id: str | None) -> int | None:
    if not style_id:
        return None
    style = next(
        (item for item in document.styles if item.style_id == style_id),
        None,
    )
    while style is not None:
        match = re.fullmatch(r"(?:Heading|Kop)\s*([1-3])", style.style_id, flags=re.IGNORECASE)
        if match is None:
            match = re.fullmatch(r"(?:heading|kop)\s*([1-3])", style.name, flags=re.IGNORECASE)
        if match is not None:
            return int(match.group(1))
        style = style.base_style
    return None


def _numbering_element(document: Any) -> Any | None:
    # numbering_part raakt een fout als het document geen nummeringsbestand heeft.
    for relationship in document.part.rels.values():
        if relationship.reltype.endswith("/numbering") and not relationship.is_external:
            return relationship.target_part.element
    return None


def _has_multilevel_heading_numbering(document: Any) -> bool:
    numbering = _numbering_element(document)
    if numbering is None:
        return False
    abstracts = {
        item.get(qn("w:abstractNumId")): item
        for item in numbering.findall(qn("w:abstractNum"))
    }
    abstract_for_num = {
        item.get(qn("w:numId")): (
            item.find(qn("w:abstractNumId")).get(qn("w:val"))
            if item.find(qn("w:abstractNumId")) is not None else None
        )
        for item in numbering.findall(qn("w:num"))
    }

    style_level_mappings: dict[str, set[tuple[str, int]]] = {}
    for style in document.styles:
        if style.type != WD_STYLE_TYPE.PARAGRAPH:
            continue
        inherited_style = style
        while inherited_style is not None:
            properties = inherited_style._element.pPr
            num_properties = properties.numPr if properties is not None else None
            if num_properties is not None and num_properties.numId is not None:
                num_id = num_properties.numId.val
                level = num_properties.ilvl.val if num_properties.ilvl is not None else 0
                abstract_id = abstract_for_num.get(str(num_id))
                if abstract_id is not None:
                    style_level_mappings.setdefault(abstract_id, set()).add(
                        (style.style_id, level)
                    )
                break
            inherited_style = inherited_style.base_style

    for abstract_id, abstract in abstracts.items():
        multi_level = abstract.find(qn("w:multiLevelType"))
        if (
            multi_level is None
            or multi_level.get(qn("w:val")) not in {"multilevel", "hybridMultilevel"}
            or abstract_id not in abstract_for_num.values()
        ):
            continue
        mapped_levels: dict[int, tuple[int, str, str]] = {}
        for level_definition in abstract.findall(qn("w:lvl")):
            level_text = level_definition.find(qn("w:lvlText"))
            number_format = level_definition.find(qn("w:numFmt"))
            style = level_definition.find(qn("w:pStyle"))
            level_value = level_definition.get(qn("w:ilvl"))
            if level_value is None or level_text is None or number_format is None:
                continue
            # Alleen een echte koppeling in de stijl zelf telt; een pStyle in de
            # lijstdefinitie of nummering op de tekst volstaat niet.
            style_level = next(
                (
                    _heading_level_for_style(document, style_id)
                    for style_id, assigned_level
                    in style_level_mappings.get(abstract_id, set())
                    if assigned_level == int(level_value)
                    and _heading_level_for_style(document, style_id) is not None
                ),
                None,
            )
            if style_level is not None:
                mapped_levels[style_level] = (
                    int(level_value),
                    level_text.get(qn("w:val")) or "",
                    number_format.get(qn("w:val")) or "",
                )

        if not {1, 2}.issubset(mapped_levels):
            continue
        if any(
            not re.fullmatch(r"decimal", mapped_levels[level][2], re.I)
            for level in ({1, 2} | ({3} if 3 in mapped_levels else set()))
        ):
            continue
        if mapped_levels[1][0] != 0 or mapped_levels[2][0] != 1:
            continue
        if not re.fullmatch(r"%1\D*", mapped_levels[1][1]) or not re.fullmatch(
            r"%1\D+%2\D*", mapped_levels[2][1]
        ):
            continue

        if 3 in mapped_levels and (
            mapped_levels[3][0] != 2
            or not re.fullmatch(r"%1\D+%2\D+%3\D*", mapped_levels[3][1])
        ):
            continue
        return True
    return False


def _format_length(value: Any, unit: str) -> str:
    if value is None:
        return "Niet ingesteld"
    emus_per_unit = 360_000 if unit == "cm" else 12_700
    amount = float(value) / emus_per_unit
    return f"{amount:g} {unit}"


def _setting_value(value: Any) -> str:
    if value is None:
        return "Niet ingesteld"
    if isinstance(value, bool):
        return "Aan" if value else "Uit"
    return str(value)


def _style_settings(
    style: Any, seen: frozenset[str] = frozenset()
) -> dict[str, Any]:
    if style.style_id in seen:
        return {"Overervingslus": style.style_id}
    font = style.font
    color = font.color
    settings: dict[str, Any] = {
        "Stijltype": {
            WD_STYLE_TYPE.PARAGRAPH: "Alinea",
            WD_STYLE_TYPE.CHARACTER: "Teken",
            WD_STYLE_TYPE.TABLE: "Tabel",
            WD_STYLE_TYPE.LIST: "Lijst",
        }.get(style.type, str(style.type)),
        "Lettertype": font.name,
        "Grootte": f"{font.size.pt:g} pt" if font.size is not None else None,
        "Vet": font.bold,
        "Cursief": font.italic,
        "Onderstrepen": font.underline,
        "Doorhalen": font.strike,
        "Hoofdletters": font.all_caps,
        "Klein kapitaal": font.small_caps,
        "Subscript": font.subscript,
        "Superscript": font.superscript,
        "Tekstkleur": (
            (
                f"RGB {color.rgb}" if color.rgb is not None
                else f"Themakleur {color.theme_color}"
                if color.theme_color is not None else "Automatisch"
            )
            + (
                f", helderheid {color.theme_brightness:g}"
                if getattr(color, "theme_brightness", None) is not None else ""
            )
            if color is not None else None
        ),
    }
    if style.type == WD_STYLE_TYPE.PARAGRAPH:
        paragraph = style.paragraph_format
        alignment = paragraph.alignment
        alignments = {
            0: "Links uitlijnen",
            1: "Centreren",
            2: "Rechts uitlijnen",
            3: "Uitvullen",
            4: "Verdeeld",
            5: "Uitvullen (medium)",
            6: "Thais verdeeld",
        }
        special_indent = paragraph.first_line_indent
        if special_indent is None:
            special_indent_value = None
        elif special_indent < 0:
            special_indent_value = f"Verkeerd-om: {_format_length(-special_indent, 'cm')}"
        else:
            special_indent_value = f"Eerste regel: {_format_length(special_indent, 'cm')}"
        line_spacing = paragraph.line_spacing
        if line_spacing is not None and not isinstance(line_spacing, (int, float)):
            line_spacing = _format_length(line_spacing, "pt")
        elif isinstance(line_spacing, float):
            line_spacing = f"Meerdere {line_spacing:g}"
        tabs = []
        tab_alignments = {
            0: "Links",
            1: "Gecentreerd",
            2: "Rechts",
            3: "Decimaal",
            4: "Staand",
        }
        tab_leaders = {
            0: "Geen",
            1: "Punten",
            2: "Streepjes",
            3: "Lijn",
            4: "Zware lijn",
            5: "Middenpunt",
        }
        for tab in paragraph.tab_stops:
            tabs.append(
                f"{_format_length(tab.position, 'cm')} "
                f"({tab_alignments.get(tab.alignment, 'Links')}, "
                f"{tab_leaders.get(tab.leader, 'Geen')})"
            )
        settings.update({
            "Uitlijning": alignments.get(alignment, "Niet ingesteld"),
            "Inspringing links": _format_length(paragraph.left_indent, "cm"),
            "Inspringing rechts": _format_length(paragraph.right_indent, "cm"),
            "Speciaal": special_indent_value,
            "Afstand vóór": _format_length(paragraph.space_before, "pt"),
            "Afstand na": _format_length(paragraph.space_after, "pt"),
            "Regelafstand": _setting_value(line_spacing),
            "Regels bijeenhouden": paragraph.keep_together,
            "Met volgende alinea bijeenhouden": paragraph.keep_with_next,
            "Pagina-einde ervoor": paragraph.page_break_before,
            "Zwevende regels voorkomen": paragraph.widow_control,
            "Tabstops": ", ".join(tabs) if tabs else None,
        })
        settings.update(paragraph_style_border_settings(style))
    base_style = style.base_style
    settings["Gebaseerd op"] = _style_name(base_style) if base_style else "Geen"
    if base_style is not None:
        settings.update({
            f"Overgenomen van {_style_name(base_style)} — {name}": value
            for name, value in _style_settings(
                base_style, seen | {style.style_id}
            ).items()
        })
    return settings


_PAGINATION_STYLE_SETTINGS = {
    "Regels bijeenhouden": "keep_together",
    "Met volgende alinea bijeenhouden": "keep_with_next",
    "Pagina-einde ervoor": "page_break_before",
    "Zwevende regels voorkomen": "widow_control",
}

_FONT_STYLE_SETTINGS = {
    "Lettertype": "name",
    "Grootte": "size",
    "Vet": "bold",
    "Cursief": "italic",
    "Onderstrepen": "underline",
    "Doorhalen": "strike",
    "Hoofdletters": "all_caps",
    "Klein kapitaal": "small_caps",
    "Subscript": "subscript",
    "Superscript": "superscript",
}


def _comparable_style_settings(style: Any) -> dict[str, Any]:
    settings = _style_settings(style)
    inherited_pagination_settings = tuple(
        f" — {name}" for name in _PAGINATION_STYLE_SETTINGS
    )
    overridden_font_settings = tuple(
        f" — {name}"
        for name, attribute in _FONT_STYLE_SETTINGS.items()
        if getattr(style.font, attribute) is not None
    )
    if style.font.color is not None:
        overridden_font_settings += (" — Tekstkleur",)
    settings = {
        name: value for name, value in settings.items()
        if not name.startswith("Overgenomen van ") or not (
            name.endswith(inherited_pagination_settings)
            or name.endswith(overridden_font_settings)
        )
    }
    if style.type != WD_STYLE_TYPE.PARAGRAPH:
        return settings

    for name, attribute in _PAGINATION_STYLE_SETTINGS.items():
        inherited_style = style
        seen: set[str] = set()
        value = None
        while inherited_style is not None and inherited_style.style_id not in seen:
            seen.add(inherited_style.style_id)
            value = getattr(inherited_style.paragraph_format, attribute)
            if value is not None:
                break
            inherited_style = inherited_style.base_style
        settings[name] = value
    return settings


def _style_definitions(
    document: Any, names: list[str]
) -> dict[str, dict[str, Any] | None]:
    styles = {_style_name(style): style for style in document.styles}
    result: dict[str, dict[str, Any] | None] = {}
    for name in names:
        style = styles.get(name)
        result[name] = _comparable_style_settings(style) if style is not None else None
    return result


def _display_style_value(value: Any) -> str:
    if isinstance(value, bool) or value is None:
        return _setting_value(value)
    if isinstance(value, str):
        return value
    return str(value)


def _add(
    result: ComparisonResult,
    section: str,
    item: str,
    expected: Any,
    actual: Any,
) -> None:
    result.sections.setdefault(section, []).append(
        Finding(item, str(expected), str(actual))
    )


def compare_documents(reference_path: Path, student_path: Path) -> ComparisonResult:
    result = ComparisonResult(student_path)
    try:
        reference = Document(reference_path)
        student = Document(student_path)
    except Exception as exc:
        result.error = f"Bestand kon niet worden gelezen: {exc}"
        return result

    reference_paragraphs = _document_paragraphs(reference)
    student_paragraphs = _document_paragraphs(student)
    reference_toc_paragraphs = _toc_paragraph_indexes(reference, reference_paragraphs)
    student_toc_paragraphs = _toc_paragraph_indexes(student, student_paragraphs)
    reference_styles = _used_style_names(reference, reference_toc_paragraphs)
    result.sections = {
        GLOBAL_SCORING_PARTS[0]: [],
        GLOBAL_SCORING_PARTS[1]: [],
        GLOBAL_SCORING_PARTS[2]: [],
        **{f"Stijl: {name}": [] for name in reference_styles},
        **{name: [] for name in GLOBAL_SCORING_PARTS[3:]},
    }
    student_styles = _used_style_names(student, student_toc_paragraphs)
    reference_definitions = _style_definitions(reference, reference_styles)
    student_definitions = _style_definitions(student, reference_styles)

    for style_name in reference_styles:
        section = f"Stijl: {style_name}"
        reference_definition = reference_definitions[style_name]
        student_definition = student_definitions[style_name]
        if reference_definition is None or student_definition is None:
            _add(
                result, section, "Stijl aanwezig",
                "ontbreekt" if reference_definition is None else "aanwezig",
                "ontbreekt" if student_definition is None else "aanwezig",
            )
        else:
            for setting in dict.fromkeys([*reference_definition, *student_definition]):
                expected = reference_definition.get(setting)
                actual = student_definition.get(setting)
                if expected != actual:
                    _add(
                        result, section, f"Stijldefinitie — {setting}",
                        _display_style_value(expected),
                        _display_style_value(actual),
                    )

    for style_name in student_styles:
        if style_name not in reference_styles:
            _add(
                result, f"Stijl: {style_name}", "Extra stijl gebruikt",
                "niet gebruikt in model", "gebruikt in leerlingbestand",
            )

    for section, location, expected, actual in compare_borders(reference, student):
        _add(result, section, f"Rand — {location}", expected, actual)
        if location.startswith("Sectie "):
            _add(result, "Kop- en voetteksten", f"Rand — {location}", expected, actual)
    for location, expected, actual in compare_header_footers(
        reference, student, _style_settings, _style_name
    ):
        _add(result, "Kop- en voetteksten", location, expected, actual)

    reference_content = [
        paragraph for index, paragraph in enumerate(reference_paragraphs)
        if index not in reference_toc_paragraphs
    ]
    student_content = [
        paragraph for index, paragraph in enumerate(student_paragraphs)
        if index not in student_toc_paragraphs
    ]
    def without_empty_paragraphs(
        paragraphs: list[Paragraph],
        paragraph_indexes: dict[int, int],
    ) -> tuple[list[Paragraph], list[tuple[int, int]]]:
        content: list[Paragraph] = []
        empty_positions: list[tuple[int, int]] = []
        for paragraph in paragraphs:
            if paragraph.text.strip():
                content.append(paragraph)
            else:
                empty_positions.append(
                    (len(content), paragraph_indexes[id(paragraph._p)])
                )
        return content, empty_positions

    reference_paragraph_indexes = {
        id(paragraph._p): index + 1
        for index, paragraph in enumerate(reference_paragraphs)
    }
    student_paragraph_indexes = {
        id(paragraph._p): index + 1
        for index, paragraph in enumerate(student_paragraphs)
    }
    reference_content, reference_empty_positions = without_empty_paragraphs(
        reference_content, reference_paragraph_indexes
    )
    student_content, student_empty_positions = without_empty_paragraphs(
        student_content, student_paragraph_indexes
    )
    expected_empty_counts: dict[int, int] = {}
    for position, _paragraph_index in reference_empty_positions:
        expected_empty_counts[position] = expected_empty_counts.get(position, 0) + 1
    actual_empty_counts: dict[int, int] = {}
    for position, paragraph_index in student_empty_positions:
        actual_empty_counts[position] = actual_empty_counts.get(position, 0) + 1
        if actual_empty_counts[position] > expected_empty_counts.get(position, 0):
            _add(
                result, "Document opschonen",
                f"Alinea {paragraph_index} — lege alinea",
                "0", "1",
            )

    # Uitlijnen op tekst, zodat één ontbrekende of extra alinea de rest niet verschuift.
    def _alignment_key(paragraph: Paragraph) -> str:
        return " ".join(_without_style_hint(paragraph.text).split())

    aligned_pairs: list[tuple[int | None, int | None]] = []
    for operation, start_ref, end_ref, start_stu, end_stu in difflib.SequenceMatcher(
        a=[_alignment_key(p) for p in reference_content],
        b=[_alignment_key(p) for p in student_content],
        autojunk=False,
    ).get_opcodes():
        reference_range = list(range(start_ref, end_ref))
        student_range = list(range(start_stu, end_stu))
        for offset in range(max(len(reference_range), len(student_range))):
            aligned_pairs.append((
                reference_range[offset] if offset < len(reference_range) else None,
                student_range[offset] if offset < len(student_range) else None,
            ))

    for reference_index, student_index in aligned_pairs:
        expected = reference_content[reference_index] if reference_index is not None else None
        actual = student_content[student_index] if student_index is not None else None
        section = f"Stijl: {_style_name(expected.style) if expected is not None else '[extra alinea]'}"
        location = f"Alinea {(student_index if student_index is not None else reference_index) + 1}"
        if expected is None or actual is None:
            _add(
                result, section, f"{location} ontbreekt of is extra",
                expected.text if expected is not None else "geen alinea",
                actual.text if actual is not None else "geen alinea",
            )
            continue
        expected_hint = _style_hint(expected.text)
        actual_hint = _style_hint(actual.text)
        if actual_hint is not None:
            _add(
                result, "Document opschonen", f"{location} — stijlaanwijzing verwijderd",
                f"({actual_hint})", "1",
            )
        expected_text = _without_style_hint(expected.text)
        actual_text = _without_style_hint(actual.text)
        expected_normalized = "".join(expected_text.split())
        actual_normalized = "".join(actual_text.split())
        if expected_normalized != actual_normalized:
            _add(result, section, f"{location} — tekenverschil", expected.text, actual.text)
        expected_style = _style_name(expected.style)
        actual_style = _style_name(actual.style)
        if (
            expected_style != actual_style
            and not _paragraph_uses_style_on_text(actual, expected.style)
        ):
            _add(
                result, "Stijlen op juiste alinea's",
                f"{location} — toegepaste stijl", expected_style, actual_style,
            )

        expected_double_spaces = len(re.findall(r" {2,}", expected.text))
        actual_double_spaces = len(re.findall(r" {2,}", actual.text))
        if actual_double_spaces > expected_double_spaces:
            _add(
                result, "Document opschonen", f"{location} — dubbele spaties",
                "0", str(actual_double_spaces - expected_double_spaces),
            )

    reference_toc = _has_heading_style_toc(reference)
    student_toc = _has_heading_style_toc(student)
    result.summaries["Inhoudsopgave"] = (
        f"Inhoudsopgave op basis van kopstijlen 1 en 2 (optioneel 3): "
        f"model {'ja' if reference_toc else 'nee'}, "
        f"leerling {'ja' if student_toc else 'nee'}."
    )
    if reference_toc != student_toc:
        _add(
            result, "Inhoudsopgave",
            "Inhoudsopgave op basis van kopstijlen 1 en 2 (optioneel 3)",
            "ja" if reference_toc else "nee",
            "ja" if student_toc else "nee",
        )
    reference_toc_breaks = _toc_page_breaks(
        reference_paragraphs, reference_toc_paragraphs
    )
    student_toc_breaks = _toc_page_breaks(student_paragraphs, student_toc_paragraphs)
    result.summaries["Pagina-eindes"] = (
        f"Handmatige pagina-eindes rond inhoudsopgave: model vóór "
        f"{'ja' if reference_toc_breaks[0] else 'nee'}, na "
        f"{'ja' if reference_toc_breaks[1] else 'nee'}; leerling vóór "
        f"{'ja' if student_toc_breaks[0] else 'nee'}, na "
        f"{'ja' if student_toc_breaks[1] else 'nee'}."
    )
    for location, expected, actual in (
        ("vóór", reference_toc_breaks[0], student_toc_breaks[0]),
        ("na", reference_toc_breaks[1], student_toc_breaks[1]),
    ):
        if expected != actual:
            _add(
                result, "Pagina-eindes",
                f"Handmatig pagina-einde {location} de inhoudsopgave",
                "ja" if expected else "nee",
                "ja" if actual else "nee",
            )

    reference_other_breaks = _other_page_break_counts(
        reference_paragraphs, reference_toc_paragraphs
    )
    student_other_breaks = _other_page_break_counts(
        student_paragraphs, student_toc_paragraphs
    )
    result.other_page_breaks = (
        _page_break_locations(reference_other_breaks),
        _page_break_locations(student_other_breaks),
    )
    # Lijn ook lege alinea's uit: een pagina-einde kan in een lege alinea staan.
    other_breaks_differ = False
    for _, start_ref, end_ref, start_stu, end_stu in difflib.SequenceMatcher(
        a=[_alignment_key(p) for p in reference_paragraphs],
        b=[_alignment_key(p) for p in student_paragraphs],
        autojunk=False,
    ).get_opcodes():
        reference_counts = reference_other_breaks[start_ref:end_ref]
        student_counts = student_other_breaks[start_stu:end_stu]
        for offset in range(max(len(reference_counts), len(student_counts))):
            expected = reference_counts[offset] if offset < len(reference_counts) else 0
            actual = student_counts[offset] if offset < len(student_counts) else 0
            if expected != actual:
                other_breaks_differ = True
                break
        if other_breaks_differ:
            break
    if other_breaks_differ:
        _add(
            result, "Pagina-eindes", "Overige handmatige pagina-eindes",
            *result.other_page_breaks,
        )

    reference_numbering = _has_multilevel_heading_numbering(reference)
    student_numbering = _has_multilevel_heading_numbering(student)
    result.summaries["Automatische nummering"] = (
        f"Meer-niveaunummering op kopstijlen: model "
        f"{'ja' if reference_numbering else 'nee'}, leerling "
        f"{'ja' if student_numbering else 'nee'}."
    )
    if reference_numbering != student_numbering:
        _add(
            result, "Automatische nummering",
            "Meer-niveaunummering op kopstijlen",
            "ja" if reference_numbering else "nee",
            "ja" if student_numbering else "nee",
        )

    return result


def _visible(text: str) -> str:
    escaped = html.escape(text)
    return (
        escaped.replace("\u00a0", "[vaste spatie]")
        .replace("\t", "[tab]")
        .replace("\n", "[regeleinde]")
        .replace(" ", "␣")
        if text.strip() == "" or any(c in text for c in "\u00a0\t\n") else escaped
    )


def _char_diff(expected: str, actual: str) -> str:
    parts: list[str] = []
    for operation, start_expected, end_expected, start_actual, end_actual in (
        difflib.SequenceMatcher(a=expected, b=actual, autojunk=False).get_opcodes()
    ):
        if operation == "equal":
            parts.append(html.escape(expected[start_expected:end_expected]))
        else:
            if operation in {"delete", "replace"}:
                parts.append(
                    f'<del>{_visible(expected[start_expected:end_expected])}</del>'
                )
            if operation in {"insert", "replace"}:
                parts.append(
                    f'<ins>{_visible(actual[start_actual:end_actual])}</ins>'
                )
    return "".join(parts) or '<span class="space">∅</span>'


def _finding_row(finding: Finding, show_expected_actual: bool = False) -> str:
    if show_expected_actual:
        item = finding.item.removeprefix("Stijldefinitie — ")
        return (
            "<tr><th>" + html.escape(item) + "</th>"
            + "<td>" + html.escape(finding.expected) + "</td>"
            + "<td>" + html.escape(finding.actual) + "</td></tr>"
        )
    return (
        "<tr><th>" + html.escape(finding.item) + "</th><td>"
        + _char_diff(finding.expected, finding.actual)
        + '<details><summary>Toon waarden</summary><p>Model: <code>'
        + html.escape(finding.expected) + "</code></p><p>Leerling: <code>"
        + html.escape(finding.actual) + "</code></p></details></td></tr>"
    )


def _columned_list(items: list[str]) -> str:
    # Per 8 alinea's een nieuwe kolom.
    columns = [items[start:start + 8] for start in range(0, len(items), 8)]
    return (
        '<div class="columns">'
        + "".join(f"<ul>{''.join(column)}</ul>" for column in columns)
        + "</div>"
    )


def _cleanup_count_row(
    findings: list[Finding],
    label: str,
    include_expected: bool = False,
) -> str:
    locations = []
    for finding in findings:
        location = finding.item.split(" — ", 1)[0]
        marker = f" {html.escape(finding.expected)}" if include_expected else ""
        locations.append(
            "<li><strong>" + html.escape(location) + "</strong>" + marker + "</li>"
        )
    count = sum(int(finding.actual) for finding in findings)
    return (
        f'<tr><th>{html.escape(label)} ({count} keer vergeten)</th>'
        f"<td>{_columned_list(locations)}</td></tr>"
    )


def _style_assignment_rows(findings: list[Finding]) -> str:
    grouped: dict[tuple[str, str], list[str]] = {}
    for finding in findings:
        location = finding.item.split(" — ", 1)[0]
        grouped.setdefault((finding.expected, finding.actual), []).append(location)
    return "".join(
        "<tr><td>" + html.escape(expected_style) + "</td><td>"
        + html.escape(actual_style) + "</td><td>"
        + _columned_list([f"<li>{html.escape(location)}</li>" for location in locations])
        + "</td></tr>"
        for (expected_style, actual_style), locations in grouped.items()
    )


def write_report(
    result: ComparisonResult,
    output_path: Path,
    scoring_parts: dict[str, float] | None = None,
) -> None:
    scoring_parts = scoring_parts or {}
    scored = [
        (section, maximum)
        for section, maximum in scoring_parts.items()
        if maximum > 0
    ]
    revision = hashlib.sha256(
        json.dumps(
            {
                "error": result.error,
                "sections": {
                    name: [(finding.item, finding.expected, finding.actual) for finding in findings]
                    for name, findings in result.sections.items()
                },
                "summaries": result.summaries,
                "other_page_breaks": result.other_page_breaks,
                "scoring_parts": scoring_parts,
            },
            ensure_ascii=False,
            sort_keys=True,
        ).encode("utf-8")
    ).hexdigest()

    score_fields: dict[str, str] = {}
    for index, (section, maximum) in enumerate(scored):
        automatic = result.error is None and not result.sections.get(section)
        value = f' value="{html.escape(str(maximum), quote=True)}"' if automatic else ""
        auto_attribute = ' data-auto-award="true"' if automatic else ""
        score_fields[section] = (
            f'<span class="score"><label for="score-{index}">Behaald</label> '
            f'<input id="score-{index}" type="number" min="0" '
            f'max="{html.escape(str(maximum), quote=True)}" step="any" '
            f'data-score-field="earned" data-maximum="{html.escape(str(maximum), quote=True)}"'
            f'{value}{auto_attribute}> / {html.escape(str(maximum))} punten</span>'
        )

    if result.error:
        detail = f'<p class="error">{html.escape(result.error)}</p>'
        detail += "".join(
            f'<section><h2>{html.escape(section)} {score_fields.get(section, "")}</h2></section>'
            for section, _maximum in scored
        )
    else:
        sections = []
        section_names = list(dict.fromkeys([*scoring_parts, *result.sections]))
        for section in section_names:
            findings = result.sections.get(section, [])
            score_field = score_fields.get(section, "")
            heading = f"<h2>{html.escape(section)} {score_field}</h2>"
            if section == "Pagina-eindes" and (
                findings or (result.other_page_breaks and result.other_page_breaks != ("geen", "geen"))
            ):
                rows = "".join(
                    "<tr><th>" + html.escape(finding.item.removeprefix(
                        "Handmatig pagina-einde "
                    )) + "</th><td>" + html.escape(finding.expected)
                    + "</td><td>" + html.escape(finding.actual) + "</td></tr>"
                    for finding in findings
                )
                if result.other_page_breaks and not any(
                    finding.item == "Overige handmatige pagina-eindes"
                    for finding in findings
                ) and result.other_page_breaks != ("geen", "geen"):
                    expected, actual = result.other_page_breaks
                    rows += (
                        "<tr><th>Overige handmatige pagina-eindes</th>"
                        f"<td>{html.escape(expected)}</td><td>{html.escape(actual)}</td></tr>"
                    )
                status = (
                    '<p class="ok">Geen verschillen gevonden.</p>' if not findings else ""
                )
                sections.append(
                    f"<section>{heading}{status}<table>"
                    "<thead><tr><th>Controle</th><th>Model</th><th>Leerling</th></tr></thead>"
                    f"<tbody>{rows}</tbody></table></section>"
                )
                continue
            if not findings:
                sections.append(
                    f"<section>{heading}"
                    '<p class="ok">Geen verschillen gevonden. '
                    f'{html.escape(result.summaries.get(section, ""))}</p></section>'
                )
                continue
            if section == "Stijlen op juiste alinea's":
                sections.append(
                    f"<section>{heading}<table>"
                    "<thead><tr><th>Verwacht</th><th>Werkelijk</th>"
                    "<th>Alinea's</th></tr></thead>"
                    f"<tbody>{_style_assignment_rows(findings)}</tbody></table></section>"
                )
                continue
            if section == "Automatische nummering":
                numbering = findings[0]
                sections.append(
                    f"<section>{heading}<table>"
                    "<thead><tr><th>Controle</th><th>Model</th><th>Leerling</th></tr></thead>"
                    "<tbody><tr><th>Meer-niveaunummering op kopstijlen</th>"
                    f"<td>{html.escape(numbering.expected)}</td>"
                    f"<td>{html.escape(numbering.actual)}</td></tr></tbody>"
                    "</table></section>"
                )
                continue
            if section == "Inhoudsopgave":
                toc = findings[0]
                sections.append(
                    f"<section>{heading}<table>"
                    "<thead><tr><th>Controle</th><th>Model</th><th>Leerling</th></tr></thead>"
                    "<tbody><tr><th>Inhoudsopgave op basis van kopstijlen 1 en 2 "
                    "(optioneel 3)</th>"
                    f"<td>{html.escape(toc.expected)}</td>"
                    f"<td>{html.escape(toc.actual)}</td></tr></tbody>"
                    "</table></section>"
                )
                continue
            duplicate_space_findings = [
                finding for finding in findings
                if finding.item.endswith(" — dubbele spaties")
            ]
            is_style_definition = section.startswith("Stijl: ") and any(
                finding.item == "Stijl aanwezig"
                or finding.item.startswith("Stijldefinitie — ")
                for finding in findings
            )
            show_expected_actual = (
                is_style_definition or section in {
                    GLOBAL_SCORING_PARTS[1], "Directe alinearanden",
                    "Tabelranden", "Kop- en voetteksten",
                }
            )
            lines: list[str] = []
            doubles_inserted = False
            empty_paragraphs_inserted = False
            empty_paragraph_findings = [
                finding for finding in findings
                if finding.item.endswith(" — lege alinea")
            ]
            style_hint_findings = [
                finding for finding in findings
                if finding.item.endswith(" — stijlaanwijzing verwijderd")
            ]
            style_hints_inserted = False
            for finding in findings:
                if (
                    section == "Document opschonen"
                    and finding.item.endswith(" — stijlaanwijzing verwijderd")
                ):
                    if not style_hints_inserted:
                        lines.append(_cleanup_count_row(
                            style_hint_findings,
                            "Stijlaanwijzingen",
                            include_expected=True,
                        ))
                        style_hints_inserted = True
                    continue
                if finding.item.endswith(" — dubbele spaties") and not show_expected_actual:
                    if not doubles_inserted:
                        lines.append(_cleanup_count_row(
                            duplicate_space_findings,
                            "Dubbele spaties",
                        ))
                        doubles_inserted = True
                    continue
                if section == "Document opschonen" and finding.item.endswith(" — lege alinea"):
                    if not empty_paragraphs_inserted:
                        lines.append(_cleanup_count_row(
                            empty_paragraph_findings,
                            "Lege alinea's",
                        ))
                        empty_paragraphs_inserted = True
                    continue
                lines.append(_finding_row(finding, show_expected_actual=show_expected_actual))
            thead = (
                "<thead><tr><th>Controle</th><th>Aantal en locatie</th></tr></thead>"
                if section == "Document opschonen"
                else (
                "<thead><tr><th>Onderdeel</th><th>Verwacht</th><th>Werkelijk</th></tr></thead>"
                if show_expected_actual
                else "<thead><tr><th>Controle</th><th>Vergelijking (rood = model, groen = leerling)</th></tr></thead>"
                )
            )
            sections.append(
                f"<section>{heading}<table>"
                f"{thead}"
                f"<tbody>{''.join(lines)}</tbody></table></section>"
            )
        detail = "".join(sections)
        if result.matches:
            detail = (
                '<p class="ok">Geen verschillen gevonden; alle ingestelde punten zijn toegekend.</p>'
                + detail
            )

    score_section = ""
    if scored:
        score_section = (
            f'<main class="grading" data-score-revision="{revision}" '
            f'data-score-file="{html.escape(output_path.name, quote=True)}">'
            '<p class="score-total">Totaal: <output id="score-total">0</output> punten</p>'
            '<p id="score-status" aria-live="polite"></p>'
        )
        detail += "</main>"

    document = f"""<!doctype html>
<html lang="nl"><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>{html.escape(result.student_file.stem)} — Word Checker</title>
<style>
body{{font:16px/1.5 system-ui,sans-serif;max-width:1100px;margin:2rem auto;padding:0 1rem;color:#222}}
h1,h2{{line-height:1.2}} h2{{display:flex;align-items:center;justify-content:space-between;gap:1rem;flex-wrap:wrap}}
section{{margin:2rem 0}} table{{border-collapse:collapse;width:100%}}
th,td{{border:1px solid #ccc;padding:.6rem;text-align:left;vertical-align:top;white-space:pre-wrap}}
th{{background:#f2f4f7}} code{{white-space:pre-wrap;overflow-wrap:anywhere}}
del{{background:#ffd9d9;color:#8b0000;text-decoration:line-through}}
ins{{background:#d9f7df;color:#075b19;text-decoration:none}} .space{{color:#777}}
.ok{{padding:1rem;background:#e6f4ea}} .error{{padding:1rem;background:#fce8e6}}
.score{{font-size:.9rem;font-weight:400;white-space:nowrap}} .score input{{width:5rem}}
details{{margin-top:.5rem}} main.grading{{border-top:2px solid #ddd}}
.columns{{display:flex;gap:2rem;align-items:flex-start}} .columns ul{{margin:0}}
main.grading>.score-total{{font-weight:700}} mark{{background:#ffdf80}}
@media print{{details{{display:none}}}}
</style>
<h1>{html.escape(result.student_file.stem)}</h1>
<p>Word-document vergeleken met de modeloplossing.</p>
{score_section}{detail}
<script>
(() => {{
 const grading = document.querySelector(".grading");
 if (!grading) return;

 const scoreRevision = grading.dataset.scoreRevision;
 const reportFile = grading.dataset.scoreFile;
 const storageKey = "word-checker-score:" + reportFile + ":" + scoreRevision;
 const fields = [...document.querySelectorAll('[data-score-field="earned"]')];
 const total = document.getElementById("score-total");
 const status = document.getElementById("score-status");
 const localServer =
   location.protocol === "http:" &&
   ["127.0.0.1", "localhost", "::1"].includes(location.hostname) &&
   Boolean(reportFile);
 let serverReady = false;
 let saveTimer = null;
 let pendingSave = Promise.resolve();
 let serverLoad = Promise.resolve();

 function update() {{
   let sum = 0, complete = true;
   fields.forEach(field => {{
     const max = Number(field.dataset.maximum);
     const value = Number(field.value);
     if (field.value === "" || !Number.isFinite(value) || value < 0 || value > max) complete = false;
     else sum += value;
   }});
   if (total) total.value = String(sum);
   if (status) status.textContent = complete ? "Alle scores zijn ingevuld." : "Niet ingevulde scores tellen als 0.";

   if (localServer) {{
     if (serverReady) {{
       clearTimeout(saveTimer);
       saveTimer = setTimeout(() => {{
         pendingSave = saveScoresToServer();
       }}, 250);
     }} else {{
       status.textContent = "Scores laden…";
     }}
   }} else if (grading.dataset.scoresEmbedded !== "true") {{
     try {{
       localStorage.setItem(storageKey, JSON.stringify(fields.map(field => field.value)));
     }} catch (error) {{
       status.textContent = "Opslaan in deze browser is niet beschikbaar: " + error.message;
     }}
   }}
 }}

 async function saveScoresToServer() {{
   try {{
     const response = await fetch(
       "/api/scores/" + encodeURIComponent(reportFile),
       {{
         method: "POST",
         headers: {{ "Content-Type": "application/json" }},
         body: JSON.stringify({{
           scores: fields.map(field => field.value),
           revision: scoreRevision
         }})
       }}
     );
     if (!response.ok) throw new Error("Opslaan mislukt (HTTP " + response.status + ").");
     if (status) status.textContent = "Scores automatisch opgeslagen op deze computer.";
     return true;
   }} catch (error) {{
     if (status) status.textContent = "Scores opslaan is niet gelukt: " + error.message;
     return false;
   }}
 }}

 async function loadScoresFromServer() {{
   try {{
     const response = await fetch(
       "/api/scores/" + encodeURIComponent(reportFile),
       {{ cache: "no-store" }}
     );
     if (!response.ok) throw new Error("Scores laden mislukt (HTTP " + response.status + ").");
     const saved = await response.json();
     if (!Array.isArray(saved.scores)) throw new Error("Opgeslagen scores hebben een ongeldig formaat.");
     if (saved.scores.length === fields.length) {{
       fields.forEach((field, index) => {{
         const keepAutoAward =
           field.dataset.autoAward === "true" && saved.scores[index] === "";
         if (typeof saved.scores[index] === "string" && !keepAutoAward) {{
           field.value = saved.scores[index];
         }}
       }});
     }} else if (saved.scores.length !== 0) {{
       throw new Error("Opgeslagen scores komen niet overeen met dit rapport.");
     }}
     serverReady = true;
     update();
   }} catch (error) {{
     if (status) status.textContent = "Scores laden is niet gelukt: " + error.message;
   }}
 }}

 async function loadScoresFromBrowser() {{
   try {{
     const saved = localStorage.getItem(storageKey);
     if (saved === null) return;
     const values = JSON.parse(saved);
     if (!Array.isArray(values) || values.length !== fields.length) {{
       throw new Error("Opgeslagen scores komen niet overeen met dit rapport.");
     }}
     fields.forEach((field, index) => {{
       const keepAutoAward =
         field.dataset.autoAward === "true" && values[index] === "";
       if (typeof values[index] === "string" && !keepAutoAward) {{
         field.value = values[index];
       }}
     }});
   }} catch (error) {{
     if (status) status.textContent = "Scores laden is niet gelukt: " + error.message;
   }}
 }}

 document.querySelectorAll(".report-navigation a").forEach(link => {{
   link.addEventListener("click", async event => {{
     if (!localServer) return;
     event.preventDefault();
     clearTimeout(saveTimer);
     await serverLoad;
     if (!serverReady) return;
     await pendingSave;
     if (await saveScoresToServer()) window.location.assign(link.href);
   }});
 }});

 fields.forEach(field => field.addEventListener("input", update));
 update();
 if (localServer) serverLoad = loadScoresFromServer();
 else if (grading.dataset.scoresEmbedded !== "true") loadScoresFromBrowser();
}})();
</script></html>"""
    output_path.write_text(document, encoding="utf-8")


def check_folder(
    reference_path: Path,
    student_folder: Path,
    output_folder: Path,
    scoring_parts: dict[str, float] | None = None,
    filename_suffix: str = "",
    class_name: str = "",
) -> list[Path]:
    return review_folder(
        reference_path,
        student_folder,
        output_folder,
        file_extension=".docx",
        compare=compare_documents,
        write_report=lambda result, destination: write_report(
            result, destination, scoring_parts
        ),
        filename_suffix=filename_suffix,
        filename_match="contains",
        filename_contains=class_name,
    )
