from __future__ import annotations

import difflib
from itertools import zip_longest
from typing import Any

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn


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
