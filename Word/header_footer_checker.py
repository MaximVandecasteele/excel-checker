from __future__ import annotations

import difflib
import hashlib
from itertools import zip_longest
from typing import Any, Callable

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from Word.border_checker import story_elements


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
