from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Any

import yaml
from docx import Document
from docx.document import Document as DocumentType
from docx.enum.section import WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Mm, Pt, RGBColor


SAMPLE_SPEC: dict[str, Any] = {
    "document": {
        "core_properties": {
            "title": "Style First DOCX Sample",
            "author": "docxflow",
            "subject": "Define styles before writing content",
        }
    },
    "numbering_definitions": [
        {
            "name": "report-outline",
            "levels": [
                {
                    "level": 1,
                    "format": "chineseCounting",
                    "text": "%1、",
                    "suffix": "nothing",
                    "align": "left",
                    "paragraph": {
                        "tabs": [{"type": "left", "position": "0pt"}],
                        "left_indent": "0pt",
                        "first_line_indent": "0pt",
                    },
                    "font": {
                        "hint": "eastAsia",
                    },
                },
                {
                    "level": 2,
                    "format": "chineseCounting",
                    "text": "（%2）",
                    "suffix": "nothing",
                    "align": "left",
                    "paragraph": {
                        "left_indent": "0pt",
                        "first_line_indent": "0pt",
                    },
                    "font": {
                        "hint": "eastAsia",
                    },
                },
            ],
        }
    ],
    "styles": [
        {
            "name": "DocTitle",
            "type": "paragraph",
            "base": "Title",
            "font": {
                "name": "Calibri",
                "size": 22,
                "bold": True,
                "color": "#1F4E79",
            },
            "paragraph": {
                "alignment": "center",
                "space_after": 18,
            },
        },
        {
            "name": "ReportBody",
            "type": "paragraph",
            "base": "Normal",
            "font": {
                "name": "Calibri",
                "size": 12,
            },
            "paragraph": {
                "first_line_indent": 24,
                "line_spacing": 1.5,
                "space_after": 8,
            },
        },
        {
            "name": "Accent",
            "type": "character",
            "font": {
                "name": "Calibri",
                "size": 12,
                "bold": True,
                "color": "#C00000",
            },
        },
        {
            "name": "ReportHeading1",
            "type": "paragraph",
            "base": "Heading 1",
            "numbering": {
                "definition": "report-outline",
                "level": 1,
            },
            "font": {
                "name": "Calibri",
                "size": 16,
                "bold": True,
                "color": "#1F1F1F",
            },
        },
        {
            "name": "ReportHeading2",
            "type": "paragraph",
            "base": "Heading 2",
            "numbering": {
                "definition": "report-outline",
                "level": 2,
            },
            "font": {
                "name": "Calibri",
                "size": 14,
                "bold": True,
                "color": "#1F1F1F",
            },
        },
        {
            "name": "DataTable",
            "type": "table",
            "base": "Table Grid",
        },
    ],
    "content": [
        {
            "type": "paragraph",
            "style": "DocTitle",
            "text": "Style First DOCX Workflow",
        },
        {
            "type": "heading",
            "level": 1,
            "style": "ReportHeading1",
            "text": "Overview",
        },
        {
            "type": "paragraph",
            "style": "ReportBody",
            "runs": [
                {"text": "Write styles once, then reuse them while drafting. "},
                {"text": "Important text", "style": "Accent"},
                {"text": " can be applied inline."},
            ],
        },
        {
            "type": "list",
            "kind": "number",
            "items": [
                "Define styles",
                {"text": "Use nested numbering for sub-steps", "level": 2},
                "Apply styles to paragraphs or runs",
            ],
        },
        {
            "type": "table",
            "style": "DataTable",
            "alignment": "center",
            "autofit": False,
            "columns": [1.6, 2.1, 3.0],
            "rows": [
                {
                    "repeat_header": True,
                    "cells": [
                        {
                            "text": "Plan Summary",
                            "grid_span": 3,
                            "alignment": "center",
                            "vertical_alignment": "center",
                            "shading": "#D9EAF7",
                        },
                        None,
                        None,
                    ],
                },
                {
                    "repeat_header": True,
                    "cells": ["Stage", "Task", "Notes"],
                },
                [
                    {
                        "text": "Drafting",
                        "row_span": 2,
                        "vertical_alignment": "center",
                        "shading": "#F2F2F2",
                    },
                    "Define styles",
                    "Reusable paragraph, character, and table styles",
                ],
                [
                    None,
                    {"runs": [{"text": "Apply "}, {"text": "Accent", "style": "Accent"}, {"text": " inline"}]},
                    "Nested formatting also works in cells",
                ],
            ],
        },
        {"type": "page_break"},
        {
            "type": "heading",
            "level": 2,
            "style": "ReportHeading2",
            "text": "Next Page",
        },
        {
            "type": "paragraph",
            "style": "ReportBody",
            "text": "The second page continues with the same style catalog.",
        },
    ],
}


STYLE_TYPE_MAP = {
    "paragraph": WD_STYLE_TYPE.PARAGRAPH,
    "character": WD_STYLE_TYPE.CHARACTER,
    "table": WD_STYLE_TYPE.TABLE,
}

ALIGNMENT_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "distribute": WD_ALIGN_PARAGRAPH.DISTRIBUTE,
}

TABLE_ALIGNMENT_MAP = {
    "left": WD_TABLE_ALIGNMENT.LEFT,
    "center": WD_TABLE_ALIGNMENT.CENTER,
    "right": WD_TABLE_ALIGNMENT.RIGHT,
}

VERTICAL_ALIGNMENT_MAP = {
    "top": WD_CELL_VERTICAL_ALIGNMENT.TOP,
    "center": WD_CELL_VERTICAL_ALIGNMENT.CENTER,
    "bottom": WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
}

ROW_HEIGHT_RULE_MAP = {
    "at_least": WD_ROW_HEIGHT_RULE.AT_LEAST,
    "exact": WD_ROW_HEIGHT_RULE.EXACTLY,
}

LIST_STYLE_MAP = {
    "bullet": "List Bullet",
    "number": "List Number",
}

SECTION_START_MAP = {
    "new_page": WD_SECTION_START.NEW_PAGE,
    "continuous": WD_SECTION_START.CONTINUOUS,
    "even_page": WD_SECTION_START.EVEN_PAGE,
    "odd_page": WD_SECTION_START.ODD_PAGE,
}

LENGTH_PATTERN = re.compile(r"^\s*(-?\d+(?:\.\d+)?)\s*(pt|in|inch|inches|cm|mm)\s*$", re.IGNORECASE)


class SpecError(ValueError):
    pass


def load_spec(spec_path: Path) -> dict[str, Any]:
    try:
        payload = yaml.safe_load(spec_path.read_text(encoding="utf-8"))
    except yaml.YAMLError as exc:
        raise SpecError(f"Invalid YAML in {spec_path}: {exc}") from exc
    if payload is None:
        return {}
    if not isinstance(payload, dict):
        raise SpecError(f"Top-level YAML in {spec_path} must be a mapping/object.")
    return payload


def write_sample_spec(output_path: Path, force: bool = False) -> None:
    if output_path.exists() and not force:
        raise FileExistsError(f"{output_path} already exists. Use --force to overwrite it.")
    output_path.write_text(
        yaml.safe_dump(SAMPLE_SPEC, allow_unicode=True, sort_keys=False),
        encoding="utf-8",
    )


def build_document(spec: dict[str, Any], template_path: Path | None = None) -> DocumentType:
    document = Document(str(template_path)) if template_path else Document()
    apply_document_settings(document, spec.get("document", {}))
    numbering_registry = register_numbering_definitions(document, spec.get("numbering_definitions", []))
    style_numbering_bindings = apply_styles(document, spec.get("styles", []), numbering_registry)
    render_content(document, spec.get("content", []), numbering_registry, style_numbering_bindings)
    return document


def apply_document_settings(document: DocumentType, document_spec: dict[str, Any]) -> None:
    core_properties = document_spec.get("core_properties", {})
    props = document.core_properties
    for key in ("title", "author", "subject", "category", "comments", "keywords"):
        value = core_properties.get(key)
        if value is not None:
            setattr(props, key, str(value))

    initial_section_spec = document_spec.get("default_section") or document_spec.get("section")
    if initial_section_spec:
        apply_section_settings(document.sections[0], initial_section_spec)

    sections = document_spec.get("sections", [])
    for section_spec in sections:
        start = parse_section_start(section_spec.get("start", "new_page"))
        section = document.add_section(start)
        apply_section_settings(section, section_spec)


def apply_styles(document: DocumentType, styles: list[dict[str, Any]],
                 numbering_registry: dict[str, dict[str, Any]]) -> dict[str, dict[str, Any]]:
    style_numbering_bindings: dict[str, dict[str, Any]] = {}
    for style_spec in styles:
        style, numbering_binding = ensure_style(document, style_spec, numbering_registry)
        if numbering_binding is not None:
            style_numbering_bindings[style.name] = numbering_binding
    return style_numbering_bindings


def ensure_style(document: DocumentType, style_spec: dict[str, Any],
                 numbering_registry: dict[str, dict[str, Any]]):
    name = style_spec.get("name")
    if not name:
        raise SpecError("Each style needs a non-empty 'name'.")

    style_type_name = style_spec.get("type", "paragraph")
    style_type = STYLE_TYPE_MAP.get(style_type_name)
    if style_type is None:
        raise SpecError(f"Unsupported style type '{style_type_name}' for style '{name}'.")

    try:
        style = document.styles[name]
    except KeyError:
        style = document.styles.add_style(name, style_type)

    base_style_name = style_spec.get("base")
    if base_style_name:
        try:
            style.base_style = document.styles[base_style_name]
        except KeyError as exc:
            raise SpecError(f"Base style '{base_style_name}' not found for '{name}'.") from exc

    if hasattr(style, "font"):
        apply_font(style.font, style_spec.get("font", {}))

    paragraph_spec = style_spec.get("paragraph")
    if paragraph_spec:
        if not hasattr(style, "paragraph_format"):
            raise SpecError(f"Style '{name}' does not support paragraph formatting.")
        apply_paragraph_format(style.paragraph_format, paragraph_spec)

    numbering_binding = None
    numbering_spec = style_spec.get("numbering")
    if numbering_spec is not None:
        if style_type != WD_STYLE_TYPE.PARAGRAPH:
            raise SpecError(f"Style '{name}' can only use numbering when type='paragraph'.")
        numbering_binding = resolve_numbering_reference(
            numbering_spec,
            numbering_registry,
            context=f"Style '{name}' numbering",
        )
        apply_style_numbering(style, numbering_binding)

    return style, numbering_binding


def apply_font(font, font_spec: dict[str, Any]) -> None:
    if "name" in font_spec:
        font.name = font_spec["name"]
    if any(key in font_spec for key in ("name", "ascii", "h_ansi", "east_asia", "cs")):
        set_font_families(
            font,
            ascii_name=font_spec.get("ascii") or font_spec.get("name"),
            h_ansi=font_spec.get("h_ansi") or font_spec.get("ascii") or font_spec.get("name"),
            east_asia=font_spec.get("east_asia"),
            cs=font_spec.get("cs") or font_spec.get("h_ansi") or font_spec.get("ascii") or font_spec.get("name"),
        )
    if "size" in font_spec:
        font.size = Pt(float(font_spec["size"]))
    if "bold" in font_spec:
        font.bold = bool(font_spec["bold"])
    if "italic" in font_spec:
        font.italic = bool(font_spec["italic"])
    if "underline" in font_spec:
        font.underline = bool(font_spec["underline"])
    if "all_caps" in font_spec:
        font.all_caps = bool(font_spec["all_caps"])
    if "small_caps" in font_spec:
        font.small_caps = bool(font_spec["small_caps"])
    color = font_spec.get("color")
    if color is not None:
        font.color.rgb = parse_rgb_color(color)


def parse_rgb_color(value: str) -> RGBColor:
    normalized = value.lstrip("#")
    if len(normalized) != 6:
        raise SpecError(f"Color '{value}' must be a 6-digit hex string like '#1F4E79'.")
    return RGBColor.from_string(normalized.upper())


def set_font_families(font, ascii_name: str | None = None, h_ansi: str | None = None,
                      east_asia: str | None = None, cs: str | None = None) -> None:
    element = font._element
    r_pr = element.get_or_add_rPr() if hasattr(element, "get_or_add_rPr") else element
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)

    if ascii_name is not None:
        r_fonts.set(qn("w:ascii"), ascii_name)
    if h_ansi is not None:
        r_fonts.set(qn("w:hAnsi"), h_ansi)
    if east_asia is not None:
        r_fonts.set(qn("w:eastAsia"), east_asia)
    if cs is not None:
        r_fonts.set(qn("w:cs"), cs)


def register_numbering_definitions(document: DocumentType, numbering_definitions: Any) -> dict[str, dict[str, Any]]:
    if numbering_definitions in (None, []):
        return {}
    if not isinstance(numbering_definitions, list):
        raise SpecError("Top-level 'numbering_definitions' must be an array.")

    registry: dict[str, dict[str, Any]] = {}
    numbering_root = document.part.numbering_part._element
    for definition_spec in numbering_definitions:
        if not isinstance(definition_spec, dict):
            raise SpecError("Each numbering definition must be an object.")

        name = definition_spec.get("name")
        if not name:
            raise SpecError("Each numbering definition needs a non-empty 'name'.")
        if name in registry:
            raise SpecError(f"Duplicate numbering definition '{name}'.")

        abstract_num_id = next_abstract_num_id(numbering_root)
        abstract_num = build_abstract_numbering(definition_spec, abstract_num_id)
        insert_abstract_numbering(numbering_root, abstract_num)
        num = numbering_root.add_num(abstract_num_id)
        registry[name] = {
            "name": name,
            "abstract_num_id": abstract_num_id,
            "num_id": int(num.numId),
            "defined_levels": {
                coerce_level(level_spec.get("level", index + 1), "Numbering definition level")
                for index, level_spec in enumerate(definition_spec["levels"])
            },
        }

    return registry


def next_abstract_num_id(numbering_root) -> int:
    abstract_ids = [int(value) for value in numbering_root.xpath("./w:abstractNum/@w:abstractNumId")]
    return max(abstract_ids, default=-1) + 1


def build_abstract_numbering(definition_spec: dict[str, Any], abstract_num_id: int):
    levels = definition_spec.get("levels")
    if not isinstance(levels, list) or not levels:
        raise SpecError(f"Numbering definition '{definition_spec.get('name', '<unnamed>')}' needs a non-empty 'levels' array.")

    abstract_num = OxmlElement("w:abstractNum")
    abstract_num.set(qn("w:abstractNumId"), str(abstract_num_id))

    nsid = str(definition_spec.get("nsid", f"{abstract_num_id + 1:08X}")).upper().zfill(8)[-8:]
    append_value_element(abstract_num, "w:nsid", nsid)
    append_value_element(abstract_num, "w:multiLevelType", str(definition_spec.get("multi_level_type", "multilevel")))
    tmpl = str(definition_spec.get("template", nsid)).upper().zfill(8)[-8:]
    append_value_element(abstract_num, "w:tmpl", tmpl)

    sorted_levels = sorted(
        levels,
        key=lambda item: coerce_level(item.get("level", levels.index(item) + 1), "Numbering definition level"),
    )
    seen_levels: set[int] = set()
    for index, level_spec in enumerate(sorted_levels, start=1):
        if not isinstance(level_spec, dict):
            raise SpecError("Each numbering level must be an object.")
        level = coerce_level(level_spec.get("level", index), "Numbering definition level")
        if level in seen_levels:
            raise SpecError(f"Numbering definition '{definition_spec.get('name')}' repeats level {level}.")
        seen_levels.add(level)
        abstract_num.append(build_numbering_level(level_spec, level))

    return abstract_num


def build_numbering_level(level_spec: dict[str, Any], level: int):
    if "format" not in level_spec:
        raise SpecError(f"Numbering level {level} requires a 'format'.")
    if "text" not in level_spec:
        raise SpecError(f"Numbering level {level} requires a 'text'.")

    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), str(level - 1))
    if "tentative" in level_spec:
        lvl.set(qn("w:tentative"), "1" if bool(level_spec["tentative"]) else "0")

    append_decimal_element(lvl, "w:start", int(level_spec.get("start", 1)))
    append_value_element(lvl, "w:numFmt", str(level_spec["format"]))
    if "suffix" in level_spec:
        append_value_element(lvl, "w:suff", str(level_spec["suffix"]))
    append_value_element(lvl, "w:lvlText", str(level_spec["text"]))
    append_value_element(lvl, "w:lvlJc", str(level_spec.get("align", "left")))

    paragraph_spec = level_spec.get("paragraph", {})
    if paragraph_spec:
        if not isinstance(paragraph_spec, dict):
            raise SpecError(f"Numbering level {level} paragraph settings must be an object.")
        p_pr = OxmlElement("w:pPr")
        append_numbering_tabs(p_pr, paragraph_spec.get("tabs"))
        append_numbering_indentation(p_pr, paragraph_spec)
        if len(p_pr):
            lvl.append(p_pr)

    font_spec = level_spec.get("font", {})
    if font_spec:
        if not isinstance(font_spec, dict):
            raise SpecError(f"Numbering level {level} font settings must be an object.")
        r_pr = OxmlElement("w:rPr")
        append_numbering_rfonts(r_pr, font_spec)
        if len(r_pr):
            lvl.append(r_pr)

    return lvl


def append_numbering_tabs(parent, tabs_spec: Any) -> None:
    if tabs_spec in (None, []):
        return
    if not isinstance(tabs_spec, list):
        raise SpecError("Numbering paragraph tabs must be an array.")

    tabs = OxmlElement("w:tabs")
    for tab_spec in tabs_spec:
        if not isinstance(tab_spec, dict):
            raise SpecError("Each numbering tab must be an object.")
        if "type" not in tab_spec or "position" not in tab_spec:
            raise SpecError("Each numbering tab requires 'type' and 'position'.")
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), str(tab_spec["type"]))
        tab.set(qn("w:pos"), str(int(parse_length(tab_spec["position"], "pt").twips)))
        tabs.append(tab)
    parent.append(tabs)


def append_numbering_indentation(parent, paragraph_spec: dict[str, Any]) -> None:
    indent_fields = {
        "left_indent": "left",
        "right_indent": "right",
        "first_line_indent": "firstLine",
        "hanging_indent": "hanging",
    }
    if not any(field in paragraph_spec for field in indent_fields):
        return

    ind = OxmlElement("w:ind")
    for source_name, xml_name in indent_fields.items():
        if source_name in paragraph_spec:
            ind.set(qn(f"w:{xml_name}"), str(int(parse_length(paragraph_spec[source_name], "pt").twips)))
    parent.append(ind)


def append_numbering_rfonts(parent, font_spec: dict[str, Any]) -> None:
    r_fonts = OxmlElement("w:rFonts")
    ascii_name = font_spec.get("ascii") or font_spec.get("name")
    h_ansi = font_spec.get("h_ansi") or font_spec.get("ascii") or font_spec.get("name")
    east_asia = font_spec.get("east_asia")
    cs = font_spec.get("cs") or font_spec.get("h_ansi") or font_spec.get("ascii") or font_spec.get("name")
    hint = font_spec.get("hint")

    if ascii_name is not None:
        r_fonts.set(qn("w:ascii"), str(ascii_name))
    if h_ansi is not None:
        r_fonts.set(qn("w:hAnsi"), str(h_ansi))
    if east_asia is not None:
        r_fonts.set(qn("w:eastAsia"), str(east_asia))
    if cs is not None:
        r_fonts.set(qn("w:cs"), str(cs))
    if hint is not None:
        r_fonts.set(qn("w:hint"), str(hint))

    if len(r_fonts.attrib):
        parent.append(r_fonts)


def append_value_element(parent, tag: str, value: str) -> None:
    element = OxmlElement(tag)
    element.set(qn("w:val"), value)
    parent.append(element)


def append_decimal_element(parent, tag: str, value: int) -> None:
    append_value_element(parent, tag, str(int(value)))


def insert_abstract_numbering(numbering_root, abstract_num) -> None:
    for index, child in enumerate(numbering_root):
        if child.tag == qn("w:num"):
            numbering_root.insert(index, abstract_num)
            return
    numbering_root.append(abstract_num)


def resolve_numbering_reference(numbering_spec: Any, numbering_registry: dict[str, dict[str, Any]], context: str) -> dict[str, Any]:
    if not isinstance(numbering_spec, dict):
        raise SpecError(f"{context} must be an object with 'definition' and optional 'level'.")
    definition_name = numbering_spec.get("definition")
    if not definition_name:
        raise SpecError(f"{context} requires a non-empty 'definition'.")

    try:
        definition = numbering_registry[definition_name]
    except KeyError as exc:
        raise SpecError(f"{context} references unknown numbering definition '{definition_name}'.") from exc

    level = coerce_level(numbering_spec.get("level", 1), f"{context} level")
    if level not in definition["defined_levels"]:
        raise SpecError(f"{context} references undefined level {level} in numbering definition '{definition_name}'.")

    return {
        "definition": definition_name,
        "num_id": definition["num_id"],
        "level": level,
    }


def apply_style_numbering(style, numbering_binding: dict[str, Any]) -> None:
    p_pr = style.element.get_or_add_pPr()
    num_pr = p_pr.get_or_add_numPr()
    ilvl = num_pr.get_or_add_ilvl()
    ilvl.val = numbering_binding["level"] - 1
    num_id = num_pr.get_or_add_numId()
    num_id.val = numbering_binding["num_id"]


def parse_length(value: Any, default_unit: str) -> Any:
    if isinstance(value, (int, float)):
        return convert_length(float(value), default_unit)
    if isinstance(value, str):
        match = LENGTH_PATTERN.match(value)
        if not match:
            raise SpecError(
                f"Length '{value}' must look like '22pt', '2cm', '0.8in', or be a number in {default_unit}."
            )
        amount, unit = match.groups()
        return convert_length(float(amount), unit.lower())
    raise SpecError(f"Unsupported length value '{value}'.")


def convert_length(amount: float, unit: str) -> Any:
    if unit in {"pt"}:
        return Pt(amount)
    if unit in {"in", "inch", "inches"}:
        return Inches(amount)
    if unit == "cm":
        return Cm(amount)
    if unit == "mm":
        return Mm(amount)
    raise SpecError(f"Unsupported length unit '{unit}'.")


def parse_section_start(value: Any) -> WD_SECTION_START:
    try:
        return SECTION_START_MAP[str(value)]
    except KeyError as exc:
        raise SpecError(
            f"Unsupported section start '{value}'. Use one of: {', '.join(SECTION_START_MAP)}."
        ) from exc


def apply_section_settings(section, section_spec: dict[str, Any]) -> None:
    margins = section_spec.get("margins", {})
    if "top" in margins:
        section.top_margin = parse_length(margins["top"], "in")
    if "bottom" in margins:
        section.bottom_margin = parse_length(margins["bottom"], "in")
    if "left" in margins:
        section.left_margin = parse_length(margins["left"], "in")
    if "right" in margins:
        section.right_margin = parse_length(margins["right"], "in")

    page_size = section_spec.get("page_size", {})
    if "width" in page_size:
        section.page_width = parse_length(page_size["width"], "in")
    if "height" in page_size:
        section.page_height = parse_length(page_size["height"], "in")

    if "different_first_page" in section_spec:
        section.different_first_page_header_footer = bool(section_spec["different_first_page"])

    page_number = section_spec.get("page_number")
    if page_number is not None:
        apply_page_number_settings(section, page_number)


def apply_page_number_settings(section, page_number_spec: dict[str, Any]) -> None:
    if not isinstance(page_number_spec, dict):
        raise SpecError("Section 'page_number' must be an object.")

    footer = section.footer
    footer.is_linked_to_previous = False

    first_page_footer = section.first_page_footer
    first_page_footer.is_linked_to_previous = False

    show = page_number_spec.get("show", True)
    if not show:
        clear_story_paragraphs(footer.paragraphs)
        clear_story_paragraphs(first_page_footer.paragraphs)
        return

    paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    clear_paragraph(paragraph)
    alignment = page_number_spec.get("alignment", "center")
    try:
        paragraph.alignment = ALIGNMENT_MAP[alignment]
    except KeyError as exc:
        raise SpecError(f"Unsupported page number alignment '{alignment}'.") from exc
    add_page_number_field(paragraph)

    if "start" in page_number_spec:
        set_page_number_start(section, int(page_number_spec["start"]))


def clear_story_paragraphs(paragraphs) -> None:
    for paragraph in paragraphs:
        clear_paragraph(paragraph)


def add_page_number_field(paragraph) -> None:
    begin_run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin_run._r.append(begin)

    instr_run = paragraph.add_run()
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = " PAGE "
    instr_run._r.append(instr_text)

    separate_run = paragraph.add_run()
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    separate_run._r.append(separate)

    text_run = paragraph.add_run("1")

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    text_run._r.append(end)


def set_page_number_start(section, start_value: int) -> None:
    if start_value < 1:
        raise SpecError("Section page_number.start must be a positive integer.")

    sect_pr = section._sectPr
    pg_num_type = sect_pr.find(qn("w:pgNumType"))
    if pg_num_type is None:
        pg_num_type = OxmlElement("w:pgNumType")
        sect_pr.append(pg_num_type)
    pg_num_type.set(qn("w:start"), str(start_value))


def apply_paragraph_format(paragraph_format, paragraph_spec: dict[str, Any]) -> None:
    alignment = paragraph_spec.get("alignment")
    if alignment is not None:
        try:
            paragraph_format.alignment = ALIGNMENT_MAP[alignment]
        except KeyError as exc:
            raise SpecError(f"Unsupported alignment '{alignment}'.") from exc

    for field_name in ("space_before", "space_after", "left_indent", "right_indent", "first_line_indent"):
        if field_name in paragraph_spec:
            setattr(paragraph_format, field_name, parse_length(paragraph_spec[field_name], "pt"))

    if "line_spacing" in paragraph_spec:
        paragraph_format.line_spacing = float(paragraph_spec["line_spacing"])
    if "line_spacing_pt" in paragraph_spec:
        paragraph_format.line_spacing = parse_length(paragraph_spec["line_spacing_pt"], "pt")
    if "keep_together" in paragraph_spec:
        paragraph_format.keep_together = bool(paragraph_spec["keep_together"])
    if "keep_with_next" in paragraph_spec:
        paragraph_format.keep_with_next = bool(paragraph_spec["keep_with_next"])
    if "page_break_before" in paragraph_spec:
        paragraph_format.page_break_before = bool(paragraph_spec["page_break_before"])


def render_content(document: DocumentType, content_blocks: list[dict[str, Any]],
                   numbering_registry: dict[str, dict[str, Any]],
                   style_numbering_bindings: dict[str, dict[str, Any]]) -> None:
    for block in content_blocks:
        block_type = block.get("type", "paragraph")
        if block_type == "paragraph":
            render_paragraph(document, block, numbering_registry, style_numbering_bindings)
        elif block_type == "heading":
            render_heading(document, block, numbering_registry, style_numbering_bindings)
        elif block_type == "list":
            render_list(document, block, numbering_registry, style_numbering_bindings)
        elif block_type == "table":
            render_table(document, block, numbering_registry, style_numbering_bindings)
        elif block_type == "page_break":
            document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        elif block_type == "section_break":
            render_section_break(document, block)
        else:
            raise SpecError(f"Unsupported content block type '{block_type}'.")


def render_section_break(document: DocumentType, section_break_spec: dict[str, Any]) -> None:
    start = parse_section_start(section_break_spec.get("start", "new_page"))
    section = document.add_section(start)
    section_settings = section_break_spec.get("section", {})
    if not isinstance(section_settings, dict):
        raise SpecError("Section break 'section' must be an object.")
    apply_section_settings(section, section_settings)


def render_heading(document: DocumentType, heading_spec: dict[str, Any],
                   numbering_registry: dict[str, dict[str, Any]],
                   style_numbering_bindings: dict[str, dict[str, Any]]) -> None:
    level = coerce_level(heading_spec.get("level", 1), "Heading level")
    default_style = f"Heading {level}"
    render_paragraph(
        document,
        {**heading_spec, "style": heading_spec.get("style", default_style)},
        numbering_registry,
        style_numbering_bindings,
    )


def render_paragraph(document: DocumentType, paragraph_spec: dict[str, Any],
                     numbering_registry: dict[str, dict[str, Any]],
                     style_numbering_bindings: dict[str, dict[str, Any]]) -> None:
    paragraph = document.add_paragraph()
    apply_paragraph_spec(paragraph, paragraph_spec, numbering_registry, style_numbering_bindings)


def render_list(document: DocumentType, list_spec: dict[str, Any],
                numbering_registry: dict[str, dict[str, Any]],
                style_numbering_bindings: dict[str, dict[str, Any]]) -> None:
    items = list_spec.get("items", [])
    if not isinstance(items, list):
        raise SpecError("List block 'items' must be an array.")

    default_level = coerce_level(list_spec.get("level", 1), "List level")
    default_style_override = list_spec.get("style")
    definition_name = list_spec.get("definition")
    kind = list_spec.get("kind", "bullet")
    if definition_name is None and kind not in LIST_STYLE_MAP:
        raise SpecError("List block 'kind' must be 'bullet' or 'number'.")

    for item in items:
        paragraph = document.add_paragraph()
        item_spec = normalize_list_item(item)
        level = coerce_level(item_spec.get("level", default_level), "List item level")
        if definition_name is not None:
            item_with_style = {
                **item_spec,
                "style": item_spec.get("style") or default_style_override,
                "numbering": {
                    "definition": definition_name,
                    "level": level,
                },
            }
            apply_paragraph_spec(paragraph, item_with_style, numbering_registry, style_numbering_bindings)
            continue

        style_name = item_spec.get("style") or default_style_override or resolve_list_style(document, kind, level)
        item_with_style = {**item_spec, "style": style_name}
        apply_paragraph_spec(paragraph, item_with_style, numbering_registry, style_numbering_bindings)
        apply_list_indentation(paragraph, level, style_name, kind)


def render_table(document: DocumentType, table_spec: dict[str, Any],
                 numbering_registry: dict[str, dict[str, Any]],
                 style_numbering_bindings: dict[str, dict[str, Any]]) -> None:
    row_specs = normalize_table_rows(table_spec.get("rows", []))
    column_count = len(row_specs[0]["cells"])

    table = document.add_table(rows=len(row_specs), cols=column_count)
    style_name = table_spec.get("style")
    if style_name:
        table.style = style_name

    table_alignment = table_spec.get("alignment")
    if table_alignment is not None:
        try:
            table.alignment = TABLE_ALIGNMENT_MAP[table_alignment]
        except KeyError as exc:
            raise SpecError(f"Unsupported table alignment '{table_alignment}'.") from exc

    if "autofit" in table_spec:
        table.autofit = bool(table_spec["autofit"])

    apply_table_column_widths(table, table_spec.get("columns"))

    covered_cells: set[tuple[int, int]] = set()
    for row_index, row_spec in enumerate(row_specs):
        row = table.rows[row_index]
        apply_table_row_format(row, row_spec)
        for col_index, cell_spec in enumerate(row_spec["cells"]):
            position = (row_index, col_index)
            if position in covered_cells:
                if cell_spec is not None:
                    raise SpecError("Cells covered by a span must be null.")
                continue
            if cell_spec is None:
                raise SpecError("Null table cells are only allowed inside a merged region.")

            normalized_cell = normalize_table_cell(cell_spec)
            merged_cell = apply_table_spans(table, row_index, col_index, normalized_cell, covered_cells, row_specs)
            if "width" in normalized_cell:
                merged_cell.width = Inches(float(normalized_cell["width"]))
            render_table_cell(merged_cell, normalized_cell, numbering_registry, style_numbering_bindings)


def normalize_table_rows(rows: Any) -> list[dict[str, Any]]:
    if not isinstance(rows, list) or not rows:
        raise SpecError("Table block 'rows' must be a non-empty array.")

    normalized: list[dict[str, Any]] = []
    for row_spec in rows:
        if isinstance(row_spec, list):
            normalized.append({"cells": row_spec})
            continue
        if isinstance(row_spec, dict) and isinstance(row_spec.get("cells"), list) and row_spec["cells"]:
            normalized.append(row_spec)
            continue
        raise SpecError("Each table row must be an array or an object with a non-empty 'cells' array.")

    column_count = len(normalized[0]["cells"])
    for row_spec in normalized:
        if len(row_spec["cells"]) != column_count:
            raise SpecError("All table rows must have the same number of cells.")

    return normalized


def apply_table_column_widths(table, columns: Any) -> None:
    if columns is None:
        return
    if not isinstance(columns, list) or len(columns) != len(table.columns):
        raise SpecError("Table 'columns' must be an array matching the table column count.")

    for col_index, width in enumerate(columns):
        length = Inches(float(width))
        table.columns[col_index].width = length
        for cell in table.columns[col_index].cells:
            cell.width = length


def apply_table_row_format(row, row_spec: dict[str, Any]) -> None:
    if "height" in row_spec:
        row.height = Inches(float(row_spec["height"]))
        row.height_rule = ROW_HEIGHT_RULE_MAP["at_least"]
    if "height_rule" in row_spec:
        try:
            row.height_rule = ROW_HEIGHT_RULE_MAP[row_spec["height_rule"]]
        except KeyError as exc:
            raise SpecError(f"Unsupported row height rule '{row_spec['height_rule']}'.") from exc
    if row_spec.get("repeat_header"):
        set_repeat_table_header(row)


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    header = tr_pr.find(qn("w:tblHeader"))
    if header is None:
        header = OxmlElement("w:tblHeader")
        tr_pr.append(header)
    header.set(qn("w:val"), "true")


def normalize_table_cell(cell_spec: Any) -> dict[str, Any]:
    if isinstance(cell_spec, str):
        return {"text": cell_spec}
    if not isinstance(cell_spec, dict):
        raise SpecError("Each table cell must be a string, null placeholder, or an object.")
    return cell_spec


def apply_table_spans(table, row_index: int, col_index: int, cell_spec: dict[str, Any], covered_cells, row_specs):
    grid_span = coerce_span(cell_spec.get("grid_span", 1), "grid_span")
    row_span = coerce_span(cell_spec.get("row_span", 1), "row_span")

    if row_index + row_span > len(row_specs) or col_index + grid_span > len(row_specs[0]["cells"]):
        raise SpecError("A table cell span extends beyond the table size.")

    for covered_row in range(row_index, row_index + row_span):
        for covered_col in range(col_index, col_index + grid_span):
            if covered_row == row_index and covered_col == col_index:
                continue
            position = (covered_row, covered_col)
            if position in covered_cells:
                raise SpecError("Overlapping table spans are not allowed.")
            covered_cells.add(position)

    cell = table.cell(row_index, col_index)
    if grid_span > 1 or row_span > 1:
        target = table.cell(row_index + row_span - 1, col_index + grid_span - 1)
        cell = cell.merge(target)
    return cell


def render_table_cell(cell, cell_spec: dict[str, Any],
                      numbering_registry: dict[str, dict[str, Any]],
                      style_numbering_bindings: dict[str, dict[str, Any]]) -> None:
    if "vertical_alignment" in cell_spec:
        try:
            cell.vertical_alignment = VERTICAL_ALIGNMENT_MAP[cell_spec["vertical_alignment"]]
        except KeyError as exc:
            raise SpecError(f"Unsupported cell vertical alignment '{cell_spec['vertical_alignment']}'.") from exc
    if "shading" in cell_spec:
        set_cell_shading(cell, cell_spec["shading"])

    cell.text = ""
    paragraph = cell.paragraphs[0]
    clear_paragraph(paragraph)
    apply_paragraph_spec(paragraph, cell_spec, numbering_registry, style_numbering_bindings)


def set_cell_shading(cell, fill_color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), parse_rgb_color(fill_color).__str__())


def apply_paragraph_spec(paragraph, paragraph_spec: dict[str, Any],
                         numbering_registry: dict[str, dict[str, Any]],
                         style_numbering_bindings: dict[str, dict[str, Any]]) -> None:
    style_name = paragraph_spec.get("style")
    if style_name:
        paragraph.style = style_name

    alignment = paragraph_spec.get("alignment")
    if alignment:
        try:
            paragraph.alignment = ALIGNMENT_MAP[alignment]
        except KeyError as exc:
            raise SpecError(f"Unsupported paragraph alignment '{alignment}'.") from exc

    if "text" in paragraph_spec and "runs" in paragraph_spec:
        raise SpecError("A paragraph can define either 'text' or 'runs', not both.")

    numbering_binding = None
    if paragraph_spec.get("numbering") is not None:
        numbering_binding = resolve_numbering_reference(
            paragraph_spec["numbering"],
            numbering_registry,
            context="Paragraph numbering",
        )
    elif style_name and style_name in style_numbering_bindings and "level" in paragraph_spec:
        numbering_binding = {
            **style_numbering_bindings[style_name],
            "level": coerce_level(paragraph_spec["level"], "Paragraph level"),
        }

    if numbering_binding is not None:
        apply_paragraph_numbering(paragraph, numbering_binding["num_id"], numbering_binding["level"])

    if "runs" in paragraph_spec:
        runs = paragraph_spec["runs"]
        if not isinstance(runs, list):
            raise SpecError("Paragraph 'runs' must be an array.")
        for run_spec in runs:
            if not isinstance(run_spec, dict):
                raise SpecError("Each run must be an object.")
            add_run(paragraph, run_spec)
    else:
        paragraph.add_run(str(paragraph_spec.get("text", "")))


def normalize_list_item(item: Any) -> dict[str, Any]:
    if isinstance(item, str):
        return {"text": item}
    if not isinstance(item, dict):
        raise SpecError("List items must be strings or paragraph-like objects.")
    return item


def resolve_list_style(document: DocumentType, kind: str, level: int) -> str:
    base_style = LIST_STYLE_MAP[kind]
    preferred = base_style if level == 1 else f"{base_style} {level}"
    candidates = [preferred]
    if level > 1:
        candidates.extend(f"{base_style} {fallback_level}" for fallback_level in range(level - 1, 1, -1))
    candidates.append(base_style)

    for candidate in candidates:
        if style_exists(document, candidate):
            return candidate
    return base_style


def style_exists(document: DocumentType, style_name: str) -> bool:
    try:
        document.styles[style_name]
        return True
    except KeyError:
        return False


def apply_list_indentation(paragraph, level: int, style_name: str, kind: str) -> None:
    base_style = LIST_STYLE_MAP[kind]
    expected_style = base_style if level == 1 else f"{base_style} {level}"
    if level > 1 and style_name == base_style and expected_style != base_style:
        paragraph.paragraph_format.left_indent = Pt(18 * level)
        paragraph.paragraph_format.first_line_indent = Pt(-18)


def apply_paragraph_numbering(paragraph, num_id: int, level: int) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    num_pr = p_pr.get_or_add_numPr()
    ilvl = num_pr.get_or_add_ilvl()
    ilvl.val = level - 1
    num_id_elm = num_pr.get_or_add_numId()
    num_id_elm.val = int(num_id)


def clear_paragraph(paragraph) -> None:
    element = paragraph._element
    for child in list(element):
        element.remove(child)


def add_run(paragraph, run_spec: dict[str, Any]) -> None:
    run = paragraph.add_run(str(run_spec.get("text", "")))
    style_name = run_spec.get("style")
    if style_name:
        run.style = style_name

    for attr in ("bold", "italic", "underline"):
        if attr in run_spec:
            setattr(run, attr, bool(run_spec[attr]))

    font_spec = run_spec.get("font")
    if font_spec:
        apply_font(run.font, font_spec)


def coerce_level(value: Any, field_name: str) -> int:
    try:
        level = int(value)
    except (TypeError, ValueError) as exc:
        raise SpecError(f"{field_name} must be an integer between 1 and 9.") from exc
    if level < 1 or level > 9:
        raise SpecError(f"{field_name} must be an integer between 1 and 9.")
    return level


def coerce_span(value: Any, field_name: str) -> int:
    try:
        span = int(value)
    except (TypeError, ValueError) as exc:
        raise SpecError(f"{field_name} must be a positive integer.") from exc
    if span < 1:
        raise SpecError(f"{field_name} must be a positive integer.")
    return span


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Create DOCX files from declarative YAML style and content specs."
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    init_parser = subparsers.add_parser("init", help="Write a sample YAML spec.")
    init_parser.add_argument("output", type=Path, help="Where to write the sample spec.")
    init_parser.add_argument("--force", action="store_true", help="Overwrite the target file.")

    build_parser = subparsers.add_parser("build", help="Build a DOCX file from a YAML spec.")
    build_parser.add_argument("spec", type=Path, help="YAML spec path.")
    build_parser.add_argument("output", type=Path, help="DOCX output path.")
    build_parser.add_argument(
        "--template",
        type=Path,
        default=None,
        help="Optional existing DOCX file used as a starting template.",
    )

    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        if args.command == "init":
            write_sample_spec(args.output, force=args.force)
            print(f"Sample spec written to {args.output}")
            return 0

        if args.command == "build":
            spec = load_spec(args.spec)
            document = build_document(spec, template_path=args.template)
            args.output.parent.mkdir(parents=True, exist_ok=True)
            document.save(str(args.output))
            print(f"DOCX written to {args.output}")
            return 0
    except (SpecError, FileExistsError) as exc:
        print(f"Error: {exc}")
        return 2

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
