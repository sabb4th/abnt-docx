"""Greenfield ABNT .docx builder from structured JSON or Markdown specification.

Stdlib-only. Emits complete OOXML packages with clean <w:docDefaults>, ABNT
styles, 3-part pagination (or NBR 6022 / UFRJ variants), TOC field, tables,
long quotes, footnotes, lists, and references, validated before output.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from apply_abnt import _build_toc_paragraphs, _configure_styles  # noqa: E402
from ooxml_lib import (  # noqa: E402
    BLACK,
    CM_2_TWIPS,
    CM_3_TWIPS,
    CT_DOCUMENT,
    CT_FOOTNOTES,
    CT_NS,
    CT_NUMBERING,
    CT_SETTINGS,
    CT_STYLES,
    DocxPackage,
    FONT_10PT,
    FONT_11PT,
    FONT_12PT,
    INDENT_4_CM,
    INDENT_NATUREZA_CM,
    LINE_10,
    LINE_15,
    PKG_REL_NS,
    PPR_ORDER,
    PROFILE_CONFIGS,
    R_NS,
    REL_TYPE_FOOTNOTES,
    REL_TYPE_NUMBERING,
    REL_TYPE_OFFICE_DOC,
    REL_TYPE_SETTINGS,
    REL_TYPE_STYLES,
    RPR_ORDER,
    SECTPR_ORDER,
    VALID_PROFILES,
    W,
    W_NS,
    XML,
    XmlPartMeta,
    cm_to_twips,
    configure_a4_sectpr,
    ensure_content_type_override,
    ensure_header_part,
    ensure_ppr,
    ensure_relationship,
    ensure_settings_update_fields,
    normalize_heading_key,
    set_child_ordered,
    set_run_font,
    set_sectpr_header_ref,
)
from validate_docx import validate_docx_file  # noqa: E402

_INLINE_FN_RE = re.compile(r"\{\{fn:([^}]+)\}\}")


# ---------------------------------------------------------------------------
# Base Package Scaffolding
# ---------------------------------------------------------------------------

def _init_base_package(pkg: DocxPackage) -> None:
    ct_root = ET.Element(f"{{{CT_NS}}}Types")
    ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": "rels", "ContentType": "application/vnd.openxmlformats-package.relationships+xml"})
    ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": "xml", "ContentType": "application/xml"})
    ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/document.xml", "ContentType": CT_DOCUMENT})
    ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/styles.xml", "ContentType": CT_STYLES})
    ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/settings.xml", "ContentType": CT_SETTINGS})
    ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/numbering.xml", "ContentType": CT_NUMBERING})
    pkg.set_xml("[Content_Types].xml", ct_root, XmlPartMeta(default_ns=CT_NS, standalone="yes"))

    pkg_rels = ET.Element(f"{{{PKG_REL_NS}}}Relationships")
    ET.SubElement(
        pkg_rels,
        f"{{{PKG_REL_NS}}}Relationship",
        {"Id": "rId1", "Type": REL_TYPE_OFFICE_DOC, "Target": "word/document.xml"},
    )
    pkg.set_xml("_rels/.rels", pkg_rels, XmlPartMeta(default_ns=PKG_REL_NS, standalone="yes"))

    doc_rels = ET.Element(f"{{{PKG_REL_NS}}}Relationships")
    pkg.set_xml("word/_rels/document.xml.rels", doc_rels, XmlPartMeta(default_ns=PKG_REL_NS, standalone="yes"))

    ensure_relationship(pkg, "word/_rels/document.xml.rels", REL_TYPE_STYLES, "styles.xml")
    ensure_relationship(pkg, "word/_rels/document.xml.rels", REL_TYPE_SETTINGS, "settings.xml")
    ensure_relationship(pkg, "word/_rels/document.xml.rels", REL_TYPE_NUMBERING, "numbering.xml")

    styles_root = ET.Element(f"{W}styles")
    pkg.set_xml("word/styles.xml", styles_root, XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes"))

    ensure_settings_update_fields(pkg)
    _init_numbering_part(pkg)


def _init_numbering_part(pkg: DocxPackage) -> None:
    num_root = ET.Element(f"{W}numbering")
    # abstractNum 1: bullets; abstractNum 2: lowercase alíneas a) b) c)
    ab1 = ET.SubElement(num_root, f"{W}abstractNum", {f"{W}abstractNumId": "1"})
    lvl1 = ET.SubElement(ab1, f"{W}lvl", {f"{W}ilvl": "0"})
    ET.SubElement(lvl1, f"{W}start", {f"{W}val": "1"})
    ET.SubElement(lvl1, f"{W}numFmt", {f"{W}val": "bullet"})
    ET.SubElement(lvl1, f"{W}lvlText", {f"{W}val": "•"})
    ET.SubElement(lvl1, f"{W}lvlJc", {f"{W}val": "left"})
    ppr1 = ET.SubElement(lvl1, f"{W}pPr")
    ET.SubElement(ppr1, f"{W}ind", {f"{W}left": "709", f"{W}hanging": "360"})

    ab2 = ET.SubElement(num_root, f"{W}abstractNum", {f"{W}abstractNumId": "2"})
    lvl2 = ET.SubElement(ab2, f"{W}lvl", {f"{W}ilvl": "0"})
    ET.SubElement(lvl2, f"{W}start", {f"{W}val": "1"})
    ET.SubElement(lvl2, f"{W}numFmt", {f"{W}val": "lowerLetter"})
    ET.SubElement(lvl2, f"{W}lvlText", {f"{W}val": "%1)"})
    ET.SubElement(lvl2, f"{W}lvlJc", {f"{W}val": "left"})
    ppr2 = ET.SubElement(lvl2, f"{W}pPr")
    ET.SubElement(ppr2, f"{W}ind", {f"{W}left": "709", f"{W}hanging": "360"})

    n1 = ET.SubElement(num_root, f"{W}num", {f"{W}numId": "1"})
    ET.SubElement(n1, f"{W}abstractNumId", {f"{W}val": "1"})
    n2 = ET.SubElement(num_root, f"{W}num", {f"{W}numId": "2"})
    ET.SubElement(n2, f"{W}abstractNumId", {f"{W}val": "2"})

    pkg.set_xml("word/numbering.xml", num_root, XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes"))


def _init_footnotes_part(
    pkg: DocxPackage,
    footnotes: List[Tuple[int, str]],
    font_name: str,
    small_half_pts: int,
) -> None:
    if not footnotes:
        return
    fn_root = ET.Element(f"{W}footnotes")

    # Standard separators id=-1 and id=0
    fn_sep = ET.SubElement(fn_root, f"{W}footnote", {f"{W}type": "separator", f"{W}id": "-1"})
    p_sep = ET.SubElement(fn_sep, f"{W}p")
    r_sep = ET.SubElement(p_sep, f"{W}r")
    ET.SubElement(r_sep, f"{W}separator")

    fn_csep = ET.SubElement(fn_root, f"{W}footnote", {f"{W}type": "continuationSeparator", f"{W}id": "0"})
    p_csep = ET.SubElement(fn_csep, f"{W}p")
    r_csep = ET.SubElement(p_csep, f"{W}r")
    ET.SubElement(r_csep, f"{W}continuationSeparator")

    for fn_id, fn_text in footnotes:
        fn = ET.SubElement(fn_root, f"{W}footnote", {f"{W}id": str(fn_id)})
        p = ET.SubElement(fn, f"{W}p")
        ppr = ET.SubElement(p, f"{W}pPr")
        ET.SubElement(ppr, f"{W}pStyle", {f"{W}val": "FootnoteText"})
        ET.SubElement(ppr, f"{W}spacing", {f"{W}before": "0", f"{W}after": "0", f"{W}line": str(LINE_10), f"{W}lineRule": "auto"})
        ET.SubElement(ppr, f"{W}ind", {f"{W}left": "360", f"{W}hanging": "360"})
        ET.SubElement(ppr, f"{W}jc", {f"{W}val": "both"})

        r_ref = ET.SubElement(p, f"{W}r")
        rpr_ref = ET.SubElement(r_ref, f"{W}rPr")
        set_run_font(rpr_ref, font_name, size_half_pts=small_half_pts, color_hex=BLACK)
        set_child_ordered(rpr_ref, ET.Element(f"{W}vertAlign", {f"{W}val": "superscript"}), RPR_ORDER)
        ET.SubElement(r_ref, f"{W}footnoteRef")

        r_txt = ET.SubElement(p, f"{W}r")
        rpr_txt = ET.SubElement(r_txt, f"{W}rPr")
        set_run_font(rpr_txt, font_name, size_half_pts=small_half_pts, color_hex=BLACK)
        t_el = ET.SubElement(r_txt, f"{W}t", {f"{XML}space": "preserve"})
        t_el.text = f" {fn_text.strip()}"

    pkg.set_xml("word/footnotes.xml", fn_root, XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes"))
    ensure_content_type_override(pkg, "word/footnotes.xml", CT_FOOTNOTES)
    ensure_relationship(pkg, "word/_rels/document.xml.rels", REL_TYPE_FOOTNOTES, "footnotes.xml")


# ---------------------------------------------------------------------------
# Element Builders
# ---------------------------------------------------------------------------

def _make_rpr(
    font_name: str,
    size_half_pts: int,
    bold: bool = False,
    italic: bool = False,
    superscript: bool = False,
) -> ET.Element:
    rpr = ET.Element(f"{W}rPr")
    set_run_font(rpr, font_name, size_half_pts=size_half_pts, color_hex=BLACK, clear_theme=True)
    if bold:
        set_child_ordered(rpr, ET.Element(f"{W}b"), RPR_ORDER)
        set_child_ordered(rpr, ET.Element(f"{W}bCs"), RPR_ORDER)
    if italic:
        set_child_ordered(rpr, ET.Element(f"{W}i"), RPR_ORDER)
        set_child_ordered(rpr, ET.Element(f"{W}iCs"), RPR_ORDER)
    if superscript:
        set_child_ordered(rpr, ET.Element(f"{W}vertAlign", {f"{W}val": "superscript"}), RPR_ORDER)
    return rpr


def _add_text_run(
    p: ET.Element,
    text: str,
    font_name: str,
    size_half_pts: int,
    bold: bool = False,
    italic: bool = False,
) -> None:
    r = ET.SubElement(p, f"{W}r")
    r.append(_make_rpr(font_name, size_half_pts, bold=bold, italic=italic))
    t = ET.SubElement(r, f"{W}t")
    t.text = text
    if text.startswith((" ", "\t")) or text.endswith((" ", "\t")):
        t.set(f"{XML}space", "preserve")


def _add_paragraph(
    body: ET.Element,
    text: str = "",
    font_name: str = "Arial",
    size_half_pts: int = FONT_12PT,
    line_spacing: int = LINE_15,
    before: int = 0,
    after: int = 0,
    left_indent: int = 0,
    first_line: Optional[int] = 0,
    hanging: Optional[int] = None,
    jc: str = "both",
    bold: bool = False,
    italic: bool = False,
    style_id: Optional[str] = None,
    outline_lvl: Optional[int] = None,
    keep_next: bool = False,
    page_break_before: bool = False,
    num_id: Optional[int] = None,
    footnotes_collector: Optional[List[Tuple[int, str]]] = None,
    footnote_lookup: Optional[Dict[str, str]] = None,
) -> ET.Element:
    p = ET.SubElement(body, f"{W}p")
    ppr = ET.SubElement(p, f"{W}pPr")
    if style_id:
        set_child_ordered(ppr, ET.Element(f"{W}pStyle", {f"{W}val": style_id}), PPR_ORDER)
    if keep_next:
        set_child_ordered(ppr, ET.Element(f"{W}keepNext"), PPR_ORDER)
    if page_break_before:
        set_child_ordered(ppr, ET.Element(f"{W}pageBreakBefore"), PPR_ORDER)
    if num_id is not None:
        np = ET.Element(f"{W}numPr")
        ET.SubElement(np, f"{W}ilvl", {f"{W}val": "0"})
        ET.SubElement(np, f"{W}numId", {f"{W}val": str(num_id)})
        set_child_ordered(ppr, np, PPR_ORDER)
    set_child_ordered(
        ppr,
        ET.Element(
            f"{W}spacing",
            {f"{W}before": str(before), f"{W}after": str(after), f"{W}line": str(line_spacing), f"{W}lineRule": "auto"},
        ),
        PPR_ORDER,
    )
    if num_id is None:
        ind_attr: Dict[str, str] = {f"{W}left": str(left_indent)}
        if hanging is not None:
            ind_attr[f"{W}hanging"] = str(hanging)
        elif first_line is not None:
            ind_attr[f"{W}firstLine"] = str(first_line)
        set_child_ordered(ppr, ET.Element(f"{W}ind", ind_attr), PPR_ORDER)
    set_child_ordered(ppr, ET.Element(f"{W}jc", {f"{W}val": jc}), PPR_ORDER)
    if outline_lvl is not None:
        set_child_ordered(ppr, ET.Element(f"{W}outlineLvl", {f"{W}val": str(outline_lvl)}), PPR_ORDER)

    if text:
        # Handle inline {{fn:...}} markers cleanly
        pos = 0
        for m in _INLINE_FN_RE.finditer(text):
            if m.start() > pos:
                _add_text_run(p, text[pos:m.start()], font_name, size_half_pts, bold=bold, italic=italic)
            fn_payload = m.group(1).strip()
            if footnote_lookup and fn_payload in footnote_lookup:
                fn_payload = footnote_lookup[fn_payload]
            if footnotes_collector is not None:
                fn_id = len(footnotes_collector) + 1
                footnotes_collector.append((fn_id, fn_payload))
                r_fn = ET.SubElement(p, f"{W}r")
                r_fn.append(_make_rpr(font_name, size_half_pts, superscript=True))
                ET.SubElement(r_fn, f"{W}footnoteReference", {f"{W}id": str(fn_id)})
            pos = m.end()
        if pos < len(text):
            _add_text_run(p, text[pos:], font_name, size_half_pts, bold=bold, italic=italic)

    return p


def _add_table(
    body: ET.Element,
    headers: List[str],
    rows: List[List[str]],
    font_name: str,
    small_half_pts: int,
) -> ET.Element:
    tbl = ET.SubElement(body, f"{W}tbl")
    tbl_pr = ET.SubElement(tbl, f"{W}tblPr")
    ET.SubElement(tbl_pr, f"{W}tblW", {f"{W}w": "9072", f"{W}type": "dxa"})
    borders = ET.SubElement(tbl_pr, f"{W}tblBorders")
    ET.SubElement(borders, f"{W}top", {f"{W}val": "single", f"{W}sz": "6", f"{W}space": "0", f"{W}color": BLACK})
    ET.SubElement(borders, f"{W}bottom", {f"{W}val": "single", f"{W}sz": "6", f"{W}space": "0", f"{W}color": BLACK})
    ET.SubElement(borders, f"{W}insideH", {f"{W}val": "single", f"{W}sz": "4", f"{W}space": "0", f"{W}color": BLACK})
    ET.SubElement(borders, f"{W}left", {f"{W}val": "none"})
    ET.SubElement(borders, f"{W}right", {f"{W}val": "none"})
    ET.SubElement(borders, f"{W}insideV", {f"{W}val": "none"})

    ncols = max(len(headers), max((len(r) for r in rows), default=0), 1)
    col_w = 9072 // ncols
    grid = ET.SubElement(tbl, f"{W}tblGrid")
    for _ in range(ncols):
        ET.SubElement(grid, f"{W}gridCol", {f"{W}w": str(col_w)})

    def append_row(cells: List[str], is_header: bool) -> None:
        tr = ET.SubElement(tbl, f"{W}tr")
        if is_header:
            tr_pr = ET.SubElement(tr, f"{W}trPr")
            ET.SubElement(tr_pr, f"{W}tblHeader")
        for c_i in range(ncols):
            val = cells[c_i] if c_i < len(cells) else ""
            tc = ET.SubElement(tr, f"{W}tc")
            tc_pr = ET.SubElement(tc, f"{W}tcPr")
            ET.SubElement(tc_pr, f"{W}tcW", {f"{W}w": str(col_w), f"{W}type": "dxa"})
            if is_header:
                tc_bdr = ET.SubElement(tc_pr, f"{W}tcBorders")
                ET.SubElement(tc_bdr, f"{W}bottom", {f"{W}val": "single", f"{W}sz": "6", f"{W}space": "0", f"{W}color": BLACK})
            _add_paragraph(
                tc,
                text=str(val),
                font_name=font_name,
                size_half_pts=small_half_pts,
                line_spacing=LINE_10,
                before=40,
                after=40,
                left_indent=0,
                first_line=0,
                jc="left",
                bold=is_header,
            )

    if headers:
        append_row(headers, is_header=True)
    for row in rows:
        append_row(row, is_header=False)
    return tbl


def _attach_sect_break(
    p: ET.Element,
    header_rid: str,
    pg_start: Optional[int] = None,
    landscape: bool = False,
) -> ET.Element:
    ppr = ensure_ppr(p)
    sp = ET.Element(f"{W}sectPr")
    set_child_ordered(ppr, sp, PPR_ORDER)
    if landscape:
        set_child_ordered(sp, ET.Element(f"{W}pgSz", {f"{W}w": "16838", f"{W}h": "11906", f"{W}orient": "landscape"}), SECTPR_ORDER)
    configure_a4_sectpr(sp, preserve_landscape=True, section_type="nextPage")
    set_sectpr_header_ref(sp, header_rid, "default")
    if pg_start is not None:
        set_child_ordered(sp, ET.Element(f"{W}pgNumType", {f"{W}fmt": "decimal", f"{W}start": str(pg_start)}), SECTPR_ORDER)
    return sp


# ---------------------------------------------------------------------------
# Markdown Spec Parser
# ---------------------------------------------------------------------------

def _parse_bool(val: Any, default: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return bool(val)
    s = str(val).strip().lower()
    if s in ("false", "0", "no", "nao", "não", "off", ""):
        return False
    if s in ("true", "1", "yes", "sim", "on"):
        return True
    return bool(val)


def parse_markdown_spec(md_text: str) -> Dict[str, Any]:
    lines = md_text.splitlines()
    spec: Dict[str, Any] = {"sections": [], "references": []}

    idx = 0
    if lines and lines[0].strip() == "---":
        idx = 1
        while idx < len(lines) and lines[idx].strip() != "---":
            line = lines[idx].strip()
            if ":" in line:
                k, v = line.split(":", 1)
                key = k.strip().lower()
                raw_v = v.strip().strip('"').strip("'")
                if key in ("capa", "folha_rosto", "sumario", "toc", "landscape"):
                    spec[key] = _parse_bool(raw_v)
                else:
                    spec[key] = raw_v
            idx += 1
        idx += 1

    current_section: Optional[Dict[str, Any]] = None
    mode = "sections"
    resumo_buf: List[str] = []
    abstract_buf: List[str] = []

    def ensure_section(title: str, level: int) -> Dict[str, Any]:
        sec = {"title": title, "level": level, "blocks": []}
        spec["sections"].append(sec)
        return sec

    while idx < len(lines):
        raw = lines[idx]
        stripped = raw.strip()
        idx += 1
        if not stripped:
            continue

        m_h = re.match(r"^(#{1,5})\s+(.+)$", stripped)
        if m_h:
            lvl = len(m_h.group(1))
            htitle = m_h.group(2).strip()
            nk = normalize_heading_key(htitle)
            if nk == "RESUMO":
                mode = "resumo"
                continue
            if nk == "ABSTRACT":
                mode = "abstract"
                continue
            if nk in ("REFERENCIAS", "REFERENCIAS BIBLIOGRAFICAS"):
                mode = "references"
                continue
            if "title" not in spec and lvl == 1 and not spec["sections"] and not re.match(r"^\d", htitle):
                spec["title"] = htitle
                continue
            mode = "sections"
            current_section = ensure_section(htitle, lvl)
            continue

        if mode == "resumo":
            if re.match(r"^palavras-chave\s*:", stripped, re.IGNORECASE):
                spec["resumo_keywords"] = stripped.split(":", 1)[1].strip()
            else:
                resumo_buf.append(stripped)
            continue

        if mode == "abstract":
            if re.match(r"^(?:keywords?|palavras-chave)\s*:", stripped, re.IGNORECASE):
                spec["abstract_keywords"] = stripped.split(":", 1)[1].strip()
            else:
                abstract_buf.append(stripped)
            continue

        if mode == "references":
            spec["references"].append(stripped)
            continue

        if current_section is None:
            current_section = ensure_section("INTRODUÇÃO", 1)

        if stripped.startswith("> "):
            quote_lines = [stripped[2:].strip()]
            while idx < len(lines) and lines[idx].strip().startswith("> "):
                quote_lines.append(lines[idx].strip()[2:].strip())
                idx += 1
            current_section["blocks"].append({"type": "long_quote", "text": " ".join(quote_lines)})
        elif re.match(r"^(?:[-*]|\w\))\s+", stripped):
            items = [re.sub(r"^(?:[-*]|\w\))\s+", "", stripped)]
            ordered = bool(re.match(r"^\w\)\s+", stripped))
            while idx < len(lines) and re.match(r"^(?:[-*]|\w\))\s+", lines[idx].strip()):
                items.append(re.sub(r"^(?:[-*]|\w\))\s+", "", lines[idx].strip()))
                idx += 1
            current_section["blocks"].append({"type": "list", "items": items, "ordered": ordered})
        else:
            current_section["blocks"].append(stripped)

    if resumo_buf:
        spec["resumo"] = {
            "text": " ".join(resumo_buf),
            "keywords": spec.pop("resumo_keywords", ""),
        }
    if abstract_buf:
        spec["abstract"] = {
            "text": " ".join(abstract_buf),
            "keywords": spec.pop("abstract_keywords", ""),
        }
    return spec


# ---------------------------------------------------------------------------
# Greenfield DOCX Builder
# ---------------------------------------------------------------------------

def _flatten_sections(
    sections: List[Dict[str, Any]],
    counters: Optional[List[int]] = None,
    default_level: int = 1,
) -> List[Dict[str, Any]]:
    if counters is None:
        counters = [0, 0, 0, 0, 0]
    flat: List[Dict[str, Any]] = []
    for sec in sections:
        lvl = min(5, max(1, int(sec.get("level") or sec.get("nivel") or default_level)))
        raw_title = str(sec.get("title") or sec.get("titulo") or "").strip()
        explicit_num = sec.get("number") or sec.get("numero")
        if explicit_num:
            num_prefix = str(explicit_num).strip()
        elif re.match(r"^\d+(?:\.\d+)*\s+", raw_title):
            num_prefix = ""
        else:
            counters[lvl - 1] += 1
            for j in range(lvl, 5):
                counters[j] = 0
            for j in range(0, lvl - 1):
                if counters[j] == 0:
                    counters[j] = 1
            num_prefix = ".".join(str(counters[j]) for j in range(lvl))

        full_title = f"{num_prefix} {raw_title}".strip() if num_prefix else raw_title
        blocks = sec.get("blocks") or sec.get("blocos") or sec.get("paragraphs") or sec.get("paragrafos") or sec.get("content") or sec.get("conteudo") or []
        flat.append({
            "title": full_title,
            "level": lvl,
            "blocks": blocks,
            "landscape": _parse_bool(sec.get("landscape", False)),
        })
        subsecs = sec.get("subsections") or sec.get("subsecoes") or []
        if subsecs:
            flat.extend(_flatten_sections(subsecs, counters=counters, default_level=min(5, lvl + 1)))
    return flat


def create_abnt_docx(
    spec: Dict[str, Any],
    output_docx: str | Path,
    profile_override: Optional[str] = None,
) -> Dict[str, Any]:
    profile = profile_override or str(spec.get("profile") or spec.get("perfil") or "nbr14724")
    if profile not in PROFILE_CONFIGS:
        raise ValueError(f"Perfil inválido: {profile}")

    cfg = PROFILE_CONFIGS[profile]
    font_name = str(spec.get("font") or spec.get("fonte") or "Arial")
    small_size = int(spec.get("small_size") or spec.get("tamanho_menor") or 10)
    small_half_pts = FONT_11PT if small_size == 11 else FONT_10PT
    indent_cm = float(spec.get("indent_cm") or 1.25)
    indent_twips = cm_to_twips(indent_cm)
    body_line = cfg["body_line_spacing"]
    abstract_line = cfg["abstract_line_spacing"]

    institution = str(spec.get("institution") or spec.get("instituicao") or "")
    unit = str(spec.get("unit") or spec.get("unidade") or "")
    author = spec.get("author") or spec.get("autor") or "Autor"
    if isinstance(author, list):
        author_str = "; ".join(str(a) for a in author)
    else:
        author_str = str(author)
    title = str(spec.get("title") or spec.get("titulo") or "Título do Trabalho")
    subtitle = str(spec.get("subtitle") or spec.get("subtitulo") or "")
    full_title = f"{title}: {subtitle}" if subtitle else title
    city = str(spec.get("city") or spec.get("cidade") or "Cidade")
    year = str(spec.get("year") or spec.get("ano") or "2026")
    natureza = str(spec.get("natureza") or spec.get("nature") or "")

    # Pre-textual flags per profile matrix
    if profile == "nbr6022":
        include_capa = False
        include_folha_rosto = False
        include_sumario = False
    else:
        raw_capa = spec.get("capa", cfg["has_cover"])
        include_capa = True if isinstance(raw_capa, dict) else _parse_bool(raw_capa, cfg["has_cover"])
        raw_fr = spec.get("folha_rosto", cfg["has_folha_rosto"])
        include_folha_rosto = True if isinstance(raw_fr, dict) else _parse_bool(raw_fr, cfg["has_folha_rosto"])
        raw_toc = spec.get("sumario", spec.get("toc", cfg["has_toc"]))
        include_sumario = _parse_bool(raw_toc, cfg["has_toc"])

    ficha_spec = spec.get("ficha_catalografica")
    include_ficha = bool(ficha_spec) and profile != "nbr6022"

    # Footnotes lookup
    fn_lookup: Dict[str, str] = {}
    for fn_item in spec.get("footnotes") or spec.get("notas") or []:
        if isinstance(fn_item, dict) and "id" in fn_item and "text" in fn_item:
            fn_lookup[str(fn_item["id"])] = str(fn_item["text"])
    footnotes_collector: List[Tuple[int, str]] = []

    raw_sections = spec.get("sections") or spec.get("secoes") or spec.get("chapters") or spec.get("capitulos") or []
    flat_sections = _flatten_sections(raw_sections)
    references = spec.get("references") or spec.get("referencias") or []
    appendices = spec.get("appendices") or spec.get("apendices") or []
    annexes = spec.get("annexes") or spec.get("anexos") or []

    out_path = Path(output_docx)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    with DocxPackage() as pkg:
        _init_base_package(pkg)
        _configure_styles(
            pkg,
            font_name=font_name,
            small_half_pts=small_half_pts,
            body_line_spacing=body_line,
            heading_numbering=True,
        )

        hdr_num_rid = ensure_header_part(
            pkg, "header_abnt_num.xml", alignment="right", font_name=font_name, font_size=FONT_12PT, empty=False
        )
        hdr_empty_rid = ensure_header_part(
            pkg, "header_abnt_empty.xml", alignment="right", font_name=font_name, font_size=FONT_12PT, empty=True
        )

        doc_root = ET.Element(f"{W}document")
        body = ET.SubElement(doc_root, f"{W}body")

        # --- 1. Capa ---
        if include_capa:
            capa_data = spec.get("capa") if isinstance(spec.get("capa"), dict) else {}
            inst_c = capa_data.get("institution", institution)
            if inst_c:
                _add_paragraph(body, str(inst_c).upper(), font_name, FONT_12PT, LINE_15, jc="center", bold=True)
            if unit:
                _add_paragraph(body, unit.upper(), font_name, FONT_12PT, LINE_15, jc="center")
            _add_paragraph(body, "", font_name, FONT_12PT, LINE_15, after=720, jc="center")
            _add_paragraph(body, author_str.upper(), font_name, FONT_12PT, LINE_15, after=1440, jc="center", bold=True)
            _add_paragraph(body, full_title.upper(), font_name, FONT_12PT, LINE_15, after=2160, jc="center", bold=True)
            _add_paragraph(body, city, font_name, FONT_12PT, LINE_15, jc="center")
            capa_end_p = _add_paragraph(body, year, font_name, FONT_12PT, LINE_15, jc="center")
            _attach_sect_break(capa_end_p, hdr_empty_rid, pg_start=None)

        # --- 2. Folha de Rosto ---
        folha_rosto_end_p: Optional[ET.Element] = None
        if include_folha_rosto:
            _add_paragraph(body, author_str.upper(), font_name, FONT_12PT, LINE_15, after=1440, jc="center", bold=True)
            _add_paragraph(body, full_title.upper(), font_name, FONT_12PT, LINE_15, after=720, jc="center", bold=True)
            if natureza:
                _add_paragraph(
                    body,
                    natureza,
                    font_name,
                    FONT_12PT,
                    LINE_10,
                    after=1440,
                    left_indent=INDENT_NATUREZA_CM,
                    first_line=0,
                    jc="both",
                )
            _add_paragraph(body, city, font_name, FONT_12PT, LINE_15, jc="center")
            folha_rosto_end_p = _add_paragraph(body, year, font_name, FONT_12PT, LINE_15, jc="center")
            if include_ficha:
                # End Folha de Rosto section with pg_start=1 before Ficha Catalográfica
                _attach_sect_break(folha_rosto_end_p, hdr_empty_rid, pg_start=1)
            else:
                # Stay in same pre-textual section, break page only if more pre-textuais follow
                has_more_pre = bool(spec.get("resumo") or spec.get("abstract") or include_sumario)
                if has_more_pre:
                    r_br = ET.SubElement(folha_rosto_end_p, f"{W}r")
                    ET.SubElement(r_br, f"{W}br", {f"{W}type": "page"})

        # --- 2b. Ficha Catalográfica (isolated & excluded under UFRJ) ---
        post_ficha_pg_start: Optional[int] = None
        if include_ficha:
            ficha_lines = (
                [str(ficha_spec)]
                if isinstance(ficha_spec, str)
                else [
                    ficha_spec.get("header", "Dados Internacionais de Catalogação na Publicação (CIP)"),
                    ficha_spec.get("body", f"{author_str}. {full_title} / {author_str}. – {city}, {year}."),
                    ficha_spec.get("cdd", "CDD 001.4"),
                ]
            )
            _add_paragraph(body, "Ficha Catalográfica", font_name, small_half_pts, LINE_10, after=120, jc="center", bold=True)
            ficha_end_p: Optional[ET.Element] = None
            for fl in ficha_lines:
                ficha_end_p = _add_paragraph(body, str(fl), font_name, small_half_pts, LINE_10, after=60, left_indent=709, first_line=0, jc="left")
            if ficha_end_p is not None:
                _attach_sect_break(ficha_end_p, hdr_empty_rid, pg_start=1)
            if profile == "ufrj":
                post_ficha_pg_start = 2

        # --- 2c. NBR 6022 Article Header (title, author, date, no cover/TOC) ---
        if profile == "nbr6022":
            _add_paragraph(body, full_title.upper(), font_name, FONT_12PT, LINE_15, after=240, jc="center", bold=True)
            _add_paragraph(body, author_str, font_name, FONT_12PT, LINE_15, after=240, jc="right")

        # --- 3. Resumo & Abstract ---
        last_pre_p: Optional[ET.Element] = folha_rosto_end_p if not include_ficha else None
        for key, heading_lbl in (("resumo", "RESUMO"), ("abstract", "ABSTRACT")):
            res_val = spec.get(key)
            if not res_val:
                continue
            if isinstance(res_val, dict):
                r_txt = str(res_val.get("text") or res_val.get("texto") or "")
                r_kw = res_val.get("keywords") or res_val.get("palavras_chave") or ""
                if isinstance(r_kw, list):
                    r_kw = "; ".join(str(k) for k in r_kw)
            else:
                r_txt = str(res_val)
                r_kw = ""
            kw_prefix = "Keywords: " if key == "abstract" else "Palavras-chave: "

            if profile == "nbr6022":
                _add_paragraph(body, heading_lbl, font_name, FONT_12PT, LINE_15, before=120, after=120, jc="left", bold=True, outline_lvl=9)
            else:
                _add_paragraph(body, heading_lbl, font_name, FONT_12PT, body_line, before=0, after=240, jc="center", bold=True, outline_lvl=9, keep_next=True)

            last_pre_p = _add_paragraph(body, r_txt, font_name, FONT_12PT, abstract_line, after=120, first_line=0, jc="both")
            if r_kw:
                kw_clean = str(r_kw).strip()
                if not kw_clean.endswith("."):
                    kw_clean += "."
                last_pre_p = _add_paragraph(body, f"{kw_prefix}{kw_clean}", font_name, FONT_12PT, abstract_line, after=240, first_line=0, jc="both")
            if profile != "nbr6022" and (key == "resumo" and spec.get("abstract") or include_sumario):
                r_br = ET.SubElement(last_pre_p, f"{W}r")
                ET.SubElement(r_br, f"{W}br", {f"{W}type": "page"})

        # --- 4. Sumário (TOC \o "1-5" \h \z \u) ---
        if include_sumario:
            _add_paragraph(body, "SUMÁRIO", font_name, FONT_12PT, body_line, before=0, after=240, jc="center", bold=True, outline_lvl=9, keep_next=True)
            toc_entries: List[Tuple[str, int]] = [(s["title"], s["level"]) for s in flat_sections]
            if references:
                toc_entries.append(("REFERÊNCIAS", 1))
            for app in appendices:
                toc_entries.append((str(app.get("title", "APÊNDICE")), 1))
            for anx in annexes:
                toc_entries.append((str(anx.get("title", "ANEXO")), 1))
            toc_paras = _build_toc_paragraphs(toc_entries, font_name=font_name, line_spacing=body_line)
            for tp in toc_paras:
                body.append(tp)
            last_pre_p = toc_paras[-1]

        # Place pre-textual -> textual section break ONLY when pre-textual paragraphs exist after capa/ficha
        textual_start_pg_num: Optional[int] = None
        if profile == "nbr6022":
            textual_start_pg_num = 1
        else:
            if last_pre_p is not None:
                # Strip any page break on last_pre_p so no blank page is emitted
                for r in list(last_pre_p):
                    if r.tag == f"{W}r":
                        for br in list(r):
                            if br.tag == f"{W}br" and br.get(f"{W}type") == "page":
                                r.remove(br)
                pg_s = post_ficha_pg_start if post_ficha_pg_start is not None else (None if include_ficha else 1)
                _attach_sect_break(last_pre_p, hdr_empty_rid, pg_start=pg_s)
            elif include_ficha:
                # Ficha section already closed with ficha_end_p; textual starts right after on page 2 (UFRJ)
                textual_start_pg_num = post_ficha_pg_start
            else:
                # Bare document with no pre-textual elements at all: start visibly at page 1 without blank page
                textual_start_pg_num = 1

        # --- 5. Textual Sections ---
        textual_sects: List[ET.Element] = []
        has_posttextual = bool(references or appendices or annexes)
        prev_was_landscape = False

        def _ensure_tail_sect_break(landscape_flag: bool) -> None:
            children_now = list(body)
            if children_now and children_now[-1].tag == f"{W}p" and children_now[-1].find(f"{W}pPr/{W}sectPr") is None:
                carrier_p = children_now[-1]
            else:
                carrier_p = _add_paragraph(body, "", font_name, FONT_12PT, body_line)
            sp = _attach_sect_break(carrier_p, hdr_num_rid, pg_start=None, landscape=landscape_flag)
            textual_sects.append(sp)

        for s_idx, sec in enumerate(flat_sections):
            lvl = sec["level"]
            is_landscape = sec["landscape"]
            if s_idx > 0 and is_landscape != prev_was_landscape:
                _ensure_tail_sect_break(prev_was_landscape)

            _add_paragraph(
                body,
                sec["title"],
                font_name=font_name,
                size_half_pts=FONT_12PT,
                line_spacing=body_line,
                before=240,
                after=240,
                left_indent=0,
                first_line=0,
                jc="left",
                bold=(lvl in (1, 2, 3)),
                style_id=f"Heading{lvl}",
                outline_lvl=lvl - 1,
                keep_next=True,
            )

            for blk in sec["blocks"]:
                if isinstance(blk, str):
                    _add_paragraph(
                        body,
                        blk,
                        font_name=font_name,
                        size_half_pts=FONT_12PT,
                        line_spacing=body_line,
                        first_line=indent_twips,
                        jc="both",
                        style_id="Normal",
                        footnotes_collector=footnotes_collector,
                        footnote_lookup=fn_lookup,
                    )
                elif isinstance(blk, dict):
                    btype = str(blk.get("type") or blk.get("tipo") or "paragraph").lower()
                    if btype in ("paragraph", "body", "paragrafo"):
                        txt = str(blk.get("text") or blk.get("texto") or "")
                        # Also append explicit footnote if provided as key
                        if blk.get("footnote"):
                            txt = f"{txt}{{{{fn:{blk['footnote']}}}}}"
                        _add_paragraph(
                            body,
                            txt,
                            font_name=font_name,
                            size_half_pts=FONT_12PT,
                            line_spacing=body_line,
                            first_line=indent_twips,
                            jc="both",
                            style_id="Normal",
                            footnotes_collector=footnotes_collector,
                            footnote_lookup=fn_lookup,
                        )
                    elif btype in ("long_quote", "citacao_longa", "quote"):
                        qtxt = str(blk.get("text") or blk.get("texto") or "")
                        cit = str(blk.get("citation") or blk.get("chamada") or "").strip()
                        if cit and cit not in qtxt:
                            qtxt = f"{qtxt} {cit}"
                        _add_paragraph(
                            body,
                            qtxt,
                            font_name=font_name,
                            size_half_pts=small_half_pts,
                            line_spacing=LINE_10,
                            before=120,
                            after=120,
                            left_indent=INDENT_4_CM,
                            first_line=0,
                            jc="both",
                            style_id="CitacaoLonga",
                        )
                    elif btype in ("list", "alineas", "lista"):
                        items = blk.get("items") or blk.get("itens") or []
                        ordered = _parse_bool(blk.get("ordered", False))
                        num_id = 2 if ordered else 1
                        for item_txt in items:
                            _add_paragraph(
                                body,
                                str(item_txt),
                                font_name=font_name,
                                size_half_pts=FONT_12PT,
                                line_spacing=body_line,
                                jc="both",
                                num_id=num_id,
                            )
                    elif btype in ("table", "tabela"):
                        cap = blk.get("caption") or blk.get("titulo")
                        if cap:
                            _add_paragraph(
                                body,
                                str(cap),
                                font_name=font_name,
                                size_half_pts=small_half_pts,
                                line_spacing=LINE_10,
                                after=60,
                                first_line=0,
                                jc="left",
                                style_id="LegendaABNT",
                                keep_next=True,
                            )
                        _add_table(
                            body,
                            headers=[str(h) for h in (blk.get("headers") or blk.get("cabecalho") or [])],
                            rows=[[str(c) for c in r] for r in (blk.get("rows") or blk.get("linhas") or [])],
                            font_name=font_name,
                            small_half_pts=small_half_pts,
                        )
                        src = blk.get("source") or blk.get("fonte")
                        if src:
                            src_txt = str(src)
                            if not re.match(r"^\s*Fonte\s*:", src_txt, re.IGNORECASE):
                                src_txt = f"Fonte: {src_txt}"
                            _add_paragraph(
                                body,
                                src_txt,
                                font_name=font_name,
                                size_half_pts=small_half_pts,
                                line_spacing=LINE_10,
                                before=60,
                                after=120,
                                first_line=0,
                                jc="left",
                                style_id="LegendaABNT",
                            )
                    elif btype in ("figure", "figura", "ilustracao"):
                        cap = blk.get("caption") or blk.get("titulo")
                        if cap:
                            _add_paragraph(
                                body,
                                str(cap),
                                font_name=font_name,
                                size_half_pts=small_half_pts,
                                line_spacing=LINE_10,
                                after=60,
                                first_line=0,
                                jc="left",
                                style_id="LegendaABNT",
                                keep_next=True,
                            )
                        ph = str(blk.get("placeholder") or blk.get("texto") or "[Inserir ilustração]")
                        _add_paragraph(body, ph, font_name, small_half_pts, LINE_10, after=60, first_line=0, jc="center")
                        src = blk.get("source") or blk.get("fonte")
                        if src:
                            src_txt = str(src)
                            if not re.match(r"^\s*Fonte\s*:", src_txt, re.IGNORECASE):
                                src_txt = f"Fonte: {src_txt}"
                            _add_paragraph(body, src_txt, font_name, small_half_pts, LINE_10, after=120, first_line=0, jc="left", style_id="LegendaABNT")
                    elif btype == "caption":
                        _add_paragraph(body, str(blk.get("text") or ""), font_name, small_half_pts, LINE_10, after=60, first_line=0, jc="left", style_id="LegendaABNT", keep_next=True)
                    elif btype == "source_note":
                        _add_paragraph(body, str(blk.get("text") or ""), font_name, small_half_pts, LINE_10, after=120, first_line=0, jc="left", style_id="LegendaABNT")
                    elif btype == "heading":
                        hlvl = min(5, max(2, int(blk.get("level") or 2)))
                        _add_paragraph(body, str(blk.get("title") or ""), font_name, FONT_12PT, body_line, before=240, after=240, first_line=0, jc="left", bold=(hlvl in (1, 2, 3)), style_id=f"Heading{hlvl}", outline_lvl=hlvl - 1, keep_next=True)

            prev_was_landscape = is_landscape

        # If final textual section was landscape AND post-textual content follows, close landscape before post-textual
        if flat_sections and prev_was_landscape and has_posttextual:
            _ensure_tail_sect_break(True)
            final_is_landscape = False
        else:
            final_is_landscape = bool(flat_sections and prev_was_landscape and not has_posttextual)

        # --- 6. Referências & Pós-textuais ---
        if references:
            _add_paragraph(body, "REFERÊNCIAS", font_name, FONT_12PT, body_line, before=240, after=240, first_line=0, jc="center", bold=True, outline_lvl=0, keep_next=True)
            for ref in references:
                _add_paragraph(body, str(ref), font_name, FONT_12PT, LINE_10, before=0, after=240, first_line=0, jc="left", style_id="ReferenciaABNT")

        for extra_list in (appendices, annexes):
            for item in extra_list:
                etitle = str(item.get("title") or item.get("titulo") or "")
                _add_paragraph(body, etitle, font_name, FONT_12PT, body_line, before=240, after=240, first_line=0, jc="center", bold=True, outline_lvl=0, keep_next=True)
                for ptxt in item.get("paragraphs") or item.get("blocks") or []:
                    _add_paragraph(body, str(ptxt), font_name, FONT_12PT, body_line, first_line=indent_twips, jc="both", style_id="Normal")

        # --- 7. Final Body Section Properties ---
        final_sect = ET.SubElement(body, f"{W}sectPr")
        if final_is_landscape:
            set_child_ordered(final_sect, ET.Element(f"{W}pgSz", {f"{W}w": "16838", f"{W}h": "11906", f"{W}orient": "landscape"}), SECTPR_ORDER)
        configure_a4_sectpr(final_sect, preserve_landscape=final_is_landscape)
        set_sectpr_header_ref(final_sect, hdr_num_rid, "default")
        textual_sects.append(final_sect)

        if textual_start_pg_num is not None and textual_sects:
            set_child_ordered(
                textual_sects[0],
                ET.Element(f"{W}pgNumType", {f"{W}fmt": "decimal", f"{W}start": str(textual_start_pg_num)}),
                SECTPR_ORDER,
            )

        pkg.set_xml("word/document.xml", doc_root, XmlPartMeta(prefix_to_uri={"w": W_NS, "r": R_NS}, standalone="yes"))

        if footnotes_collector:
            _init_footnotes_part(pkg, footnotes_collector, font_name=font_name, small_half_pts=small_half_pts)

        tmp_fd, tmp_name = tempfile.mkstemp(prefix=".create_abnt_", suffix=".docx", dir=str(out_path.parent))
        os.close(tmp_fd)
        try:
            pkg.save(tmp_name)
            val = validate_docx_file(tmp_name)
            if not val["valid"]:
                raise RuntimeError("Validação do DOCX gerado falhou: " + "; ".join(val["errors"]))
            os.replace(tmp_name, out_path)
        except Exception:
            if os.path.exists(tmp_name):
                os.unlink(tmp_name)
            raise

    return {
        "created": True,
        "output_docx": str(out_path),
        "profile": profile,
        "font": font_name,
        "sections_count": len(flat_sections),
        "references_count": len(references),
        "footnotes_count": len(footnotes_collector),
        "valid": True,
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec_path", help="Especificação em JSON (.json) ou Markdown (.md)")
    parser.add_argument("-o", "--output", required=True, help="Caminho do arquivo .docx a gerar")
    parser.add_argument("--profile", choices=list(VALID_PROFILES), default=None, help="Sobrescrever perfil ABNT")
    args = parser.parse_args(argv)

    sp = Path(args.spec_path)
    if not sp.is_file():
        raise FileNotFoundError(f"Arquivo de especificação não encontrado: {sp}")

    raw_text = sp.read_text(encoding="utf-8")
    if sp.suffix.lower() == ".json":
        spec = json.loads(raw_text)
    else:
        spec = parse_markdown_spec(raw_text)

    res = create_abnt_docx(spec, output_docx=args.output, profile_override=args.profile)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
