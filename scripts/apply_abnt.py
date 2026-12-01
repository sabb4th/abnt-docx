"""Deterministic ABNT OOXML formatter for existing .docx files.

Stdlib-only. Applies profile-aware page setup, docDefaults & styles, role-aware
paragraph/run formatting (preserving semantic emphasis, hyperlinks, footnotes,
equations, media, and ADDIN fields), 3-part pagination, heading numbering,
citation normalization, TOC insertion, and pre-commit OOXML validation.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from check_citations import normalize_citations_in_package  # noqa: E402
from ooxml_lib import (  # noqa: E402
    BLACK,
    CM_2_TWIPS,
    CM_3_TWIPS,
    CT_STYLES,
    DocxPackage,
    FONT_10PT,
    FONT_11PT,
    FONT_12PT,
    INDENT_4_CM,
    INDENT_NATUREZA_CM,
    LINE_10,
    LINE_15,
    PPR_ORDER,
    PROFILE_CONFIGS,
    REL_TYPE_STYLES,
    RPR_ORDER,
    SECTPR_ORDER,
    VALID_PROFILES,
    W,
    W_NS,
    XML,
    XmlPartMeta,
    cm_to_twips,
    classify_document,
    coalesce_runs,
    configure_a4_sectpr,
    ensure_content_type_override,
    ensure_header_part,
    ensure_paragraph_style,
    ensure_ppr,
    ensure_relationship,
    ensure_rpr,
    ensure_settings_update_fields,
    find_style_by_id,
    is_addin_instr,
    iter_logical_text_spans,
    normalize_heading_key,
    paragraph_full_text,
    paragraph_has_sect_pr,
    remove_children,
    replace_logical_span,
    set_child_ordered,
    set_run_font,
    set_sectpr_header_ref,
    strip_accents,
    update_doc_defaults,
)
from validate_docx import validate_docx_file  # noqa: E402

_ARABIC_PREFIX_RE = re.compile(r"^\s*\d{1,2}(?:\.\d{1,2})*(?:\s*[.\-–—)]+\s*|\s+)")


# ---------------------------------------------------------------------------
# Paragraph & Run Formatting Helpers
# ---------------------------------------------------------------------------

def _set_ppr_spacing(
    ppr: ET.Element,
    line: int,
    before: int = 0,
    after: int = 0,
) -> None:
    sp = ET.Element(
        f"{W}spacing",
        {
            f"{W}before": str(before),
            f"{W}after": str(after),
            f"{W}line": str(line),
            f"{W}lineRule": "auto",
        },
    )
    set_child_ordered(ppr, sp, PPR_ORDER)


def _set_ppr_ind(
    ppr: ET.Element,
    left: int = 0,
    first_line: Optional[int] = 0,
    hanging: Optional[int] = None,
) -> None:
    attrib: Dict[str, str] = {f"{W}left": str(left)}
    if hanging is not None:
        attrib[f"{W}hanging"] = str(hanging)
    elif first_line is not None:
        attrib[f"{W}firstLine"] = str(first_line)
    set_child_ordered(ppr, ET.Element(f"{W}ind", attrib), PPR_ORDER)


def _set_ppr_jc(ppr: ET.Element, jc_val: str) -> None:
    set_child_ordered(ppr, ET.Element(f"{W}jc", {f"{W}val": jc_val}), PPR_ORDER)


def _set_ppr_outline_lvl(ppr: ET.Element, lvl: int) -> None:
    set_child_ordered(ppr, ET.Element(f"{W}outlineLvl", {f"{W}val": str(lvl)}), PPR_ORDER)


def _set_ppr_style(ppr: ET.Element, style_id: str) -> None:
    set_child_ordered(ppr, ET.Element(f"{W}pStyle", {f"{W}val": style_id}), PPR_ORDER)


def _strip_page_breaks_in_paragraph(p: ET.Element) -> bool:
    """Remove <w:br w:type='page'/> and <w:pageBreakBefore/> from paragraph. Returns True if modified."""
    changed = False
    ppr = p.find(f"{W}pPr")
    if ppr is not None and remove_children(ppr, f"{W}pageBreakBefore") > 0:
        changed = True
    for r in list(p):
        if r.tag != f"{W}r":
            continue
        for br in list(r):
            if br.tag == f"{W}br" and br.get(f"{W}type") == "page":
                r.remove(br)
                changed = True
    return changed


def _format_runs_in_paragraph(
    p: ET.Element,
    font_name: str,
    size_half_pts: int,
    color_hex: str = BLACK,
    force_bold: Optional[bool] = None,
) -> None:
    """Normalize font, size, and color on paragraph runs while preserving semantic emphasis and ADDIN fields."""
    field_depth = 0
    in_addin_stack: List[bool] = []
    addin_instr_buf: List[List[str]] = []

    def handle_run(r: ET.Element) -> None:
        nonlocal field_depth
        # Track complex field depth so ADDIN fields are never mutated
        for child in r:
            if child.tag == f"{W}fldChar":
                ft = child.get(f"{W}fldCharType")
                if ft == "begin":
                    field_depth += 1
                    in_addin_stack.append(False)
                    addin_instr_buf.append([])
                elif ft == "separate":
                    if in_addin_stack:
                        instr = "".join(addin_instr_buf[-1])
                        in_addin_stack[-1] = is_addin_instr(instr)
                elif ft == "end":
                    if field_depth > 0:
                        field_depth -= 1
                        in_addin_stack.pop()
                        addin_instr_buf.pop()
            elif child.tag == f"{W}instrText" and addin_instr_buf:
                addin_instr_buf[-1].append(child.text or "")

        if any(in_addin_stack):
            return
        # Never touch runs that only hold fldChar/instrText
        if r.find(f"{W}t") is None and r.find(f"{W}sym") is None:
            return

        rpr = ensure_rpr(r)
        set_run_font(rpr, font_name, size_half_pts=size_half_pts, color_hex=color_hex, clear_theme=True)
        if force_bold is True:
            set_child_ordered(rpr, ET.Element(f"{W}b"), RPR_ORDER)
            set_child_ordered(rpr, ET.Element(f"{W}bCs"), RPR_ORDER)
        elif force_bold is False:
            remove_children(rpr, f"{W}b")
            remove_children(rpr, f"{W}bCs")

    for ch in p:
        if ch.tag == f"{W}r":
            handle_run(ch)
        elif ch.tag == f"{W}hyperlink":
            for sub in ch:
                if sub.tag == f"{W}r":
                    handle_run(sub)


def _strip_outer_quotes_in_long_quote(p: ET.Element) -> None:
    """Safely remove wrapping quotation marks from a standalone long-quote paragraph."""
    coalesce_runs(p)
    view = iter_logical_text_spans(p)
    txt = view.text
    m = re.match(r'^(\s*)[“"](.+?)[”"](\s*(?:\([^)]+\))?\s*\.?\s*)$', txt, flags=re.DOTALL)
    if not m:
        return
    lead, inner, tail = m.groups()
    # Replace opening quote and closing quote carefully by span offsets
    open_idx = len(lead)
    close_idx = len(lead) + 1 + len(inner)
    replacements = [
        (close_idx, close_idx + 1, ""),
        (open_idx, open_idx + 1, ""),
    ]
    replace_logical_span(p, replacements)


# ---------------------------------------------------------------------------
# Stylesheet Setup
# ---------------------------------------------------------------------------

def _configure_styles(
    pkg: DocxPackage,
    font_name: str,
    small_half_pts: int,
    body_line_spacing: int,
    heading_numbering: bool,
) -> None:
    if pkg.part_exists("word/styles.xml"):
        styles_root, styles_meta = pkg.get_xml("word/styles.xml")
    else:
        styles_root = ET.Element(f"{W}styles")
        styles_meta = XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes")
        ensure_content_type_override(pkg, "word/styles.xml", CT_STYLES)
        ensure_relationship(pkg, "word/_rels/document.xml.rels", REL_TYPE_STYLES, "styles.xml")

    update_doc_defaults(
        styles_root,
        font_name=font_name,
        size_half_pts=FONT_12PT,
        color_hex=BLACK,
        line_spacing=body_line_spacing,
    )

    # Clear theme font & non-black colors on existing styles
    for st in styles_root.findall(f"{W}style"):
        if st.get(f"{W}type") not in ("paragraph", "character", "table"):
            continue
        rpr = st.find(f"{W}rPr")
        if rpr is not None:
            rf = rpr.find(f"{W}rFonts")
            if rf is not None:
                for attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
                    rf.attrib.pop(f"{W}{attr}", None)
                for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                    rf.set(f"{W}{attr}", font_name)
            col = rpr.find(f"{W}color")
            if col is not None:
                col.set(f"{W}val", BLACK)

    ensure_paragraph_style(
        styles_root,
        style_id="Normal",
        name="Normal",
        based_on=None,
        font_name=font_name,
        size_half_pts=FONT_12PT,
        color_hex=BLACK,
        jc="both",
        line_spacing=body_line_spacing,
        before=0,
        after=0,
        is_default=True,
    )

    for lvl in range(1, 6):
        style_id = f"Heading{lvl}"
        ensure_paragraph_style(
            styles_root,
            style_id=style_id,
            name=f"heading {lvl}",
            based_on="Normal",
            font_name=font_name,
            size_half_pts=FONT_12PT,
            color_hex=BLACK,
            bold=(lvl in (1, 2, 3)),
            jc="left",
            line_spacing=body_line_spacing,
            before=240,
            after=240,
            first_line=0,
            left_indent=0,
            outline_lvl=lvl - 1,
            keep_next=True,
            remove_num_pr=heading_numbering,
        )
        # Also clean localized heading styles if present
        for alias in (f"Heading {lvl}", f"Título {lvl}", f"Titulo {lvl}"):
            st_alias = find_style_by_id(styles_root, alias)
            if st_alias is not None:
                ensure_paragraph_style(
                    styles_root,
                    style_id=alias,
                    name=alias,
                    based_on="Normal",
                    font_name=font_name,
                    size_half_pts=FONT_12PT,
                    color_hex=BLACK,
                    bold=(lvl in (1, 2, 3)),
                    jc="left",
                    line_spacing=body_line_spacing,
                    before=240,
                    after=240,
                    first_line=0,
                    left_indent=0,
                    outline_lvl=lvl - 1,
                    keep_next=True,
                    remove_num_pr=heading_numbering,
                )

    ensure_paragraph_style(
        styles_root,
        style_id="CitacaoLonga",
        name="Citação Longa ABNT",
        based_on="Normal",
        font_name=font_name,
        size_half_pts=small_half_pts,
        color_hex=BLACK,
        jc="both",
        line_spacing=LINE_10,
        before=120,
        after=120,
        left_indent=INDENT_4_CM,
        first_line=0,
    )
    ensure_paragraph_style(
        styles_root,
        style_id="LegendaABNT",
        name="Legenda ABNT",
        based_on="Normal",
        font_name=font_name,
        size_half_pts=small_half_pts,
        color_hex=BLACK,
        jc="left",
        line_spacing=LINE_10,
        before=0,
        after=60,
        left_indent=0,
        first_line=0,
    )
    ensure_paragraph_style(
        styles_root,
        style_id="ReferenciaABNT",
        name="Referência ABNT",
        based_on="Normal",
        font_name=font_name,
        size_half_pts=FONT_12PT,
        color_hex=BLACK,
        jc="left",
        line_spacing=LINE_10,
        before=0,
        after=240,
        left_indent=0,
        first_line=0,
    )
    ensure_paragraph_style(
        styles_root,
        style_id="FootnoteText",
        name="footnote text",
        based_on="Normal",
        font_name=font_name,
        size_half_pts=small_half_pts,
        color_hex=BLACK,
        jc="both",
        line_spacing=LINE_10,
        before=0,
        after=0,
        left_indent=360,
        hanging=360,
    )

    pkg.set_xml("word/styles.xml", styles_root, styles_meta)


# ---------------------------------------------------------------------------
# Pagination & 3-Part Section Builder
# ---------------------------------------------------------------------------

def _ensure_sectpr_on_paragraph(p: ET.Element) -> ET.Element:
    ppr = ensure_ppr(p)
    sp = ppr.find(f"{W}sectPr")
    if sp is None:
        sp = ET.Element(f"{W}sectPr")
        set_child_ordered(ppr, sp, PPR_ORDER)
    return sp


def _set_pg_num_start(sect_pr: ET.Element, start_val: Optional[int]) -> None:
    if start_val is None:
        remove_children(sect_pr, f"{W}pgNumType")
    else:
        set_child_ordered(
            sect_pr,
            ET.Element(f"{W}pgNumType", {f"{W}fmt": "decimal", f"{W}start": str(start_val)}),
            SECTPR_ORDER,
        )


def _set_clean_section_header(sect_pr: ET.Element, rid: str) -> None:
    """Strip stale titlePg, first/even headerReferences, and conflicting footerReferences, then attach default header."""
    remove_children(sect_pr, f"{W}titlePg")
    remove_children(sect_pr, f"{W}headerReference")
    remove_children(sect_pr, f"{W}footerReference")
    set_sectpr_header_ref(sect_pr, rid, "default")


def _apply_pagination(
    pkg: DocxPackage,
    doc_root: ET.Element,
    analysis: Any,
    profile: str,
    font_name: str,
) -> Dict[str, Any]:
    """Apply profile-aware pagination & section breaks without emitting blank pages."""
    body = doc_root.find(f"{W}body")
    if body is None:
        return {"aplicado": False}

    cfg = PROFILE_CONFIGS[profile]
    mode = cfg["pagination_mode"]

    hdr_num_rid = ensure_header_part(
        pkg, "header_abnt_num.xml", alignment="right", font_name=font_name, font_size=FONT_12PT, empty=False
    )

    body_children = list(body)
    final_sect = body.find(f"{W}sectPr")
    if final_sect is None:
        final_sect = ET.Element(f"{W}sectPr")
        body.append(final_sect)

    if mode == "first_page_visible":
        # NBR 6022: visible PAGE starting at 1 on Section 1 and continuing across all sections
        all_sects: List[ET.Element] = []
        for child in body:
            if child.tag == f"{W}p":
                sp = child.find(f"{W}pPr/{W}sectPr")
                if sp is not None:
                    all_sects.append(sp)
        all_sects.append(final_sect)
        for idx, sp in enumerate(all_sects):
            configure_a4_sectpr(sp, preserve_landscape=True)
            _set_clean_section_header(sp, hdr_num_rid)
            _set_pg_num_start(sp, 1 if idx == 0 else None)
        return {"modo": "nbr6022_pagina_1_visivel", "secoes": len(all_sects)}

    # 3-part pagination (nbr14724, ufrj, nbr15287, nbr10719)
    hdr_empty_rid = ensure_header_part(
        pkg, "header_abnt_empty.xml", alignment="right", font_name=font_name, font_size=FONT_12PT, empty=True
    )

    # 1) Determine Capa -> Folha de Rosto boundary paragraph (if Capa exists)
    capa_sect: Optional[ET.Element] = None
    if analysis.has_capa and analysis.capa_end_body_idx is not None:
        capa_el = body_children[analysis.capa_end_body_idx]
        if capa_el.tag == f"{W}p":
            _strip_page_breaks_in_paragraph(capa_el)
            capa_sect = _ensure_sectpr_on_paragraph(capa_el)
            configure_a4_sectpr(capa_sect, preserve_landscape=True, section_type="nextPage")
            _set_clean_section_header(capa_sect, hdr_empty_rid)
            _set_pg_num_start(capa_sect, None)
            # Suppress pageBreakBefore on first paragraph of Folha de Rosto
            if analysis.folha_rosto_start_body_idx is not None:
                fr_el = body_children[analysis.folha_rosto_start_body_idx]
                if fr_el.tag == f"{W}p":
                    _strip_page_breaks_in_paragraph(fr_el)

    # 2) UFRJ Ficha Catalográfica isolation (when profile == "ufrj" and ficha exists)
    ficha_end_sect: Optional[ET.Element] = None
    folha_before_ficha_sect: Optional[ET.Element] = None
    if profile == "ufrj" and analysis.has_ficha and analysis.ficha_start_body_idx is not None and analysis.ficha_end_body_idx is not None:
        # Section ending right before Ficha (Folha de Rosto)
        pre_ficha_idx = analysis.ficha_start_body_idx - 1
        if pre_ficha_idx >= 0:
            pre_ficha_el = body_children[pre_ficha_idx]
            if pre_ficha_el.tag != f"{W}p":
                # Insert a break paragraph right before ficha
                brk_p = ET.Element(f"{W}p")
                body.insert(list(body).index(body_children[analysis.ficha_start_body_idx]), brk_p)
                pre_ficha_el = brk_p
            else:
                _strip_page_breaks_in_paragraph(pre_ficha_el)
            folha_before_ficha_sect = _ensure_sectpr_on_paragraph(pre_ficha_el)
            configure_a4_sectpr(folha_before_ficha_sect, preserve_landscape=True, section_type="nextPage")
            _set_clean_section_header(folha_before_ficha_sect, hdr_empty_rid)
            _set_pg_num_start(folha_before_ficha_sect, 1)

        # Section ending at Ficha Catalográfica itself
        ficha_end_el = body_children[analysis.ficha_end_body_idx]
        if ficha_end_el.tag != f"{W}p":
            brk_p = ET.Element(f"{W}p")
            body.insert(list(body).index(ficha_end_el) + 1, brk_p)
            ficha_end_el = brk_p
        else:
            _strip_page_breaks_in_paragraph(ficha_end_el)
        ficha_end_sect = _ensure_sectpr_on_paragraph(ficha_end_el)
        configure_a4_sectpr(ficha_end_sect, preserve_landscape=True, section_type="nextPage")
        _set_clean_section_header(ficha_end_sect, hdr_empty_rid)
        _set_pg_num_start(ficha_end_sect, 1)

    # 3) Pre-textual -> Textual boundary: MUST sit on paragraph IMMEDIATELY preceding first_textual_body_idx
    pre_textual_sect: Optional[ET.Element] = None
    textual_start_idx: Optional[int] = None
    if analysis.first_textual_body_idx is not None:
        first_txt_el = body_children[analysis.first_textual_body_idx]
        cur_children = list(body)
        ft_pos = cur_children.index(first_txt_el)
        if ft_pos > 0:
            prev_el = cur_children[ft_pos - 1]
            if prev_el.tag != f"{W}p":
                prev_el = ET.Element(f"{W}p")
                body.insert(ft_pos, prev_el)
                ft_pos += 1
            _strip_page_breaks_in_paragraph(prev_el)
            _strip_page_breaks_in_paragraph(first_txt_el)

            pre_textual_sect = _ensure_sectpr_on_paragraph(prev_el)
            configure_a4_sectpr(pre_textual_sect, preserve_landscape=True, section_type="nextPage")
            _set_clean_section_header(pre_textual_sect, hdr_empty_rid)
            if ficha_end_sect is not None and prev_el is not body_children[analysis.ficha_end_body_idx]:
                _set_pg_num_start(pre_textual_sect, 2)
            elif ficha_end_sect is None:
                _set_pg_num_start(pre_textual_sect, 1)
            textual_start_idx = ft_pos
        else:
            textual_start_idx = 0
    else:
        textual_start_idx = 0

    # 4) Assign headers to all sections in document order
    cur_children = list(body)
    textual_sects: List[ET.Element] = []
    for idx, child in enumerate(cur_children):
        if child.tag != f"{W}p":
            continue
        sp = child.find(f"{W}pPr/{W}sectPr")
        if sp is None:
            continue
        if textual_start_idx is not None and idx < textual_start_idx:
            if sp not in (capa_sect, folha_before_ficha_sect, ficha_end_sect, pre_textual_sect):
                configure_a4_sectpr(sp, preserve_landscape=True)
                _set_clean_section_header(sp, hdr_empty_rid)
        else:
            textual_sects.append(sp)
    textual_sects.append(final_sect)

    for s_idx, sp in enumerate(textual_sects):
        configure_a4_sectpr(sp, preserve_landscape=True)
        _set_clean_section_header(sp, hdr_num_rid)
        if s_idx == 0 and ficha_end_sect is not None and pre_textual_sect is ficha_end_sect:
            _set_pg_num_start(sp, 2)
        elif s_idx == 0 and textual_start_idx == 0:
            _set_pg_num_start(sp, 1)
        else:
            _set_pg_num_start(sp, None)

    return {
        "modo": mode,
        "capa_isolada": capa_sect is not None,
        "ficha_catalografica_excluida": ficha_end_sect is not None,
        "quebra_pre_textual_antes_introducao": pre_textual_sect is not None,
        "secoes_textuais_com_page": len(textual_sects),
    }


# ---------------------------------------------------------------------------
# TOC Insertion (--insert-toc)
# ---------------------------------------------------------------------------

def _build_toc_paragraphs(
    headings: List[Tuple[str, int]],
    font_name: str,
    line_spacing: int,
) -> List[ET.Element]:
    """Create OOXML TOC field (TOC \\o '1-5' \\h \\z \\u) with cached placeholder entries."""
    result: List[ET.Element] = []

    def make_rpr(bold: bool = False) -> ET.Element:
        rpr = ET.Element(f"{W}rPr")
        set_run_font(rpr, font_name, size_half_pts=FONT_12PT, color_hex=BLACK, clear_theme=True)
        if bold:
            set_child_ordered(rpr, ET.Element(f"{W}b"), RPR_ORDER)
            set_child_ordered(rpr, ET.Element(f"{W}bCs"), RPR_ORDER)
        return rpr

    if not headings:
        headings = [("1 INTRODUÇÃO", 1)]

    # First paragraph: field begin (dirty=true) + instrText + separate + first entry (or standalone opener)
    p_open = ET.Element(f"{W}p")
    ppr_open = ET.SubElement(p_open, f"{W}pPr")
    _set_ppr_spacing(ppr_open, line=line_spacing, before=0, after=0)
    _set_ppr_ind(ppr_open, left=0, first_line=0)

    r_beg = ET.SubElement(p_open, f"{W}r")
    r_beg.append(make_rpr())
    ET.SubElement(r_beg, f"{W}fldChar", {f"{W}fldCharType": "begin", f"{W}dirty": "true"})

    r_ins = ET.SubElement(p_open, f"{W}r")
    r_ins.append(make_rpr())
    ins = ET.SubElement(r_ins, f"{W}instrText", {f"{XML}space": "preserve"})
    ins.text = ' TOC \\o "1-5" \\h \\z \\u '

    r_sep = ET.SubElement(p_open, f"{W}r")
    r_sep.append(make_rpr())
    ET.SubElement(r_sep, f"{W}fldChar", {f"{W}fldCharType": "separate"})
    result.append(p_open)

    # Cached toc_entry paragraphs
    for title_txt, lvl in headings:
        p_ent = ET.Element(f"{W}p")
        ppr = ET.SubElement(p_ent, f"{W}pPr")
        _set_ppr_style(ppr, f"TOC{min(5, max(1, lvl))}")
        tabs = ET.Element(f"{W}tabs")
        ET.SubElement(tabs, f"{W}tab", {f"{W}val": "right", f"{W}leader": "dot", f"{W}pos": "9072"})
        set_child_ordered(ppr, tabs, PPR_ORDER)
        _set_ppr_spacing(ppr, line=line_spacing, before=0, after=0)
        _set_ppr_ind(ppr, left=(max(1, lvl) - 1) * 360, first_line=0)

        r_t = ET.SubElement(p_ent, f"{W}r")
        r_t.append(make_rpr(bold=(lvl == 1)))
        t_el = ET.SubElement(r_t, f"{W}t")
        t_el.text = title_txt

        r_tab = ET.SubElement(p_ent, f"{W}r")
        r_tab.append(make_rpr())
        ET.SubElement(r_tab, f"{W}tab")

        r_pg = ET.SubElement(p_ent, f"{W}r")
        r_pg.append(make_rpr())
        t_pg = ET.SubElement(r_pg, f"{W}t")
        t_pg.text = "—"
        result.append(p_ent)

    # Closing field paragraph
    p_end = ET.Element(f"{W}p")
    ppr_end = ET.SubElement(p_end, f"{W}pPr")
    _set_ppr_spacing(ppr_end, line=line_spacing, before=0, after=0)
    _set_ppr_ind(ppr_end, left=0, first_line=0)
    r_end = ET.SubElement(p_end, f"{W}r")
    r_end.append(make_rpr())
    ET.SubElement(r_end, f"{W}fldChar", {f"{W}fldCharType": "end"})
    result.append(p_end)

    return result


def _is_toc_sdt_elem(sdt: ET.Element) -> bool:
    sdt_pr = sdt.find(f"{W}sdtPr/{W}docPartObj/{W}docPartGallery")
    if sdt_pr is not None:
        val = (sdt_pr.get(f"{W}val") or "").lower()
        if "table of contents" in val or "sumario" in val or "sumário" in val:
            return True
    if any("TOC" in (it.text or "").upper() for it in sdt.iter(f"{W}instrText")):
        return True
    if any((st.get(f"{W}val") or "").lower().startswith("toc") for st in sdt.iter(f"{W}pStyle")):
        return True
    if any((hl.get(f"{W}anchor") or "").lower().startswith("_toc") for hl in sdt.iter(f"{W}hyperlink")):
        return True
    return False


def _insert_or_replace_toc(
    pkg: DocxPackage,
    doc_root: ET.Element,
    font_name: str,
    line_spacing: int,
    profile: str,
) -> bool:
    body = doc_root.find(f"{W}body")
    if body is None:
        return False
    styles_root = pkg.get_xml("word/styles.xml")[0] if pkg.part_exists("word/styles.xml") else None
    analysis = classify_document(doc_root, styles_root=styles_root, profile=profile)

    # Collect headings eligible for TOC (outlineLvl 0-4: heading_1..5 and posttextual_heading; exclude pretextual!)
    toc_headings: List[Tuple[str, int]] = []
    for cp in analysis.paragraphs:
        if cp.role.startswith("heading_") and cp.heading_level:
            toc_headings.append((cp.text, cp.heading_level))
        elif cp.role == "posttextual_heading":
            toc_headings.append((cp.text, 1))

    toc_paras = _build_toc_paragraphs(toc_headings, font_name=font_name, line_spacing=line_spacing)

    children = list(body)

    # 1. Check for [[TOC]] marker
    for idx, ch in enumerate(children):
        if ch.tag == f"{W}p" and paragraph_full_text(ch).strip() == "[[TOC]]":
            sp = ch.find(f"{W}pPr/{W}sectPr")
            body.remove(ch)
            for offset, np in enumerate(toc_paras):
                body.insert(idx + offset, np)
            if sp is not None:
                ppr_last = ensure_ppr(toc_paras[-1])
                set_child_ordered(ppr_last, sp, PPR_ORDER)
            ensure_settings_update_fields(pkg)
            return True

    # 2. Check for existing SUMÁRIO heading (either direct <w:p> or wrapped inside <w:sdt>)
    sumario_pos: Optional[int] = None
    sumario_sdt_pos: Optional[int] = None
    for idx, ch in enumerate(children):
        if ch.tag == f"{W}p" and normalize_heading_key(paragraph_full_text(ch)) == "SUMARIO":
            sumario_pos = idx
            break
        if ch.tag == f"{W}sdt":
            if any(normalize_heading_key(paragraph_full_text(p)) == "SUMARIO" for p in ch.findall(f".//{W}p")):
                sumario_sdt_pos = idx
                break

    # If SUMÁRIO heading itself was inside a TOC <w:sdt>, unwrap SUMÁRIO heading and replace SDT with TOC
    if sumario_sdt_pos is not None:
        sdt_el = children[sumario_sdt_pos]
        preserved_sp = None
        sumario_p = None
        for p in sdt_el.iter(f"{W}p"):
            sp = p.find(f"{W}pPr/{W}sectPr")
            if sp is not None:
                preserved_sp = sp
            if sumario_p is None and normalize_heading_key(paragraph_full_text(p)) == "SUMARIO":
                sumario_p = p
        body.remove(sdt_el)
        ins_idx = sumario_sdt_pos
        if sumario_p is not None:
            ppr_s = sumario_p.find(f"{W}pPr")
            if ppr_s is not None:
                remove_children(ppr_s, f"{W}sectPr")
            body.insert(ins_idx, sumario_p)
            ins_idx += 1
        for offset, np in enumerate(toc_paras):
            body.insert(ins_idx + offset, np)
        if preserved_sp is not None:
            ppr_last = ensure_ppr(toc_paras[-1])
            set_child_ordered(ppr_last, preserved_sp, PPR_ORDER)
        ensure_settings_update_fields(pkg)
        return True

    # Remove existing TOC field or <w:sdt> TOC right after SUMÁRIO (idempotency)
    if sumario_pos is not None:
        remove_indices: List[int] = []
        in_toc = False
        toc_found = False
        for idx in range(sumario_pos + 1, len(children)):
            ch = children[idx]
            if ch.tag == f"{W}sdt":
                if _is_toc_sdt_elem(ch):
                    remove_indices.append(idx)
                    toc_found = True
                    continue
                break
            if ch.tag != f"{W}p":
                break
            has_toc_instr = any("TOC" in (it.text or "").upper() for it in ch.iter(f"{W}instrText"))
            has_begin = any(fc.get(f"{W}fldCharType") == "begin" for fc in ch.iter(f"{W}fldChar"))
            has_end = any(fc.get(f"{W}fldCharType") == "end" for fc in ch.iter(f"{W}fldChar"))
            pstyle_el = ch.find(f"{W}pPr/{W}pStyle")
            pstyle = (pstyle_el.get(f"{W}val", "") if pstyle_el is not None else "").lower()

            if has_toc_instr and has_begin:
                in_toc = True
                toc_found = True
                remove_indices.append(idx)
                if has_end:
                    in_toc = False
                    break
                continue
            if in_toc:
                remove_indices.append(idx)
                if has_end:
                    in_toc = False
                    break
                continue
            if pstyle.startswith("toc") or re.match(r"^.+(?:\t|\.{2,})\s*(?:\d+|—)\s*$", paragraph_full_text(ch).strip()):
                remove_indices.append(idx)
                toc_found = True
                continue
            if not paragraph_full_text(ch).strip() and not paragraph_has_sect_pr(ch) and not toc_found:
                continue
            break

        # Preserve any sectPr on removed TOC paragraphs/SDTs by moving it to last new TOC paragraph
        preserved_sp: Optional[ET.Element] = None
        for r_idx in reversed(remove_indices):
            rem = children[r_idx]
            for p_sub in rem.iter(f"{W}p"):
                sp = p_sub.find(f"{W}pPr/{W}sectPr")
                if sp is not None and preserved_sp is None:
                    preserved_sp = sp
            body.remove(rem)

        insert_pos = sumario_pos + 1
        for offset, np in enumerate(toc_paras):
            body.insert(insert_pos + offset, np)
        if preserved_sp is not None:
            ppr_last = ensure_ppr(toc_paras[-1])
            set_child_ordered(ppr_last, preserved_sp, PPR_ORDER)
        ensure_settings_update_fields(pkg)
        return True

    return False


# ---------------------------------------------------------------------------
# Main Transformation Pipeline
# ---------------------------------------------------------------------------

def apply_abnt_formatting(
    input_docx: str | Path,
    output_docx: Optional[str | Path] = None,
    profile: str = "nbr14724",
    font_name: str = "Arial",
    small_size: int = 10,
    indent_cm: float = 1.25,
    normalize_citations: bool = False,
    fix_references: bool = False,
    page_numbers: bool = False,
    heading_numbering: bool = False,
    page_break_h1: bool = False,
    insert_toc: bool = False,
    dry_run: bool = False,
) -> Dict[str, Any]:
    if profile not in PROFILE_CONFIGS:
        raise ValueError(f"Perfil inválido: {profile}")

    src_path = Path(input_docx)
    if not src_path.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {src_path}")

    if output_docx is None:
        out_path = src_path.with_name(f"{src_path.stem}-ABNT.docx")
    else:
        out_path = Path(output_docx)

    cfg = PROFILE_CONFIGS[profile]
    body_line = cfg["body_line_spacing"]
    abstract_line = cfg["abstract_line_spacing"]
    small_half_pts = FONT_11PT if small_size == 11 else FONT_10PT
    indent_twips = cm_to_twips(indent_cm)

    report: Dict[str, Any] = {
        "input_docx": str(src_path),
        "output_docx": None if dry_run else str(out_path),
        "dry_run": dry_run,
        "perfil": profile,
        "fonte": font_name,
        "tamanho_menor_pt": small_size,
        "recuo_corpo_cm": indent_cm,
        "espacamento_corpo": body_line,
        "transformacoes": {
            "secoes_a4_configuradas": 0,
            "paragrafos_formatados": {},
            "espacadores_referencias_removidos": 0,
            "notas_rodape_formatadas": 0,
            "citacoes_normalizadas": {},
            "paginacao": {},
            "sumario_inserido": False,
        },
        "validacao": {},
    }

    with DocxPackage(src_path) as pkg:
        doc_root, doc_meta = pkg.get_xml("word/document.xml")
        body = doc_root.find(f"{W}body")
        if body is None:
            raise ValueError("word/document.xml não contém <w:body>")

        # 1. Configure Styles & docDefaults
        _configure_styles(
            pkg,
            font_name=font_name,
            small_half_pts=small_half_pts,
            body_line_spacing=body_line,
            heading_numbering=heading_numbering,
        )
        styles_root, _ = pkg.get_xml("word/styles.xml")

        # 2. Configure A4 & ABNT margins on all existing sections
        sect_count = 0
        for sp in body.iter(f"{W}sectPr"):
            configure_a4_sectpr(sp, preserve_landscape=True)
            sect_count += 1
        report["transformacoes"]["secoes_a4_configuradas"] = sect_count

        # 3. Classify document paragraphs
        analysis = classify_document(doc_root, styles_root=styles_root, profile=profile)
        resumo_set = {cp.para_index for cp in analysis.resumo_paragraphs + analysis.abstract_paragraphs}
        role_counts: Dict[str, int] = {}
        heading_counters = [0, 0, 0, 0, 0]
        spacers_to_remove: List[ET.Element] = []

        # Track whether previous body element has a nextPage section break (for page_break_h1 suppression)
        prev_body_has_sectpr = False
        prev_b_idx = -1

        for cp in analysis.paragraphs:
            p = cp.element
            role = cp.role
            role_counts[role] = role_counts.get(role, 0) + 1
            ppr = ensure_ppr(p)

            if role == "equation_or_media":
                # Keep math & drawings untouched; ensure no 1.25cm body indent
                _set_ppr_ind(ppr, left=0, first_line=0)
                if p.find(f".//{W}drawing") is not None and ppr.find(f"{W}jc") is None:
                    _set_ppr_jc(ppr, "center")
                continue

            if role == "table_cell":
                # Never apply 1.25cm body indent; clean 1.0 spacing, font, and black color
                _set_ppr_spacing(ppr, line=LINE_10, before=0, after=0)
                _set_ppr_ind(ppr, left=0, first_line=0)
                _format_runs_in_paragraph(p, font_name, small_half_pts, BLACK)
                continue

            if role == "ficha_catalografica":
                _set_ppr_ind(ppr, left=0, first_line=0)
                _format_runs_in_paragraph(p, font_name, small_half_pts, BLACK)
                continue

            if role == "list_item":
                # Preserve <w:numPr> and existing list left/hanging indents; never apply 1.25cm first-line
                ind = ppr.find(f"{W}ind")
                if ind is not None:
                    ind.attrib.pop(f"{W}firstLine", None)
                else:
                    _set_ppr_ind(ppr, left=360, first_line=None, hanging=360)
                _set_ppr_spacing(ppr, line=body_line, before=0, after=0)
                _set_ppr_jc(ppr, "both")
                _format_runs_in_paragraph(p, font_name, FONT_12PT, BLACK)
                continue

            if role == "pretextual_cover":
                _set_ppr_spacing(ppr, line=LINE_15, before=0, after=0)
                _set_ppr_ind(ppr, left=0, first_line=0)
                _set_ppr_jc(ppr, "center")
                _format_runs_in_paragraph(p, font_name, FONT_12PT, BLACK)

            elif role == "pretextual_natureza":
                _set_ppr_spacing(ppr, line=LINE_10, before=0, after=0)
                _set_ppr_ind(ppr, left=INDENT_NATUREZA_CM, first_line=0)
                _set_ppr_jc(ppr, "both")
                _format_runs_in_paragraph(p, font_name, FONT_12PT, BLACK)

            elif role == "pretextual_heading":
                _set_ppr_spacing(ppr, line=body_line, before=0, after=240)
                _set_ppr_ind(ppr, left=0, first_line=0)
                _set_ppr_jc(ppr, "center")
                set_child_ordered(ppr, ET.Element(f"{W}keepNext"), PPR_ORDER)
                _set_ppr_outline_lvl(ppr, 9)
                _format_runs_in_paragraph(p, font_name, FONT_12PT, BLACK, force_bold=True)

            elif role == "posttextual_heading":
                _set_ppr_spacing(ppr, line=body_line, before=0, after=240)
                _set_ppr_ind(ppr, left=0, first_line=0)
                _set_ppr_jc(ppr, "center")
                set_child_ordered(ppr, ET.Element(f"{W}keepNext"), PPR_ORDER)
                _set_ppr_outline_lvl(ppr, 0)
                _format_runs_in_paragraph(p, font_name, FONT_12PT, BLACK, force_bold=True)

            elif role.startswith("heading_") and cp.heading_level:
                lvl = cp.heading_level
                _set_ppr_style(ppr, f"Heading{lvl}")
                _set_ppr_spacing(ppr, line=body_line, before=240, after=240)
                _set_ppr_ind(ppr, left=0, first_line=0)
                _set_ppr_jc(ppr, "left")
                set_child_ordered(ppr, ET.Element(f"{W}keepNext"), PPR_ORDER)
                _set_ppr_outline_lvl(ppr, lvl - 1)

                if heading_numbering:
                    # Unlink <w:numPr> to prevent double numbering (1 1 INTRODUÇÃO)
                    remove_children(ppr, f"{W}numPr")
                    heading_counters[lvl - 1] += 1
                    for j in range(lvl, 5):
                        heading_counters[j] = 0
                    for j in range(0, lvl - 1):
                        if heading_counters[j] == 0:
                            heading_counters[j] = 1
                    prefix = ".".join(str(heading_counters[j]) for j in range(lvl))

                    coalesce_runs(p)
                    view = iter_logical_text_spans(p)
                    m_old = _ARABIC_PREFIX_RE.match(view.text)
                    if m_old:
                        replace_logical_span(p, [(0, m_old.end(), f"{prefix} ")])
                    elif view.text.strip():
                        replace_logical_span(p, [(0, 0, f"{prefix} ")])

                if page_break_h1 and lvl == 1:
                    # Suppress pageBreakBefore if immediately preceded by a nextPage section break
                    is_after_sect = (
                        prev_body_has_sectpr
                        or (page_numbers and cp.body_child_index == analysis.first_textual_body_idx and cp.body_child_index > 0)
                    )
                    if is_after_sect:
                        remove_children(ppr, f"{W}pageBreakBefore")
                    else:
                        set_child_ordered(ppr, ET.Element(f"{W}pageBreakBefore"), PPR_ORDER)

                _format_runs_in_paragraph(
                    p,
                    font_name,
                    FONT_12PT,
                    BLACK,
                    force_bold=(True if lvl in (1, 2, 3) else None),
                )

            elif role == "long_quote":
                _strip_outer_quotes_in_long_quote(p)
                _set_ppr_style(ppr, "CitacaoLonga")
                _set_ppr_spacing(ppr, line=LINE_10, before=120, after=120)
                _set_ppr_ind(ppr, left=INDENT_4_CM, first_line=0)
                _set_ppr_jc(ppr, "both")
                _format_runs_in_paragraph(p, font_name, small_half_pts, BLACK)

            elif role == "caption":
                _set_ppr_style(ppr, "LegendaABNT")
                _set_ppr_spacing(ppr, line=LINE_10, before=0, after=60)
                _set_ppr_ind(ppr, left=0, first_line=0)
                _set_ppr_jc(ppr, "left")
                set_child_ordered(ppr, ET.Element(f"{W}keepNext"), PPR_ORDER)
                _format_runs_in_paragraph(p, font_name, small_half_pts, BLACK)

            elif role == "source_note":
                _set_ppr_style(ppr, "LegendaABNT")
                _set_ppr_spacing(ppr, line=LINE_10, before=0, after=120)
                _set_ppr_ind(ppr, left=0, first_line=0)
                _set_ppr_jc(ppr, "left")
                _format_runs_in_paragraph(p, font_name, small_half_pts, BLACK)

            elif role == "reference_entry":
                if cp.is_empty:
                    if not cp.protected_empty:
                        spacers_to_remove.append(p)
                    continue
                _set_ppr_style(ppr, "ReferenciaABNT")
                _set_ppr_spacing(ppr, line=LINE_10, before=0, after=240)
                _set_ppr_ind(ppr, left=0, first_line=0)
                _set_ppr_jc(ppr, "left")
                if fix_references:
                    coalesce_runs(p)
                    view = iter_logical_text_spans(p)
                    t_str = view.text.rstrip()
                    if t_str and t_str[-1] not in ".?!>":
                        replace_logical_span(p, [(len(t_str), len(view.text), ".")])
                _format_runs_in_paragraph(p, font_name, FONT_12PT, BLACK)

            elif role == "toc_entry":
                _set_ppr_spacing(ppr, line=body_line, before=0, after=0)
                _format_runs_in_paragraph(p, font_name, FONT_12PT, BLACK)

            else:
                # body
                _set_ppr_style(ppr, "Normal")
                if cp.para_index in resumo_set:
                    _set_ppr_spacing(ppr, line=abstract_line, before=0, after=0)
                    _set_ppr_ind(ppr, left=0, first_line=0)
                    _set_ppr_jc(ppr, "both")
                elif cp.is_empty:
                    _set_ppr_spacing(ppr, line=body_line, before=0, after=0)
                    _set_ppr_ind(ppr, left=0, first_line=0)
                else:
                    _set_ppr_spacing(ppr, line=body_line, before=0, after=0)
                    _set_ppr_ind(ppr, left=0, first_line=indent_twips)
                    _set_ppr_jc(ppr, "both")
                _format_runs_in_paragraph(p, font_name, FONT_12PT, BLACK)

            if cp.body_child_index != prev_b_idx:
                prev_body_has_sectpr = paragraph_has_sect_pr(p)
                prev_b_idx = cp.body_child_index

        # Safely remove unprotected empty spacers in REFERÊNCIAS
        for sp_p in spacers_to_remove:
            if sp_p in list(body):
                body.remove(sp_p)
        report["transformacoes"]["paragrafos_formatados"] = role_counts
        report["transformacoes"]["espacadores_referencias_removidos"] = len(spacers_to_remove)

        # 4. Format footnotes (word/footnotes.xml)
        if pkg.part_exists("word/footnotes.xml"):
            fn_root, fn_meta = pkg.get_xml("word/footnotes.xml")
            fn_count = 0
            for fn in fn_root.findall(f"{W}footnote"):
                if fn.get(f"{W}type") in ("separator", "continuationSeparator"):
                    continue
                for fp in fn.findall(f"{W}p"):
                    fppr = ensure_ppr(fp)
                    _set_ppr_spacing(fppr, line=LINE_10, before=0, after=0)
                    ind = fppr.find(f"{W}ind")
                    if ind is None or (ind.get(f"{W}hanging") is None and ind.get(f"{W}left") is None):
                        _set_ppr_ind(fppr, left=360, first_line=None, hanging=360)
                    _set_ppr_jc(fppr, "both")
                    _format_runs_in_paragraph(fp, font_name, small_half_pts, BLACK)
                    fn_count += 1
            pkg.set_xml("word/footnotes.xml", fn_root, fn_meta)
            report["transformacoes"]["notas_rodape_formatadas"] = fn_count

        pkg.set_xml("word/document.xml", doc_root, doc_meta)

        # 5. Normalize citations if requested (safe across proofErr, never mutating ADDIN)
        if normalize_citations:
            cit_sum = normalize_citations_in_package(pkg)
            report["transformacoes"]["citacoes_normalizadas"] = cit_sum

        # 6. Insert / update TOC if requested
        if insert_toc:
            doc_root, doc_meta = pkg.get_xml("word/document.xml")
            toc_ok = _insert_or_replace_toc(
                pkg, doc_root, font_name=font_name, line_spacing=body_line, profile=profile
            )
            if toc_ok:
                pkg.set_xml("word/document.xml", doc_root, doc_meta)
            report["transformacoes"]["sumario_inserido"] = toc_ok

        # 7. Pagination & 3-part sections if requested
        if page_numbers:
            doc_root, doc_meta = pkg.get_xml("word/document.xml")
            styles_root = pkg.get_xml("word/styles.xml")[0]
            # Re-classify after spacer deletion / TOC insertion so indices are exact
            analysis_pg = classify_document(doc_root, styles_root=styles_root, profile=profile)
            pg_sum = _apply_pagination(pkg, doc_root, analysis_pg, profile=profile, font_name=font_name)
            pkg.set_xml("word/document.xml", doc_root, doc_meta)
            report["transformacoes"]["paginacao"] = pg_sum

        if dry_run:
            report["validacao"] = {"valid": True, "dry_run": True}
            return report

        # 8. Write to temporary path and validate before committing to output_docx
        out_path.parent.mkdir(parents=True, exist_ok=True)
        tmp_fd, tmp_out_name = tempfile.mkstemp(prefix=".abnt_val_", suffix=".docx", dir=str(out_path.parent))
        os.close(tmp_fd)
        try:
            pkg.save(tmp_out_name)
            val_res = validate_docx_file(
                tmp_out_name,
                original_path=src_path,
                allow_structural_additions=bool(page_numbers or insert_toc),
            )
            report["validacao"] = val_res
            if not val_res["valid"]:
                raise RuntimeError(
                    "Validação OOXML falhou antes da gravação final: " + "; ".join(val_res["errors"])
                )
            os.replace(tmp_out_name, out_path)
        except Exception:
            if os.path.exists(tmp_out_name):
                os.unlink(tmp_out_name)
            raise

    return report


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_docx", help="Arquivo .docx de entrada")
    parser.add_argument("-o", "--output", help="Caminho do .docx de saída (padrão: <nome>-ABNT.docx)")
    parser.add_argument("--profile", choices=list(VALID_PROFILES), default="nbr14724")
    parser.add_argument("--font", default="Arial", help="Família tipográfica (ex.: Arial ou Times New Roman)")
    parser.add_argument("--small-size", type=int, choices=[10, 11], default=10, help="Tamanho menor uniforme (10 ou 11 pt)")
    parser.add_argument("--indent-cm", type=float, default=1.25, help="Recuo da primeira linha do corpo em cm (padrão: 1.25)")
    parser.add_argument("--normalize-citations", action="store_true", help="Converter chamadas (SILVA, 2020) para (Silva, 2020)")
    parser.add_argument("--fix-references", action="store_true", help="Formatar e padronizar entradas de REFERÊNCIAS")
    parser.add_argument("--page-numbers", action="store_true", help="Aplicar paginação e quebras de seção ABNT com campo PAGE")
    parser.add_argument("--heading-numbering", action="store_true", help="Aplicar numeração progressiva arábica nos títulos e desvincular numPr")
    parser.add_argument("--page-break-h1", action="store_true", help="Inserir quebra de página antes de seções primárias (H1)")
    parser.add_argument("--insert-toc", action="store_true", help="Inserir campo TOC no Sumário ou marcador [[TOC]]")
    parser.add_argument("--report", help="Salvar relatório JSON detalhado no caminho informado")
    parser.add_argument("--dry-run", action="store_true", help="Simular classificação e plano sem criar ou alterar arquivos .docx")
    args = parser.parse_args(argv)

    report = apply_abnt_formatting(
        input_docx=args.input_docx,
        output_docx=args.output,
        profile=args.profile,
        font_name=args.font,
        small_size=args.small_size,
        indent_cm=args.indent_cm,
        normalize_citations=args.normalize_citations,
        fix_references=args.fix_references,
        page_numbers=args.page_numbers,
        heading_numbering=args.heading_numbering,
        page_break_h1=args.page_break_h1,
        insert_toc=args.insert_toc,
        dry_run=args.dry_run,
    )

    if args.report:
        Path(args.report).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
