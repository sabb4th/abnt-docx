"""Comprehensive self-contained black-box acceptance & regression test suite for abnt-docx.

Uses Python 3.10+ stdlib unittest only and programmatic OOXML fixtures inside
tempfile.TemporaryDirectory(). Exercises CLI and module entrypoints across all 6 scenarios.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
import zlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.etree import ElementTree as ET
from zipfile import ZipFile

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ooxml_lib import (  # noqa: E402
    A4_HEIGHT_TWIPS,
    A4_LANDSCAPE_HEIGHT_TWIPS,
    A4_LANDSCAPE_WIDTH_TWIPS,
    A4_WIDTH_TWIPS,
    A_NS,
    BLACK,
    CM_2_TWIPS,
    CM_3_TWIPS,
    CT_DOCUMENT,
    CT_FOOTNOTES,
    CT_NS,
    CT_NUMBERING,
    CT_SETTINGS,
    CT_STYLES,
    FONT_10PT,
    FONT_12PT,
    INDENT_125_CM,
    INDENT_4_CM,
    LINE_10,
    LINE_15,
    M,
    M_NS,
    MC,
    MC_NS,
    PIC_NS,
    PKG_REL_NS,
    PPR_ORDER,
    R,
    R_NS,
    REL_TYPE_FOOTNOTES,
    REL_TYPE_NUMBERING,
    REL_TYPE_OFFICE_DOC,
    REL_TYPE_SETTINGS,
    REL_TYPE_STYLES,
    RPR_ORDER,
    SECTPR_ORDER,
    STYLE_ORDER,
    W,
    W14_NS,
    W15_NS,
    W16SE_NS,
    W_NS,
    WP14_NS,
    WP_NS,
    XML,
    DocxPackage,
    XmlPartMeta,
    capture_xml_meta,
    paragraph_full_text,
    set_child_ordered,
)

REL_TYPE_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def _make_valid_1x1_png() -> bytes:
    """Return minimal valid 1x1 RGB PNG bytes using stdlib zlib/struct."""
    def chunk(ctype: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(ctype + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + ctype + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    raw_scanline = b"\x00\xff\x00\x00"  # filter=0, red pixel
    idat = zlib.compress(raw_scanline)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")


def _run_cli(script_name: str, args: Sequence[str], check: bool = True) -> subprocess.CompletedProcess[str]:
    cmd = [sys.executable, str(SCRIPTS_DIR / script_name), *args]
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
    if check and proc.returncode != 0:
        raise AssertionError(
            f"CLI {script_name} failed (rc={proc.returncode}):\n"
            f"CMD: {cmd}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _make_p(
    text: str = "",
    *,
    style_id: Optional[str] = None,
    font_name: Optional[str] = None,
    size_half_pts: Optional[int] = None,
    color_hex: Optional[str] = None,
    bold: bool = False,
    italic: bool = False,
    line: Optional[int] = None,
    before: Optional[int] = None,
    after: Optional[int] = None,
    left_indent: Optional[int] = None,
    first_line: Optional[int] = None,
    hanging: Optional[int] = None,
    jc: Optional[str] = None,
    page_break_before: bool = False,
    trailing_page_break: bool = False,
    num_id: Optional[int] = None,
    ilvl: int = 0,
    outline_lvl: Optional[int] = None,
) -> ET.Element:
    p = ET.Element(f"{W}p")
    ppr = ET.SubElement(p, f"{W}pPr")
    if style_id:
        set_child_ordered(ppr, ET.Element(f"{W}pStyle", {f"{W}val": style_id}), PPR_ORDER)
    if page_break_before:
        set_child_ordered(ppr, ET.Element(f"{W}pageBreakBefore"), PPR_ORDER)
    if num_id is not None:
        np = ET.Element(f"{W}numPr")
        ET.SubElement(np, f"{W}ilvl", {f"{W}val": str(ilvl)})
        ET.SubElement(np, f"{W}numId", {f"{W}val": str(num_id)})
        set_child_ordered(ppr, np, PPR_ORDER)
    if any(v is not None for v in (line, before, after)):
        sp_attr = {f"{W}lineRule": "auto"}
        if before is not None:
            sp_attr[f"{W}before"] = str(before)
        if after is not None:
            sp_attr[f"{W}after"] = str(after)
        if line is not None:
            sp_attr[f"{W}line"] = str(line)
        set_child_ordered(ppr, ET.Element(f"{W}spacing", sp_attr), PPR_ORDER)
    if any(v is not None for v in (left_indent, first_line, hanging)):
        ind_attr: Dict[str, str] = {}
        if left_indent is not None:
            ind_attr[f"{W}left"] = str(left_indent)
        if hanging is not None:
            ind_attr[f"{W}hanging"] = str(hanging)
        elif first_line is not None:
            ind_attr[f"{W}firstLine"] = str(first_line)
        set_child_ordered(ppr, ET.Element(f"{W}ind", ind_attr), PPR_ORDER)
    if jc is not None:
        set_child_ordered(ppr, ET.Element(f"{W}jc", {f"{W}val": jc}), PPR_ORDER)
    if outline_lvl is not None:
        set_child_ordered(ppr, ET.Element(f"{W}outlineLvl", {f"{W}val": str(outline_lvl)}), PPR_ORDER)

    if text:
        r = ET.SubElement(p, f"{W}r")
        rpr = ET.SubElement(r, f"{W}rPr")
        if font_name:
            set_child_ordered(
                rpr,
                ET.Element(
                    f"{W}rFonts",
                    {
                        f"{W}ascii": font_name,
                        f"{W}hAnsi": font_name,
                        f"{W}cs": font_name,
                        f"{W}eastAsia": font_name,
                    },
                ),
                RPR_ORDER,
            )
        if bold:
            set_child_ordered(rpr, ET.Element(f"{W}b"), RPR_ORDER)
        if italic:
            set_child_ordered(rpr, ET.Element(f"{W}i"), RPR_ORDER)
        if color_hex:
            set_child_ordered(rpr, ET.Element(f"{W}color", {f"{W}val": color_hex}), RPR_ORDER)
        if size_half_pts is not None:
            set_child_ordered(rpr, ET.Element(f"{W}sz", {f"{W}val": str(size_half_pts)}), RPR_ORDER)
            set_child_ordered(rpr, ET.Element(f"{W}szCs", {f"{W}val": str(size_half_pts)}), RPR_ORDER)
        if len(rpr) == 0:
            r.remove(rpr)
        t = ET.SubElement(r, f"{W}t")
        t.text = text
        if text.startswith((" ", "\t")) or text.endswith((" ", "\t")):
            t.set(f"{XML}space", "preserve")

    if trailing_page_break:
        r_br = ET.SubElement(p, f"{W}r")
        ET.SubElement(r_br, f"{W}br", {f"{W}type": "page"})

    return p


def _make_letter_sectpr(*, landscape: bool = False) -> ET.Element:
    sp = ET.Element(f"{W}sectPr")
    if landscape:
        set_child_ordered(
            sp,
            ET.Element(f"{W}pgSz", {f"{W}w": str(A4_LANDSCAPE_WIDTH_TWIPS), f"{W}h": str(A4_LANDSCAPE_HEIGHT_TWIPS), f"{W}orient": "landscape"}),
            SECTPR_ORDER,
        )
    else:
        set_child_ordered(sp, ET.Element(f"{W}pgSz", {f"{W}w": "12240", f"{W}h": "15840"}), SECTPR_ORDER)
    set_child_ordered(
        sp,
        ET.Element(
            f"{W}pgMar",
            {
                f"{W}top": "1440",
                f"{W}right": "1440",
                f"{W}bottom": "1440",
                f"{W}left": "1440",
                f"{W}header": "720",
                f"{W}footer": "720",
                f"{W}gutter": "0",
            },
        ),
        SECTPR_ORDER,
    )
    return sp


def _make_drawing_paragraph(embed_rid: str) -> ET.Element:
    p = ET.Element(f"{W}p")
    r = ET.SubElement(p, f"{W}r")
    drawing = ET.SubElement(r, f"{W}drawing")
    inline = ET.SubElement(drawing, f"{{{WP_NS}}}inline", {"distT": "0", "distB": "0", "distL": "0", "distR": "0"})
    ET.SubElement(inline, f"{{{WP_NS}}}extent", {"cx": "952500", "cy": "952500"})
    ET.SubElement(inline, f"{{{WP_NS}}}docPr", {"id": "1", "name": "Img1"})
    graphic = ET.SubElement(inline, f"{{{A_NS}}}graphic")
    gd = ET.SubElement(graphic, f"{{{A_NS}}}graphicData", {"uri": PIC_NS})
    pic = ET.SubElement(gd, f"{{{PIC_NS}}}pic")
    nv = ET.SubElement(pic, f"{{{PIC_NS}}}nvPicPr")
    ET.SubElement(nv, f"{{{PIC_NS}}}cNvPr", {"id": "1", "name": "img1.png"})
    ET.SubElement(nv, f"{{{PIC_NS}}}cNvPicPr")
    blip_fill = ET.SubElement(pic, f"{{{PIC_NS}}}blipFill")
    ET.SubElement(blip_fill, f"{{{A_NS}}}blip", {f"{R}embed": embed_rid})
    stretch = ET.SubElement(blip_fill, f"{{{A_NS}}}stretch")
    ET.SubElement(stretch, f"{{{A_NS}}}fillRect")
    sp_pr = ET.SubElement(pic, f"{{{PIC_NS}}}spPr")
    ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", {"prst": "rect"})
    return p


def _make_math_paragraph() -> ET.Element:
    p = ET.Element(f"{W}p")
    ppr = ET.SubElement(p, f"{W}pPr")
    set_child_ordered(ppr, ET.Element(f"{W}jc", {f"{W}val": "center"}), PPR_ORDER)
    omp = ET.SubElement(p, f"{{{M_NS}}}oMathPara")
    om = ET.SubElement(omp, f"{{{M_NS}}}oMath")
    mr = ET.SubElement(om, f"{{{M_NS}}}r")
    mt = ET.SubElement(mr, f"{{{M_NS}}}t")
    mt.text = "E = mc^2"
    return p


def _make_table_element(headers: List[str], rows: List[List[str]]) -> ET.Element:
    tbl = ET.Element(f"{W}tbl")
    tbl_pr = ET.SubElement(tbl, f"{W}tblPr")
    ET.SubElement(tbl_pr, f"{W}tblW", {f"{W}w": "9000", f"{W}type": "dxa"})
    grid = ET.SubElement(tbl, f"{W}tblGrid")
    col_w = 9000 // max(1, len(headers))
    for _ in headers:
        ET.SubElement(grid, f"{W}gridCol", {f"{W}w": str(col_w)})
    for row_vals in [headers, *rows]:
        tr = ET.SubElement(tbl, f"{W}tr")
        for cell in row_vals:
            tc = ET.SubElement(tr, f"{W}tc")
            tc_pr = ET.SubElement(tc, f"{W}tcPr")
            ET.SubElement(tc_pr, f"{W}tcW", {f"{W}w": str(col_w), f"{W}type": "dxa"})
            tc.append(_make_p(cell, font_name="Calibri", size_half_pts=22, color_hex="333333", line=240, first_line=709))
    return tbl


def _build_synthetic_docx(
    out_path: Path,
    body_elements: Sequence[ET.Element],
    *,
    final_sectpr: Optional[ET.Element] = None,
    include_media_png: bool = False,
    footnotes: Optional[List[Tuple[int, str]]] = None,
    hyperlink_url: Optional[str] = None,
    extra_doc_prefixes: Optional[Dict[str, str]] = None,
    mc_ignorable: Optional[str] = None,
    unformatted_defaults: bool = True,
    blue_heading_styles: bool = True,
) -> None:
    """Assemble a clean, schema-valid synthetic OOXML .docx package."""
    with DocxPackage() as pkg:
        # [Content_Types].xml
        ct_root = ET.Element(f"{{{CT_NS}}}Types")
        ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": "rels", "ContentType": "application/vnd.openxmlformats-package.relationships+xml"})
        ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": "xml", "ContentType": "application/xml"})
        if include_media_png:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": "png", "ContentType": "image/png"})
        ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/document.xml", "ContentType": CT_DOCUMENT})
        ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/styles.xml", "ContentType": CT_STYLES})
        ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/settings.xml", "ContentType": CT_SETTINGS})
        ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/numbering.xml", "ContentType": CT_NUMBERING})
        if footnotes:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": "/word/footnotes.xml", "ContentType": CT_FOOTNOTES})
        pkg.set_xml("[Content_Types].xml", ct_root, XmlPartMeta(default_ns=CT_NS, standalone="yes"))

        # _rels/.rels
        pkg_rels = ET.Element(f"{{{PKG_REL_NS}}}Relationships")
        ET.SubElement(pkg_rels, f"{{{PKG_REL_NS}}}Relationship", {"Id": "rId1", "Type": REL_TYPE_OFFICE_DOC, "Target": "word/document.xml"})
        pkg.set_xml("_rels/.rels", pkg_rels, XmlPartMeta(default_ns=PKG_REL_NS, standalone="yes"))

        # word/_rels/document.xml.rels
        doc_rels = ET.Element(f"{{{PKG_REL_NS}}}Relationships")
        ET.SubElement(doc_rels, f"{{{PKG_REL_NS}}}Relationship", {"Id": "rIdStyles", "Type": REL_TYPE_STYLES, "Target": "styles.xml"})
        ET.SubElement(doc_rels, f"{{{PKG_REL_NS}}}Relationship", {"Id": "rIdSettings", "Type": REL_TYPE_SETTINGS, "Target": "settings.xml"})
        ET.SubElement(doc_rels, f"{{{PKG_REL_NS}}}Relationship", {"Id": "rIdNumbering", "Type": REL_TYPE_NUMBERING, "Target": "numbering.xml"})
        if footnotes:
            ET.SubElement(doc_rels, f"{{{PKG_REL_NS}}}Relationship", {"Id": "rIdFootnotes", "Type": REL_TYPE_FOOTNOTES, "Target": "footnotes.xml"})
        if include_media_png:
            ET.SubElement(doc_rels, f"{{{PKG_REL_NS}}}Relationship", {"Id": "rIdImg1", "Type": REL_TYPE_IMAGE, "Target": "media/img1.png"})
            pkg.write_bytes("word/media/img1.png", _make_valid_1x1_png())
        if hyperlink_url:
            ET.SubElement(
                doc_rels,
                f"{{{PKG_REL_NS}}}Relationship",
                {"Id": "rIdLink1", "Type": REL_TYPE_HYPERLINK, "Target": hyperlink_url, "TargetMode": "External"},
            )
        pkg.set_xml("word/_rels/document.xml.rels", doc_rels, XmlPartMeta(default_ns=PKG_REL_NS, standalone="yes"))

        # word/settings.xml
        settings_root = ET.Element(f"{W}settings")
        pkg.set_xml("word/settings.xml", settings_root, XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes"))

        # word/numbering.xml (numId=1 bullet, numId=2 alinea)
        num_root = ET.Element(f"{W}numbering")
        ab1 = ET.SubElement(num_root, f"{W}abstractNum", {f"{W}abstractNumId": "1"})
        lvl1 = ET.SubElement(ab1, f"{W}lvl", {f"{W}ilvl": "0"})
        ET.SubElement(lvl1, f"{W}start", {f"{W}val": "1"})
        ET.SubElement(lvl1, f"{W}numFmt", {f"{W}val": "lowerLetter"})
        ET.SubElement(lvl1, f"{W}lvlText", {f"{W}val": "%1)"})
        ppr_n1 = ET.SubElement(lvl1, f"{W}pPr")
        ET.SubElement(ppr_n1, f"{W}ind", {f"{W}left": "720", f"{W}hanging": "360"})
        n1 = ET.SubElement(num_root, f"{W}num", {f"{W}numId": "1"})
        ET.SubElement(n1, f"{W}abstractNumId", {f"{W}val": "1"})

        ab2 = ET.SubElement(num_root, f"{W}abstractNum", {f"{W}abstractNumId": "2"})
        lvl2 = ET.SubElement(ab2, f"{W}lvl", {f"{W}ilvl": "0"})
        ET.SubElement(lvl2, f"{W}start", {f"{W}val": "1"})
        ET.SubElement(lvl2, f"{W}numFmt", {f"{W}val": "decimal"})
        ET.SubElement(lvl2, f"{W}lvlText", {f"{W}val": "%1"})
        n2 = ET.SubElement(num_root, f"{W}num", {f"{W}numId": "2"})
        ET.SubElement(n2, f"{W}abstractNumId", {f"{W}val": "2"})
        pkg.set_xml("word/numbering.xml", num_root, XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes"))

        # word/styles.xml
        styles_root = ET.Element(f"{W}styles")
        dd = ET.SubElement(styles_root, f"{W}docDefaults")
        rpr_def = ET.SubElement(dd, f"{W}rPrDefault")
        rpr_d = ET.SubElement(rpr_def, f"{W}rPr")
        if unformatted_defaults:
            set_child_ordered(
                rpr_d,
                ET.Element(
                    f"{W}rFonts",
                    {
                        f"{W}ascii": "Calibri",
                        f"{W}asciiTheme": "minorHAnsi",
                        f"{W}hAnsiTheme": "minorHAnsi",
                        f"{W}cstheme": "minorBidi",
                    },
                ),
                RPR_ORDER,
            )
            set_child_ordered(rpr_d, ET.Element(f"{W}sz", {f"{W}val": "22"}), RPR_ORDER)
            set_child_ordered(rpr_d, ET.Element(f"{W}szCs", {f"{W}val": "22"}), RPR_ORDER)
        ppr_def = ET.SubElement(dd, f"{W}pPrDefault")
        ppr_d = ET.SubElement(ppr_def, f"{W}pPr")
        if unformatted_defaults:
            set_child_ordered(
                ppr_d,
                ET.Element(f"{W}spacing", {f"{W}after": "160", f"{W}line": "259", f"{W}lineRule": "auto"}),
                PPR_ORDER,
            )

        st_norm = ET.SubElement(styles_root, f"{W}style", {f"{W}type": "paragraph", f"{W}styleId": "Normal", f"{W}default": "1"})
        set_child_ordered(st_norm, ET.Element(f"{W}name", {f"{W}val": "Normal"}), STYLE_ORDER)

        for lvl in (1, 2):
            st_h = ET.SubElement(styles_root, f"{W}style", {f"{W}type": "paragraph", f"{W}styleId": f"Heading{lvl}"})
            set_child_ordered(st_h, ET.Element(f"{W}name", {f"{W}val": f"heading {lvl}"}), STYLE_ORDER)
            set_child_ordered(st_h, ET.Element(f"{W}basedOn", {f"{W}val": "Normal"}), STYLE_ORDER)
            ppr_h = ET.SubElement(st_h, f"{W}pPr")
            set_child_ordered(ppr_h, ET.Element(f"{W}outlineLvl", {f"{W}val": str(lvl - 1)}), PPR_ORDER)
            if blue_heading_styles:
                rpr_h = ET.SubElement(st_h, f"{W}rPr")
                set_child_ordered(rpr_h, ET.Element(f"{W}color", {f"{W}val": "2F5496"}), RPR_ORDER)
                set_child_ordered(rpr_h, ET.Element(f"{W}sz", {f"{W}val": "32" if lvl == 1 else "26"}), RPR_ORDER)
        pkg.set_xml("word/styles.xml", styles_root, XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes"))

        # word/footnotes.xml
        if footnotes:
            fn_root = ET.Element(f"{W}footnotes")
            fn_sep = ET.SubElement(fn_root, f"{W}footnote", {f"{W}type": "separator", f"{W}id": "-1"})
            ET.SubElement(ET.SubElement(ET.SubElement(fn_sep, f"{W}p"), f"{W}r"), f"{W}separator")
            fn_csep = ET.SubElement(fn_root, f"{W}footnote", {f"{W}type": "continuationSeparator", f"{W}id": "0"})
            ET.SubElement(ET.SubElement(ET.SubElement(fn_csep, f"{W}p"), f"{W}r"), f"{W}continuationSeparator")
            for fn_id, fn_txt in footnotes:
                fn_el = ET.SubElement(fn_root, f"{W}footnote", {f"{W}id": str(fn_id)})
                p_fn = ET.SubElement(fn_el, f"{W}p")
                r_ref = ET.SubElement(p_fn, f"{W}r")
                ET.SubElement(r_ref, f"{W}footnoteRef")
                r_t = ET.SubElement(p_fn, f"{W}r")
                t_el = ET.SubElement(r_t, f"{W}t", {f"{XML}space": "preserve"})
                t_el.text = f" {fn_txt}"
            pkg.set_xml("word/footnotes.xml", fn_root, XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes"))

        # word/document.xml
        prefixes = {
            "w": W_NS,
            "r": R_NS,
            "mc": MC_NS,
            "m": M_NS,
            "wp": WP_NS,
            "a": A_NS,
            "pic": PIC_NS,
            "w14": W14_NS,
            "w15": W15_NS,
            "w16se": W16SE_NS,
            "wp14": WP14_NS,
        }
        if extra_doc_prefixes:
            prefixes.update(extra_doc_prefixes)

        doc_root = ET.Element(f"{W}document")
        if mc_ignorable:
            doc_root.set(f"{MC}Ignorable", mc_ignorable)
        body = ET.SubElement(doc_root, f"{W}body")
        for el in body_elements:
            body.append(el)
        body.append(final_sectpr if final_sectpr is not None else _make_letter_sectpr())

        pkg.set_xml(
            "word/document.xml",
            doc_root,
            XmlPartMeta(prefix_to_uri=prefixes, ignorable=mc_ignorable, standalone="yes"),
        )
        pkg.save(out_path)


class TestAbntDocxAcceptance(unittest.TestCase):
    """End-to-end black-box acceptance & regression suite across 6 ABNT scenarios."""

    # ------------------------------------------------------------------
    # Scenario 1: Unformatted TCC/Monografia -> apply_abnt.py --profile nbr14724
    # ------------------------------------------------------------------
    def test_scenario_1_unformatted_tcc_nbr14724(self) -> None:
        with tempfile.TemporaryDirectory(prefix="abnt_s1_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "tcc_bruto.docx"
            out = tmp_dir / "tcc_abnt.docx"
            rep_path = tmp_dir / "relatorio.json"
            render_dir = tmp_dir / "render_out"

            # Paragraph with italicized scientific name + hyperlink + footnote
            p_sci = ET.Element(f"{W}p")
            ppr_sci = ET.SubElement(p_sci, f"{W}pPr")
            set_child_ordered(ppr_sci, ET.Element(f"{W}spacing", {f"{W}line": "240", f"{W}lineRule": "auto"}), PPR_ORDER)
            set_child_ordered(ppr_sci, ET.Element(f"{W}ind", {f"{W}left": "0", f"{W}firstLine": "0"}), PPR_ORDER)
            for txt, ital in [("O manejo de ", False), ("Apis mellifera", True), (" exige controle térmico", False)]:
                r = ET.SubElement(p_sci, f"{W}r")
                rpr = ET.SubElement(r, f"{W}rPr")
                set_child_ordered(rpr, ET.Element(f"{W}rFonts", {f"{W}ascii": "Calibri", f"{W}hAnsi": "Calibri"}), RPR_ORDER)
                if ital:
                    set_child_ordered(rpr, ET.Element(f"{W}i"), RPR_ORDER)
                set_child_ordered(rpr, ET.Element(f"{W}color", {f"{W}val": "2F5496"}), RPR_ORDER)
                set_child_ordered(rpr, ET.Element(f"{W}sz", {f"{W}val": "22"}), RPR_ORDER)
                t = ET.SubElement(r, f"{W}t", {f"{XML}space": "preserve"})
                t.text = txt
            # Footnote reference
            r_fn = ET.SubElement(p_sci, f"{W}r")
            rpr_fn = ET.SubElement(r_fn, f"{W}rPr")
            set_child_ordered(rpr_fn, ET.Element(f"{W}vertAlign", {f"{W}val": "superscript"}), RPR_ORDER)
            ET.SubElement(r_fn, f"{W}footnoteReference", {f"{W}id": "1"})
            # Hyperlink
            r_mid = ET.SubElement(p_sci, f"{W}r")
            ET.SubElement(r_mid, f"{W}t", {f"{XML}space": "preserve"}).text = " conforme dados em "
            hl = ET.SubElement(p_sci, f"{W}hyperlink", {f"{R}id": "rIdLink1"})
            r_hl = ET.SubElement(hl, f"{W}r")
            ET.SubElement(r_hl, f"{W}t").text = "portal oficial"
            r_end = ET.SubElement(p_sci, f"{W}r")
            ET.SubElement(r_end, f"{W}t").text = "."

            long_quote_txt = (
                '"A padronização documental assegura a rastreabilidade das fontes consultadas e permite que '
                "bancas examinadoras avaliem com precisão os procedimentos metodológicos adotados em pesquisas "
                "acadêmicas conduzidas em diferentes instituições nacionais e internacionais ao longo do tempo, "
                'garantindo integridade científica e clareza expositiva." (Silva, 2020, p. 42).'
            )

            # Unsafe spacer in REFERÊNCIAS (contains bookmarkStart + page break -> MUST NOT be deleted)
            p_unsafe_spacer = ET.Element(f"{W}p")
            ET.SubElement(p_unsafe_spacer, f"{W}bookmarkStart", {f"{W}id": "0", f"{W}name": "ref_anchor"})
            r_ubr = ET.SubElement(p_unsafe_spacer, f"{W}r")
            ET.SubElement(r_ubr, f"{W}br", {f"{W}type": "page"})
            ET.SubElement(p_unsafe_spacer, f"{W}bookmarkEnd", {f"{W}id": "0"})

            elems = [
                # Capa
                _make_p("UNIVERSIDADE EXEMPLO", font_name="Calibri", size_half_pts=22, color_hex="2F5496", line=240, jc="left"),
                _make_p("MARIA OLIVEIRA", font_name="Calibri", size_half_pts=22, line=240),
                _make_p("ESTUDO APLICADO DE APICULTURA", font_name="Calibri", size_half_pts=22, line=240, trailing_page_break=True),
                # Folha de Rosto
                _make_p("MARIA OLIVEIRA", font_name="Calibri", size_half_pts=22, line=240),
                _make_p("Trabalho de Conclusão de Curso apresentado ao curso de Agronomia como requisito parcial para obtenção do título de bacharel.", font_name="Calibri", size_half_pts=22, line=240),
                _make_p("São Paulo\n2025", font_name="Calibri", size_half_pts=22, line=240, trailing_page_break=True),
                # Textual
                _make_p("1 Introdução", style_id="Heading1", font_name="Calibri", size_half_pts=32, color_hex="2F5496", bold=True, line=240),
                p_sci,
                _make_p(long_quote_txt, font_name="Calibri", size_half_pts=22, line=240, first_line=0, jc="left"),
                # List / alíneas with w:numPr
                _make_p("coleta de amostras em campo;", font_name="Calibri", size_half_pts=22, line=240, num_id=1, left_indent=720, hanging=360, first_line=709),
                _make_p("análise laboratorial controlada.", font_name="Calibri", size_half_pts=22, line=240, num_id=1, left_indent=720, hanging=360),
                # Caption + Table + Source note
                _make_p("Tabela 1 – Parâmetros observados nas colmeias", font_name="Calibri", size_half_pts=22, line=240),
                _make_table_element(["Colmeia", "Temperatura (°C)"], [["A1", "34,5"], ["A2", "35,0"]]),
                _make_p("Fonte: Elaboração própria (2025).", font_name="Calibri", size_half_pts=22, line=240),
                # Media + Equation
                _make_drawing_paragraph("rIdImg1"),
                _make_math_paragraph(),
                # References with safe empty spacers + unsafe spacer + post-REFERÊNCIAS APÊNDICE A
                _make_p("REFERÊNCIAS", style_id="Heading1", font_name="Calibri", size_half_pts=32, color_hex="2F5496", bold=True, line=240),
                _make_p("SILVA, João. Metodologia apícola. São Paulo: Editora Exemplo, 2020.", font_name="Calibri", size_half_pts=22, line=240, jc="both"),
                _make_p("", font_name="Calibri", size_half_pts=22),  # safe empty spacer -> must be removed
                _make_p("OLIVEIRA, Ana. Polinização e clima. Rio de Janeiro: Ciência, 2022", font_name="Calibri", size_half_pts=22, line=240, jc="both"),
                _make_p("", font_name="Calibri", size_half_pts=22),  # safe empty spacer -> must be removed
                p_unsafe_spacer,  # unsafe spacer -> must be preserved
                _make_p("APÊNDICE A — Questionário de campo", font_name="Calibri", size_half_pts=28, color_hex="2F5496", bold=True, line=240),
                _make_p("Pergunta 1: Qual a frequência de inspeção?", font_name="Calibri", size_half_pts=22, line=240),
            ]

            _build_synthetic_docx(
                src,
                elems,
                final_sectpr=_make_letter_sectpr(),
                include_media_png=True,
                footnotes=[(1, "Nota de rodapé original sobre manejo apícola.")],
                hyperlink_url="https://example.org/apicultura",
                mc_ignorable="w14 w15 w16se wp14",
            )

            # Validate fixture itself first
            val_orig = _run_cli("validate_docx.py", [str(src)])
            self.assertTrue(json.loads(val_orig.stdout)["valid"])

            # Apply ABNT formatting
            proc = _run_cli(
                "apply_abnt.py",
                [
                    str(src),
                    "-o", str(out),
                    "--profile", "nbr14724",
                    "--font", "Arial",
                    "--small-size", "10",
                    "--indent-cm", "1.25",
                    "--fix-references",
                    "--page-numbers",
                    "--report", str(rep_path),
                ],
            )
            report = json.loads(proc.stdout)
            self.assertTrue(report["validacao"]["valid"])
            self.assertEqual(report["transformacoes"]["espacadores_referencias_removidos"], 2)

            # Verify validate_docx.py --original ... --allow-structural-additions passes
            val_out = _run_cli(
                "validate_docx.py",
                [str(out), "--original", str(src), "--allow-structural-additions"],
            )
            val_data = json.loads(val_out.stdout)
            self.assertTrue(val_data["valid"], val_data["errors"])

            # Inspect output XML thoroughly
            with DocxPackage(out) as pkg:
                self.assertTrue(pkg.part_exists("word/media/img1.png"))
                self.assertTrue(pkg.part_exists("word/footnotes.xml"))

                raw_doc = pkg.read_bytes("word/document.xml")
                doc_meta = capture_xml_meta(raw_doc)
                self.assertEqual(doc_meta.ignorable, "w14 w15 w16se wp14")
                for pfx in ("w14", "w15", "w16se", "wp14"):
                    self.assertIn(pfx, doc_meta.prefix_to_uri)

                doc_root, _ = pkg.get_xml("word/document.xml")
                body = doc_root.find(f"{W}body")
                self.assertIsNotNone(body)

                # Sections: A4 (11906 x 16838) and margins 3/3/2/2 cm (1701/1134)
                sect_prs = list(body.iter(f"{W}sectPr"))
                self.assertGreaterEqual(len(sect_prs), 2)
                for sp in sect_prs:
                    pg_sz = sp.find(f"{W}pgSz")
                    pg_mar = sp.find(f"{W}pgMar")
                    self.assertEqual(pg_sz.get(f"{W}w"), str(A4_WIDTH_TWIPS))
                    self.assertEqual(pg_sz.get(f"{W}h"), str(A4_HEIGHT_TWIPS))
                    self.assertEqual(pg_mar.get(f"{W}top"), str(CM_3_TWIPS))
                    self.assertEqual(pg_mar.get(f"{W}left"), str(CM_3_TWIPS))
                    self.assertEqual(pg_mar.get(f"{W}bottom"), str(CM_2_TWIPS))
                    self.assertEqual(pg_mar.get(f"{W}right"), str(CM_2_TWIPS))

                # docDefaults updated without 11pt/theme/8pt-after leaks
                styles_root, _ = pkg.get_xml("word/styles.xml")
                dd_rpr = styles_root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr")
                dd_ppr = styles_root.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr")
                dd_rf = dd_rpr.find(f"{W}rFonts")
                self.assertEqual(dd_rf.get(f"{W}ascii"), "Arial")
                for theme_attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
                    self.assertIsNone(dd_rf.get(f"{W}{theme_attr}"))
                self.assertEqual(dd_rpr.find(f"{W}sz").get(f"{W}val"), str(FONT_12PT))
                self.assertEqual(dd_rpr.find(f"{W}color").get(f"{W}val"), BLACK)
                dd_sp = dd_ppr.find(f"{W}spacing")
                self.assertEqual(dd_sp.get(f"{W}after"), "0")
                self.assertEqual(dd_sp.get(f"{W}line"), str(LINE_15))

                # Inspect body paragraphs by content
                all_body_p = [el for el in body if el.tag == f"{W}p"]
                by_text = {paragraph_full_text(p).strip(): p for p in all_body_p if paragraph_full_text(p).strip()}

                # Body paragraph: Arial 12pt black, 1.5 (360), 1.25cm (709) indent, justified, italicized Apis mellifera, hyperlink & footnote preserved
                sci_key = next(k for k in by_text if "Apis mellifera" in k)
                p_sci_out = by_text[sci_key]
                self.assertEqual(p_sci_out.find(f"{W}pPr/{W}spacing").get(f"{W}line"), str(LINE_15))
                self.assertEqual(p_sci_out.find(f"{W}pPr/{W}ind").get(f"{W}firstLine"), str(INDENT_125_CM))
                self.assertEqual(p_sci_out.find(f"{W}pPr/{W}jc").get(f"{W}val"), "both")
                self.assertIsNotNone(p_sci_out.find(f".//{W}footnoteReference"))
                self.assertIsNotNone(p_sci_out.find(f"{W}hyperlink"))

                ital_runs = [
                    r for r in p_sci_out.findall(f"{W}r")
                    if r.find(f"{W}rPr/{W}i") is not None and "Apis mellifera" in "".join(t.text or "" for t in r.findall(f"{W}t"))
                ]
                self.assertEqual(len(ital_runs), 1)
                for r in p_sci_out.findall(f"{W}r"):
                    if r.find(f"{W}t") is not None:
                        self.assertEqual(r.find(f"{W}rPr/{W}rFonts").get(f"{W}ascii"), "Arial")
                        self.assertEqual(r.find(f"{W}rPr/{W}sz").get(f"{W}val"), str(FONT_12PT))
                        self.assertEqual(r.find(f"{W}rPr/{W}color").get(f"{W}val"), BLACK)

                # List items: numPr preserved, no 1.25cm firstLine
                for item_key in ("coleta de amostras em campo;", "análise laboratorial controlada."):
                    lp = by_text[item_key]
                    self.assertIsNotNone(lp.find(f"{W}pPr/{W}numPr"))
                    ind = lp.find(f"{W}pPr/{W}ind")
                    self.assertIsNone(ind.get(f"{W}firstLine"))
                    self.assertEqual(ind.get(f"{W}left"), "720")
                    self.assertEqual(ind.get(f"{W}hanging"), "360")

                # Table cells: no 1.25cm firstLine
                tbl = body.find(f"{W}tbl")
                self.assertIsNotNone(tbl)
                for tp in tbl.iter(f"{W}p"):
                    t_ind = tp.find(f"{W}pPr/{W}ind")
                    self.assertEqual(t_ind.get(f"{W}firstLine"), "0")
                    self.assertEqual(tp.find(f"{W}pPr/{W}spacing").get(f"{W}line"), str(LINE_10))

                # Caption & source note: 10pt (20), 1.0 spacing (240), 0 indent, keepNext on top caption
                cap_p = by_text["Tabela 1 – Parâmetros observados nas colmeias"]
                self.assertEqual(cap_p.find(f"{W}pPr/{W}spacing").get(f"{W}line"), str(LINE_10))
                self.assertEqual(cap_p.find(f"{W}pPr/{W}ind").get(f"{W}firstLine"), "0")
                self.assertIsNotNone(cap_p.find(f"{W}pPr/{W}keepNext"))
                self.assertEqual(cap_p.find(f"{W}r/{W}rPr/{W}sz").get(f"{W}val"), str(FONT_10PT))

                src_p = by_text["Fonte: Elaboração própria (2025)."]
                self.assertEqual(src_p.find(f"{W}pPr/{W}spacing").get(f"{W}line"), str(LINE_10))
                self.assertEqual(src_p.find(f"{W}pPr/{W}ind").get(f"{W}firstLine"), "0")
                self.assertEqual(src_p.find(f"{W}r/{W}rPr/{W}sz").get(f"{W}val"), str(FONT_10PT))

                # Equation & drawing untouched without 1.25cm indent
                math_ps = [p for p in all_body_p if p.find(f".//{M}oMathPara") is not None]
                self.assertEqual(len(math_ps), 1)
                self.assertEqual(math_ps[0].find(f"{W}pPr/{W}ind").get(f"{W}firstLine"), "0")
                draw_ps = [p for p in all_body_p if p.find(f".//{W}drawing") is not None]
                self.assertEqual(len(draw_ps), 1)
                self.assertEqual(draw_ps[0].find(f"{W}pPr/{W}ind").get(f"{W}firstLine"), "0")

                # Long quote: 4cm (2268) left indent, 10pt, 1.0 spacing (240)
                lq_key = next(k for k in by_text if "padronização documental" in k)
                lq_p = by_text[lq_key]
                self.assertEqual(lq_p.find(f"{W}pPr/{W}ind").get(f"{W}left"), str(INDENT_4_CM))
                self.assertEqual(lq_p.find(f"{W}pPr/{W}spacing").get(f"{W}line"), str(LINE_10))
                self.assertEqual(lq_p.find(f"{W}r/{W}rPr/{W}sz").get(f"{W}val"), str(FONT_10PT))

                # References: left-aligned, single spacing, 12pt (240) space after, period fixed
                ref1 = by_text["SILVA, João. Metodologia apícola. São Paulo: Editora Exemplo, 2020."]
                ref2 = by_text["OLIVEIRA, Ana. Polinização e clima. Rio de Janeiro: Ciência, 2022."]
                for rp in (ref1, ref2):
                    self.assertEqual(rp.find(f"{W}pPr/{W}pStyle").get(f"{W}val"), "ReferenciaABNT")
                    self.assertEqual(rp.find(f"{W}pPr/{W}jc").get(f"{W}val"), "left")
                    self.assertEqual(rp.find(f"{W}pPr/{W}spacing").get(f"{W}line"), str(LINE_10))
                    self.assertEqual(rp.find(f"{W}pPr/{W}spacing").get(f"{W}after"), "240")

                # Unsafe spacer preserved (with bookmarkStart + br)
                bm_ps = [p for p in all_body_p if p.find(f"{W}bookmarkStart") is not None]
                self.assertEqual(len(bm_ps), 1)
                self.assertIsNotNone(bm_ps[0].find(f"{W}r/{W}br"))

                # APÊNDICE A NOT tagged as reference_entry
                ap_p = by_text["APÊNDICE A — Questionário de campo"]
                ap_style = ap_p.find(f"{W}pPr/{W}pStyle")
                self.assertTrue(ap_style is None or ap_style.get(f"{W}val") != "ReferenciaABNT")
                self.assertEqual(ap_p.find(f"{W}pPr/{W}outlineLvl").get(f"{W}val"), "0")

            # render_verify.py produces valid non-empty PNGs
            ren = _run_cli("render_verify.py", [str(out), "--output-dir", str(render_dir), "--dpi", "100"])
            manifest = json.loads(ren.stdout)
            self.assertGreaterEqual(manifest["page_count"], 2)
            for png in manifest["png_paths"]:
                p_png = Path(png)
                self.assertTrue(p_png.is_file())
                self.assertGreater(p_png.stat().st_size, 1000)

    # ------------------------------------------------------------------
    # Scenario 2: 3-Part Pagination, Multi-Section & Landscape A4 (--page-numbers)
    # ------------------------------------------------------------------
    def test_scenario_2_three_part_pagination_and_landscape(self) -> None:
        with tempfile.TemporaryDirectory(prefix="abnt_s2_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "multi_sec.docx"
            out = tmp_dir / "multi_sec_abnt.docx"
            render_dir = tmp_dir / "render_s2"

            # Section break ending portrait section before landscape table
            p_before_land = _make_p("Texto introdutório antes da tabela extensa em paisagem.", line=360)
            ppr_bl = p_before_land.find(f"{W}pPr")
            set_child_ordered(ppr_bl, _make_letter_sectpr(landscape=False), PPR_ORDER)

            # Landscape section ending paragraph
            p_land_end = _make_p("Fonte: Levantamento próprio (2025).", line=240)
            ppr_le = p_land_end.find(f"{W}pPr")
            set_child_ordered(ppr_le, _make_letter_sectpr(landscape=True), PPR_ORDER)

            elems = [
                # Capa
                _make_p("UNIVERSIDADE FEDERAL EXEMPLO", bold=True, jc="center"),
                _make_p("JOÃO SOUZA", bold=True, jc="center"),
                _make_p("RELATÓRIO DE PESQUISA MULTISSEÇÃO", bold=True, jc="center"),
                _make_p("Rio de Janeiro\n2025", jc="center", trailing_page_break=True),
                # Folha de Rosto
                _make_p("JOÃO SOUZA", bold=True, jc="center"),
                _make_p("Monografia apresentada ao Departamento de Engenharia como requisito parcial para conclusão de curso.", left_indent=4536),
                _make_p("Rio de Janeiro\n2025", jc="center", trailing_page_break=True),
                # Resumo (paragraph immediately before 1 INTRODUÇÃO has redundant trailing_page_break)
                _make_p("RESUMO", bold=True, jc="center"),
                _make_p("Este trabalho apresenta uma análise estruturada de múltiplos formatos de seção e paginação.", jc="both"),
                _make_p("Palavras-chave: Normas técnicas. Paginação. Paisagem.", trailing_page_break=True),
                # Textual
                _make_p("1 INTRODUÇÃO", style_id="Heading1", bold=True),
                p_before_land,
                # Landscape table section
                _make_p("Tabela 1 – Dados extensos em paisagem", bold=True),
                _make_table_element(["Código", "Descrição", "Valor A", "Valor B"], [["01", "Amostra Alfa", "10", "20"]]),
                p_land_end,
                # Post-textual
                _make_p("REFERÊNCIAS", bold=True, jc="center"),
                _make_p("SOUZA, João. Estrutura documental. Rio de Janeiro: Ed, 2025.", jc="left"),
            ]

            _build_synthetic_docx(src, elems, final_sectpr=_make_letter_sectpr(landscape=False))

            _run_cli(
                "apply_abnt.py",
                [str(src), "-o", str(out), "--profile", "nbr14724", "--page-numbers", "--page-break-h1"],
            )

            val_res = json.loads(
                _run_cli("validate_docx.py", [str(out), "--original", str(src), "--allow-structural-additions"]).stdout
            )
            self.assertTrue(val_res["valid"], val_res["errors"])

            inv = json.loads(_run_cli("inventario.py", [str(out), "--profile", "nbr14724"]).stdout)[0]
            sections = inv["abnt_auditoria"]["secoes"]
            # Sections: 1=Capa, 2=FolhaRosto+Resumo, 3=Introdução(portrait), 4=Tabela(landscape), 5=Referências(portrait)
            self.assertEqual(len(sections), 5)

            # Sec 1 (Capa): empty header, uncounted (pg_num_start=None)
            self.assertFalse(sections[0]["tem_campo_page"])
            self.assertIsNone(sections[0]["pg_num_start"])

            # Sec 2 (Pre-textual): empty header, starts at 1
            self.assertFalse(sections[1]["tem_campo_page"])
            self.assertEqual(sections[1]["pg_num_start"], 1)

            # Sec 3, 4, 5 (Textual + Landscape + Post-textual): continuous numbering, top-right PAGE header
            for s in sections[2:]:
                self.assertTrue(s["tem_campo_page"])
                self.assertIsNone(s["pg_num_start"])

            # Landscape section (index 3 -> 4th section) preserves 16838 x 11906 & landscape
            self.assertEqual(sections[3]["orientacao"], "landscape")
            self.assertTrue(sections[3]["eh_a4"])

            # Verify XML placement: sectPr on paragraph immediately before 1 INTRODUÇÃO, NOT on 1 INTRODUÇÃO itself
            with DocxPackage(out) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                body = doc_root.find(f"{W}body")
                children = list(body)
                intro_idx = next(
                    i for i, ch in enumerate(children)
                    if ch.tag == f"{W}p" and paragraph_full_text(ch).strip() == "1 INTRODUÇÃO"
                )
                intro_p = children[intro_idx]
                prev_p = children[intro_idx - 1]
                self.assertIsNone(intro_p.find(f"{W}pPr/{W}sectPr"))
                self.assertIsNone(intro_p.find(f"{W}pPr/{W}pageBreakBefore"))
                self.assertIsNotNone(prev_p.find(f"{W}pPr/{W}sectPr"))
                # Redundant <w:br w:type="page"/> stripped from prev_p
                self.assertFalse(any(br.get(f"{W}type") == "page" for br in prev_p.iter(f"{W}br")))

                # Landscape sectPr exact dimensions
                land_sps = [
                    sp for sp in body.iter(f"{W}sectPr")
                    if sp.find(f"{W}pgSz") is not None and sp.find(f"{W}pgSz").get(f"{W}orient") == "landscape"
                ]
                self.assertEqual(len(land_sps), 1)
                self.assertEqual(land_sps[0].find(f"{W}pgSz").get(f"{W}w"), str(A4_LANDSCAPE_WIDTH_TWIPS))
                self.assertEqual(land_sps[0].find(f"{W}pgSz").get(f"{W}h"), str(A4_LANDSCAPE_HEIGHT_TWIPS))

            # Render with --emit-pdf and inspect pages via pdftotext if available
            ren = _run_cli("render_verify.py", [str(out), "--output-dir", str(render_dir), "--dpi", "100", "--emit-pdf"])
            manifest = json.loads(ren.stdout)
            pdf_path = Path(manifest["pdf_path"])
            self.assertTrue(pdf_path.is_file())
            # 6 pages: Capa, Folha de Rosto, Resumo, Intro, Landscape Table, Referências (no blank page!)
            self.assertEqual(manifest["page_count"], 6)

            pdftotext_bin = shutil.which("pdftotext")
            if pdftotext_bin:
                txt_out = subprocess.run([pdftotext_bin, str(pdf_path), "-"], capture_output=True, text=True, check=True).stdout
                pages = [p for p in txt_out.split("\f") if p.strip()]
                self.assertEqual(len(pages), 6)
                # Page 1 = Capa (no page number), Page 2 = Folha de Rosto (counted as 1), Page 3 = Resumo (2), Page 4 = Intro -> displays "3"
                self.assertIn("RELATÓRIO DE PESQUISA MULTISSEÇÃO", pages[0])
                self.assertNotIn("1\n", pages[0])
                self.assertIn("1 INTRODUÇÃO", pages[3])
                self.assertRegex(pages[3], r"\b3\b")

    # ------------------------------------------------------------------
    # Scenario 3: Profile Behavior Matrix (nbr10719, nbr6022, ufrj, nbr15287)
    # ------------------------------------------------------------------
    def test_scenario_3_profile_behavior_matrix(self) -> None:
        with tempfile.TemporaryDirectory(prefix="abnt_s3_") as tmp:
            tmp_dir = Path(tmp)

            # 3A. nbr10719: body line spacing 1.0 (240)
            rel_src = tmp_dir / "relatorio_bruto.docx"
            rel_out = tmp_dir / "relatorio_10719.docx"
            _build_synthetic_docx(
                rel_src,
                [
                    _make_p("JOÃO PEREIRA", jc="center"),
                    _make_p("Relatório técnico apresentado à diretoria de pesquisa.", left_indent=4536),
                    _make_p("1 OBJETIVO", style_id="Heading1"),
                    _make_p("Este relatório técnico descreve os ensaios conduzidos em laboratório.", line=360),
                ],
            )
            _run_cli("apply_abnt.py", [str(rel_src), "-o", str(rel_out), "--profile", "nbr10719"])
            inv_10719 = json.loads(_run_cli("inventario.py", [str(rel_out), "--profile", "nbr10719"]).stdout)[0]
            aud_10719 = inv_10719["abnt_auditoria"]
            self.assertEqual(aud_10719["tipografia_e_espacamento"]["espacamento_esperado_corpo"], LINE_10)
            self.assertIn(str(LINE_10), aud_10719["tipografia_e_espacamento"]["espacamentos_entre_linhas"])
            self.assertNotIn(str(LINE_15), aud_10719["tipografia_e_espacamento"]["espacamentos_entre_linhas"])

            # 3B. nbr6022: omits Capa/Folha de Rosto/Sumário and numbers visibly from page 1
            art_spec = {
                "profile": "nbr6022",
                "capa": True,
                "folha_rosto": True,
                "sumario": True,
                "title": "Artigo científico sobre métodos numéricos",
                "author": "Ana Costa",
                "resumo": {
                    "text": " ".join(["palavra"] * 120) + ".",
                    "keywords": "Métodos numéricos; Simulação; Engenharia.",
                },
                "sections": [
                    {"title": "Introdução", "level": 1, "blocks": ["Texto introdutório do artigo científico."]},
                ],
                "references": ["COSTA, Ana. Métodos numéricos. São Paulo: Ed, 2025."],
            }
            art_spec_path = tmp_dir / "artigo.json"
            art_spec_path.write_text(json.dumps(art_spec, ensure_ascii=False), encoding="utf-8")
            art_out = tmp_dir / "artigo_6022.docx"
            _run_cli("create_abnt.py", [str(art_spec_path), "-o", str(art_out), "--profile", "nbr6022"])

            inv_6022 = json.loads(_run_cli("inventario.py", [str(art_out), "--profile", "nbr6022"]).stdout)[0]
            aud_6022 = inv_6022["abnt_auditoria"]
            self.assertFalse(aud_6022["estrutura_pre_textual"]["has_capa"])
            self.assertFalse(aud_6022["estrutura_pre_textual"]["has_folha_rosto"])
            self.assertFalse(aud_6022["estrutura_pre_textual"]["has_sumario"])
            self.assertEqual(len(aud_6022["secoes"]), 1)
            self.assertTrue(aud_6022["secoes"][0]["tem_campo_page"])
            self.assertEqual(aud_6022["secoes"][0]["pg_num_start"], 1)

            # 3C. ufrj: validates 150-500 word abstract with 1.5 spacing & isolates/excludes ficha catalográfica
            ufrj_bad = tmp_dir / "ufrj_bad.docx"
            short_resumo = " ".join(["termo"] * 40) + "."
            _build_synthetic_docx(
                ufrj_bad,
                [
                    _make_p("UNIVERSIDADE FEDERAL DO RIO DE JANEIRO", jc="center"),
                    _make_p("AUTOR TESTE", jc="center", trailing_page_break=True),
                    _make_p("AUTOR TESTE", jc="center"),
                    _make_p("Dissertação apresentada ao Programa de Pós-Graduação da UFRJ.", left_indent=4536, trailing_page_break=True),
                    _make_p("Dados Internacionais de Catalogação na Publicação (CIP)\nCDD 001.4", trailing_page_break=True),
                    _make_p("RESUMO", jc="center"),
                    _make_p(short_resumo, line=LINE_10),
                    _make_p("Palavras-chave: Ciência, Tecnologia.", line=LINE_10, trailing_page_break=True),
                    _make_p("1 INTRODUÇÃO", style_id="Heading1"),
                    _make_p("Texto principal da dissertação UFRJ.", line=LINE_15),
                ],
            )
            inv_ufrj_bad = json.loads(_run_cli("inventario.py", [str(ufrj_bad), "--profile", "ufrj"]).stdout)[0]
            bad_codes = {p["codigo"] for p in inv_ufrj_bad["abnt_auditoria"]["pendencias"]}
            self.assertIn("UFRJ_RESUMO_EXTENSAO", bad_codes)
            self.assertIn("UFRJ_RESUMO_ESPACAMENTO", bad_codes)
            self.assertIn("UFRJ_PALAVRAS_CHAVE_SEPARADOR", bad_codes)

            # Now valid UFRJ document formatted with apply_abnt.py --profile ufrj --page-numbers
            ufrj_src = tmp_dir / "ufrj_src.docx"
            ufrj_out = tmp_dir / "ufrj_out.docx"
            valid_resumo = " ".join(["pesquisa"] * 180) + "."
            _build_synthetic_docx(
                ufrj_src,
                [
                    _make_p("UNIVERSIDADE FEDERAL DO RIO DE JANEIRO", jc="center"),
                    _make_p("AUTOR TESTE", jc="center", trailing_page_break=True),
                    _make_p("AUTOR TESTE", jc="center"),
                    _make_p("Tese apresentada ao Programa de Pós-Graduação da UFRJ.", left_indent=4536, trailing_page_break=True),
                    _make_p("Ficha Catalográfica"),
                    _make_p("Dados Internacionais de Catalogação na Publicação (CIP) - CDD 001.4", trailing_page_break=True),
                    _make_p("RESUMO", jc="center"),
                    _make_p(valid_resumo, line=LINE_10),
                    _make_p("Palavras-chave: Ciência; Tecnologia; Inovação.", line=LINE_10, trailing_page_break=True),
                    _make_p("1 INTRODUÇÃO", style_id="Heading1"),
                    _make_p("Texto principal da tese UFRJ.", line=LINE_15),
                ],
            )
            rep_ufrj = json.loads(
                _run_cli("apply_abnt.py", [str(ufrj_src), "-o", str(ufrj_out), "--profile", "ufrj", "--page-numbers"]).stdout
            )
            self.assertTrue(rep_ufrj["transformacoes"]["paginacao"]["ficha_catalografica_excluida"])

            inv_ufrj_ok = json.loads(_run_cli("inventario.py", [str(ufrj_out), "--profile", "ufrj"]).stdout)[0]
            aud_ufrj_ok = inv_ufrj_ok["abnt_auditoria"]
            ok_codes = {p["codigo"] for p in aud_ufrj_ok["pendencias"]}
            self.assertNotIn("UFRJ_RESUMO_EXTENSAO", ok_codes)
            self.assertNotIn("UFRJ_RESUMO_ESPACAMENTO", ok_codes)
            self.assertNotIn("UFRJ_PALAVRAS_CHAVE_SEPARADOR", ok_codes)
            self.assertEqual(aud_ufrj_ok["resumo_analise"]["resumo_espacamentos"], [str(LINE_15)])
            # Sections: 1=Capa (uncounted), 2=Folha de Rosto (start=1), 3=Ficha (isolated, empty header), 4=Resumo (start=2, excluding Ficha!), 5=Textual (continuous, PAGE header)
            secs_ufrj = aud_ufrj_ok["secoes"]
            self.assertEqual(len(secs_ufrj), 5)
            self.assertIsNone(secs_ufrj[0]["pg_num_start"])
            self.assertEqual(secs_ufrj[1]["pg_num_start"], 1)
            self.assertFalse(secs_ufrj[2]["tem_campo_page"])
            self.assertEqual(secs_ufrj[3]["pg_num_start"], 2)
            self.assertTrue(secs_ufrj[4]["tem_campo_page"])
            self.assertIsNone(secs_ufrj[4]["pg_num_start"])

            # 3D. nbr15287: Projeto de pesquisa (1.5 spacing, Folha de Rosto ~8cm natureza, 3-part if cover present)
            proj_src = tmp_dir / "projeto_src.docx"
            proj_out = tmp_dir / "projeto_15287.docx"
            _build_synthetic_docx(
                proj_src,
                [
                    _make_p("CARLOS LIMA", jc="center"),
                    _make_p("Projeto de pesquisa apresentado ao comitê científico.", left_indent=1000),
                    _make_p("1 TEMA E PROBLEMA", style_id="Heading1"),
                    _make_p("O projeto investiga modelos computacionais.", line=LINE_10),
                ],
            )
            _run_cli("apply_abnt.py", [str(proj_src), "-o", str(proj_out), "--profile", "nbr15287", "--page-numbers"])
            inv_15287 = json.loads(_run_cli("inventario.py", [str(proj_out), "--profile", "nbr15287"]).stdout)[0]
            self.assertEqual(inv_15287["abnt_auditoria"]["tipografia_e_espacamento"]["espacamento_esperado_corpo"], LINE_15)
            self.assertIn(str(LINE_15), inv_15287["abnt_auditoria"]["tipografia_e_espacamento"]["espacamentos_entre_linhas"])
            with DocxPackage(proj_out) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                nat_p = next(p for p in doc_root.iter(f"{W}p") if "Projeto de pesquisa" in paragraph_full_text(p))
                self.assertEqual(nat_p.find(f"{W}pPr/{W}ind").get(f"{W}left"), "4536")

    # ------------------------------------------------------------------
    # Scenario 4: Citation Edge Cases & check_citations.py + --normalize-citations
    # ------------------------------------------------------------------
    def test_scenario_4_citations_edge_cases_and_addin_preservation(self) -> None:
        with tempfile.TemporaryDirectory(prefix="abnt_s4_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "citacoes.docx"
            out_abnt = tmp_dir / "citacoes_norm.docx"

            # Paragraph with <w:proofErr> splitting "(SILVA" and ", 2020, p. 15)"
            p_split = ET.Element(f"{W}p")
            r1 = ET.SubElement(p_split, f"{W}r")
            ET.SubElement(r1, f"{W}t", {f"{XML}space": "preserve"}).text = "Conforme estudo recente (SILVA"
            ET.SubElement(p_split, f"{W}proofErr", {f"{W}type": "spellStart"})
            r2 = ET.SubElement(p_split, f"{W}r")
            ET.SubElement(r2, f"{W}t").text = ", 2020, p. 15)"
            ET.SubElement(p_split, f"{W}proofErr", {f"{W}type": "spellEnd"})
            r3 = ET.SubElement(p_split, f"{W}r")
            ET.SubElement(r3, f"{W}t").text = "."

            # Paragraph with Zotero ADDIN field containing uppercase text (MUST NOT be mutated)
            p_zotero = ET.Element(f"{W}p")
            ET.SubElement(ET.SubElement(p_zotero, f"{W}r"), f"{W}t", {f"{XML}space": "preserve"}).text = "Segundo gerenciador "
            r_zb = ET.SubElement(p_zotero, f"{W}r")
            ET.SubElement(r_zb, f"{W}fldChar", {f"{W}fldCharType": "begin"})
            r_zi = ET.SubElement(p_zotero, f"{W}r")
            it_z = ET.SubElement(r_zi, f"{W}instrText", {f"{XML}space": "preserve"})
            it_z.text = ' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"z1"} '
            r_zs = ET.SubElement(p_zotero, f"{W}r")
            ET.SubElement(r_zs, f"{W}fldChar", {f"{W}fldCharType": "separate"})
            r_zd = ET.SubElement(p_zotero, f"{W}r")
            ET.SubElement(r_zd, f"{W}t").text = "(UPPERCASE_ZOTERO, 2021)"
            r_ze = ET.SubElement(p_zotero, f"{W}r")
            ET.SubElement(r_ze, f"{W}fldChar", {f"{W}fldCharType": "end"})
            ET.SubElement(ET.SubElement(p_zotero, f"{W}r"), f"{W}t").text = " os dados são consistentes."

            elems = [
                _make_p("1 INTRODUÇÃO", style_id="Heading1"),
                p_split,
                p_zotero,
                _make_p("Partículas (DA SILVA, 2020) e (COSTA E SILVA, 2021) devem ser mantidas."),
                _make_p("Algarismo romano (PIO XII, 2020) e siglas (IBGE, 2022), (FIOCRUZ, 2023) e (CETESB, 2023)."),
                _make_p("Múltiplos anos (SILVA, 2019, 2021) e múltiplos autores (COSTA, 2023; REIS, 2020)."),
                _make_p("Citação indireta de segunda mão (LIMA, 1981 apud REIS, 2023, p. 17)."),
                _make_p('Afirma o autor que "texto citado diretamente" (Reis, 2023) sem indicar página.'),
                _make_p("Citação órfã sem referência (MENDES, 2019)."),
                _make_p("REFERÊNCIAS", style_id="Heading1"),
                _make_p("SILVA, João. Obra A. São Paulo: Ed, 2019."),
                _make_p("SILVA, João. Obra B. São Paulo: Ed, 2020."),
                _make_p("SILVA, João. Obra C. São Paulo: Ed, 2021."),
                _make_p("DA SILVA, Maria. Artigo de campo. Rio de Janeiro: Ed, 2020."),
                _make_p("COSTA E SILVA, Pedro. Análise jurídica. Brasília: Ed, 2021."),
                _make_p("PIO XII, Papa. Carta encíclica. Roma: Ed, 2020."),
                _make_p("IBGE. Censo demográfico. Rio de Janeiro: IBGE, 2022."),
                _make_p("FUNDAÇÃO OSWALDO CRUZ (FIOCRUZ). Boletim epidemiológico. Rio de Janeiro: Fiocruz, 2023."),
                _make_p("COMPANHIA AMBIENTAL DO ESTADO DE SÃO PAULO (CETESB). Relatório anual. São Paulo: CETESB, 2023."),
                _make_p("COSTA, Ana. Pesquisa atual. Belo Horizonte: Ed, 2023."),
                _make_p("COSTA, Ana. Trabalho antigo não citado. Belo Horizonte: Ed, 2018."),
                _make_p("REIS, Carlos. Metodologia científica. Curitiba: Ed, 2020."),
                _make_p("REIS, Carlos. Teoria aplicada. Curitiba: Ed, 2023."),
            ]
            _build_synthetic_docx(src, elems)

            # 1. Audit with check_citations.py
            audit = json.loads(_run_cli("check_citations.py", [str(src), "--format", "json"]).stdout)
            self.assertIn("CETESB", audit["siglas_dinamicas_referencias"])
            self.assertIn("FIOCRUZ", audit["siglas_dinamicas_referencias"])

            # ADDIN reported read-only
            addins = audit["campos_gerenciador_referencias"]
            self.assertEqual(len(addins), 1)
            self.assertEqual(addins[0]["gerenciador"], "Zotero")
            self.assertEqual(addins[0]["texto_visivel"], "(UPPERCASE_ZOTERO, 2021)")

            # Missing reference: MENDES (2019); NO false positive on Lima (1981) or Costa (2023) / Reis (2020) / Silva (2019, 2021)
            missing_pairs = {(c["autor"].upper(), c["ano"]) for c in audit["citacoes_sem_referencia"]}
            self.assertEqual(missing_pairs, {("MENDES", "2019")})

            # Uncited reference: COSTA, 2018
            uncited_texts = [r["texto"] for r in audit["referencias_nao_citadas"]]
            self.assertEqual(len(uncited_texts), 1)
            self.assertIn("COSTA, Ana. Trabalho antigo não citado", uncited_texts[0])

            # Direct quote missing page: (Reis, 2023)
            mpq = audit["citacoes_diretas_sem_pagina"]
            self.assertEqual(len(mpq), 1)
            self.assertEqual(mpq[0]["chamada"], "(Reis, 2023)")

            # 2. Apply normalization via apply_abnt.py --normalize-citations
            _run_cli("apply_abnt.py", [str(src), "-o", str(out_abnt), "--normalize-citations"])

            with DocxPackage(out_abnt) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                all_texts = [paragraph_full_text(p) for p in doc_root.iter(f"{W}p")]
                joined = "\n".join(all_texts)

                # proofErr-split normalized
                self.assertIn("(Silva, 2020, p. 15)", joined)
                # Particles & Roman numeral & acronyms
                self.assertIn("(da Silva, 2020)", joined)
                self.assertIn("(Costa e Silva, 2021)", joined)
                self.assertIn("(Pio XII, 2020)", joined)
                self.assertIn("(IBGE, 2022)", joined)
                self.assertIn("(FIOCRUZ, 2023)", joined)
                self.assertIn("(CETESB, 2023)", joined)
                # Multi-year, multi-author, apud, missing ref
                self.assertIn("(Silva, 2019, 2021)", joined)
                self.assertIn("(Costa, 2023; Reis, 2020)", joined)
                self.assertIn("(Lima, 1981 apud Reis, 2023, p. 17)", joined)
                self.assertIn("(Mendes, 2019)", joined)
                # ADDIN NEVER mutated!
                self.assertIn("(UPPERCASE_ZOTERO, 2021)", joined)

    # ------------------------------------------------------------------
    # Scenario 5: Greenfield Creation (create_abnt.py)
    # ------------------------------------------------------------------
    def test_scenario_5_greenfield_create_abnt(self) -> None:
        with tempfile.TemporaryDirectory(prefix="abnt_s5_") as tmp:
            tmp_dir = Path(tmp)
            spec_path = tmp_dir / "tcc_spec.json"
            out_docx = tmp_dir / "tcc_criado.docx"
            render_dir = tmp_dir / "render_s5"

            resumo_txt = " ".join(["Este estudo investiga métodos automatizados de padronização documental em conformidade com as normas técnicas vigentes."] * 14)
            spec = {
                "profile": "nbr14724",
                "font": "Arial",
                "small_size": 10,
                "institution": "Universidade Exemplo",
                "unit": "Faculdade de Tecnologia",
                "author": "Lucas Almeida",
                "title": "Automação Documental em Normas Técnicas",
                "subtitle": "Um estudo experimental",
                "city": "Belo Horizonte",
                "year": "2025",
                "natureza": "Trabalho de Conclusão de Curso apresentado à Faculdade de Tecnologia como requisito parcial para obtenção do título de Bacharel.",
                "capa": True,
                "folha_rosto": True,
                "sumario": True,
                "resumo": {
                    "text": resumo_txt,
                    "keywords": "Normalização; OOXML; Documentação.",
                },
                "footnotes": [
                    {"id": "n1", "text": "Nota explicativa sobre o protocolo OOXML utilizado nos experimentos."},
                ],
                "sections": [
                    {
                        "title": "INTRODUÇÃO",
                        "level": 1,
                        "blocks": [
                            "A estruturação formal de documentos científicos garante uniformidade e clareza{{fn:n1}}.",
                            {
                                "type": "long_quote",
                                "text": "A normalização documental constitui instrumento essencial para a comunicação científica confiável entre pesquisadores e instituições.",
                                "citation": "(Almeida, 2025, p. 12)",
                            },
                        ],
                        "subsections": [
                            {
                                "title": "Objetivos específicos",
                                "level": 2,
                                "blocks": [
                                    "Detalhar os critérios de formatação automática aplicáveis ao texto principal.",
                                ],
                            }
                        ],
                    },
                    {
                        "title": "DESENVOLVIMENTO EXPERIMENTAL",
                        "level": 1,
                        "blocks": [
                            {
                                "type": "table",
                                "caption": "Tabela 1 – Resultados dos testes de conformidade",
                                "headers": ["Critério", "Status"],
                                "rows": [["Margens A4", "Conforme"], ["Entrelinha 1,5", "Conforme"]],
                                "source": "Elaboração própria (2025).",
                            },
                            "Os resultados demonstram aderência integral às regras estabelecidas.",
                        ],
                    },
                ],
                "references": [
                    "ALMEIDA, Lucas. Normalização computacional. Belo Horizonte: Ed, 2025.",
                ],
            }
            spec_path.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")

            create_res = json.loads(_run_cli("create_abnt.py", [str(spec_path), "-o", str(out_docx)]).stdout)
            self.assertTrue(create_res["created"])
            self.assertTrue(create_res["valid"])
            self.assertEqual(create_res["footnotes_count"], 1)
            self.assertEqual(create_res["references_count"], 1)

            val = json.loads(_run_cli("validate_docx.py", [str(out_docx)]).stdout)
            self.assertTrue(val["valid"], val["errors"])

            inv = json.loads(_run_cli("inventario.py", [str(out_docx), "--profile", "nbr14724"]).stdout)[0]
            self.assertEqual(inv["estruturas_no_corpo"]["tbl"], 1)
            self.assertEqual(inv["estruturas_no_corpo"]["footnoteReference"], 1)
            aud = inv["abnt_auditoria"]
            self.assertTrue(aud["estrutura_pre_textual"]["has_capa"])
            self.assertTrue(aud["estrutura_pre_textual"]["has_folha_rosto"])
            self.assertTrue(aud["estrutura_pre_textual"]["has_sumario"])
            self.assertEqual(len(aud["secoes"]), 3)
            self.assertFalse(aud["secoes"][0]["tem_campo_page"])
            self.assertFalse(aud["secoes"][1]["tem_campo_page"])
            self.assertEqual(aud["secoes"][1]["pg_num_start"], 1)
            self.assertTrue(aud["secoes"][2]["tem_campo_page"])
            self.assertEqual(aud["papeis_paragrafos"].get("long_quote"), 1)
            self.assertEqual(aud["papeis_paragrafos"].get("reference_entry"), 1)

            ren = json.loads(
                _run_cli("render_verify.py", [str(out_docx), "--output-dir", str(render_dir), "--dpi", "100", "--emit-pdf"]).stdout
            )
            self.assertGreaterEqual(ren["page_count"], 4)
            self.assertTrue(Path(ren["pdf_path"]).is_file())
            for png in ren["png_paths"]:
                self.assertGreater(Path(png).stat().st_size, 1000)

    # ------------------------------------------------------------------
    # Scenario 6: Audit-only, --dry-run, and Idempotency
    # ------------------------------------------------------------------
    def test_scenario_6_audit_only_dry_run_and_idempotency(self) -> None:
        with tempfile.TemporaryDirectory(prefix="abnt_s6_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "idemp_src.docx"
            dry_out = tmp_dir / "should_not_exist.docx"
            out1 = tmp_dir / "out1.docx"
            out2 = tmp_dir / "out2.docx"

            elems = [
                # Capa
                _make_p("UNIVERSIDADE TESTE", jc="center"),
                _make_p("AUTOR TESTE", jc="center", trailing_page_break=True),
                # Folha de rosto
                _make_p("AUTOR TESTE", jc="center"),
                _make_p("Monografia apresentada como requisito parcial de graduação.", left_indent=4536, trailing_page_break=True),
                # Pre-textual headings
                _make_p("RESUMO", style_id="Heading1", jc="center"),
                _make_p("Resumo de teste para verificação de idempotência."),
                _make_p("Palavras-chave: Teste. Idempotência.", trailing_page_break=True),
                _make_p("SUMÁRIO", style_id="Heading1", jc="center"),
                # Headings with pre-existing <w:numPr> AND arabic prefix (risk of "1 1 INTRODUÇÃO" if not cleaned)
                _make_p("1 INTRODUÇÃO", style_id="Heading1", num_id=2),
                _make_p("Primeiro parágrafo textual do documento."),
                _make_p("1.1 Contexto inicial", style_id="Heading2", num_id=2),
                _make_p("Segundo parágrafo textual do documento."),
                _make_p("METODOLOGIA", style_id="Heading1"),
                _make_p("Terceiro parágrafo textual do documento."),
                _make_p("REFERÊNCIAS", style_id="Heading1"),
                _make_p("AUTOR, Teste. Obra modelo. Brasília: Ed, 2025."),
            ]
            _build_synthetic_docx(src, elems)
            orig_hash = _sha256(src)

            # 1. Audit-only & --dry-run must NOT create output or mutate input
            _run_cli("inventario.py", [str(src), "--format", "md", "--profile", "nbr14724"])
            _run_cli("check_citations.py", [str(src), "--format", "json"])
            dry_rep = json.loads(
                _run_cli(
                    "apply_abnt.py",
                    [
                        str(src),
                        "-o", str(dry_out),
                        "--dry-run",
                        "--heading-numbering",
                        "--page-numbers",
                        "--insert-toc",
                    ],
                ).stdout
            )
            self.assertTrue(dry_rep["dry_run"])
            self.assertFalse(dry_out.exists())
            self.assertEqual(_sha256(src), orig_hash)

            # 2. Run apply_abnt.py twice: src -> out1 -> out2
            flags = ["--heading-numbering", "--page-numbers", "--insert-toc", "--page-break-h1"]
            _run_cli("apply_abnt.py", [str(src), "-o", str(out1), *flags])
            _run_cli("apply_abnt.py", [str(out1), "-o", str(out2), *flags])

            # Validate out2 vs src (--allow-structural-additions) AND out2 vs out1
            val_vs_src = json.loads(
                _run_cli("validate_docx.py", [str(out2), "--original", str(src), "--allow-structural-additions"]).stdout
            )
            self.assertTrue(val_vs_src["valid"], val_vs_src["errors"])
            val_vs_out1 = json.loads(_run_cli("validate_docx.py", [str(out2), "--original", str(out1)]).stdout)
            self.assertTrue(val_vs_out1["valid"], val_vs_out1["errors"])
            self.assertEqual(val_vs_out1["warnings"], [])

            def inspect_doc(path: Path) -> Dict[str, Any]:
                with DocxPackage(path) as pkg:
                    doc_root, _ = pkg.get_xml("word/document.xml")
                    body = doc_root.find(f"{W}body")
                    paras = [paragraph_full_text(p).strip() for p in body.findall(f"{W}p")]
                    toc_instrs = [
                        it.text or ""
                        for it in body.iter(f"{W}instrText")
                        if "TOC" in (it.text or "").upper()
                    ]
                    headings_info = []
                    for p in body.findall(f"{W}p"):
                        txt = paragraph_full_text(p).strip()
                        if txt in ("RESUMO", "SUMÁRIO", "1 INTRODUÇÃO", "1.1 Contexto inicial", "2 METODOLOGIA", "METODOLOGIA", "REFERÊNCIAS"):
                            ol = p.find(f"{W}pPr/{W}outlineLvl")
                            np = p.find(f"{W}pPr/{W}numPr")
                            headings_info.append((txt, ol.get(f"{W}val") if ol is not None else None, np is not None))
                    return {
                        "paras": paras,
                        "sect_count": sum(1 for _ in body.iter(f"{W}sectPr")),
                        "header_refs": sum(1 for _ in body.iter(f"{W}headerReference")),
                        "toc_instr_count": len(toc_instrs),
                        "headings_info": headings_info,
                    }

            s1 = inspect_doc(out1)
            s2 = inspect_doc(out2)

            # No double numbering like "1 1 INTRODUÇÃO"
            self.assertIn("1 INTRODUÇÃO", s1["paras"])
            self.assertIn("1.1 Contexto inicial", s1["paras"])
            self.assertIn("2 METODOLOGIA", s1["paras"])
            self.assertFalse(any("1 1 " in p or "1.1 1.1" in p or "2 2 " in p for p in s1["paras"]))
            self.assertFalse(any("1 1 " in p or "1.1 1.1" in p or "2 2 " in p for p in s2["paras"]))

            # Pre-textual headings keep outlineLvl="9" and headings have numPr unlinked
            self.assertEqual(
                s2["headings_info"],
                [
                    ("RESUMO", "9", False),
                    ("SUMÁRIO", "9", False),
                    ("1 INTRODUÇÃO", "0", False),
                    ("1.1 Contexto inicial", "1", False),
                    ("2 METODOLOGIA", "0", False),
                    ("REFERÊNCIAS", "0", False),
                ],
            )
            self.assertEqual(s1["headings_info"], s2["headings_info"])

            # No duplicate section breaks, headers, or TOCs
            self.assertEqual(s1["toc_instr_count"], 1)
            self.assertEqual(s2["toc_instr_count"], 1)
            self.assertEqual(s1["sect_count"], s2["sect_count"])
            self.assertEqual(s1["header_refs"], s2["header_refs"])
            self.assertEqual(s1["paras"], s2["paras"])


class TestAbntDocxAdversarialProbes(unittest.TestCase):
    """Adversarial OOXML & CLI boundary probes and bug regression tests."""

    def test_regression_bug_heading_numbering_no_space_separator(self) -> None:
        """Bug: _ARABIC_PREFIX_RE requires trailing whitespace, double-numbering '2-METODOLOGIA' as '2 2-METODOLOGIA'."""
        with tempfile.TemporaryDirectory(prefix="abnt_bug_hnum_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "hnum.docx"
            out = tmp_dir / "hnum_out.docx"
            _build_synthetic_docx(
                src,
                [
                    _make_p("1 - INTRODUÇÃO", style_id="Heading1", num_id=2),
                    _make_p("Texto introdutório."),
                    _make_p("1.2.  Subtítulo", style_id="Heading2", num_id=2),
                    _make_p("Texto secundário."),
                    _make_p("2-METODOLOGIA", style_id="Heading1", num_id=2),
                    _make_p("Texto metodológico."),
                ],
            )
            _run_cli("apply_abnt.py", [str(src), "-o", str(out), "--heading-numbering"])
            with DocxPackage(out) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                paras = [paragraph_full_text(p).strip() for p in doc_root.iter(f"{W}p") if paragraph_full_text(p).strip()]
            self.assertIn("1 INTRODUÇÃO", paras)
            self.assertIn("1.1 Subtítulo", paras)
            self.assertIn("2 METODOLOGIA", paras)
            self.assertFalse(any("2 2-" in p for p in paras), f"Double-numbered heading found: {paras}")

    def test_regression_bug_insert_toc_over_existing_sdt_and_hyperlink_toc(self) -> None:
        """Bug: replacing Word <w:sdt> or <w:hyperlink> cached TOC triggers validate_docx regression error."""
        with tempfile.TemporaryDirectory(prefix="abnt_bug_toc_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "sdt_toc.docx"
            out = tmp_dir / "sdt_toc_out.docx"

            sdt = ET.Element(f"{W}sdt")
            sdt_pr = ET.SubElement(sdt, f"{W}sdtPr")
            dp = ET.SubElement(sdt_pr, f"{W}docPartObj")
            ET.SubElement(dp, f"{W}docPartGallery", {f"{W}val": "Table of Contents"})
            sdt_c = ET.SubElement(sdt, f"{W}sdtContent")
            p_ent = _make_p("", style_id="TOC1")
            hl = ET.SubElement(p_ent, f"{W}hyperlink", {f"{W}anchor": "_Toc12345"})
            ET.SubElement(ET.SubElement(hl, f"{W}r"), f"{W}t").text = "1 INTRODUÇÃO\t3"
            sdt_c.append(p_ent)

            _build_synthetic_docx(
                src,
                [
                    _make_p("SUMÁRIO", jc="center"),
                    sdt,
                    _make_p("1 INTRODUÇÃO", style_id="Heading1"),
                    _make_p("Texto principal."),
                ],
            )
            proc = _run_cli(
                "apply_abnt.py",
                [str(src), "-o", str(out), "--insert-toc", "--page-numbers"],
                check=False,
            )
            self.assertEqual(proc.returncode, 0, f"apply_abnt.py crashed replacing SDT/hyperlink TOC:\n{proc.stderr}")
            with DocxPackage(out) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                toc_instrs = [it.text or "" for it in doc_root.iter(f"{W}instrText") if "TOC" in (it.text or "").upper()]
                self.assertEqual(len(toc_instrs), 1)

    def test_regression_bug_markdown_spec_boolean_false_frontmatter(self) -> None:
        """Bug: parse_markdown_spec stores 'false' as string so bool('false') evaluates True for capa/folha_rosto/sumario."""
        with tempfile.TemporaryDirectory(prefix="abnt_bug_md_") as tmp:
            tmp_dir = Path(tmp)
            md_path = tmp_dir / "spec.md"
            out_docx = tmp_dir / "md_out.docx"
            md_path.write_text(
                "---\n"
                "profile: nbr14724\n"
                "author: Maria Silva\n"
                "title: Estudo em Markdown\n"
                "capa: false\n"
                "folha_rosto: false\n"
                "sumario: false\n"
                "---\n"
                "# 1 INTRODUÇÃO\n"
                "Parágrafo único do corpo.\n",
                encoding="utf-8",
            )
            _run_cli("create_abnt.py", [str(md_path), "-o", str(out_docx)])
            inv = json.loads(_run_cli("inventario.py", [str(out_docx), "--profile", "nbr14724"]).stdout)[0]
            pre = inv["abnt_auditoria"]["estrutura_pre_textual"]
            self.assertFalse(pre["has_capa"], f"capa: false produced Capa: {pre}")
            self.assertFalse(pre["has_folha_rosto"], f"folha_rosto: false produced Folha de Rosto: {pre}")
            self.assertFalse(pre["has_sumario"], f"sumario: false produced Sumário: {pre}")

    def test_regression_bug_missing_styles_xml_registers_rels_and_content_types(self) -> None:
        """Bug: apply_abnt.py creating word/styles.xml omits relationship in document.xml.rels and Override in [Content_Types].xml."""
        with tempfile.TemporaryDirectory(prefix="abnt_bug_st_") as tmp:
            tmp_dir = Path(tmp)
            base = tmp_dir / "base.docx"
            src = tmp_dir / "no_styles.docx"
            out = tmp_dir / "no_styles_out.docx"
            _build_synthetic_docx(base, [_make_p("1 INTRODUÇÃO", style_id="Heading1"), _make_p("Texto.")])
            from zipfile import ZIP_DEFLATED
            with ZipFile(base, "r") as zin, ZipFile(src, "w", ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    if info.filename == "word/styles.xml":
                        continue
                    data = zin.read(info.filename)
                    if info.filename == "[Content_Types].xml":
                        root = ET.fromstring(data)
                        for ov in list(root):
                            if ov.get("PartName") == "/word/styles.xml":
                                root.remove(ov)
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    elif info.filename == "word/_rels/document.xml.rels":
                        root = ET.fromstring(data)
                        for rel in list(root):
                            if rel.get("Target") == "styles.xml":
                                root.remove(rel)
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    zout.writestr(info.filename, data)

            _run_cli("apply_abnt.py", [str(src), "-o", str(out)])
            with DocxPackage(out) as pkg:
                self.assertTrue(pkg.part_exists("word/styles.xml"))
                rels_root, _ = pkg.get_xml("word/_rels/document.xml.rels")
                rel_targets = {rel.get("Target") for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")}
                self.assertIn("styles.xml", rel_targets)
                ct_root, _ = pkg.get_xml("[Content_Types].xml")
                ct_parts = {ov.get("PartName") for ov in ct_root.findall(f"{{{CT_NS}}}Override")}
                self.assertIn("/word/styles.xml", ct_parts)

    def test_regression_bug_create_abnt_bare_nbr14724_no_blank_page(self) -> None:
        """Bug: create_abnt.py with capa=False, folha_rosto=False, sumario=False inserts an empty page-1 section break."""
        with tempfile.TemporaryDirectory(prefix="abnt_bug_blank_") as tmp:
            tmp_dir = Path(tmp)
            spec_path = tmp_dir / "bare.json"
            out_docx = tmp_dir / "bare.docx"
            render_dir = tmp_dir / "render_bare"
            spec_path.write_text(
                json.dumps(
                    {
                        "profile": "nbr14724",
                        "capa": False,
                        "folha_rosto": False,
                        "sumario": False,
                        "title": "Documento Sem Pré-textuais",
                        "sections": [{"title": "Introdução", "blocks": ["Parágrafo único."]}],
                    }
                ),
                encoding="utf-8",
            )
            _run_cli("create_abnt.py", [str(spec_path), "-o", str(out_docx)])
            ren = json.loads(_run_cli("render_verify.py", [str(out_docx), "--output-dir", str(render_dir), "--dpi", "100"]).stdout)
            self.assertEqual(ren["page_count"], 1, f"Unexpected blank page emitted: page_count={ren['page_count']}")

    def test_edge_addin_prooferr_hyperlink_footnote_and_italic_split_refs(self) -> None:
        """Edge probe: mixed Zotero ADDIN + proofErr + hyperlink + footnote, and split italic ref titles + APÊNDICE/ANEXO."""
        with tempfile.TemporaryDirectory(prefix="abnt_edge_mix_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "mix.docx"
            out = tmp_dir / "mix_out.docx"

            p_mix = ET.Element(f"{W}p")
            ET.SubElement(ET.SubElement(p_mix, f"{W}r"), f"{W}t", {f"{XML}space": "preserve"}).text = "Segundo (SILVA"
            ET.SubElement(p_mix, f"{W}proofErr", {f"{W}type": "spellStart"})
            ET.SubElement(ET.SubElement(p_mix, f"{W}r"), f"{W}t", {f"{XML}space": "preserve"}).text = ", 2020) e "
            ET.SubElement(p_mix, f"{W}proofErr", {f"{W}type": "spellEnd"})
            # Single-run begin/instr/separate Zotero ADDIN
            r_z = ET.SubElement(p_mix, f"{W}r")
            ET.SubElement(r_z, f"{W}fldChar", {f"{W}fldCharType": "begin"})
            it_z = ET.SubElement(r_z, f"{W}instrText", {f"{XML}space": "preserve"})
            it_z.text = ' ADDIN ZOTERO_ITEM CSL_CITATION {"id":"z1"} '
            ET.SubElement(r_z, f"{W}fldChar", {f"{W}fldCharType": "separate"})
            r_zd = ET.SubElement(p_mix, f"{W}r")
            ET.SubElement(ET.SubElement(r_zd, f"{W}rPr"), f"{W}color", {f"{W}val": "FF0000"})
            ET.SubElement(r_zd, f"{W}t").text = "(ZOTERO_RAW, 2021)"
            ET.SubElement(ET.SubElement(p_mix, f"{W}r"), f"{W}fldChar", {f"{W}fldCharType": "end"})
            ET.SubElement(ET.SubElement(p_mix, f"{W}r"), f"{W}t", {f"{XML}space": "preserve"}).text = " conforme "
            hl = ET.SubElement(p_mix, f"{W}hyperlink", {f"{R}id": "rIdLink1"})
            ET.SubElement(ET.SubElement(hl, f"{W}r"), f"{W}t").text = "(SOUZA, 2022)"
            ET.SubElement(ET.SubElement(p_mix, f"{W}r"), f"{W}footnoteReference", {f"{W}id": "1"})

            # Italicized title split across multiple runs in REFERÊNCIAS
            p_ref = ET.Element(f"{W}p")
            ET.SubElement(ET.SubElement(p_ref, f"{W}r"), f"{W}t", {f"{XML}space": "preserve"}).text = "SILVA, João. "
            for part in ("Título ", "em ", "itálico"):
                ri = ET.SubElement(p_ref, f"{W}r")
                ET.SubElement(ET.SubElement(ri, f"{W}rPr"), f"{W}i")
                ET.SubElement(ri, f"{W}t", {f"{XML}space": "preserve"}).text = part
            ET.SubElement(ET.SubElement(p_ref, f"{W}r"), f"{W}t", {f"{XML}space": "preserve"}).text = ". São Paulo: Ed, 2020"

            _build_synthetic_docx(
                src,
                [
                    _make_p("1 INTRODUÇÃO", style_id="Heading1"),
                    p_mix,
                    _make_p("REFERÊNCIAS", style_id="Heading1"),
                    p_ref,
                    _make_p(""),
                    _make_p("APÊNDICE A — Instrumento"),
                    _make_p("ANEXO A — Normativa"),
                ],
                footnotes=[(1, "Nota com (SILVA, 2020).")],
                hyperlink_url="https://example.org",
            )

            _run_cli("apply_abnt.py", [str(src), "-o", str(out), "--normalize-citations", "--fix-references"])
            val = json.loads(_run_cli("validate_docx.py", [str(out), "--original", str(src)]).stdout)
            self.assertTrue(val["valid"], val["errors"])

            with DocxPackage(out) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                texts = [paragraph_full_text(p) for p in doc_root.iter(f"{W}p")]
                joined = "\n".join(texts)
                self.assertIn("(Silva, 2020)", joined)
                self.assertIn("(ZOTERO_RAW, 2021)", joined)
                self.assertIn("(Souza, 2022)", joined)
                self.assertIn("SILVA, João. Título em itálico. São Paulo: Ed, 2020.", joined)
                # Italic preserved on merged title run
                ref_p = next(p for p in doc_root.iter(f"{W}p") if "Título em itálico" in paragraph_full_text(p))
                self.assertTrue(any(r.find(f"{W}rPr/{W}i") is not None for r in ref_p.findall(f"{W}r")))
                # APÊNDICE A and ANEXO A not tagged as ReferenciaABNT
                for lbl in ("APÊNDICE A — Instrumento", "ANEXO A — Normativa"):
                    p_post = next(p for p in doc_root.iter(f"{W}p") if paragraph_full_text(p).strip() == lbl)
                    st = p_post.find(f"{W}pPr/{W}pStyle")
                    self.assertTrue(st is None or st.get(f"{W}val") != "ReferenciaABNT")

    def test_edge_backslash_zip_and_extended_mc_ignorable(self) -> None:
        """Edge probe: Windows backslash ZIP entries & extended mc:Ignorable='w14 w15 w16se w16cid wp14'."""
        with tempfile.TemporaryDirectory(prefix="abnt_edge_bs_") as tmp:
            tmp_dir = Path(tmp)
            clean_src = tmp_dir / "clean.docx"
            bs_src = tmp_dir / "backslash.docx"
            out = tmp_dir / "clean_out.docx"
            _build_synthetic_docx(
                clean_src,
                [_make_p("1 INTRODUÇÃO", style_id="Heading1"), _make_p("Texto.")],
                extra_doc_prefixes={"w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid"},
                mc_ignorable="w14 w15 w16se w16cid wp14",
            )
            from zipfile import ZIP_DEFLATED
            with ZipFile(clean_src, "r") as zin, ZipFile(bs_src, "w", ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    zout.writestr(info.filename.replace("/", "\\"), zin.read(info.filename))

            # validate_docx rejects backslash ZIP
            v_bs = _run_cli("validate_docx.py", [str(bs_src)], check=False)
            self.assertNotEqual(v_bs.returncode, 0)
            self.assertFalse(json.loads(v_bs.stdout)["valid"])

            # apply_abnt normalizes backslash ZIP into valid forward-slash output & preserves mc:Ignorable
            _run_cli("apply_abnt.py", [str(bs_src), "-o", str(out), "--page-numbers", "--insert-toc"])
            v_out = json.loads(_run_cli("validate_docx.py", [str(out)]).stdout)
            self.assertTrue(v_out["valid"], v_out["errors"])
            with DocxPackage(out) as pkg:
                meta = capture_xml_meta(pkg.read_bytes("word/document.xml"))
                self.assertEqual(meta.ignorable, "w14 w15 w16se w16cid wp14")
                self.assertIn("w16cid", meta.prefix_to_uri)

    def test_edge_cli_boundaries_default_o_fix_out_and_validator_rejections(self) -> None:
        """Edge probe: default -o (<stem>-ABNT.docx), check_citations --fix-out, and validate_docx rejections."""
        with tempfile.TemporaryDirectory(prefix="abnt_edge_cli_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "trabalho.docx"
            _build_synthetic_docx(
                src,
                [
                    _make_p("1 INTRODUÇÃO", style_id="Heading1"),
                    _make_p("Conforme (SILVA, 2020)."),
                    _make_p("REFERÊNCIAS", style_id="Heading1"),
                    _make_p("SILVA, João. Obra. 2020."),
                ],
            )
            # Default -o omission -> trabalho-ABNT.docx
            _run_cli("apply_abnt.py", [str(src)])
            self.assertTrue((tmp_dir / "trabalho-ABNT.docx").is_file())

            # check_citations.py --fix-out + --format md
            fix_out = tmp_dir / "fixed.docx"
            proc_fix = _run_cli("check_citations.py", [str(src), "--fix-out", str(fix_out), "--format", "md"])
            self.assertIn("# Auditoria de Citações e Referências", proc_fix.stdout)
            with DocxPackage(fix_out) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                self.assertIn("(Silva, 2020)", "\n".join(paragraph_full_text(p) for p in doc_root.iter(f"{W}p")))

            # Corrupted ZIP rejected
            bad_zip = tmp_dir / "corrupt.docx"
            bad_zip.write_bytes(b"corrupted-not-a-zip")
            self.assertNotEqual(_run_cli("validate_docx.py", [str(bad_zip)], check=False).returncode, 0)

            # Dangling rId rejected
            dang = tmp_dir / "dangling.docx"
            with DocxPackage(src) as pkg:
                rels, meta = pkg.get_xml("word/_rels/document.xml.rels")
                ET.SubElement(rels, f"{{{PKG_REL_NS}}}Relationship", {"Id": "rId999", "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", "Target": "missing_hdr.xml"})
                pkg.set_xml("word/_rels/document.xml.rels", rels, meta)
                pkg.save(dang)
            self.assertNotEqual(_run_cli("validate_docx.py", [str(dang)], check=False).returncode, 0)

            # Out-of-order w:pPr rejected
            ooo = tmp_dir / "ooo.docx"
            with DocxPackage(src) as pkg:
                doc_root, meta = pkg.get_xml("word/document.xml")
                p = doc_root.find(f".//{W}body/{W}p")
                ppr = p.find(f"{W}pPr")
                for ch in list(ppr):
                    ppr.remove(ch)
                ET.SubElement(ppr, f"{W}jc", {f"{W}val": "left"})
                ET.SubElement(ppr, f"{W}pStyle", {f"{W}val": "Heading1"})
                pkg.set_xml("word/document.xml", doc_root, meta)
                pkg.save(ooo)
            self.assertNotEqual(_run_cli("validate_docx.py", [str(ooo)], check=False).returncode, 0)

    def test_regression_gate2_hyphenated_surname_normalization(self) -> None:
        """Gate 2 regression: hyphenated uppercase surname (SANTOS-SILVA, 2020) -> (Santos-Silva, 2020)."""
        with tempfile.TemporaryDirectory(prefix="abnt_g2_hyph_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "hyph.docx"
            out = tmp_dir / "hyph_out.docx"
            _build_synthetic_docx(
                src,
                [
                    _make_p("1 INTRODUÇÃO", style_id="Heading1"),
                    _make_p("Conforme (SANTOS-SILVA, 2020) e (D'ÁVILA, 2021)."),
                    _make_p("REFERÊNCIAS", style_id="Heading1"),
                    _make_p("SANTOS-SILVA, Maria. Estudo aplicado. São Paulo: Ed, 2020."),
                    _make_p("D'ÁVILA, João. Pesquisa regional. Rio de Janeiro: Ed, 2021."),
                ],
            )
            audit = json.loads(_run_cli("check_citations.py", [str(src), "--format", "json"]).stdout)
            self.assertEqual(audit["citacoes_sem_referencia"], [])
            proposals = {item["original"]: item["proposta"] for item in audit["chamadas_caixa_alta_legada"]}
            self.assertEqual(proposals.get("(SANTOS-SILVA, 2020)"), "(Santos-Silva, 2020)")
            self.assertEqual(proposals.get("(D'ÁVILA, 2021)"), "(D'Ávila, 2021)")

            _run_cli("apply_abnt.py", [str(src), "-o", str(out), "--normalize-citations"])
            with DocxPackage(out) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                joined = "\n".join(paragraph_full_text(p) for p in doc_root.iter(f"{W}p"))
                self.assertIn("(Santos-Silva, 2020)", joined)
                self.assertNotIn("(Santos-SILVA, 2020)", joined)
                self.assertIn("(D'Ávila, 2021)", joined)

    def test_regression_gate2_create_abnt_landscape_and_ufrj_ficha_edge_cases(self) -> None:
        """Gate 2 regression: nbr6022 mixed landscape, ufrj ficha without resumo/sumario, and sections[0] landscape."""
        with tempfile.TemporaryDirectory(prefix="abnt_g2_land_") as tmp:
            tmp_dir = Path(tmp)

            # A. nbr6022 with sections[0] portrait + sections[1] landscape -> sections[0] gets start=1, no blank pages
            spec_6022 = {
                "profile": "nbr6022",
                "title": "Artigo com seção paisagem",
                "author": "Ana Lima",
                "sections": [
                    {"title": "Introdução", "level": 1, "blocks": ["Texto inicial em retrato."]},
                    {"title": "Dados em Paisagem", "level": 1, "landscape": True, "blocks": ["Conteúdo em paisagem."]},
                ],
            }
            p_6022 = tmp_dir / "art_land.json"
            out_6022 = tmp_dir / "art_land.docx"
            ren_6022 = tmp_dir / "ren_6022"
            p_6022.write_text(json.dumps(spec_6022, ensure_ascii=False), encoding="utf-8")
            _run_cli("create_abnt.py", [str(p_6022), "-o", str(out_6022)])
            inv_6022 = json.loads(_run_cli("inventario.py", [str(out_6022), "--profile", "nbr6022"]).stdout)[0]
            secs_6022 = inv_6022["abnt_auditoria"]["secoes"]
            self.assertEqual(len(secs_6022), 2)
            self.assertEqual(secs_6022[0]["orientacao"], "portrait")
            self.assertEqual(secs_6022[0]["pg_num_start"], 1)
            self.assertTrue(secs_6022[0]["tem_campo_page"])
            self.assertEqual(secs_6022[1]["orientacao"], "landscape")
            self.assertTrue(secs_6022[1]["tem_campo_page"])
            man_6022 = json.loads(_run_cli("render_verify.py", [str(out_6022), "--output-dir", str(ren_6022), "--dpi", "100"]).stdout)
            self.assertEqual(man_6022["page_count"], 2)

            # B. ufrj with ficha_catalografica and NO resumo/abstract/sumario -> no blank page, textual_sects[0] gets start=2
            spec_ufrj = {
                "profile": "ufrj",
                "institution": "Universidade Federal do Rio de Janeiro",
                "author": "Pedro Rocha",
                "title": "Dissertação sem resumo",
                "natureza": "Dissertação apresentada ao Programa de Pós-Graduação da UFRJ.",
                "capa": True,
                "folha_rosto": True,
                "sumario": False,
                "ficha_catalografica": {"body": "Rocha, Pedro. Dissertação. UFRJ, 2025.", "cdd": "CDD 001.4"},
                "sections": [
                    {"title": "Introdução", "level": 1, "blocks": ["Primeiro parágrafo textual."]},
                ],
            }
            p_ufrj = tmp_dir / "ufrj_min.json"
            out_ufrj = tmp_dir / "ufrj_min.docx"
            ren_ufrj = tmp_dir / "ren_ufrj"
            p_ufrj.write_text(json.dumps(spec_ufrj, ensure_ascii=False), encoding="utf-8")
            _run_cli("create_abnt.py", [str(p_ufrj), "-o", str(out_ufrj)])
            inv_ufrj = json.loads(_run_cli("inventario.py", [str(out_ufrj), "--profile", "ufrj"]).stdout)[0]
            secs_ufrj = inv_ufrj["abnt_auditoria"]["secoes"]
            self.assertEqual(len(secs_ufrj), 4)
            self.assertIsNone(secs_ufrj[0]["pg_num_start"])
            self.assertFalse(secs_ufrj[0]["tem_campo_page"])
            self.assertEqual(secs_ufrj[1]["pg_num_start"], 1)
            self.assertFalse(secs_ufrj[1]["tem_campo_page"])
            self.assertEqual(secs_ufrj[2]["pg_num_start"], 1)
            self.assertFalse(secs_ufrj[2]["tem_campo_page"])
            self.assertEqual(secs_ufrj[3]["pg_num_start"], 2)
            self.assertTrue(secs_ufrj[3]["tem_campo_page"])
            man_ufrj = json.loads(_run_cli("render_verify.py", [str(out_ufrj), "--output-dir", str(ren_ufrj), "--dpi", "100"]).stdout)
            self.assertEqual(man_ufrj["page_count"], 4)

            # C. sections[0] with landscape=True and no pre-textuais -> no phantom blank portrait page before section 1
            spec_l0 = {
                "profile": "nbr14724",
                "capa": False,
                "folha_rosto": False,
                "sumario": False,
                "title": "Tabela Inicial",
                "sections": [
                    {"title": "Quadro Geral", "level": 1, "landscape": True, "blocks": ["Conteúdo inicial em paisagem."]},
                ],
            }
            p_l0 = tmp_dir / "land0.json"
            out_l0 = tmp_dir / "land0.docx"
            ren_l0 = tmp_dir / "ren_l0"
            p_l0.write_text(json.dumps(spec_l0, ensure_ascii=False), encoding="utf-8")
            _run_cli("create_abnt.py", [str(p_l0), "-o", str(out_l0)])
            inv_l0 = json.loads(_run_cli("inventario.py", [str(out_l0), "--profile", "nbr14724"]).stdout)[0]
            secs_l0 = inv_l0["abnt_auditoria"]["secoes"]
            self.assertEqual(len(secs_l0), 1)
            self.assertEqual(secs_l0[0]["orientacao"], "landscape")
            self.assertEqual(secs_l0[0]["pg_num_start"], 1)
            self.assertTrue(secs_l0[0]["tem_campo_page"])
            man_l0 = json.loads(_run_cli("render_verify.py", [str(out_l0), "--output-dir", str(ren_l0), "--dpi", "100"]).stdout)
            self.assertEqual(man_l0["page_count"], 1)

    def test_regression_gate2_apply_abnt_clears_stale_titlepg_and_footer_ref(self) -> None:
        """Gate 2 regression: apply_abnt.py --page-numbers clears stale <w:titlePg/> and <w:footerReference>."""
        with tempfile.TemporaryDirectory(prefix="abnt_g2_ftr_") as tmp:
            tmp_dir = Path(tmp)
            src = tmp_dir / "stale_hdr.docx"
            out = tmp_dir / "stale_hdr_out.docx"
            ren_dir = tmp_dir / "ren_stale"

            _build_synthetic_docx(
                src,
                [
                    _make_p("UNIVERSIDADE TESTE", jc="center"),
                    _make_p("AUTOR TESTE", jc="center", trailing_page_break=True),
                    _make_p("AUTOR TESTE", jc="center"),
                    _make_p("Monografia apresentada ao curso como requisito parcial.", left_indent=4536, trailing_page_break=True),
                    _make_p("1 INTRODUÇÃO", style_id="Heading1"),
                    _make_p("Texto introdutório da primeira página textual."),
                ],
            )
            # Inject a valid word/footer1.xml + relationship + <w:footerReference> + <w:titlePg/> into final sectPr
            with DocxPackage(src) as pkg:
                ftr_root = ET.Element(f"{W}ftr")
                p_f = ET.SubElement(ftr_root, f"{W}p")
                ET.SubElement(ET.SubElement(p_f, f"{W}r"), f"{W}t").text = "Rodapé legado"
                pkg.set_xml("word/footer1.xml", ftr_root, XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes"))

                ct_root, ct_meta = pkg.get_xml("[Content_Types].xml")
                ET.SubElement(
                    ct_root,
                    f"{{{CT_NS}}}Override",
                    {"PartName": "/word/footer1.xml", "ContentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"},
                )
                pkg.set_xml("[Content_Types].xml", ct_root, ct_meta)

                rels_root, rels_meta = pkg.get_xml("word/_rels/document.xml.rels")
                ET.SubElement(
                    rels_root,
                    f"{{{PKG_REL_NS}}}Relationship",
                    {"Id": "rIdFtr1", "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", "Target": "footer1.xml"},
                )
                pkg.set_xml("word/_rels/document.xml.rels", rels_root, rels_meta)

                doc_root, doc_meta = pkg.get_xml("word/document.xml")
                final_sp = doc_root.find(f"{W}body/{W}sectPr")
                set_child_ordered(final_sp, ET.Element(f"{W}footerReference", {f"{W}type": "default", f"{R}id": "rIdFtr1"}), SECTPR_ORDER)
                set_child_ordered(final_sp, ET.Element(f"{W}titlePg"), SECTPR_ORDER)
                pkg.set_xml("word/document.xml", doc_root, doc_meta)
                pkg.save(src)

            proc = _run_cli("apply_abnt.py", [str(src), "-o", str(out), "--profile", "nbr14724", "--page-numbers"], check=False)
            self.assertEqual(proc.returncode, 0, f"apply_abnt.py failed clearing stale footerReference/titlePg:\n{proc.stderr}")

            with DocxPackage(out) as pkg:
                doc_root, _ = pkg.get_xml("word/document.xml")
                for sp in doc_root.iter(f"{W}sectPr"):
                    self.assertIsNone(sp.find(f"{W}titlePg"))
                    self.assertEqual(sp.findall(f"{W}footerReference"), [])

            inv = json.loads(_run_cli("inventario.py", [str(out), "--profile", "nbr14724"]).stdout)[0]
            secs = inv["abnt_auditoria"]["secoes"]
            self.assertTrue(secs[-1]["tem_campo_page"])
            self.assertEqual(secs[-1]["rodapes"], [])

            man = json.loads(_run_cli("render_verify.py", [str(out), "--output-dir", str(ren_dir), "--dpi", "100", "--emit-pdf"]).stdout)
            self.assertEqual(man["page_count"], 3)
            pdftotext_bin = shutil.which("pdftotext")
            if pdftotext_bin:
                txt_out = subprocess.run([pdftotext_bin, man["pdf_path"], "-"], capture_output=True, text=True, check=True).stdout
                pages = [p for p in txt_out.split("\f") if p.strip()]
                self.assertEqual(len(pages), 3)
                self.assertRegex(pages[2], r"\b2\b")
                self.assertNotIn("Rodapé legado", pages[2])


if __name__ == "__main__":
    unittest.main()
