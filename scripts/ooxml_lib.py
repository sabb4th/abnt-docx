"""Core stdlib-only OOXML manipulation engine for abnt-docx.

Provides safe ZIP packaging, per-part namespace & mc:Ignorable preservation,
schema-ordered element builders, run coalescing, logical text span mapping
(preserving ADDIN reference-manager fields), and header/footer/settings helpers.
"""
from __future__ import annotations

import copy
import html
import os
import posixpath
import re
import shutil
import tempfile
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

# ---------------------------------------------------------------------------
# OOXML Namespaces & Constants
# ---------------------------------------------------------------------------

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
XML_NS = "http://www.w3.org/XML/1998/namespace"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
W16_NS = "http://schemas.microsoft.com/office/word/2018/wordml"
W16SE_NS = "http://schemas.microsoft.com/office/word/2015/wordml/symex"
W16CID_NS = "http://schemas.microsoft.com/office/word/2016/wordml/cid"
WP14_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"
MC = f"{{{MC_NS}}}"
XML = f"{{{XML_NS}}}"
M = f"{{{M_NS}}}"
CT = f"{{{CT_NS}}}"
PKG_REL = f"{{{PKG_REL_NS}}}"

STANDARD_PREFIX_TO_URI: Dict[str, str] = {
    "w": W_NS,
    "r": R_NS,
    "mc": MC_NS,
    "m": M_NS,
    "wp": WP_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "v": V_NS,
    "o": O_NS,
    "w14": W14_NS,
    "w15": W15_NS,
    "w16": W16_NS,
    "w16se": W16SE_NS,
    "w16cid": W16CID_NS,
    "wp14": WP14_NS,
}
STANDARD_URI_TO_PREFIX: Dict[str, str] = {v: k for k, v in STANDARD_PREFIX_TO_URI.items()}

REL_TYPE_HEADER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
REL_TYPE_FOOTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
REL_TYPE_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
REL_TYPE_SETTINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings"
REL_TYPE_NUMBERING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
REL_TYPE_FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
REL_TYPE_OFFICE_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"

CT_HEADER = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
CT_FOOTER = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
CT_STYLES = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
CT_SETTINGS = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"
CT_NUMBERING = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
CT_FOOTNOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
CT_DOCUMENT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"

# Measurements
A4_WIDTH_TWIPS = 11906
A4_HEIGHT_TWIPS = 16838
A4_LANDSCAPE_WIDTH_TWIPS = 16838
A4_LANDSCAPE_HEIGHT_TWIPS = 11906

CM_3_TWIPS = 1701
CM_2_TWIPS = 1134
INDENT_125_CM = 709
INDENT_4_CM = 2268
INDENT_NATUREZA_CM = 4536

LINE_15 = 360
LINE_10 = 240
FONT_12PT = 24
FONT_11PT = 22
FONT_10PT = 20
BLACK = "000000"

TWIPS_PER_CM = 566.9291338582677

# ---------------------------------------------------------------------------
# Strict OOXML Element Schema Orders
# ---------------------------------------------------------------------------

PPR_ORDER: List[str] = [
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
]

RPR_ORDER: List[str] = [
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
    "rPrChange",
]

SECTPR_ORDER: List[str] = [
    "headerReference",
    "footerReference",
    "footnotePr",
    "endnotePr",
    "type",
    "pgSz",
    "pgMar",
    "paperSrc",
    "pgBorders",
    "lnNumType",
    "pgNumType",
    "cols",
    "formProt",
    "vAlign",
    "noEndnote",
    "titlePg",
    "textDirection",
    "bidi",
    "rtlGutter",
    "docGrid",
    "printerSettings",
    "sectPrChange",
]

STYLE_ORDER: List[str] = [
    "name",
    "aliases",
    "basedOn",
    "next",
    "link",
    "autoRedefine",
    "hidden",
    "uiPriority",
    "semiHidden",
    "unhideWhenUsed",
    "qFormat",
    "locked",
    "personal",
    "personalCompose",
    "personalReply",
    "rsid",
    "pPr",
    "rPr",
    "tblPr",
    "trPr",
    "tcPr",
    "tblStylePr",
]

SETTINGS_ORDER: List[str] = [
    "writeProtection",
    "view",
    "zoom",
    "removePersonalInformation",
    "removeDateAndTime",
    "doNotDisplayPageBoundaries",
    "displayBackgroundShape",
    "printPostScriptOverText",
    "printFractionalCharacterWidth",
    "printFormsData",
    "embedTrueTypeFonts",
    "embedSystemFonts",
    "saveSubsetFonts",
    "saveFormsData",
    "mirrorMargins",
    "alignBordersAndEdges",
    "evenAndOddHeaders",
    "bookFoldRevPrinting",
    "bookFoldPrinting",
    "bookFoldPrintingSheets",
    "proofState",
    "stylePaneFormatFilter",
    "stylePaneSortMethod",
    "documentType",
    "mailMerge",
    "revisionView",
    "trackRevisions",
    "doNotTrackMoves",
    "doNotTrackFormatting",
    "documentProtection",
    "autoFormatOverride",
    "styleLockTheme",
    "styleLockQFSet",
    "defaultTabStop",
    "autoHyphenation",
    "consecutiveHyphenLimit",
    "hyphenationZone",
    "doNotHyphenateCaps",
    "showEnvelope",
    "summaryLength",
    "clickAndTypeStyle",
    "defaultTableStyle",
    "evenAndOddHeaders",
    "characterSpacingControl",
    "doNotExpandShiftReturn",
    "doNotUseHTMLParagraphAutoSpacing",
    "updateFields",
    "hdrShapeDefaults",
    "footnotePr",
    "endnotePr",
    "compat",
    "docVars",
    "rsids",
    "mathPr",
    "uiCompat97To2003",
    "attachedSchema",
    "themeFontLang",
    "clrSchemeMapping",
    "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures",
    "compatSetting",
    "decimalSymbol",
    "listSeparator",
]

# ---------------------------------------------------------------------------
# Profile Matrix
# ---------------------------------------------------------------------------

PROFILE_CONFIGS: Dict[str, Dict[str, Any]] = {
    "nbr14724": {
        "name": "nbr14724",
        "label": "ABNT NBR 14724 (Trabalho Acadêmico: TCC, Monografia, Dissertação, Tese)",
        "body_line_spacing": LINE_15,
        "abstract_line_spacing": LINE_10,
        "abstract_min_words": 150,
        "abstract_max_words": 500,
        "has_cover": True,
        "has_folha_rosto": True,
        "has_toc": True,
        "pagination_mode": "three_part",
        "ficha_excluded": False,
        "require_institution_cover": False,
    },
    "ufrj": {
        "name": "ufrj",
        "label": "UFRJ SiBI 9ª ed. 2026 (NBR 14724 + particularidades UFRJ)",
        "body_line_spacing": LINE_15,
        "abstract_line_spacing": LINE_15,
        "abstract_min_words": 150,
        "abstract_max_words": 500,
        "has_cover": True,
        "has_folha_rosto": True,
        "has_toc": True,
        "pagination_mode": "three_part_ufrj",
        "ficha_excluded": True,
        "require_institution_cover": True,
    },
    "nbr6022": {
        "name": "nbr6022",
        "label": "ABNT NBR 6022:2018 (Artigo Científico)",
        "body_line_spacing": LINE_15,
        "abstract_line_spacing": LINE_10,
        "abstract_min_words": 100,
        "abstract_max_words": 250,
        "has_cover": False,
        "has_folha_rosto": False,
        "has_toc": False,
        "pagination_mode": "first_page_visible",
        "ficha_excluded": False,
        "require_institution_cover": False,
    },
    "nbr15287": {
        "name": "nbr15287",
        "label": "ABNT NBR 15287:2025 (Projeto de Pesquisa)",
        "body_line_spacing": LINE_15,
        "abstract_line_spacing": LINE_10,
        "abstract_min_words": 150,
        "abstract_max_words": 500,
        "has_cover": False,
        "has_folha_rosto": True,
        "has_toc": True,
        "pagination_mode": "three_part",
        "ficha_excluded": False,
        "require_institution_cover": False,
    },
    "nbr10719": {
        "name": "nbr10719",
        "label": "ABNT NBR 10719:2015 (Relatório Técnico e/ou Científico)",
        "body_line_spacing": LINE_10,
        "abstract_line_spacing": LINE_10,
        "abstract_min_words": 150,
        "abstract_max_words": 500,
        "has_cover": False,
        "has_folha_rosto": True,
        "has_toc": True,
        "pagination_mode": "three_part",
        "ficha_excluded": False,
        "require_institution_cover": False,
    },
}

VALID_PROFILES = tuple(PROFILE_CONFIGS.keys())


def cm_to_twips(cm: float) -> int:
    return int(round(cm * TWIPS_PER_CM))


def twips_to_cm(twips: int) -> float:
    return round(twips / TWIPS_PER_CM, 2)


def local_name(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def split_qname(tag: str) -> Tuple[Optional[str], str]:
    if tag.startswith("{"):
        uri, local = tag[1:].split("}", 1)
        return uri, local
    return None, tag


def qn(prefix: str, local: str) -> str:
    uri = STANDARD_PREFIX_TO_URI.get(prefix)
    if uri:
        return f"{{{uri}}}{local}"
    raise KeyError(f"Unknown OOXML prefix: {prefix}")


# ---------------------------------------------------------------------------
# Per-Part Namespace & mc:Ignorable Capture + Collision-Free Serialization
# ---------------------------------------------------------------------------

_XML_DECL_RE = re.compile(r"^\s*(?:<\?xml\s+([^?]*?)\?>)?", re.DOTALL)
_ROOT_START_TAG_RE = re.compile(
    r"<([A-Za-z_][\w.-]*(?::[A-Za-z_][\w.-]*)?)((?:\s+[^>\"']*(?:\"[^\"]*\"|'[^']*'))*\s*)/?>",
    re.DOTALL,
)
_XMLNS_DECL_RE = re.compile(
    r"""\bxmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*(?:"([^"]*)"|'([^']*)')"""
)


@dataclass
class XmlPartMeta:
    default_ns: Optional[str] = None
    prefix_to_uri: Dict[str, str] = field(default_factory=dict)
    ignorable: Optional[str] = None
    standalone: Optional[str] = "yes"
    encoding: str = "UTF-8"


def _strip_comments_and_pis(text: str) -> str:
    pos = 0
    n = len(text)
    if text.startswith("\ufeff"):
        pos = 1
    while pos < n:
        while pos < n and text[pos].isspace():
            pos += 1
        if text.startswith("<?", pos):
            end = text.find("?>", pos + 2)
            if end == -1:
                break
            pos = end + 2
        elif text.startswith("<!--", pos):
            end = text.find("-->", pos + 4)
            if end == -1:
                break
            pos = end + 3
        elif text.startswith("<!", pos):
            end = text.find(">", pos + 2)
            if end == -1:
                break
            pos = end + 1
        else:
            break
    return text[pos:]


def capture_xml_meta(raw_bytes: bytes) -> XmlPartMeta:
    """Capture original xmlns/xmlns:* declarations and mc:Ignorable from raw XML bytes."""
    text = raw_bytes.decode("utf-8", errors="replace")
    meta = XmlPartMeta()
    m_decl = _XML_DECL_RE.match(text)
    if m_decl and m_decl.group(1):
        decl = m_decl.group(1)
        m_sa = re.search(r"""standalone\s*=\s*["'](yes|no)["']""", decl)
        if m_sa:
            meta.standalone = m_sa.group(1)
        else:
            meta.standalone = None
        m_enc = re.search(r"""encoding\s*=\s*["']([^"']+)["']""", decl)
        if m_enc:
            meta.encoding = m_enc.group(1)

    body = _strip_comments_and_pis(text)
    m_root = _ROOT_START_TAG_RE.match(body)
    if m_root:
        attrs_str = m_root.group(2)
        for m_ns in _XMLNS_DECL_RE.finditer(attrs_str):
            prefix = m_ns.group(1)
            uri = m_ns.group(2) if m_ns.group(2) is not None else (m_ns.group(3) or "")
            if prefix is None:
                meta.default_ns = uri
            else:
                meta.prefix_to_uri[prefix] = uri
        m_ign = re.search(
            r"""\bmc:Ignorable\s*=\s*(?:"([^"]*)"|'([^']*)')""", attrs_str
        )
        if m_ign:
            meta.ignorable = m_ign.group(1) if m_ign.group(1) is not None else m_ign.group(2)
    return meta


def parse_xml_bytes(raw_bytes: bytes) -> Tuple[ET.Element, XmlPartMeta]:
    meta = capture_xml_meta(raw_bytes)
    root = ET.fromstring(raw_bytes)
    if meta.ignorable is None:
        ign = root.get(f"{MC}Ignorable")
        if ign is not None:
            meta.ignorable = ign
    return root, meta


def _escape_text(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def _escape_attr(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("\r", "&#xD;")
        .replace("\n", "&#xA;")
        .replace("\t", "&#x9;")
    )


def serialize_xml(root: ET.Element, meta: Optional[XmlPartMeta] = None) -> bytes:
    """Serialize ET.Element without global ET.register_namespace collisions.

    Preserves all per-part xmlns/xmlns:* declarations and mc:Ignorable prefixes.
    """
    if meta is None:
        meta = XmlPartMeta()

    default_ns = meta.default_ns
    prefix_to_uri: Dict[str, str] = dict(meta.prefix_to_uri)
    uri_to_prefix: Dict[str, str] = {}
    for pfx, uri in prefix_to_uri.items():
        if uri not in uri_to_prefix:
            uri_to_prefix[uri] = pfx

    # Ensure root element's own namespace is declared properly
    root_uri, _ = split_qname(root.tag)
    if root_uri and root_uri != default_ns and root_uri not in uri_to_prefix:
        pfx = STANDARD_URI_TO_PREFIX.get(root_uri)
        if pfx and pfx not in prefix_to_uri:
            prefix_to_uri[pfx] = root_uri
            uri_to_prefix[root_uri] = pfx
        elif default_ns is None:
            default_ns = root_uri

    # Ensure mc:Ignorable tokens remain bound on root
    ignorable_val = root.get(f"{MC}Ignorable") or meta.ignorable
    if ignorable_val:
        if f"{MC}Ignorable" not in root.attrib:
            root.set(f"{MC}Ignorable", ignorable_val)
        for token in ignorable_val.split():
            if token not in prefix_to_uri and token in STANDARD_PREFIX_TO_URI:
                uri = STANDARD_PREFIX_TO_URI[token]
                prefix_to_uri[token] = uri
                if uri not in uri_to_prefix:
                    uri_to_prefix[uri] = token

    ns_counter = 0

    def ensure_uri(uri: str, is_attr: bool) -> str:
        nonlocal ns_counter
        if uri == XML_NS:
            return "xml"
        if not is_attr and uri == default_ns:
            return ""
        if uri in uri_to_prefix:
            return uri_to_prefix[uri]
        cand = STANDARD_URI_TO_PREFIX.get(uri)
        if cand and cand not in prefix_to_uri:
            prefix_to_uri[cand] = uri
            uri_to_prefix[uri] = cand
            return cand
        while True:
            cand = f"ns{ns_counter}"
            ns_counter += 1
            if cand not in prefix_to_uri:
                prefix_to_uri[cand] = uri
                uri_to_prefix[uri] = cand
                return cand

    # Pre-scan entire tree so all needed xmlns declarations appear on root
    for elem in root.iter():
        e_uri, _ = split_qname(elem.tag)
        if e_uri:
            ensure_uri(e_uri, is_attr=False)
        for attr_key in elem.attrib:
            a_uri, _ = split_qname(attr_key)
            if a_uri:
                ensure_uri(a_uri, is_attr=True)

    def fmt_elem_name(tag: str) -> str:
        uri, local = split_qname(tag)
        if not uri or uri == default_ns:
            return local
        pfx = uri_to_prefix[uri]
        return f"{pfx}:{local}" if pfx else local

    def fmt_attr_name(attr_key: str) -> str:
        uri, local = split_qname(attr_key)
        if not uri:
            return local
        if uri == XML_NS:
            return f"xml:{local}"
        return f"{uri_to_prefix[uri]}:{local}"

    parts: List[str] = []
    if meta.standalone:
        parts.append(f'<?xml version="1.0" encoding="UTF-8" standalone="{meta.standalone}"?>\n')
    else:
        parts.append('<?xml version="1.0" encoding="UTF-8"?>\n')

    def write_elem(elem: ET.Element, is_root: bool = False) -> None:
        tag_str = fmt_elem_name(elem.tag)
        parts.append(f"<{tag_str}")
        if is_root:
            if default_ns is not None:
                parts.append(f' xmlns="{_escape_attr(default_ns)}"')
            for pfx, uri in prefix_to_uri.items():
                if pfx == "xml":
                    continue
                parts.append(f' xmlns:{pfx}="{_escape_attr(uri)}"')
        for k, v in elem.attrib.items():
            parts.append(f' {fmt_attr_name(k)}="{_escape_attr(v)}"')

        children = list(elem)
        if not children and elem.text is None:
            parts.append("/>")
        else:
            parts.append(">")
            if elem.text is not None:
                parts.append(_escape_text(elem.text))
            for ch in children:
                write_elem(ch, is_root=False)
                if ch.tail is not None:
                    parts.append(_escape_text(ch.tail))
            parts.append(f"</{tag_str}>")

    write_elem(root, is_root=True)
    return "".join(parts).encode("utf-8")


# ---------------------------------------------------------------------------
# Safe ZIP Operations & DocxPackage
# ---------------------------------------------------------------------------

def normalize_zip_member(name: str) -> str:
    norm = name.replace("\\", "/").lstrip("/")
    norm = posixpath.normpath(norm)
    if norm in ("", ".") or norm.startswith("../") or "/../" in f"/{norm}":
        raise ValueError(f"Unsafe ZIP member path: {name!r}")
    return norm


def safe_unpack(docx_path: str | Path, dest_dir: str | Path) -> List[str]:
    """Safely extract a .docx ZIP archive into dest_dir without path traversal."""
    dest_path = Path(dest_dir).resolve()
    dest_path.mkdir(parents=True, exist_ok=True)
    extracted: List[str] = []
    with ZipFile(docx_path, "r") as zf:
        for info in zf.infolist():
            # Reject symlinks
            if (info.external_attr >> 16) & 0o170000 == 0o120000:
                raise ValueError(f"Symlink ZIP entry rejected: {info.filename!r}")
            if info.is_dir():
                continue
            member = normalize_zip_member(info.filename)
            target = (dest_path / member).resolve()
            if dest_path not in target.parents and target != dest_path:
                raise ValueError(f"Path traversal detected for {info.filename!r}")
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info, "r") as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst)
            extracted.append(member)
    return extracted


def safe_pack(src_dir: str | Path, out_docx_path: str | Path) -> None:
    """Deterministically pack src_dir into a valid .docx archive using forward slashes."""
    src_path = Path(src_dir).resolve()
    out_path = Path(out_docx_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    files: List[Tuple[str, Path]] = []
    for root_dir, _, filenames in os.walk(src_path):
        for fname in filenames:
            full = Path(root_dir) / fname
            rel = full.relative_to(src_path).as_posix()
            files.append((rel, full))
    # Put [Content_Types].xml and _rels/.rels first, then deterministic sort
    files.sort(key=lambda item: (0 if item[0] == "[Content_Types].xml" else (1 if item[0] == "_rels/.rels" else 2), item[0]))

    tmp_fd, tmp_name = tempfile.mkstemp(prefix=".pack_", suffix=".docx", dir=str(out_path.parent))
    os.close(tmp_fd)
    try:
        with ZipFile(tmp_name, "w", compression=ZIP_DEFLATED) as zf:
            for arcname, full in files:
                zf.write(full, arcname=arcname)
        os.replace(tmp_name, out_path)
    except Exception:
        if os.path.exists(tmp_name):
            os.unlink(tmp_name)
        raise


class DocxPackage:
    """Context-managed unpacked DOCX workspace preserving untouched parts byte-for-byte."""

    def __init__(self, source_path: Optional[str | Path] = None) -> None:
        self.source_path = Path(source_path) if source_path else None
        self._tmpdir: Optional[tempfile.TemporaryDirectory[str]] = None
        self.workdir: Optional[Path] = None
        self._xml_cache: Dict[str, Tuple[ET.Element, XmlPartMeta]] = {}
        self._dirty_parts: set[str] = set()

    def __enter__(self) -> "DocxPackage":
        self._tmpdir = tempfile.TemporaryDirectory(prefix="abnt_docx_")
        self.workdir = Path(self._tmpdir.name)
        if self.source_path is not None:
            safe_unpack(self.source_path, self.workdir)
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.close()

    def close(self) -> None:
        if self._tmpdir is not None:
            self._tmpdir.cleanup()
            self._tmpdir = None
            self.workdir = None

    def _require_workdir(self) -> Path:
        if self.workdir is None:
            raise RuntimeError("DocxPackage must be opened as a context manager")
        return self.workdir

    def part_exists(self, part_name: str) -> bool:
        wd = self._require_workdir()
        norm = normalize_zip_member(part_name)
        return norm in self._xml_cache or (wd / norm).is_file()

    def list_parts(self) -> List[str]:
        wd = self._require_workdir()
        parts: set[str] = set(self._xml_cache.keys())
        for root_dir, _, filenames in os.walk(wd):
            for fn in filenames:
                rel = (Path(root_dir) / fn).relative_to(wd).as_posix()
                parts.add(rel)
        return sorted(parts)

    def read_bytes(self, part_name: str) -> bytes:
        wd = self._require_workdir()
        norm = normalize_zip_member(part_name)
        if norm in self._dirty_parts and norm in self._xml_cache:
            root, meta = self._xml_cache[norm]
            return serialize_xml(root, meta)
        return (wd / norm).read_bytes()

    def write_bytes(self, part_name: str, data: bytes) -> None:
        wd = self._require_workdir()
        norm = normalize_zip_member(part_name)
        target = wd / norm
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
        self._xml_cache.pop(norm, None)
        self._dirty_parts.discard(norm)

    def get_xml(self, part_name: str) -> Tuple[ET.Element, XmlPartMeta]:
        norm = normalize_zip_member(part_name)
        if norm not in self._xml_cache:
            raw = self.read_bytes(norm)
            self._xml_cache[norm] = parse_xml_bytes(raw)
        return self._xml_cache[norm]

    def set_xml(self, part_name: str, root: ET.Element, meta: Optional[XmlPartMeta] = None) -> None:
        norm = normalize_zip_member(part_name)
        if meta is None:
            if norm in self._xml_cache:
                meta = self._xml_cache[norm][1]
            else:
                meta = XmlPartMeta()
        self._xml_cache[norm] = (root, meta)
        self._dirty_parts.add(norm)

    def mark_dirty(self, part_name: str) -> None:
        norm = normalize_zip_member(part_name)
        if norm in self._xml_cache:
            self._dirty_parts.add(norm)

    def flush(self) -> None:
        wd = self._require_workdir()
        for norm in sorted(self._dirty_parts):
            root, meta = self._xml_cache[norm]
            data = serialize_xml(root, meta)
            target = wd / norm
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(data)
        self._dirty_parts.clear()

    def save(self, out_docx_path: str | Path) -> None:
        self.flush()
        safe_pack(self._require_workdir(), out_docx_path)


# ---------------------------------------------------------------------------
# Schema-Ordered Element Builders
# ---------------------------------------------------------------------------

def set_child_ordered(
    parent: ET.Element,
    child: ET.Element,
    order_list: Sequence[str],
    replace_existing: bool = True,
) -> ET.Element:
    """Insert or replace child inside parent strictly following OOXML order_list."""
    child_local = local_name(child.tag)
    order_map = {name: idx for idx, name in enumerate(order_list)}
    target_rank = order_map.get(child_local, len(order_list))

    if replace_existing:
        for existing in list(parent):
            if existing.tag == child.tag:
                parent.remove(existing)

    insert_idx = len(parent)
    for idx, existing in enumerate(parent):
        ex_local = local_name(existing.tag)
        ex_rank = order_map.get(ex_local, len(order_list))
        if ex_rank > target_rank:
            insert_idx = idx
            break
    parent.insert(insert_idx, child)
    return child


def remove_children(parent: ET.Element, tag: str) -> int:
    count = 0
    for existing in list(parent):
        if existing.tag == tag:
            parent.remove(existing)
            count += 1
    return count


def get_or_create_child(
    parent: ET.Element,
    tag: str,
    order_list: Optional[Sequence[str]] = None,
) -> ET.Element:
    existing = parent.find(tag)
    if existing is not None:
        return existing
    elem = ET.Element(tag)
    if order_list is not None:
        set_child_ordered(parent, elem, order_list, replace_existing=False)
    else:
        parent.append(elem)
    return elem


def ensure_ppr(p: ET.Element) -> ET.Element:
    ppr = p.find(f"{W}pPr")
    if ppr is not None:
        return ppr
    ppr = ET.Element(f"{W}pPr")
    p.insert(0, ppr)
    return ppr


def ensure_rpr(r: ET.Element) -> ET.Element:
    rpr = r.find(f"{W}rPr")
    if rpr is not None:
        return rpr
    rpr = ET.Element(f"{W}rPr")
    r.insert(0, rpr)
    return rpr


def set_run_font(
    rPr: ET.Element,
    font_name: str,
    size_half_pts: Optional[int] = FONT_12PT,
    color_hex: Optional[str] = BLACK,
    clear_theme: bool = True,
) -> None:
    """Set w:rFonts, w:sz/w:szCs, w:color in schema order and clear theme overrides."""
    rfonts = rPr.find(f"{W}rFonts")
    if rfonts is None:
        rfonts = ET.Element(f"{W}rFonts")
    else:
        rPr.remove(rfonts)
    if clear_theme:
        for attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
            rfonts.attrib.pop(f"{W}{attr}", None)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rfonts.set(f"{W}{attr}", font_name)
    set_child_ordered(rPr, rfonts, RPR_ORDER)

    if color_hex is not None:
        color = ET.Element(f"{W}color", {f"{W}val": color_hex})
        set_child_ordered(rPr, color, RPR_ORDER)

    if size_half_pts is not None:
        sz = ET.Element(f"{W}sz", {f"{W}val": str(size_half_pts)})
        sz_cs = ET.Element(f"{W}szCs", {f"{W}val": str(size_half_pts)})
        set_child_ordered(rPr, sz, RPR_ORDER)
        set_child_ordered(rPr, sz_cs, RPR_ORDER)


def update_doc_defaults(
    styles_root: ET.Element,
    font_name: str,
    size_half_pts: int = FONT_12PT,
    color_hex: str = BLACK,
    line_spacing: int = LINE_15,
) -> None:
    """Update <w:docDefaults> so Word 11pt/theme/8pt-after/1.08 defaults never leak."""
    doc_defaults = styles_root.find(f"{W}docDefaults")
    if doc_defaults is None:
        doc_defaults = ET.Element(f"{W}docDefaults")
        styles_root.insert(0, doc_defaults)

    rpr_default = doc_defaults.find(f"{W}rPrDefault")
    if rpr_default is None:
        rpr_default = ET.Element(f"{W}rPrDefault")
        doc_defaults.insert(0, rpr_default)
    rpr = rpr_default.find(f"{W}rPr")
    if rpr is None:
        rpr = ET.Element(f"{W}rPr")
        rpr_default.append(rpr)
    set_run_font(rpr, font_name, size_half_pts=size_half_pts, color_hex=color_hex, clear_theme=True)
    # Remove default w:lang only if needed? No, keep w:lang if present.

    ppr_default = doc_defaults.find(f"{W}pPrDefault")
    if ppr_default is None:
        ppr_default = ET.Element(f"{W}pPrDefault")
        doc_defaults.append(ppr_default)
    ppr = ppr_default.find(f"{W}pPr")
    if ppr is None:
        ppr = ET.Element(f"{W}pPr")
        ppr_default.append(ppr)
    spacing = ET.Element(
        f"{W}spacing",
        {
            f"{W}before": "0",
            f"{W}after": "0",
            f"{W}line": str(line_spacing),
            f"{W}lineRule": "auto",
        },
    )
    set_child_ordered(ppr, spacing, PPR_ORDER)


def find_style_by_id(styles_root: ET.Element, style_id: str) -> Optional[ET.Element]:
    for st in styles_root.findall(f"{W}style"):
        if st.get(f"{W}styleId") == style_id:
            return st
    return None


def ensure_paragraph_style(
    styles_root: ET.Element,
    style_id: str,
    name: str,
    based_on: Optional[str] = "Normal",
    font_name: str = "Arial",
    size_half_pts: int = FONT_12PT,
    color_hex: str = BLACK,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    jc: Optional[str] = None,
    line_spacing: Optional[int] = None,
    before: Optional[int] = None,
    after: Optional[int] = None,
    first_line: Optional[int] = None,
    left_indent: Optional[int] = None,
    hanging: Optional[int] = None,
    outline_lvl: Optional[int] = None,
    keep_next: Optional[bool] = None,
    is_default: bool = False,
    remove_num_pr: bool = False,
) -> ET.Element:
    st = find_style_by_id(styles_root, style_id)
    if st is None:
        st = ET.Element(f"{W}style", {f"{W}type": "paragraph", f"{W}styleId": style_id})
        if is_default:
            st.set(f"{W}default", "1")
        styles_root.append(st)

    nm = ET.Element(f"{W}name", {f"{W}val": name})
    set_child_ordered(st, nm, STYLE_ORDER)

    if based_on and based_on != style_id:
        bo = ET.Element(f"{W}basedOn", {f"{W}val": based_on})
        set_child_ordered(st, bo, STYLE_ORDER)

    if st.find(f"{W}qFormat") is None:
        set_child_ordered(st, ET.Element(f"{W}qFormat"), STYLE_ORDER)

    ppr = st.find(f"{W}pPr")
    if ppr is None:
        ppr = ET.Element(f"{W}pPr")
        set_child_ordered(st, ppr, STYLE_ORDER)
    else:
        # Ensure pPr itself is positioned in STYLE_ORDER
        set_child_ordered(st, ppr, STYLE_ORDER, replace_existing=True)

    if remove_num_pr:
        remove_children(ppr, f"{W}numPr")

    if keep_next is True:
        set_child_ordered(ppr, ET.Element(f"{W}keepNext"), PPR_ORDER)
    elif keep_next is False:
        remove_children(ppr, f"{W}keepNext")

    if any(v is not None for v in (line_spacing, before, after)):
        sp_attrib: Dict[str, str] = {}
        old_sp = ppr.find(f"{W}spacing")
        if old_sp is not None:
            sp_attrib.update(old_sp.attrib)
        if before is not None:
            sp_attrib[f"{W}before"] = str(before)
        if after is not None:
            sp_attrib[f"{W}after"] = str(after)
        if line_spacing is not None:
            sp_attrib[f"{W}line"] = str(line_spacing)
            sp_attrib[f"{W}lineRule"] = "auto"
        set_child_ordered(ppr, ET.Element(f"{W}spacing", sp_attrib), PPR_ORDER)

    if any(v is not None for v in (first_line, left_indent, hanging)):
        ind_attrib: Dict[str, str] = {}
        if left_indent is not None:
            ind_attrib[f"{W}left"] = str(left_indent)
        if hanging is not None:
            ind_attrib[f"{W}hanging"] = str(hanging)
        elif first_line is not None:
            ind_attrib[f"{W}firstLine"] = str(first_line)
        set_child_ordered(ppr, ET.Element(f"{W}ind", ind_attrib), PPR_ORDER)

    if jc is not None:
        set_child_ordered(ppr, ET.Element(f"{W}jc", {f"{W}val": jc}), PPR_ORDER)

    if outline_lvl is not None:
        set_child_ordered(ppr, ET.Element(f"{W}outlineLvl", {f"{W}val": str(outline_lvl)}), PPR_ORDER)

    rpr = st.find(f"{W}rPr")
    if rpr is None:
        rpr = ET.Element(f"{W}rPr")
        set_child_ordered(st, rpr, STYLE_ORDER)
    else:
        set_child_ordered(st, rpr, STYLE_ORDER, replace_existing=True)

    set_run_font(rpr, font_name, size_half_pts=size_half_pts, color_hex=color_hex, clear_theme=True)

    if bold is True:
        set_child_ordered(rpr, ET.Element(f"{W}b"), RPR_ORDER)
        set_child_ordered(rpr, ET.Element(f"{W}bCs"), RPR_ORDER)
    elif bold is False:
        remove_children(rpr, f"{W}b")
        remove_children(rpr, f"{W}bCs")

    if italic is True:
        set_child_ordered(rpr, ET.Element(f"{W}i"), RPR_ORDER)
        set_child_ordered(rpr, ET.Element(f"{W}iCs"), RPR_ORDER)
    elif italic is False:
        remove_children(rpr, f"{W}i")
        remove_children(rpr, f"{W}iCs")

    return st


# ---------------------------------------------------------------------------
# Run Coalescing & Logical Text Span Mapping (with ADDIN isolation)
# ---------------------------------------------------------------------------

_ADDIN_MARKERS = (
    "ADDIN ZOTERO_ITEM",
    "ADDIN CSL_CITATION",
    "ADDIN MENDELEY",
    "ADDIN EN.CITE",
    "ADDIN CITAVI",
    "ADDIN REFWORKS",
)


def is_addin_instr(instr_text: str) -> bool:
    upper = instr_text.upper()
    return any(marker in upper for marker in _ADDIN_MARKERS)


def _canonical_rpr_signature(r: ET.Element) -> Optional[Tuple[Tuple[str, Tuple[Tuple[str, str], ...]], ...]]:
    rpr = r.find(f"{W}rPr")
    if rpr is None:
        return ()
    sig: List[Tuple[str, Tuple[Tuple[str, str], ...]]] = []
    for child in rpr:
        sig.append((child.tag, tuple(sorted(child.attrib.items()))))
    return tuple(sig)


def _is_plain_text_run(r: ET.Element) -> bool:
    if r.tag != f"{W}r":
        return False
    has_t = False
    for child in r:
        if child.tag == f"{W}rPr":
            continue
        if child.tag == f"{W}t":
            has_t = True
            continue
        return False
    return has_t


def _set_t_text(t_elem: ET.Element, text: str) -> None:
    t_elem.text = text
    if text.startswith((" ", "\t")) or text.endswith((" ", "\t")):
        t_elem.set(f"{XML}space", "preserve")
    else:
        t_elem.attrib.pop(f"{XML}space", None)


def coalesce_runs(paragraph: ET.Element) -> int:
    """Merge adjacent <w:r> children when they share identical <w:rPr> and contain only <w:t>.

    Never merges across fields, hyperlinks, drawings, footnotes, tracked changes, or ADDIN fields.
    Returns number of merged runs.
    """
    children = list(paragraph)
    if not children:
        return 0

    # Track field state so we never merge runs inside complex fields
    in_field = False
    merged_count = 0
    prev_plain_run: Optional[ET.Element] = None
    prev_sig: Optional[Tuple[Any, ...]] = None

    for ch in children:
        if ch.tag != f"{W}r":
            prev_plain_run = None
            prev_sig = None
            continue

        # Check for field markers inside run
        has_fld = ch.find(f"{W}fldChar") is not None or ch.find(f"{W}instrText") is not None
        if has_fld:
            for fld in ch.findall(f"{W}fldChar"):
                ftype = fld.get(f"{W}fldCharType")
                if ftype == "begin":
                    in_field = True
                elif ftype == "end":
                    in_field = False
            prev_plain_run = None
            prev_sig = None
            continue

        if in_field or not _is_plain_text_run(ch):
            prev_plain_run = None
            prev_sig = None
            continue

        sig = _canonical_rpr_signature(ch)
        if prev_plain_run is not None and sig == prev_sig:
            # Merge ch's <w:t> texts into prev_plain_run's single/last <w:t>
            prev_ts = prev_plain_run.findall(f"{W}t")
            ch_ts = ch.findall(f"{W}t")
            combined = "".join(t.text or "" for t in prev_ts) + "".join(t.text or "" for t in ch_ts)
            # Collapse to single <w:t> in prev_plain_run
            for extra in prev_ts[1:]:
                prev_plain_run.remove(extra)
            _set_t_text(prev_ts[0], combined)
            paragraph.remove(ch)
            merged_count += 1
        else:
            prev_plain_run = ch
            prev_sig = sig

    return merged_count


@dataclass
class TextSegment:
    """Maps a contiguous slice [start, end) of logical paragraph text to a <w:t> element."""
    start: int
    end: int
    run: ET.Element
    t_elem: ET.Element


@dataclass
class AddinFieldInfo:
    instr_text: str
    display_text: str
    manager: str


@dataclass
class LogicalParagraphView:
    text: str
    segments: List[TextSegment]
    addin_fields: List[AddinFieldInfo]


def _detect_manager(instr: str) -> str:
    upper = instr.upper()
    if "ZOTERO" in upper or "CSL_CITATION" in upper:
        return "Zotero"
    if "MENDELEY" in upper:
        return "Mendeley"
    if "EN.CITE" in upper:
        return "EndNote"
    if "CITAVI" in upper:
        return "Citavi"
    return "ReferenceManager"


def iter_logical_text_spans(paragraph: ET.Element) -> LogicalParagraphView:
    """Extract logical mutable text across <w:proofErr>/bookmarks while isolating ADDIN fields.

    Text inside ADDIN fields is excluded from mutable `text`/`segments` and reported read-only
    in `addin_fields` (with display_text and instr_text). Non-ADDIN fields (like HYPERLINK or
    REF) have their visible display text included read-only or mapped safely.
    """
    buf: List[str] = []
    segments: List[TextSegment] = []
    addin_fields: List[AddinFieldInfo] = []
    cursor = 0

    # Complex field stack: list of dicts {instr: List[str], display: List[str], in_result: bool, is_addin: bool}
    field_stack: List[Dict[str, Any]] = []

    def process_run(r: ET.Element, allow_mutate: bool) -> None:
        nonlocal cursor
        for child in r:
            if child.tag == f"{W}fldChar":
                ftype = child.get(f"{W}fldCharType")
                if ftype == "begin":
                    field_stack.append({"instr": [], "display": [], "in_result": False, "is_addin": False})
                elif ftype == "separate":
                    if field_stack:
                        top = field_stack[-1]
                        top["in_result"] = True
                        instr_full = "".join(top["instr"]).strip()
                        top["is_addin"] = is_addin_instr(instr_full)
                elif ftype == "end":
                    if field_stack:
                        top = field_stack.pop()
                        instr_full = "".join(top["instr"]).strip()
                        disp_full = "".join(top["display"])
                        if top["is_addin"] or is_addin_instr(instr_full):
                            addin_fields.append(
                                AddinFieldInfo(
                                    instr_text=instr_full,
                                    display_text=disp_full,
                                    manager=_detect_manager(instr_full),
                                )
                            )
            elif child.tag == f"{W}instrText":
                if field_stack and not field_stack[-1]["in_result"]:
                    field_stack[-1]["instr"].append(child.text or "")
            elif child.tag == f"{W}t":
                txt = child.text or ""
                if field_stack:
                    top = field_stack[-1]
                    if top["in_result"]:
                        top["display"].append(txt)
                        if top["is_addin"] or is_addin_instr("".join(top["instr"])):
                            # Strictly skip ADDIN field text from mutable logical text
                            continue
                    else:
                        # Inside field instruction before separate
                        continue
                if txt:
                    start = cursor
                    buf.append(txt)
                    cursor += len(txt)
                    if allow_mutate:
                        segments.append(TextSegment(start=start, end=cursor, run=r, t_elem=child))
            elif child.tag == f"{W}tab":
                if not field_stack or (field_stack[-1]["in_result"] and not field_stack[-1]["is_addin"]):
                    buf.append("\t")
                    cursor += 1
            elif child.tag == f"{W}br":
                btype = child.get(f"{W}type")
                if btype in (None, "textWrapping"):
                    if not field_stack or (field_stack[-1]["in_result"] and not field_stack[-1]["is_addin"]):
                        buf.append(" ")
                        cursor += 1

    for ch in paragraph:
        if ch.tag == f"{W}r":
            process_run(ch, allow_mutate=True)
        elif ch.tag == f"{W}hyperlink":
            for sub in ch:
                if sub.tag == f"{W}r":
                    process_run(sub, allow_mutate=True)
        elif ch.tag == f"{W}fldSimple":
            instr = ch.get(f"{W}instr", "")
            disp_parts: List[str] = []
            for sub in ch:
                if sub.tag == f"{W}r":
                    for t in sub.findall(f"{W}t"):
                        disp_parts.append(t.text or "")
            if is_addin_instr(instr):
                addin_fields.append(
                    AddinFieldInfo(
                        instr_text=instr,
                        display_text="".join(disp_parts),
                        manager=_detect_manager(instr),
                    )
                )
            else:
                for sub in ch:
                    if sub.tag == f"{W}r":
                        process_run(sub, allow_mutate=False)
        elif ch.tag in (f"{W}proofErr", f"{W}bookmarkStart", f"{W}bookmarkEnd"):
            # Transparent markers: do not break logical text
            continue
        elif ch.tag == f"{W}ins":
            for sub in ch:
                if sub.tag == f"{W}r":
                    process_run(sub, allow_mutate=False)

    return LogicalParagraphView(text="".join(buf), segments=segments, addin_fields=addin_fields)


def replace_logical_span(
    paragraph: ET.Element,
    replacements: List[Tuple[int, int, str]],
) -> int:
    """Apply non-overlapping (start, end, new_text) replacements onto logical text segments.

    Preserves each run's <w:rPr> and never touches ADDIN fields. Supports zero-width
    insertions (start == end). Applies replacements from right to left so earlier
    offsets remain exact. Returns number of replacements applied.
    """
    if not replacements:
        return 0
    view = iter_logical_text_spans(paragraph)
    applied = 0
    for start, end, new_text in sorted(replacements, key=lambda x: (x[0], x[1]), reverse=True):
        if start == end:
            # Zero-width insertion: prefer segment containing [start, start+1), else boundary match
            target_seg: Optional[TextSegment] = None
            for seg in view.segments:
                if seg.start <= start < seg.end:
                    target_seg = seg
                    break
            if target_seg is None:
                for seg in view.segments:
                    if seg.start <= start <= seg.end:
                        target_seg = seg
            if target_seg is None:
                continue
            seg_txt = target_seg.t_elem.text or ""
            local_pos = start - target_seg.start
            updated = seg_txt[:local_pos] + new_text + seg_txt[local_pos:]
            _set_t_text(target_seg.t_elem, updated)
            applied += 1
            if len(replacements) > 1:
                view = iter_logical_text_spans(paragraph)
            continue

        overlapping = [seg for seg in view.segments if seg.end > start and seg.start < end]
        if not overlapping:
            continue
        # Ensure the span is fully backed by contiguous mutable segments (never cross non-text gaps)
        cov_start = overlapping[0].start
        cov_end = overlapping[-1].end
        if cov_start > start or cov_end < end:
            continue
        if not all(overlapping[i].end == overlapping[i + 1].start for i in range(len(overlapping) - 1)):
            continue
        # Put full replacement text into the first segment (at offset start - seg0.start),
        # and remove the covered suffix/prefix from subsequent overlapping segments.
        first = overlapping[0]
        first_txt = first.t_elem.text or ""
        local_start = start - first.start
        if len(overlapping) == 1:
            local_end = end - first.start
            updated = first_txt[:local_start] + new_text + first_txt[local_end:]
            _set_t_text(first.t_elem, updated)
        else:
            updated_first = first_txt[:local_start] + new_text
            _set_t_text(first.t_elem, updated_first)
            for seg in overlapping[1:-1]:
                _set_t_text(seg.t_elem, "")
            last = overlapping[-1]
            last_txt = last.t_elem.text or ""
            local_end = end - last.start
            _set_t_text(last.t_elem, last_txt[local_end:])
        applied += 1
        # Recompute view if multiple replacements occur
        if len(replacements) > 1:
            view = iter_logical_text_spans(paragraph)
    return applied


def paragraph_full_text(paragraph: ET.Element, include_addin: bool = True) -> str:
    """Return full visible paragraph text (including ADDIN display text if requested)."""
    view = iter_logical_text_spans(paragraph)
    if include_addin and view.addin_fields:
        # Re-extract raw visible text across all <w:t> outside instrText
        parts: List[str] = []
        in_instr = False
        for elem in paragraph.iter():
            if elem.tag == f"{W}fldChar":
                ft = elem.get(f"{W}fldCharType")
                if ft == "begin":
                    in_instr = True
                elif ft in ("separate", "end"):
                    in_instr = False
            elif elem.tag == f"{W}instrText":
                continue
            elif elem.tag == f"{W}t" and not in_instr:
                parts.append(elem.text or "")
            elif elem.tag == f"{W}tab" and not in_instr:
                parts.append("\t")
        return "".join(parts)
    return view.text


def strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def normalize_heading_key(text: str) -> str:
    cleaned = strip_accents(text).upper()
    cleaned = re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", cleaned).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned


# ---------------------------------------------------------------------------
# Relationships, Content Types, Headers & Settings Helpers
# ---------------------------------------------------------------------------

def ensure_content_type_override(pkg: DocxPackage, part_name: str, content_type: str) -> None:
    ct_root, ct_meta = pkg.get_xml("[Content_Types].xml")
    norm_part = "/" + normalize_zip_member(part_name)
    for ov in ct_root.findall(f"{CT}Override"):
        if ov.get("PartName") == norm_part:
            ov.set("ContentType", content_type)
            pkg.mark_dirty("[Content_Types].xml")
            return
    ov = ET.Element(f"{CT}Override", {"PartName": norm_part, "ContentType": content_type})
    ct_root.append(ov)
    pkg.set_xml("[Content_Types].xml", ct_root, ct_meta)


def ensure_content_type_default(pkg: DocxPackage, extension: str, content_type: str) -> None:
    ct_root, ct_meta = pkg.get_xml("[Content_Types].xml")
    for df in ct_root.findall(f"{CT}Default"):
        if (df.get("Extension") or "").lower() == extension.lower():
            return
    df = ET.Element(f"{CT}Default", {"Extension": extension, "ContentType": content_type})
    ct_root.insert(0, df)
    pkg.set_xml("[Content_Types].xml", ct_root, ct_meta)


def ensure_relationship(
    pkg: DocxPackage,
    rels_part: str,
    rel_type: str,
    target: str,
    target_mode: Optional[str] = None,
) -> str:
    if pkg.part_exists(rels_part):
        rels_root, rels_meta = pkg.get_xml(rels_part)
    else:
        rels_root = ET.Element(f"{PKG_REL}Relationships")
        rels_meta = XmlPartMeta(default_ns=PKG_REL_NS)

    existing_ids: set[str] = set()
    for rel in rels_root.findall(f"{PKG_REL}Relationship"):
        rid = rel.get("Id", "")
        existing_ids.add(rid)
        if rel.get("Type") == rel_type and rel.get("Target") == target:
            return rid

    idx = 1
    while f"rId{idx}" in existing_ids:
        idx += 1
    new_rid = f"rId{idx}"
    attrib = {"Id": new_rid, "Type": rel_type, "Target": target}
    if target_mode:
        attrib["TargetMode"] = target_mode
    rels_root.append(ET.Element(f"{PKG_REL}Relationship", attrib))
    pkg.set_xml(rels_part, rels_root, rels_meta)
    return new_rid


def build_header_xml(
    alignment: str = "right",
    font_name: str = "Arial",
    size_half_pts: int = FONT_12PT,
    empty: bool = False,
) -> Tuple[ET.Element, XmlPartMeta]:
    meta = XmlPartMeta(
        prefix_to_uri={"w": W_NS, "r": R_NS, "mc": MC_NS},
        standalone="yes",
    )
    hdr = ET.Element(f"{W}hdr")
    p = ET.SubElement(hdr, f"{W}p")
    ppr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(ppr, f"{W}spacing", {f"{W}before": "0", f"{W}after": "0", f"{W}line": str(LINE_10), f"{W}lineRule": "auto"})
    ET.SubElement(ppr, f"{W}ind", {f"{W}firstLine": "0", f"{W}left": "0"})
    ET.SubElement(ppr, f"{W}jc", {f"{W}val": alignment})

    if not empty:
        def make_rpr() -> ET.Element:
            rpr = ET.Element(f"{W}rPr")
            set_run_font(rpr, font_name, size_half_pts=size_half_pts, color_hex=BLACK, clear_theme=True)
            return rpr

        r_begin = ET.SubElement(p, f"{W}r")
        r_begin.append(make_rpr())
        ET.SubElement(r_begin, f"{W}fldChar", {f"{W}fldCharType": "begin"})

        r_instr = ET.SubElement(p, f"{W}r")
        r_instr.append(make_rpr())
        instr = ET.SubElement(r_instr, f"{W}instrText", {f"{XML}space": "preserve"})
        instr.text = " PAGE "

        r_sep = ET.SubElement(p, f"{W}r")
        r_sep.append(make_rpr())
        ET.SubElement(r_sep, f"{W}fldChar", {f"{W}fldCharType": "separate"})

        r_val = ET.SubElement(p, f"{W}r")
        r_val.append(make_rpr())
        t_val = ET.SubElement(r_val, f"{W}t")
        t_val.text = "1"

        r_end = ET.SubElement(p, f"{W}r")
        r_end.append(make_rpr())
        ET.SubElement(r_end, f"{W}fldChar", {f"{W}fldCharType": "end"})

    return hdr, meta


def ensure_header_part(
    pkg: DocxPackage,
    header_filename: str,
    alignment: str = "right",
    font_name: str = "Arial",
    font_size: int = FONT_12PT,
    empty: bool = False,
) -> str:
    """Create/update word/<header_filename>, register relationship and content type, return rId."""
    fname = os.path.basename(header_filename)
    part_path = f"word/{fname}"
    hdr_root, hdr_meta = build_header_xml(
        alignment=alignment,
        font_name=font_name,
        size_half_pts=font_size,
        empty=empty,
    )
    pkg.set_xml(part_path, hdr_root, hdr_meta)
    ensure_content_type_override(pkg, part_path, CT_HEADER)
    rid = ensure_relationship(pkg, "word/_rels/document.xml.rels", REL_TYPE_HEADER, fname)
    return rid


def set_sectpr_header_ref(sect_pr: ET.Element, rid: str, hdr_type: str = "default") -> None:
    """Set or replace w:headerReference of a given w:type in schema order."""
    for existing in list(sect_pr):
        if existing.tag == f"{W}headerReference" and existing.get(f"{W}type", "default") == hdr_type:
            sect_pr.remove(existing)
    ref = ET.Element(f"{W}headerReference", {f"{W}type": hdr_type, f"{R}id": rid})
    set_child_ordered(sect_pr, ref, SECTPR_ORDER, replace_existing=False)


def configure_a4_sectpr(
    sect_pr: ET.Element,
    preserve_landscape: bool = True,
    section_type: Optional[str] = None,
) -> bool:
    """Configure A4 dimensions and ABNT margins (3/3/2/2 cm, header/footer 2 cm).

    Returns True if section is landscape.
    """
    pg_sz = sect_pr.find(f"{W}pgSz")
    is_landscape = False
    if preserve_landscape and pg_sz is not None:
        orient = pg_sz.get(f"{W}orient")
        w_val = int(pg_sz.get(f"{W}w", "0") or 0)
        h_val = int(pg_sz.get(f"{W}h", "0") or 0)
        if orient == "landscape" or (w_val > h_val and w_val > 0 and h_val > 0):
            is_landscape = True

    if is_landscape:
        new_pg_sz = ET.Element(
            f"{W}pgSz",
            {
                f"{W}w": str(A4_LANDSCAPE_WIDTH_TWIPS),
                f"{W}h": str(A4_LANDSCAPE_HEIGHT_TWIPS),
                f"{W}orient": "landscape",
            },
        )
    else:
        new_pg_sz = ET.Element(
            f"{W}pgSz",
            {
                f"{W}w": str(A4_WIDTH_TWIPS),
                f"{W}h": str(A4_HEIGHT_TWIPS),
            },
        )
    set_child_ordered(sect_pr, new_pg_sz, SECTPR_ORDER)

    old_mar = sect_pr.find(f"{W}pgMar")
    gutter = old_mar.get(f"{W}gutter", "0") if old_mar is not None else "0"
    new_mar = ET.Element(
        f"{W}pgMar",
        {
            f"{W}top": str(CM_3_TWIPS),
            f"{W}right": str(CM_2_TWIPS),
            f"{W}bottom": str(CM_2_TWIPS),
            f"{W}left": str(CM_3_TWIPS),
            f"{W}header": str(CM_2_TWIPS),
            f"{W}footer": str(CM_2_TWIPS),
            f"{W}gutter": gutter,
        },
    )
    set_child_ordered(sect_pr, new_mar, SECTPR_ORDER)

    if section_type is not None:
        set_child_ordered(sect_pr, ET.Element(f"{W}type", {f"{W}val": section_type}), SECTPR_ORDER)

    return is_landscape


def ensure_settings_update_fields(pkg: DocxPackage) -> None:
    """Ensure word/settings.xml exists and has <w:updateFields w:val="true"/>."""
    if pkg.part_exists("word/settings.xml"):
        root, meta = pkg.get_xml("word/settings.xml")
    else:
        root = ET.Element(f"{W}settings")
        meta = XmlPartMeta(prefix_to_uri={"w": W_NS}, standalone="yes")
        ensure_content_type_override(pkg, "word/settings.xml", CT_SETTINGS)
        ensure_relationship(pkg, "word/_rels/document.xml.rels", REL_TYPE_SETTINGS, "settings.xml")
    uf = ET.Element(f"{W}updateFields", {f"{W}val": "true"})
    set_child_ordered(root, uf, SETTINGS_ORDER)
    pkg.set_xml("word/settings.xml", root, meta)


# ---------------------------------------------------------------------------
# Shared Document Classification & Section Inspection
# ---------------------------------------------------------------------------

PRETEXTUAL_HEADING_KEYS = {
    "RESUMO",
    "ABSTRACT",
    "RESUMEN",
    "RESUME",
    "SUMARIO",
    "AGRADECIMENTOS",
    "DEDICATORIA",
    "EPIGRAFE",
    "ERRATA",
    "FOLHA DE APROVACAO",
    "LISTA DE ILUSTRACOES",
    "LISTA DE FIGURAS",
    "LISTA DE QUADROS",
    "LISTA DE TABELAS",
    "LISTA DE ABREVIATURAS E SIGLAS",
    "LISTA DE SIGLAS",
    "LISTA DE ABREVIATURAS",
    "LISTA DE SIMBOLOS",
    "LISTA DE GRAFICOS",
    "LISTA DE MAPAS",
    "LISTA DE ALGORITMOS",
}

POSTTEXTUAL_HEADING_PREFIXES = (
    "REFERENCIAS",
    "REFERENCIAS BIBLIOGRAFICAS",
    "REFERENCIA",
    "GLOSSARIO",
    "APENDICE",
    "ANEXO",
    "INDICE",
    "INDICE REMISSIVO",
    "POSFACIO",
)

_NATUREZA_RE = re.compile(
    r"(?:trabalho\s+de\s+conclus[aã]o|monografia\s+apresentada|disserta[çc][aã]o\s+apresentada|"
    r"tese\s+apresentada|projeto\s+de\s+pesquisa\s+apresentad|relat[óo]rio\s+t[ée]cnico|"
    r"requisito\s+parcial\s+para\s+obten[çc][aã]o|programa\s+de\s+p[óo]s-gradua[çc][aã]o|"
    r"orientador\s*:|orientadora\s*:|coorientador)",
    re.IGNORECASE,
)

_FICHA_RE = re.compile(
    r"(?:ficha\s+catalogr[áa]fica|dados\s+internacionais\s+de\s+cataloga[çc][aã]o|"
    r"cataloga[çc][aã]o\s+na\s+publica[çc][aã]o|\bcdd\b\s*:?|\bcdu\b\s*:?|elaborada\s+pel[ao])",
    re.IGNORECASE,
)

_CAPTION_RE = re.compile(
    r"^\s*(?:Figura|Tabela|Quadro|Gr[áa]fico|Mapa|Ilustra[çc][ãa]o|Algoritmo|Fluxograma|"
    r"Fotografia|F[óo]rmula|Prancha)\s+\d+(?:\.\d+)*\s*[-–—:]",
    re.IGNORECASE,
)

_SOURCE_NOTE_RE = re.compile(
    r"^\s*(?:Fonte|Nota|Notas|Legenda)\s*:",
    re.IGNORECASE,
)

_NUMBERED_HEADING_RE = re.compile(
    r"^\s*(\d+(?:\.\d+){0,4})(?:\s*[.\-–—)]+\s*|\s+)(\S.*)$"
)

_UNNUMBERED_TEXTUAL_HEADINGS = {
    "INTRODUCAO",
    "CONSIDERACOES INICIAIS",
    "DESENVOLVIMENTO",
    "METODOLOGIA",
    "MATERIAIS E METODOS",
    "MATERIAL E METODOS",
    "REVISAO DE LITERATURA",
    "REFERENCIAL TEORICO",
    "FUNDAMENTACAO TEORICA",
    "RESULTADOS",
    "RESULTADOS E DISCUSSAO",
    "DISCUSSAO",
    "CONCLUSAO",
    "CONCLUSOES",
    "CONSIDERACOES FINAIS",
}


def is_pretextual_heading_text(text: str) -> bool:
    key = normalize_heading_key(text)
    if key in PRETEXTUAL_HEADING_KEYS:
        return True
    if key.startswith("LISTA DE "):
        return True
    return False


def is_posttextual_heading_text(text: str) -> bool:
    key = normalize_heading_key(text)
    for pfx in POSTTEXTUAL_HEADING_PREFIXES:
        if key == pfx or key.startswith(pfx + " ") or key.startswith(pfx + ":") or key.startswith(pfx + "-"):
            return True
    return False


def is_references_heading_text(text: str) -> bool:
    key = normalize_heading_key(text)
    return key in ("REFERENCIAS", "REFERENCIAS BIBLIOGRAFICAS", "REFERENCIA")


def paragraph_has_page_break(p: ET.Element) -> bool:
    ppr = p.find(f"{W}pPr")
    if ppr is not None and ppr.find(f"{W}pageBreakBefore") is not None:
        return True
    for br in p.iter(f"{W}br"):
        if br.get(f"{W}type") == "page":
            return True
    return False


def paragraph_has_sect_pr(p: ET.Element) -> bool:
    ppr = p.find(f"{W}pPr")
    return ppr is not None and ppr.find(f"{W}sectPr") is not None


def paragraph_is_protected_empty(p: ET.Element) -> bool:
    """Return True if an empty paragraph contains structural/anchor XML that must not be deleted."""
    if paragraph_has_sect_pr(p):
        return True
    if paragraph_has_page_break(p):
        return True
    protected_tags = {
        f"{W}br",
        f"{W}bookmarkStart",
        f"{W}bookmarkEnd",
        f"{W}drawing",
        f"{W}pict",
        f"{W}fldChar",
        f"{W}fldSimple",
        f"{W}footnoteReference",
        f"{W}endnoteReference",
        f"{W}commentRangeStart",
        f"{W}commentRangeEnd",
        f"{M}oMathPara",
        f"{M}oMath",
    }
    for el in p.iter():
        if el.tag in protected_tags:
            return True
    return False


def _style_heading_level(pstyle: str, p: ET.Element, styles_root: Optional[ET.Element]) -> Optional[int]:
    """Detect Word heading level 1..5 from pStyle or outlineLvl (when not pre/post-textual)."""
    s_low = strip_accents(pstyle).lower().strip()
    m = re.match(r"^(?:heading|titulo|abnt_h)\s*([1-5])$", s_low)
    if m:
        return int(m.group(1))
    # Check outlineLvl on paragraph itself
    ppr = p.find(f"{W}pPr")
    if ppr is not None:
        ol = ppr.find(f"{W}outlineLvl")
        if ol is not None:
            try:
                lvl = int(ol.get(f"{W}val", "9"))
                if 0 <= lvl <= 4:
                    return lvl + 1
            except ValueError:
                pass
    # Check style definition's outlineLvl
    if styles_root is not None and pstyle:
        st = find_style_by_id(styles_root, pstyle)
        if st is not None:
            ol = st.find(f"{W}pPr/{W}outlineLvl")
            if ol is not None:
                try:
                    lvl = int(ol.get(f"{W}val", "9"))
                    if 0 <= lvl <= 4:
                        return lvl + 1
                except ValueError:
                    pass
    return None


def _is_toc_paragraph(p: ET.Element, pstyle: str, in_toc_field: bool, after_sumario: bool, text: str) -> bool:
    if in_toc_field:
        return True
    s_low = strip_accents(pstyle).lower()
    if s_low.startswith(("toc", "sumario", "tableofcontents")):
        return True
    if after_sumario:
        if text.strip() == "[[TOC]]":
            return True
        if re.match(r"^.+(?:\t|\.{2,})\s*\d+\s*$", text.strip()):
            return True
    return False


def _is_long_quote_paragraph(p: ET.Element, pstyle: str, text: str) -> bool:
    s_low = strip_accents(pstyle).lower()
    if any(k in s_low for k in ("citacao", "quote", "blocktext")):
        return True
    ind = p.find(f"{W}pPr/{W}ind")
    if ind is not None:
        try:
            left_twips = int(ind.get(f"{W}left", "0") or 0)
            if left_twips >= 1701 and p.find(f"{W}pPr/{W}numPr") is None:
                return True
        except ValueError:
            pass
    stripped = text.strip()
    # Unformatted long quote heuristic (>3 lines ~ >=230 chars wrapped in quotes, optionally followed by citation)
    if len(stripped) >= 230 and stripped[0] in ('"', "“"):
        if re.search(r'[”"]\s*(?:\([^)]+\))?\s*\.?$', stripped):
            return True
    return False


def _has_equation_or_media(p: ET.Element, text: str) -> bool:
    if p.find(f".//{M}oMathPara") is not None:
        return True
    if p.find(f".//{M}oMath") is not None:
        # Standalone equation if minimal text outside math
        non_math_chars = len(text.strip())
        if non_math_chars <= 30:
            return True
    if p.find(f".//{W}drawing") is not None or p.find(f".//{W}pict") is not None:
        if len(text.strip()) <= 25:
            return True
    return False


@dataclass
class ClassifiedParagraph:
    body_child_index: int
    para_index: int
    element: ET.Element
    role: str
    zone: str
    text: str
    pstyle: str
    heading_level: Optional[int] = None
    in_table: bool = False
    has_page_break: bool = False
    has_sect_pr: bool = False
    is_empty: bool = False
    protected_empty: bool = False
    pretextual_subrole: Optional[str] = None


@dataclass
class DocumentAnalysis:
    paragraphs: List[ClassifiedParagraph]
    capa_end_body_idx: Optional[int]
    folha_rosto_start_body_idx: Optional[int]
    ficha_start_body_idx: Optional[int]
    ficha_end_body_idx: Optional[int]
    first_textual_body_idx: Optional[int]
    has_capa: bool
    has_folha_rosto: bool
    has_ficha: bool
    has_sumario: bool
    resumo_paragraphs: List[ClassifiedParagraph]
    resumo_keywords: str
    abstract_paragraphs: List[ClassifiedParagraph]
    abstract_keywords: str
    institution_detected: bool


def classify_document(
    doc_root: ET.Element,
    styles_root: Optional[ET.Element] = None,
    profile: str = "nbr14724",
) -> DocumentAnalysis:
    """Classify all paragraphs in word/document.xml into deterministic ABNT roles and zones."""
    body = doc_root.find(f"{W}body")
    classified: List[ClassifiedParagraph] = []
    if body is None:
        return DocumentAnalysis([], None, None, None, None, None, False, False, False, False, [], "", [], "", False)

    body_children = list(body)
    para_counter = 0

    # Pass 1: find structural milestones among direct body children
    first_pre_heading_idx: Optional[int] = None
    first_textual_idx: Optional[int] = None
    sumario_idx: Optional[int] = None
    in_toc_field = False
    after_sumario = False

    # Also track visual pages before first_pre_heading_idx / first_textual_idx
    pre_opening_elements: List[Tuple[int, ET.Element, str]] = []

    for b_idx, child in enumerate(body_children):
        if child.tag == f"{W}sdt":
            # Check paragraphs inside SDT (commonly TOC)
            sdt_pr = child.find(f"{W}sdtPr/{W}docPartObj/{W}docPartGallery")
            is_toc_sdt = sdt_pr is not None and "table of contents" in (sdt_pr.get(f"{W}val") or "").lower()
            for p in child.findall(f".//{W}p"):
                txt = paragraph_full_text(p).strip()
                pstyle_el = p.find(f"{W}pPr/{W}pStyle")
                pstyle = pstyle_el.get(f"{W}val", "") if pstyle_el is not None else ""
                if is_toc_sdt or normalize_heading_key(txt) == "SUMARIO":
                    if normalize_heading_key(txt) == "SUMARIO":
                        sumario_idx = b_idx
                        after_sumario = True
                    continue
            continue

        if child.tag == f"{W}tbl":
            tbl_txt = " ".join(paragraph_full_text(p).strip() for p in child.iter(f"{W}p"))
            if first_textual_idx is None:
                pre_opening_elements.append((b_idx, child, tbl_txt))
            continue

        if child.tag != f"{W}p":
            continue

        txt = paragraph_full_text(child).strip()
        pstyle_el = child.find(f"{W}pPr/{W}pStyle")
        pstyle = pstyle_el.get(f"{W}val", "") if pstyle_el is not None else ""

        # Track TOC field
        for fc in child.iter(f"{W}fldChar"):
            ft = fc.get(f"{W}fldCharType")
            if ft == "begin":
                instr_txt = "".join(it.text or "" for it in child.iter(f"{W}instrText"))
                if "TOC" in instr_txt.upper():
                    in_toc_field = True
            elif ft == "end":
                in_toc_field = False
        for it in child.iter(f"{W}instrText"):
            if "TOC" in (it.text or "").upper():
                in_toc_field = True

        if _is_toc_paragraph(child, pstyle, in_toc_field, after_sumario, txt):
            continue

        if txt and after_sumario:
            after_sumario = False

        if txt and is_pretextual_heading_text(txt):
            if first_pre_heading_idx is None:
                first_pre_heading_idx = b_idx
            if normalize_heading_key(txt) == "SUMARIO":
                sumario_idx = b_idx
                after_sumario = True
            continue

        if txt and first_textual_idx is None:
            # Check if this is the start of textual body (or posttextual if document skipped intro)
            norm_k = normalize_heading_key(txt)
            style_lvl = _style_heading_level(pstyle, child, styles_root)
            m_num = _NUMBERED_HEADING_RE.match(txt)
            is_num_heading = False
            if m_num:
                num_str = m_num.group(1)
                first_num = int(num_str.split(".")[0])
                title_part = m_num.group(2).strip()
                if 1 <= first_num <= 20 and len(txt) <= 160 and not title_part[0].islower():
                    # Avoid mistaking years or dates/measurements like "10 kg" or "2024 - ..."
                    if not re.match(r"^(?:kg|g|mg|ml|l|cm|mm|m|km|%|anos?|meses|dias)\b", title_part, re.IGNORECASE):
                        is_num_heading = True
            if (
                style_lvl is not None
                or is_num_heading
                or norm_k in _UNNUMBERED_TEXTUAL_HEADINGS
                or is_posttextual_heading_text(txt)
            ):
                first_textual_idx = b_idx
                continue

        if first_pre_heading_idx is None and first_textual_idx is None:
            pre_opening_elements.append((b_idx, child, txt))

    # Analyze opening pre-textual pages (before first_pre_heading_idx / first_textual_idx)
    capa_end_body_idx: Optional[int] = None
    folha_rosto_start_body_idx: Optional[int] = None
    ficha_start_body_idx: Optional[int] = None
    ficha_end_body_idx: Optional[int] = None
    has_capa = False
    has_folha_rosto = False
    has_ficha = False
    institution_detected = False

    if profile != "nbr6022":
        # Split opening elements into pages by explicit page breaks or sectPr
        pages: List[List[Tuple[int, ET.Element, str]]] = [[]]
        for b_idx, el, txt in pre_opening_elements:
            is_p = el.tag == f"{W}p"
            has_pbb = is_p and el.find(f"{W}pPr/{W}pageBreakBefore") is not None
            if has_pbb and pages[-1]:
                pages.append([])
            pages[-1].append((b_idx, el, txt))
            if is_p and (paragraph_has_sect_pr(el) or any(br.get(f"{W}type") == "page" for br in el.iter(f"{W}br"))):
                pages.append([])
        pages = [pg for pg in pages if any(t.strip() for _, _, t in pg)]

        natureza_page_idx: Optional[int] = None
        ficha_page_idx: Optional[int] = None
        for p_i, pg in enumerate(pages):
            pg_text = "\n".join(t for _, _, t in pg)
            if _FICHA_RE.search(pg_text) and ficha_page_idx is None:
                ficha_page_idx = p_i
            elif _NATUREZA_RE.search(pg_text) and natureza_page_idx is None:
                natureza_page_idx = p_i
            else:
                for _, el, _ in pg:
                    if el.tag == f"{W}p":
                        ind = el.find(f"{W}pPr/{W}ind")
                        if ind is not None and int(ind.get(f"{W}left", "0") or 0) >= 1984:
                            if natureza_page_idx is None:
                                natureza_page_idx = p_i
                                break

        if pages:
            first_pg_txt = "\n".join(t for _, _, t in pages[0])
            if re.search(r"\b(?:universidade|instituto|faculdade|centro\s+universit[áa]rio|ufrj|usp|unicamp)\b", first_pg_txt, re.IGNORECASE):
                institution_detected = True

        if natureza_page_idx is not None and natureza_page_idx > 0:
            has_capa = True
            has_folha_rosto = True
            capa_end_body_idx = pages[natureza_page_idx - 1][-1][0]
            folha_rosto_start_body_idx = pages[natureza_page_idx][0][0]
        elif natureza_page_idx == 0:
            has_capa = False
            has_folha_rosto = True
            folha_rosto_start_body_idx = pages[0][0][0]
        elif len(pages) >= 2:
            # Two opening pages without explicit natureza keywords: page 0 = Capa, page 1 = Folha de Rosto
            has_capa = True
            has_folha_rosto = True
            capa_end_body_idx = pages[0][-1][0]
            folha_rosto_start_body_idx = pages[1][0][0]
        elif len(pages) == 1:
            if profile in ("nbr14724", "ufrj"):
                has_capa = True
                capa_end_body_idx = pages[0][-1][0]
            else:
                has_folha_rosto = True
                folha_rosto_start_body_idx = pages[0][0][0]

        if ficha_page_idx is not None:
            has_ficha = True
            ficha_start_body_idx = pages[ficha_page_idx][0][0]
            ficha_end_body_idx = pages[ficha_page_idx][-1][0]

    # Pass 2: classify every paragraph cleanly
    zone = "textual" if profile == "nbr6022" else "pretextual"
    in_refs = False
    in_toc_field = False
    after_sumario = False
    active_pre_heading = ""
    resumo_paragraphs: List[ClassifiedParagraph] = []
    abstract_paragraphs: List[ClassifiedParagraph] = []
    resumo_keywords = ""
    abstract_keywords = ""

    for b_idx, child in enumerate(body_children):
        if child.tag == f"{W}sdt":
            sdt_pr = child.find(f"{W}sdtPr/{W}docPartObj/{W}docPartGallery")
            is_toc_sdt = sdt_pr is not None and "table of contents" in (sdt_pr.get(f"{W}val") or "").lower()
            for p in child.findall(f".//{W}p"):
                txt = paragraph_full_text(p).strip()
                pstyle_el = p.find(f"{W}pPr/{W}pStyle")
                pstyle = pstyle_el.get(f"{W}val", "") if pstyle_el is not None else ""
                role = "toc_entry" if is_toc_sdt else "body"
                if normalize_heading_key(txt) == "SUMARIO":
                    role = "pretextual_heading"
                    after_sumario = True
                classified.append(ClassifiedParagraph(
                    body_child_index=b_idx,
                    para_index=para_counter,
                    element=p,
                    role=role,
                    zone="pretextual" if zone == "pretextual" else zone,
                    text=txt,
                    pstyle=pstyle,
                    has_page_break=paragraph_has_page_break(p),
                    has_sect_pr=paragraph_has_sect_pr(p),
                    is_empty=(not txt),
                    protected_empty=paragraph_is_protected_empty(p),
                ))
                para_counter += 1
            continue

        if child.tag == f"{W}tbl":
            is_ficha_tbl = (
                ficha_start_body_idx is not None
                and ficha_end_body_idx is not None
                and ficha_start_body_idx <= b_idx <= ficha_end_body_idx
            )
            for p in child.iter(f"{W}p"):
                txt = paragraph_full_text(p).strip()
                pstyle_el = p.find(f"{W}pPr/{W}pStyle")
                pstyle = pstyle_el.get(f"{W}val", "") if pstyle_el is not None else ""
                classified.append(ClassifiedParagraph(
                    body_child_index=b_idx,
                    para_index=para_counter,
                    element=p,
                    role="ficha_catalografica" if is_ficha_tbl else "table_cell",
                    zone=zone,
                    text=txt,
                    pstyle=pstyle,
                    in_table=True,
                    has_page_break=paragraph_has_page_break(p),
                    has_sect_pr=paragraph_has_sect_pr(p),
                    is_empty=(not txt),
                    protected_empty=paragraph_is_protected_empty(p),
                ))
                para_counter += 1
            continue

        if child.tag != f"{W}p":
            continue

        txt = paragraph_full_text(child).strip()
        pstyle_el = child.find(f"{W}pPr/{W}pStyle")
        pstyle = pstyle_el.get(f"{W}val", "") if pstyle_el is not None else ""
        has_pb = paragraph_has_page_break(child)
        has_sp = paragraph_has_sect_pr(child)
        is_empty = not txt
        prot_empty = paragraph_is_protected_empty(child)

        # Track TOC field state
        for fc in child.iter(f"{W}fldChar"):
            ft = fc.get(f"{W}fldCharType")
            if ft == "begin":
                instr_txt = "".join(it.text or "" for it in child.iter(f"{W}instrText"))
                if "TOC" in instr_txt.upper():
                    in_toc_field = True
            elif ft == "end":
                in_toc_field = False
        for it in child.iter(f"{W}instrText"):
            if "TOC" in (it.text or "").upper():
                in_toc_field = True

        # Determine role
        role = "body"
        h_lvl: Optional[int] = None
        subrole: Optional[str] = None

        if first_textual_idx is not None and b_idx >= first_textual_idx and zone == "pretextual":
            zone = "textual"
            active_pre_heading = ""
            after_sumario = False

        if _is_toc_paragraph(child, pstyle, in_toc_field, after_sumario, txt):
            role = "toc_entry"
        elif ficha_start_body_idx is not None and ficha_end_body_idx is not None and ficha_start_body_idx <= b_idx <= ficha_end_body_idx:
            role = "ficha_catalografica"
        elif txt and is_posttextual_heading_text(txt):
            zone = "posttextual"
            role = "posttextual_heading"
            active_pre_heading = ""
            in_refs = is_references_heading_text(txt)
        elif in_refs:
            # Stop reference_entry if we hit an unexpected heading
            style_lvl = _style_heading_level(pstyle, child, styles_root)
            if style_lvl is not None:
                in_refs = False
                role = f"heading_{style_lvl}"
                h_lvl = style_lvl
            else:
                role = "reference_entry"
        elif txt and is_pretextual_heading_text(txt) and zone == "pretextual":
            role = "pretextual_heading"
            nk = normalize_heading_key(txt)
            active_pre_heading = nk
            after_sumario = (nk == "SUMARIO")
        elif txt and profile == "nbr6022" and normalize_heading_key(txt) in ("RESUMO", "ABSTRACT", "RESUMEN"):
            role = "pretextual_heading"
            active_pre_heading = normalize_heading_key(txt)
        elif _has_equation_or_media(child, txt):
            role = "equation_or_media"
        elif txt and _CAPTION_RE.match(txt):
            role = "caption"
        elif txt and _SOURCE_NOTE_RE.match(txt):
            role = "source_note"
        elif child.find(f"{W}pPr/{W}numPr") is not None and _style_heading_level(pstyle, child, styles_root) is None:
            role = "list_item"
        elif zone == "pretextual" and (first_pre_heading_idx is None or b_idx < first_pre_heading_idx) and (first_textual_idx is None or b_idx < first_textual_idx):
            # Inside opening Capa / Folha de Rosto region
            ind = child.find(f"{W}pPr/{W}ind")
            left_tw = int(ind.get(f"{W}left", "0") or 0) if ind is not None else 0
            if txt and (_NATUREZA_RE.search(txt) or left_tw >= 1984):
                role = "pretextual_natureza"
            else:
                role = "pretextual_cover"
            if capa_end_body_idx is not None and b_idx <= capa_end_body_idx:
                subrole = "capa"
            else:
                subrole = "folha_rosto"
        else:
            # Check headings (style, outlineLvl, numbered, or known unnumbered textual heading)
            style_lvl = _style_heading_level(pstyle, child, styles_root)
            if style_lvl is not None and txt:
                role = f"heading_{style_lvl}"
                h_lvl = style_lvl
                if zone == "pretextual":
                    zone = "textual"
            elif txt:
                m_num = _NUMBERED_HEADING_RE.match(txt)
                is_num_h = False
                if m_num:
                    num_str = m_num.group(1)
                    first_num = int(num_str.split(".")[0])
                    title_part = m_num.group(2).strip()
                    if 1 <= first_num <= 25 and len(txt) <= 160 and not title_part[0].islower():
                        if not re.match(r"^(?:kg|g|mg|ml|l|cm|mm|m|km|%|anos?|meses|dias)\b", title_part, re.IGNORECASE):
                            is_num_h = True
                if is_num_h:
                    lvl = min(5, max(1, len(m_num.group(1).split("."))))
                    role = f"heading_{lvl}"
                    h_lvl = lvl
                    if zone == "pretextual":
                        zone = "textual"
                elif normalize_heading_key(txt) in _UNNUMBERED_TEXTUAL_HEADINGS and len(txt) <= 80:
                    role = "heading_1"
                    h_lvl = 1
                    if zone == "pretextual":
                        zone = "textual"
                elif child.find(f"{W}pPr/{W}numPr") is not None or any(
                    k in strip_accents(pstyle).lower() for k in ("list", "alinea", "bullet", "enumer")
                ):
                    role = "list_item"
                elif _is_long_quote_paragraph(child, pstyle, txt):
                    role = "long_quote"
                else:
                    role = "body"

        cp = ClassifiedParagraph(
            body_child_index=b_idx,
            para_index=para_counter,
            element=child,
            role=role,
            zone=zone,
            text=txt,
            pstyle=pstyle,
            heading_level=h_lvl,
            in_table=False,
            has_page_break=has_pb,
            has_sect_pr=has_sp,
            is_empty=is_empty,
            protected_empty=prot_empty,
            pretextual_subrole=subrole,
        )
        classified.append(cp)

        # Track resumo / abstract paragraphs for audit
        if role == "body" and not is_empty:
            if active_pre_heading == "RESUMO":
                if re.match(r"^\s*palavras-chave\s*:", txt, re.IGNORECASE):
                    resumo_keywords = txt
                else:
                    resumo_paragraphs.append(cp)
            elif active_pre_heading == "ABSTRACT":
                if re.match(r"^\s*(?:keywords?|palavras-chave)\s*:", txt, re.IGNORECASE):
                    abstract_keywords = txt
                else:
                    abstract_paragraphs.append(cp)

        para_counter += 1

    return DocumentAnalysis(
        paragraphs=classified,
        capa_end_body_idx=capa_end_body_idx,
        folha_rosto_start_body_idx=folha_rosto_start_body_idx,
        ficha_start_body_idx=ficha_start_body_idx,
        ficha_end_body_idx=ficha_end_body_idx,
        first_textual_body_idx=first_textual_idx,
        has_capa=has_capa,
        has_folha_rosto=has_folha_rosto,
        has_ficha=has_ficha,
        has_sumario=(sumario_idx is not None),
        resumo_paragraphs=resumo_paragraphs,
        resumo_keywords=resumo_keywords,
        abstract_paragraphs=abstract_paragraphs,
        abstract_keywords=abstract_keywords,
        institution_detected=institution_detected,
    )

