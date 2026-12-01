"""OOXML integrity, schema ordering, relationship & regression validator.

Stdlib-only. Validates ZIP safety, XML parse & mc:Ignorable declarations,
[Content_Types].xml, .rels targets, OOXML child sequence order, and --original preservation.
"""
from __future__ import annotations

import argparse
import json
import posixpath
import sys
from collections import Counter
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ooxml_lib import (  # noqa: E402
    CT,
    M,
    MC,
    PKG_REL,
    PPR_ORDER,
    RPR_ORDER,
    SECTPR_ORDER,
    STYLE_ORDER,
    W,
    capture_xml_meta,
    local_name,
)

_PRESERVED_PREFIXES = (
    "word/media/",
    "word/embeddings/",
    "word/footnotes",
    "word/endnotes",
    "word/comments",
    "word/charts/",
    "customXml/",
)

_PRESERVED_BODY_TAGS: List[Tuple[str, str]] = [
    (f"{W}tbl", "w:tbl"),
    (f"{W}drawing", "w:drawing"),
    (f"{W}pict", "w:pict"),
    (f"{W}footnoteReference", "w:footnoteReference"),
    (f"{W}endnoteReference", "w:endnoteReference"),
    (f"{W}hyperlink", "w:hyperlink"),
    (f"{M}oMathPara", "m:oMathPara"),
    (f"{M}oMath", "m:oMath"),
]

_STRUCTURAL_BODY_TAGS: List[Tuple[str, str]] = [
    (f"{W}sectPr", "w:sectPr"),
    (f"{W}fldChar", "w:fldChar"),
    (f"{W}sdt", "w:sdt"),
    (f"{W}headerReference", "w:headerReference"),
    (f"{W}footerReference", "w:footerReference"),
]


def _check_sequence_order(
    parent: ET.Element,
    order_list: Sequence[str],
    part_name: str,
    container_label: str,
    errors: List[str],
) -> None:
    order_map = {name: idx for idx, name in enumerate(order_list)}
    prev_rank = -1
    prev_name = ""
    for child in parent:
        cname = local_name(child.tag)
        rank = order_map.get(cname)
        if rank is None:
            continue
        if rank < prev_rank:
            errors.append(
                f"{part_name}: out-of-order <{cname}> after <{prev_name}> inside <{container_label}>"
            )
            return
        prev_rank = rank
        prev_name = cname


def _resolve_rels_target(rels_part: str, target: str) -> str:
    # e.g. "_rels/.rels" -> base "", "word/_rels/document.xml.rels" -> base "word"
    rels_dir = posixpath.dirname(rels_part)
    if rels_dir.endswith("_rels"):
        base_dir = posixpath.dirname(rels_dir)
    else:
        base_dir = rels_dir
    joined = posixpath.join(base_dir, target) if base_dir else target
    return posixpath.normpath(joined.lstrip("/"))


def _is_toc_sdt(sdt: ET.Element) -> bool:
    dp = sdt.find(f"{W}sdtPr/{W}docPartObj/{W}docPartGallery")
    if dp is not None:
        val = (dp.get(f"{W}val") or "").lower()
        if "table of contents" in val or "sumario" in val or "sumário" in val:
            return True
    for it in sdt.iter(f"{W}instrText"):
        if "TOC" in (it.text or "").upper():
            return True
    for st in sdt.iter(f"{W}pStyle"):
        if (st.get(f"{W}val") or "").lower().startswith("toc"):
            return True
    for hl in sdt.iter(f"{W}hyperlink"):
        if (hl.get(f"{W}anchor") or "").lower().startswith("_toc"):
            return True
    return False


def _collect_body_counts(zf: ZipFile) -> Dict[str, int]:
    counts: Dict[str, int] = {}
    doc_member = None
    for name in zf.namelist():
        if name.replace("\\", "/").lstrip("/") == "word/document.xml":
            doc_member = name
            break
    if doc_member is None:
        return counts
    root = ET.fromstring(zf.read(doc_member))
    for qtag, label in _PRESERVED_BODY_TAGS + _STRUCTURAL_BODY_TAGS:
        counts[label] = sum(1 for _ in root.iter(qtag))

    # Also compute non-TOC counts for w:sdt, w:hyperlink, and w:fldChar
    toc_sdts: set[int] = set()
    toc_hyperlinks: set[int] = set()
    toc_fldchars: set[int] = set()

    for sdt in root.iter(f"{W}sdt"):
        if _is_toc_sdt(sdt):
            toc_sdts.add(id(sdt))
            for hl in sdt.iter(f"{W}hyperlink"):
                toc_hyperlinks.add(id(hl))
            for fc in sdt.iter(f"{W}fldChar"):
                toc_fldchars.add(id(fc))

    for p in root.iter(f"{W}p"):
        pstyle_el = p.find(f"{W}pPr/{W}pStyle")
        pstyle_low = (pstyle_el.get(f"{W}val") or "").lower() if pstyle_el is not None else ""
        is_toc_p = pstyle_low.startswith("toc") or any(
            "TOC" in (it.text or "").upper() or "PAGEREF" in (it.text or "").upper()
            for it in p.iter(f"{W}instrText")
        )
        for hl in p.iter(f"{W}hyperlink"):
            if is_toc_p or (hl.get(f"{W}anchor") or "").lower().startswith("_toc"):
                toc_hyperlinks.add(id(hl))
        if is_toc_p:
            for fc in p.iter(f"{W}fldChar"):
                toc_fldchars.add(id(fc))

    counts["w:sdt_non_toc"] = sum(1 for sdt in root.iter(f"{W}sdt") if id(sdt) not in toc_sdts)
    counts["w:hyperlink_non_toc"] = sum(1 for hl in root.iter(f"{W}hyperlink") if id(hl) not in toc_hyperlinks)
    counts["w:fldChar_non_toc"] = sum(1 for fc in root.iter(f"{W}fldChar") if id(fc) not in toc_fldchars)
    return counts


def validate_docx_file(
    candidate_path: str | Path,
    original_path: Optional[str | Path] = None,
    allow_structural_additions: bool = False,
) -> Dict[str, Any]:
    errors: List[str] = []
    warnings: List[str] = []
    checks: Dict[str, Any] = {
        "zip_safe": False,
        "xml_valid": False,
        "content_types_valid": False,
        "relationships_valid": False,
        "schema_order_valid": False,
        "regression_checked": original_path is not None,
    }

    cand = Path(candidate_path)
    if not cand.is_file():
        errors.append(f"Candidate file not found: {cand}")
        return {"valid": False, "errors": errors, "warnings": warnings, "checks": checks}

    try:
        zf = ZipFile(cand, "r")
    except BadZipFile as exc:
        errors.append(f"Invalid ZIP archive: {exc}")
        return {"valid": False, "errors": errors, "warnings": warnings, "checks": checks}

    with zf:
        members: List[str] = []
        zip_ok = True
        for info in zf.infolist():
            name = info.filename
            if "\\" in name:
                errors.append(f"Backslash in ZIP member name: {name!r}")
                zip_ok = False
            if name.startswith("/") or ".." in name.split("/"):
                errors.append(f"Unsafe ZIP member path: {name!r}")
                zip_ok = False
            if (info.external_attr >> 16) & 0o170000 == 0o120000:
                errors.append(f"Symlink ZIP entry not allowed: {name!r}")
                zip_ok = False
            if not info.is_dir():
                members.append(name)
        checks["zip_safe"] = zip_ok

        member_set = set(members)
        if "[Content_Types].xml" not in member_set:
            errors.append("Missing required part: [Content_Types].xml")
        if "word/document.xml" not in member_set:
            errors.append("Missing required part: word/document.xml")

        # 2. Parse all XML & .rels parts and validate mc:Ignorable prefixes
        parsed_xml: Dict[str, ET.Element] = {}
        xml_ok = True
        for m in members:
            if not (m.endswith(".xml") or m.endswith(".rels")):
                continue
            raw = zf.read(m)
            try:
                meta = capture_xml_meta(raw)
                root = ET.fromstring(raw)
                parsed_xml[m] = root
            except ET.ParseError as exc:
                errors.append(f"XML parse error in {m}: {exc}")
                xml_ok = False
                continue

            ign = root.get(f"{MC}Ignorable") or meta.ignorable
            if ign:
                missing_pfx = [tok for tok in ign.split() if tok not in meta.prefix_to_uri]
                if missing_pfx:
                    errors.append(
                        f"{m}: mc:Ignorable references undeclared namespace prefix(es): {missing_pfx}"
                    )
                    xml_ok = False
        checks["xml_valid"] = xml_ok

        # 3. [Content_Types].xml check
        ct_ok = True
        ct_root = parsed_xml.get("[Content_Types].xml")
        if ct_root is not None:
            defaults = {
                (d.get("Extension") or "").lower()
                for d in ct_root.findall(f"{CT}Default")
                if d.get("Extension")
            }
            overrides = {
                (o.get("PartName") or "").lstrip("/")
                for o in ct_root.findall(f"{CT}Override")
                if o.get("PartName")
            }
            for m in members:
                if m == "[Content_Types].xml":
                    continue
                bname = posixpath.basename(m)
                ext = bname.rsplit(".", 1)[-1].lower() if "." in bname else ""
                if m not in overrides and ext not in defaults:
                    errors.append(f"[Content_Types].xml does not cover part: {m}")
                    ct_ok = False
        else:
            ct_ok = False
        checks["content_types_valid"] = ct_ok

        # 4. Relationship targets check
        rels_ok = True
        for m, r_root in parsed_xml.items():
            if not m.endswith(".rels"):
                continue
            for rel in r_root.findall(f"{PKG_REL}Relationship"):
                tmode = (rel.get("TargetMode") or "").lower()
                target = rel.get("Target") or ""
                if tmode == "external":
                    continue
                if not target:
                    errors.append(f"{m}: relationship {rel.get('Id')} has empty Target")
                    rels_ok = False
                    continue
                resolved = _resolve_rels_target(m, target.split("#", 1)[0])
                if resolved not in member_set:
                    errors.append(
                        f"{m}: dangling relationship {rel.get('Id')} -> {target!r} (resolved {resolved!r})"
                    )
                    rels_ok = False
        checks["relationships_valid"] = rels_ok

        # 5. Strict OOXML element schema ordering check
        order_errors: List[str] = []
        for m, root in parsed_xml.items():
            if not (m.startswith("word/") and m.endswith(".xml")):
                continue
            for ppr in root.iter(f"{W}pPr"):
                _check_sequence_order(ppr, PPR_ORDER, m, "w:pPr", order_errors)
            for rpr in root.iter(f"{W}rPr"):
                _check_sequence_order(rpr, RPR_ORDER, m, "w:rPr", order_errors)
            for sectpr in root.iter(f"{W}sectPr"):
                _check_sequence_order(sectpr, SECTPR_ORDER, m, "w:sectPr", order_errors)
            if m == "word/styles.xml":
                for st in root.iter(f"{W}style"):
                    _check_sequence_order(st, STYLE_ORDER, m, "w:style", order_errors)
        errors.extend(order_errors)
        checks["schema_order_valid"] = len(order_errors) == 0

        # 6. Regression check against --original
        if original_path is not None:
            orig = Path(original_path)
            if not orig.is_file():
                errors.append(f"Original file not found: {orig}")
            else:
                with ZipFile(orig, "r") as ozf:
                    orig_members = {n.replace("\\", "/").lstrip("/") for n in ozf.namelist() if not n.endswith("/")}
                    orig_preserved = {n for n in orig_members if n.startswith(_PRESERVED_PREFIXES)}
                    cand_preserved = {n for n in member_set if n.startswith(_PRESERVED_PREFIXES)}
                    missing_parts = sorted(orig_preserved - cand_preserved)
                    if missing_parts:
                        errors.append(f"Preserved parts missing vs original: {missing_parts}")

                    orig_counts = _collect_body_counts(ozf)
                    cand_counts = _collect_body_counts(zf)
                    for _, label in _PRESERVED_BODY_TAGS:
                        if allow_structural_additions and label == "w:hyperlink":
                            oc = orig_counts.get("w:hyperlink_non_toc", 0)
                            cc = cand_counts.get("w:hyperlink_non_toc", 0)
                            if cc < oc:
                                errors.append(
                                    f"Regression in non-TOC {label}: original={oc}, candidate={cc}"
                                )
                            continue
                        oc = orig_counts.get(label, 0)
                        cc = cand_counts.get(label, 0)
                        if cc < oc:
                            errors.append(
                                f"Regression in {label}: original={oc}, candidate={cc}"
                            )
                    for _, label in _STRUCTURAL_BODY_TAGS:
                        if allow_structural_additions:
                            if label == "w:sdt":
                                oc = orig_counts.get("w:sdt_non_toc", 0)
                                cc = cand_counts.get("w:sdt_non_toc", 0)
                                if cc < oc:
                                    errors.append(
                                        f"Regression in non-TOC {label}: original={oc}, candidate={cc}"
                                    )
                            elif label == "w:fldChar":
                                oc = orig_counts.get("w:fldChar_non_toc", 0)
                                cc = cand_counts.get("w:fldChar_non_toc", 0)
                                if cc < oc:
                                    errors.append(
                                        f"Regression in non-TOC {label}: original={oc}, candidate={cc}"
                                    )
                            elif label == "w:sectPr":
                                oc = orig_counts.get(label, 0)
                                cc = cand_counts.get(label, 0)
                                if cc < oc:
                                    errors.append(
                                        f"Regression in {label}: original={oc}, candidate={cc}"
                                    )
                            # w:headerReference / w:footerReference may legitimately be replaced under --page-numbers
                            continue
                        oc = orig_counts.get(label, 0)
                        cc = cand_counts.get(label, 0)
                        if cc < oc:
                            errors.append(
                                f"Regression in {label}: original={oc}, candidate={cc}"
                            )
                        elif cc > oc:
                            warnings.append(
                                f"Structural increase in {label}: original={oc}, candidate={cc} "
                                f"(pass --allow-structural-additions if expected)"
                            )

    return {
        "valid": len(errors) == 0,
        "candidate": str(cand),
        "original": str(original_path) if original_path else None,
        "errors": errors,
        "warnings": warnings,
        "checks": checks,
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("candidate", help="Arquivo .docx a validar")
    parser.add_argument("--original", help="Arquivo .docx original para verificação de regressão")
    parser.add_argument(
        "--allow-structural-additions",
        action="store_true",
        help="Permite aumento em fldChar, sdt, sectPr, headerReference (ex: --insert-toc / --page-numbers)",
    )
    parser.add_argument("--format", choices=["json", "text"], default="json")
    args = parser.parse_args(argv)

    result = validate_docx_file(
        args.candidate,
        original_path=args.original,
        allow_structural_additions=args.allow_structural_additions,
    )
    if args.format == "text":
        status = "PASS" if result["valid"] else "FAIL"
        print(f"[{status}] {result['candidate']}")
        for err in result["errors"]:
            print(f"  ERROR: {err}")
        for warn in result["warnings"]:
            print(f"  WARN: {warn}")
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["valid"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
