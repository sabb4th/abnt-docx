"""NBR 10520:2023 <-> NBR 6023:2025 citation cross-validator & call normalizer.

Stdlib-only. Uses ooxml_lib logical run mapping across <w:proofErr> while
strictly preserving Zotero/Mendeley/EndNote ADDIN fields read-only.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from xml.etree import ElementTree as ET

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ooxml_lib import (  # noqa: E402
    DocxPackage,
    W,
    coalesce_runs,
    iter_logical_text_spans,
    normalize_heading_key,
    paragraph_full_text,
    replace_logical_span,
    strip_accents,
)

# ---------------------------------------------------------------------------
# Constants: Particles, Acronyms, Roman Numerals, Heading Boundaries
# ---------------------------------------------------------------------------

PORTUGUESE_PARTICLES: Set[str] = {
    "de", "da", "do", "das", "dos", "e", "em", "del", "van", "von", "la", "las", "los",
}

BUILTIN_ACRONYMS: Set[str] = {
    "IBGE", "OMS", "ONU", "WHO", "UNESCO", "UFRJ", "ABNT", "CNPQ", "CAPES",
    "MEC", "STF", "STJ", "IPEA", "FIOCRUZ", "EMBRAPA", "INEP", "SUS", "ANVISA",
    "IBAMA", "INPE", "USP", "UNICAMP", "UFMG", "UFRGS", "UFSC", "UNESP", "UNB",
    "UFBA", "UFPE", "UFPR", "UFC", "UFPA", "FAO", "OCDE", "OECD", "UNICEF",
    "UNFPA", "ISO", "IEC", "IEEE", "INMETRO", "BCB", "BNDES", "CGU", "TCU",
    "TSE", "INSS", "IPEA", "FGV", "PUC", "CEPAL", "PNUD", "UNDP", "FMI", "IMF",
    "OMC", "WTO", "OIT", "ILO", "OPAS", "PAHO", "NASA", "NOAA", "IPCC", "EUA",
    "USA", "UE", "EU", "BRICS", "MERCOSUL", "SIBI", "BN", "DOU", "CONAMA",
    "ANA", "ANEEL", "ANATEL", "BACEN", "CVM", "MPF", "OAB", "CFC", "CREA",
    "CRM", "COFEN", "BIREME", "SCIELO", "LILACS", "PUBMED", "DOI", "ISBN", "ISSN",
}

_ROMAN_RE = re.compile(r"^(?:X{1,3}(?:IX|IV|V?I{0,3})|IX|IV|V?I{1,3}|V)$")

_POSTTEXT_STOP_PREFIXES = (
    "GLOSSARIO",
    "APENDICE",
    "ANEXO",
    "INDICE",
    "POSFACIO",
    "POS-TEXTO",
    "BIBLIOGRAFIA COMPLEMENTAR",
)

_REF_HEADING_KEYS = {
    "REFERENCIAS",
    "REFERENCIAS BIBLIOGRAFICAS",
    "REFERENCIA",
}

_LOCATOR_RE = re.compile(
    r"\b(?:p\.|pp\.|f\.|fl\.|fls\.|local\.|loc\.|v\.|vol\.|t\.|cap\.|art\.|par\.|s\.p\.|min\.|seg\.)|§",
    re.IGNORECASE,
)

_YEAR_TOKEN_RE = re.compile(r"\b((?:1[5-9]\d{2}|20\d{2})[a-z]?)\b")
_PAREN_CALL_RE = re.compile(r"\(([^()\n]{3,220})\)")
_NUMERIC_CALL_RE = re.compile(r"\((\d{1,3})(?:\s*,\s*(?:p\.|pp\.|local\.|f\.|fl\.)[^)]*)?\)")
_INLINE_QUOTE_BEFORE_PAREN_RE = re.compile(
    r"""([“"][^”"\n]{4,}[”"])\s*(?:\[[^\]]+\]\s*)?\(([^()\n]{3,220})\)"""
)

# Narrative call: e.g. "Silva (2020)", "Costa e Silva (2021, p. 15)", "Silva et al. (2020)", "IBGE (2022)"
_LEAD_NON_AUTHOR_WORDS = {
    "Segundo", "Conforme", "Para", "De", "Em", "No", "Na", "Nos", "Nas",
    "Como", "Entre", "Sobre", "Após", "Apos", "Desde", "Até", "Ate", "Por",
    "Pelo", "Pela", "Pelos", "Pelas", "Com", "Sem", "Sob", "Ante", "Contra",
    "Durante", "Mediante", "Quando", "Enquanto", "Embora", "Logo", "Portanto",
    "Assim", "Ainda", "Também", "Tambem", "Já", "Ja", "Mas", "Porém", "Porem",
    "Contudo", "Todavia", "Entretanto", "Ou", "E", "A", "O", "As", "Os",
    "Um", "Uma", "Uns", "Umas", "Esse", "Essa", "Este", "Esta", "Isso",
    "Isto", "Aquele", "Aquela", "Acordo", "Base", "Termos", "Exemplo",
    "Artigo", "Seção", "Secao", "Capítulo", "Capitulo", "Tabela", "Figura",
    "Quadro", "Gráfico", "Grafico", "Ano", "Anos", "Década", "Decada",
    "Nota", "Notas", "Item", "Itens", "Lei", "Decreto", "Resolução", "Resolucao",
    "Portaria", "Norma", "Projeto", "Relatório", "Relatorio", "Manual",
    "Fonte", "Dados", "Resultados", "Análise", "Analise", "Estudo",
}

_NARRATIVE_CALL_RE = re.compile(
    r"""(?<![\w(])([A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ][A-Za-zÁÀÂÃÉÊÍÓÔÕÚÜÇáàâãéêíóôõúüç'-]+"""
    r"""(?:\s+(?:(?:de|da|do|das|dos|e|del|van|von)\s+)?[A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ][A-Za-zÁÀÂÃÉÊÍÓÔÕÚÜÇáàâãéêíóôõúüç'-]+){0,4}"""
    r"""(?:\s+et\s+al\.?)?)"""
    r"""\s*\(([^()\n]{4,140})\)"""
)

_TRAILING_EDITORIAL_NOTES = {
    "GRIFO NOSSO", "GRIFO PRÓPRIO", "GRIFO PROPRIO", "GRIFOS NOSSOS",
    "TRADUÇÃO NOSSA", "TRADUCAO NOSSA", "TRADUÇÃO PRÓPRIA", "TRADUCAO PROPRIA",
    "DESTAQUE NOSSO", "SEM GRIFO NO ORIGINAL",
}


# ---------------------------------------------------------------------------
# Reference List Extraction & Dynamic Acronyms
# ---------------------------------------------------------------------------

def _is_posttextual_stop(norm_key: str) -> bool:
    for pfx in _POSTTEXT_STOP_PREFIXES:
        if norm_key == pfx or norm_key.startswith(pfx + " ") or norm_key.startswith(pfx + ":") or norm_key.startswith(pfx + "-"):
            return True
    return False


def _extract_acronyms_from_reference(ref_text: str) -> Set[str]:
    """Extract organizational acronyms from a reference entry without mistaking author surnames."""
    found: Set[str] = set()
    # 1. Acronyms inside parentheses e.g. "(FIOCRUZ)", "(IBGE)"
    for m in re.finditer(r"\(([A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ]{2,14})\)", ref_text):
        found.add(m.group(1))
    # 2. Entry opening with standalone acronym followed by period (no comma): e.g. "FIOCRUZ. Título..."
    m_open = re.match(r"^\s*([A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ]{2,14})\s*\.\s+[A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇa-z]", ref_text)
    if m_open:
        found.add(m_open.group(1))
    # 3. Secondary organization after spaced slash or acronym slash e.g. "BRASIL. Ministério... / IPEA." or "IBGE/DPE"
    for m in re.finditer(r"(?:\s+/\s+|(?<=[A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ]{2})/)([A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ]{2,14})(?=\s*[.,;)\s]|$)", ref_text):
        found.add(m.group(1))
    return found


def _clean_author_key(raw: str) -> str:
    txt = strip_accents(raw).lower()
    txt = re.sub(r"\bet\s+al\.?", "", txt)
    txt = re.sub(r"[^a-z0-9\s'-]", " ", txt)
    txt = re.sub(r"\s+", " ", txt).strip()
    return txt


def parse_reference_entry(text: str, para_index: int = -1) -> Dict[str, Any]:
    """Parse an NBR 6023 reference entry into searchable author keys and publication years."""
    cleaned = text.strip()
    acronyms = _extract_acronyms_from_reference(cleaned)

    # Extract years, preferring those not preceded by "Acesso em:"
    no_access = re.sub(r"Acesso\s+em\s*:[^.]*", "", cleaned, flags=re.IGNORECASE)
    years = _YEAR_TOKEN_RE.findall(no_access)
    if not years:
        years = _YEAR_TOKEN_RE.findall(cleaned)
    years_unique = list(dict.fromkeys(y.lower() for y in years))

    # Extract entry head (before first ". " that ends author/entity block)
    # Handle initials like "SILVA, J. A." carefully
    author_keys: Set[str] = set()

    # Check if starts with "SURNAME, Given" (possibly multiple authors separated by ;)
    m_person = re.match(r"^([A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ][A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ'\-\s]{1,60}?),\s", cleaned)
    if m_person:
        first_surname = _clean_author_key(m_person.group(1))
        if first_surname:
            author_keys.add(first_surname)
            # Also add without leading particle for matching convenience (e.g. "da silva" -> "silva")
            parts = first_surname.split()
            if len(parts) >= 2 and parts[0] in PORTUGUESE_PARTICLES:
                author_keys.add(" ".join(parts[1:]))
            # Also handle compound surnames where second author is separated by ; before title
            # e.g. "SILVA, João; OLIVEIRA, Maria. Título..."
            head_block = re.split(r"\.\s+[A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ][a-záàâãéêíóôõúüç]", cleaned, maxsplit=1)[0]
            if ";" in head_block:
                surnames = []
                for auth_part in head_block.split(";"):
                    sm = re.match(r"^\s*([A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ][A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ'\-\s]{1,50}?),", auth_part)
                    if sm:
                        sk = _clean_author_key(sm.group(1))
                        if sk:
                            surnames.append(sk)
                if len(surnames) >= 2:
                    author_keys.add(" ".join(surnames))
                    author_keys.add(" e ".join(surnames))
                    author_keys.add("; ".join(surnames))
                    author_keys.add(surnames[0])
    else:
        # Entity or title entry: take text before first period
        first_seg = cleaned.split(".", 1)[0].strip()
        # Strip "(ACRONYM)" from entity if present
        entity_no_acr = re.sub(r"\s*\([A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ]{2,14}\)\s*", " ", first_seg).strip()
        for cand in (first_seg, entity_no_acr):
            ck = _clean_author_key(cand)
            if ck:
                author_keys.add(ck)
        # First word(s) for title-entry matching "(Os rios [...], 2021)"
        words = _clean_author_key(first_seg).split()
        if words:
            author_keys.add(words[0])
            if len(words) >= 2:
                author_keys.add(" ".join(words[:2]))

    for acr in acronyms:
        author_keys.add(_clean_author_key(acr))

    return {
        "paragrafo_indice": para_index,
        "texto": cleaned,
        "chaves_autor": sorted(k for k in author_keys if k),
        "anos": years_unique,
        "siglas_detectadas": sorted(acronyms),
    }


def extract_references_from_body(body: ET.Element) -> Tuple[List[Dict[str, Any]], Set[str]]:
    """Scan document body for REFERÊNCIAS section and parse entries up to next post-textual heading."""
    refs: List[Dict[str, Any]] = []
    dynamic_acronyms: Set[str] = set()
    in_refs = False

    paragraphs = [el for el in body if el.tag == f"{W}p"]
    for idx, p in enumerate(paragraphs):
        text = paragraph_full_text(p).strip()
        if not text:
            continue
        norm = normalize_heading_key(text)
        pstyle_el = p.find(f"{W}pPr/{W}pStyle")
        pstyle = pstyle_el.get(f"{W}val", "") if pstyle_el is not None else ""

        if not in_refs:
            if norm in _REF_HEADING_KEYS:
                in_refs = True
            continue

        # Inside REFERÊNCIAS: stop immediately on any subsequent post-textual or major heading
        if _is_posttextual_stop(norm) or (
            pstyle.lower().startswith(("heading", "título", "titulo"))
            and norm not in _REF_HEADING_KEYS
        ):
            break

        parsed = parse_reference_entry(text, para_index=idx)
        refs.append(parsed)
        dynamic_acronyms.update(parsed["siglas_detectadas"])

    return refs, dynamic_acronyms


# ---------------------------------------------------------------------------
# Case Normalization (NBR 10520:2023)
# ---------------------------------------------------------------------------

def _is_roman_numeral(token: str, index: int) -> bool:
    if index == 0:
        return False
    return bool(_ROMAN_RE.match(token))


def _normalize_single_word(word: str, index: int, acronyms: Set[str]) -> str:
    if not word:
        return word
    # Preserve punctuation around word
    m = re.match(r"^([^A-Za-zÁÀÂÃÉÊÍÓÔÕÚÜÇáàâãéêíóôõúüç]*)(.*?)([^A-Za-zÁÀÂÃÉÊÍÓÔÕÚÜÇáàâãéêíóôõúüç]*)$", word)
    if not m:
        return word
    pre, core, post = m.groups()
    if not core:
        return word

    core_upper = core.upper()
    core_lower = core.lower()

    # Handle hyphenated words (e.g. SANTOS-SILVA -> Santos-Silva)
    if "-" in core:
        parts = [_normalize_single_word(p, index if i == 0 else index + i, acronyms) for i, p in enumerate(core.split("-"))]
        return pre + "-".join(parts) + post

    # Handle apostrophes (e.g. D'ÁVILA -> D'Ávila)
    if "'" in core:
        subparts = core.split("'")
        norm_sub = []
        for si, sp in enumerate(subparts):
            if si == 0 and len(sp) == 1:
                norm_sub.append(sp.upper())
            elif sp:
                norm_sub.append(sp[0].upper() + sp[1:].lower())
            else:
                norm_sub.append(sp)
        return pre + "'".join(norm_sub) + post

    if core_lower in PORTUGUESE_PARTICLES:
        return pre + core_lower + post

    if core_upper in acronyms:
        return pre + core_upper + post

    if _is_roman_numeral(core_upper, index):
        return pre + core_upper + post

    # Standard Title Case
    return pre + core[0].upper() + core[1:].lower() + post


def _has_legacy_uppercase_author(author_chunk: str, acronyms: Set[str]) -> bool:
    """Return True if author_chunk contains at least one ALL-CAPS surname word requiring normalization."""
    # Strip trailing keywords like "et al.", "org.", "orgs."
    cleaned = re.sub(r"\b(?:et\s+al\.?|orgs?\.?|ed\.?|trad\.?|coord\.?|comp\.?)\b", "", author_chunk, flags=re.IGNORECASE)
    tokens = re.findall(r"[A-Za-zÁÀÂÃÉÊÍÓÔÕÚÜÇáàâãéêíóôõúüç'-]+", cleaned)
    for idx, tok in enumerate(tokens):
        for sub in tok.split("-"):
            letters = re.sub(r"[^A-Za-zÁÀÂÃÉÊÍÓÔÕÚÜÇáàâãéêíóôõúüç]", "", sub)
            if len(letters) < 2:
                continue
            if letters.isupper():
                if letters.lower() in PORTUGUESE_PARTICLES:
                    continue
                if letters.upper() in acronyms:
                    continue
                if _is_roman_numeral(letters.upper(), idx):
                    continue
                return True
    return False


def _normalize_author_chunk(author_chunk: str, acronyms: Set[str]) -> str:
    """Normalize an author chunk from uppercase NBR 10520:2002 to NBR 10520:2023 sentence/title case."""
    # Preserve spacing and punctuation while normalizing author words
    # First protect "et al." and editorial role tags
    def repl_segment(seg: str) -> str:
        # Process word tokens in order so index 0 is known for Roman numeral check
        parts = re.split(r"(\s+)", seg)
        word_idx = 0
        out: List[str] = []
        for part in parts:
            if not part or part.isspace():
                out.append(part)
                continue
            low = part.lower().rstrip(".,;")
            if low in ("et", "al", "org", "orgs", "ed", "eds", "trad", "coord", "comp", "s.d", "s.l", "s.n"):
                out.append(part.lower())
            else:
                out.append(_normalize_single_word(part, word_idx, acronyms))
                word_idx += 1
        result = "".join(out)
        # Fix "et al." capitalization if touched
        result = re.sub(r"\bet\s+al\.?", "et al.", result, flags=re.IGNORECASE)
        return result

    return repl_segment(author_chunk)


def normalize_parenthetical_call(inner_text: str, acronyms: Set[str]) -> Tuple[str, bool]:
    """Normalize a parenthetical citation's inner text. Returns (normalized_text, was_changed)."""
    segments = inner_text.split(";")
    changed = False
    new_segments: List[str] = []

    for seg in segments:
        # Handle "apud" inside a segment: normalize both sides of apud
        m_apud = re.split(r"(\bapud\b)", seg, maxsplit=1, flags=re.IGNORECASE)
        if len(m_apud) == 3:
            left, apud_kw, right = m_apud
            left_norm, c1 = _normalize_single_call_part(left, acronyms)
            right_norm, c2 = _normalize_single_call_part(right, acronyms)
            apud_norm = "apud"
            if apud_kw != "apud":
                changed = True
            if c1 or c2:
                changed = True
            new_segments.append(f"{left_norm}{apud_norm}{right_norm}")
        else:
            seg_norm, c = _normalize_single_call_part(seg, acronyms)
            if c:
                changed = True
            new_segments.append(seg_norm)

    return ";".join(new_segments), changed


def _normalize_single_call_part(part: str, acronyms: Set[str]) -> Tuple[str, bool]:
    """Normalize a single author-year[-locator] part."""
    # Split before first year or "s.d."
    m_split = re.match(
        r"^(\s*)(.+?)(\s*,\s*(?:(?:1[5-9]\d{2}|20\d{2})[a-z]?|s\.d\.|no\s+prelo).*)$",
        part,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if not m_split:
        return part, False

    lead_ws, author_part, rest = m_split.groups()
    if not _has_legacy_uppercase_author(author_part, acronyms):
        # Still normalize trailing editorial notes like GRIFO NOSSO if uppercase
        rest_fixed = rest
        for note in _TRAILING_EDITORIAL_NOTES:
            if note in rest_fixed:
                rest_fixed = rest_fixed.replace(note, note.lower())
        return lead_ws + author_part + rest_fixed, (rest_fixed != rest)

    norm_author = _normalize_author_chunk(author_part, acronyms)
    rest_fixed = rest
    for note in _TRAILING_EDITORIAL_NOTES:
        if note in rest_fixed:
            rest_fixed = rest_fixed.replace(note, note.lower())
    updated = lead_ws + norm_author + rest_fixed
    return updated, (updated != part)


# ---------------------------------------------------------------------------
# Citation Extraction & Cross-Matching
# ---------------------------------------------------------------------------

def _split_author_and_years(part: str) -> Optional[Tuple[str, List[str], bool]]:
    """Extract (author_text, [years], has_locator) from a single call segment."""
    m = re.match(
        r"^\s*(.+?)\s*,\s*((?:(?:1[5-9]\d{2}|20\d{2})[a-z]?(?:\s*,\s*(?:1[5-9]\d{2}|20\d{2})[a-z]?)*)|s\.d\.|no\s+prelo)(.*)$",
        part.strip(),
        flags=re.IGNORECASE,
    )
    if not m:
        return None
    author_raw, years_str, tail = m.groups()
    # Reject false positives that are obviously not citations (e.g. dates "12 de maio, 2020" or long prose)
    if len(author_raw.split()) > 10:
        return None
    if re.search(r"\d{2,}", author_raw):
        return None
    years = [y.lower() for y in _YEAR_TOKEN_RE.findall(years_str)]
    if not years and ("s.d." in years_str.lower() or "no prelo" in years_str.lower()):
        years = [years_str.lower().strip()]
    has_locator = bool(_LOCATOR_RE.search(tail))
    return author_raw.strip(), years, has_locator


def _author_candidates(author_raw: str) -> List[str]:
    """Generate normalized candidate lookup keys for an author string."""
    # Remove "et al.", role suffixes, and split multiple authors in same call if "&" / "e" / ","
    cleaned = re.sub(r"\b(?:et\s+al\.?|orgs?\.?|ed\.?|trad\.?|coord\.?)\b", "", author_raw, flags=re.IGNORECASE)
    cleaned = re.sub(r"\[\.\.\.\]", "", cleaned)
    full = _clean_author_key(cleaned)
    cands: List[str] = []
    if full:
        cands.append(full)
    # Without leading Portuguese particle
    parts = full.split()
    if len(parts) >= 2 and parts[0] in PORTUGUESE_PARTICLES:
        cands.append(" ".join(parts[1:]))
    # If "Autor1 e Autor2" (when not a compound surname particle), also add first author as fallback?
    # Better: keep "autor1 e autor2" and also individual authors if " e " joins 2 surnames
    if " e " in full:
        sides = [s.strip() for s in full.split(" e ") if s.strip()]
        if len(sides) == 2 and all(len(s.split()) <= 2 for s in sides):
            cands.append(sides[0])
    return list(dict.fromkeys(cands))


def _match_citation_to_refs(
    author_raw: str,
    year: str,
    references: List[Dict[str, Any]],
) -> List[int]:
    """Return list of matching reference indices."""
    cands = _author_candidates(author_raw)
    matched: List[int] = []
    for ref_idx, ref in enumerate(references):
        ref_years = ref["anos"]
        ref_keys = ref["chaves_autor"]
        year_ok = (not ref_years) or (year in ref_years) or (year in ("s.d.", "no prelo"))
        if not year_ok:
            continue
        for c in cands:
            if c in ref_keys:
                matched.append(ref_idx)
                break
            # Prefix/word boundary match for institutional names or multi-word entries
            if any(rk.startswith(c + " ") or c.startswith(rk + " ") for rk in ref_keys if len(rk) >= 3 and len(c) >= 3):
                matched.append(ref_idx)
                break
    return matched


def _strip_leading_non_authors(phrase: str) -> str:
    words = phrase.split()
    while words and words[0].rstrip(",;:") in _LEAD_NON_AUTHOR_WORDS:
        words.pop(0)
    return " ".join(words)


def _extract_citations_from_text(
    text: str,
    para_index: int,
    location: str,
    acronyms: Set[str],
    is_long_quote: bool = False,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Extract citation calls, legacy uppercase calls, and direct-quote-missing-page findings."""
    citations: List[Dict[str, Any]] = []
    uppercase_calls: List[Dict[str, Any]] = []
    missing_page_quotes: List[Dict[str, Any]] = []

    covered_paren_spans: List[Tuple[int, int]] = []

    # First check inline direct quotes followed by parenthetical call
    inline_quote_call_spans: Set[Tuple[int, int]] = set()
    for m_q in _INLINE_QUOTE_BEFORE_PAREN_RE.finditer(text):
        quote_txt = m_q.group(1)
        inner = m_q.group(2)
        if _YEAR_TOKEN_RE.search(inner) and not _LOCATOR_RE.search(inner):
            inline_quote_call_spans.add((m_q.start(2) - 1, m_q.end(2) + 1))
            missing_page_quotes.append({
                "paragrafo_indice": para_index,
                "localizacao": location,
                "trecho": m_q.group(0),
                "chamada": f"({inner})",
                "motivo": "Citação direta entre aspas sem indicação de página/localizador.",
            })

    # 1. Parenthetical citations
    for m in _PAREN_CALL_RE.finditer(text):
        inner = m.group(1)
        full_call = m.group(0)
        span = (m.start(), m.end())

        # Check numeric citation like (1) or (7, p. 21)
        m_num = _NUMERIC_CALL_RE.fullmatch(full_call.strip())
        if m_num:
            num_val = int(m_num.group(1))
            if 1 <= num_val <= 500:
                covered_paren_spans.append(span)
                citations.append({
                    "tipo": "numerico",
                    "paragrafo_indice": para_index,
                    "localizacao": location,
                    "chamada": full_call,
                    "numero": num_val,
                    "tem_localizador": bool(_LOCATOR_RE.search(inner)),
                })
            continue

        if not (_YEAR_TOKEN_RE.search(inner) or re.search(r"\b(?:s\.d\.|no\s+prelo)\b", inner, re.IGNORECASE)):
            continue

        # Check legacy uppercase normalization proposal
        norm_inner, was_upper = normalize_parenthetical_call(inner, acronyms)
        if was_upper:
            uppercase_calls.append({
                "paragrafo_indice": para_index,
                "localizacao": location,
                "span": [m.start(1), m.end(1)],
                "original": full_call,
                "proposta": f"({norm_inner})",
            })

        # Split by ';' into independent calls
        parsed_any = False
        for seg in inner.split(";"):
            seg_s = seg.strip()
            if not seg_s:
                continue
            # Check apud
            apud_split = re.split(r"\bapud\b", seg_s, maxsplit=1, flags=re.IGNORECASE)
            if len(apud_split) == 2:
                primary_raw, secondary_raw = apud_split[0].strip().rstrip(","), apud_split[1].strip()
                sec_parsed = _split_author_and_years(secondary_raw)
                if sec_parsed:
                    parsed_any = True
                    sec_author, sec_years, sec_loc = sec_parsed
                    for yr in sec_years:
                        citations.append({
                            "tipo": "autor-data",
                            "forma": "apud",
                            "paragrafo_indice": para_index,
                            "localizacao": location,
                            "chamada": full_call,
                            "autor": sec_author,
                            "ano": yr,
                            "apud_original": primary_raw,
                            "tem_localizador": sec_loc,
                        })
                continue

            parsed = _split_author_and_years(seg_s)
            if parsed:
                parsed_any = True
                author_raw, years, has_loc = parsed
                for yr in years:
                    citations.append({
                        "tipo": "autor-data",
                        "forma": "parentetica",
                        "paragrafo_indice": para_index,
                        "localizacao": location,
                        "chamada": full_call,
                        "autor": author_raw,
                        "ano": yr,
                        "tem_localizador": has_loc,
                    })

        if parsed_any:
            covered_paren_spans.append(span)
            if is_long_quote and not _LOCATOR_RE.search(inner):
                missing_page_quotes.append({
                    "paragrafo_indice": para_index,
                    "localizacao": location,
                    "trecho": text[:140],
                    "chamada": full_call,
                    "motivo": "Citação direta longa (>3 linhas) sem indicação de página/localizador.",
                })

    # 2. Narrative citations: Autor (ano)
    for m in _NARRATIVE_CALL_RE.finditer(text):
        p_span = (m.start(2) - 1, m.end(2) + 1)
        # Skip if already captured as parenthetical (e.g. if author was inside same parens)
        if any(cs[0] <= p_span[0] and p_span[1] <= cs[1] for cs in covered_paren_spans):
            continue
        inner = m.group(2)
        if not (_YEAR_TOKEN_RE.search(inner) or re.search(r"\b(?:s\.d\.|no\s+prelo)\b", inner, re.IGNORECASE)):
            continue

        # Check if inner itself has apud: e.g. "Lima (1981 apud Reis, 2023, p. 17)"
        apud_split = re.split(r"\bapud\b", inner, maxsplit=1, flags=re.IGNORECASE)
        if len(apud_split) == 2:
            sec_parsed = _split_author_and_years(apud_split[1].strip())
            if sec_parsed:
                sec_author, sec_years, sec_loc = sec_parsed
                for yr in sec_years:
                    citations.append({
                        "tipo": "autor-data",
                        "forma": "narrativa-apud",
                        "paragrafo_indice": para_index,
                        "localizacao": location,
                        "chamada": m.group(0),
                        "autor": sec_author,
                        "ano": yr,
                        "apud_original": f"{m.group(1)} ({apud_split[0].strip()})",
                        "tem_localizador": sec_loc,
                    })
                continue

        # Check if "(1981) apud Reis (2023)" follows right after
        after_txt = text[m.end():m.end() + 80]
        m_after_apud = re.match(r"^\s*apud\s+([A-ZÁÀÂÃÉÊÍÓÔÕÚÜÇ][^()\n]{1,60})\(([^()\n]{4,60})\)", after_txt, flags=re.IGNORECASE)
        if m_after_apud:
            sec_author = m_after_apud.group(1).strip()
            sec_years = [y.lower() for y in _YEAR_TOKEN_RE.findall(m_after_apud.group(2))]
            sec_loc = bool(_LOCATOR_RE.search(m_after_apud.group(2)))
            for yr in sec_years:
                citations.append({
                    "tipo": "autor-data",
                    "forma": "narrativa-apud",
                    "paragrafo_indice": para_index,
                    "localizacao": location,
                    "chamada": m.group(0) + m_after_apud.group(0),
                    "autor": sec_author,
                    "ano": yr,
                    "apud_original": m.group(0),
                    "tem_localizador": sec_loc,
                })
            continue

        author_cand = _strip_leading_non_authors(m.group(1).strip())
        if not author_cand or len(author_cand) < 2:
            continue
        # Ensure inner starts with a year (so it's a narrative call, not "(Autor, 2020)" matched weirdly)
        if not re.match(r"^\s*(?:(?:1[5-9]\d{2}|20\d{2})[a-z]?|s\.d\.|no\s+prelo)\b", inner, re.IGNORECASE):
            continue

        years = [y.lower() for y in _YEAR_TOKEN_RE.findall(inner)]
        has_loc = bool(_LOCATOR_RE.search(inner))
        for yr in years:
            citations.append({
                "tipo": "autor-data",
                "forma": "narrativa",
                "paragrafo_indice": para_index,
                "localizacao": location,
                "chamada": m.group(0),
                "autor": author_cand,
                "ano": yr,
                "tem_localizador": has_loc,
            })

    return citations, uppercase_calls, missing_page_quotes


# ---------------------------------------------------------------------------
# Package-Level Analysis & Safe Uppercase Normalization
# ---------------------------------------------------------------------------

def _iter_document_paragraphs(pkg: DocxPackage) -> List[Tuple[int, str, ET.Element, bool]]:
    """Return [(index, location_label, p_element, is_long_quote), ...] across body, tables, footnotes."""
    items: List[Tuple[int, str, ET.Element, bool]] = []
    doc_root, _ = pkg.get_xml("word/document.xml")
    body = doc_root.find(f"{W}body")
    if body is None:
        return items

    in_refs = False
    p_idx = 0
    for child in body:
        if child.tag == f"{W}p":
            txt = paragraph_full_text(child).strip()
            norm = normalize_heading_key(txt)
            if norm in _REF_HEADING_KEYS:
                in_refs = True
            elif in_refs and _is_posttextual_stop(norm):
                in_refs = False

            if not in_refs:
                # Detect long_quote heuristic (left indent >= 3cm = 1701 twips or quote style)
                ind = child.find(f"{W}pPr/{W}ind")
                left_twips = int(ind.get(f"{W}left", "0") or 0) if ind is not None else 0
                pstyle_el = child.find(f"{W}pPr/{W}pStyle")
                pstyle = (pstyle_el.get(f"{W}val", "") if pstyle_el is not None else "").lower()
                is_lq = left_twips >= 1701 or "citacao" in strip_accents(pstyle) or "quote" in pstyle
                items.append((p_idx, "corpo", child, is_lq))
            p_idx += 1
        elif child.tag == f"{W}tbl":
            for p in child.iter(f"{W}p"):
                items.append((p_idx, "tabela", p, False))
                p_idx += 1

    if pkg.part_exists("word/footnotes.xml"):
        fn_root, _ = pkg.get_xml("word/footnotes.xml")
        for fn in fn_root.findall(f"{W}footnote"):
            fn_type = fn.get(f"{W}type")
            if fn_type in ("separator", "continuationSeparator"):
                continue
            for p in fn.findall(f"{W}p"):
                items.append((p_idx, "nota_rodape", p, False))
                p_idx += 1

    return items


def analyze_citations(pkg: DocxPackage) -> Dict[str, Any]:
    """Perform full NBR 10520:2023 <-> NBR 6023:2025 audit on an open DocxPackage."""
    doc_root, _ = pkg.get_xml("word/document.xml")
    body = doc_root.find(f"{W}body")
    references: List[Dict[str, Any]] = []
    dynamic_acronyms: Set[str] = set()
    if body is not None:
        references, dynamic_acronyms = extract_references_from_body(body)

    all_acronyms = BUILTIN_ACRONYMS | {a.upper() for a in dynamic_acronyms}

    all_citations: List[Dict[str, Any]] = []
    uppercase_calls: List[Dict[str, Any]] = []
    missing_page_quotes: List[Dict[str, Any]] = []
    addin_fields: List[Dict[str, Any]] = []

    for p_idx, loc, p_elem, is_lq in _iter_document_paragraphs(pkg):
        view = iter_logical_text_spans(p_elem)
        for af in view.addin_fields:
            addin_fields.append({
                "paragrafo_indice": p_idx,
                "localizacao": loc,
                "gerenciador": af.manager,
                "texto_visivel": af.display_text,
                "instrucao": af.instr_text[:160],
            })
        if not view.text.strip():
            continue
        cits, ups, mpq = _extract_citations_from_text(
            view.text, p_idx, loc, all_acronyms, is_long_quote=is_lq
        )
        all_citations.extend(cits)
        uppercase_calls.extend(ups)
        missing_page_quotes.extend(mpq)

    # Cross-match citations against references
    ref_hit_counts = [0] * len(references)
    citacoes_sem_referencia: List[Dict[str, Any]] = []

    for cit in all_citations:
        if cit["tipo"] == "autor-data":
            matches = _match_citation_to_refs(cit["autor"], cit["ano"], references)
            cit["referencias_correspondentes"] = matches
            if matches:
                for m_idx in matches:
                    ref_hit_counts[m_idx] += 1
            else:
                citacoes_sem_referencia.append({
                    "paragrafo_indice": cit["paragrafo_indice"],
                    "localizacao": cit["localizacao"],
                    "chamada": cit["chamada"],
                    "autor": cit["autor"],
                    "ano": cit["ano"],
                })
        elif cit["tipo"] == "numerico":
            num = cit["numero"]
            if 1 <= num <= len(references):
                cit["referencias_correspondentes"] = [num - 1]
                ref_hit_counts[num - 1] += 1
            else:
                cit["referencias_correspondentes"] = []
                citacoes_sem_referencia.append({
                    "paragrafo_indice": cit["paragrafo_indice"],
                    "localizacao": cit["localizacao"],
                    "chamada": cit["chamada"],
                    "numero": num,
                })

    referencias_nao_citadas: List[Dict[str, Any]] = []
    for ref_idx, ref in enumerate(references):
        if ref_hit_counts[ref_idx] == 0:
            referencias_nao_citadas.append({
                "paragrafo_indice": ref["paragrafo_indice"],
                "texto": ref["texto"],
                "chaves_autor": ref["chaves_autor"],
                "anos": ref["anos"],
            })

    has_ad = any(c["tipo"] == "autor-data" for c in all_citations)
    has_num = any(c["tipo"] == "numerico" for c in all_citations)
    if has_ad and has_num:
        sistema = "misto"
    elif has_ad:
        sistema = "autor-data"
    elif has_num:
        sistema = "numerico"
    else:
        sistema = "nenhum"

    return {
        "sistema_detectado": sistema,
        "siglas_dinamicas_referencias": sorted(dynamic_acronyms),
        "citacoes": all_citations,
        "referencias": references,
        "citacoes_sem_referencia": citacoes_sem_referencia,
        "referencias_nao_citadas": referencias_nao_citadas,
        "chamadas_caixa_alta_legada": uppercase_calls,
        "citacoes_diretas_sem_pagina": missing_page_quotes,
        "campos_gerenciador_referencias": addin_fields,
        "resumo": {
            "total_citacoes": len(all_citations),
            "total_referencias": len(references),
            "citacoes_sem_referencia": len(citacoes_sem_referencia),
            "referencias_nao_citadas": len(referencias_nao_citadas),
            "chamadas_caixa_alta_legada": len(uppercase_calls),
            "citacoes_diretas_sem_pagina": len(missing_page_quotes),
            "campos_gerenciador_referencias": len(addin_fields),
        },
    }


def normalize_citations_in_package(pkg: DocxPackage) -> Dict[str, Any]:
    """Normalize legacy NBR 10520:2002 uppercase calls across body/tables/footnotes.

    Never mutates text inside ADDIN Zotero/Mendeley/EndNote fields.
    Returns summary dict of changes made.
    """
    doc_root, _ = pkg.get_xml("word/document.xml")
    body = doc_root.find(f"{W}body")
    dynamic_acronyms: Set[str] = set()
    if body is not None:
        _, dynamic_acronyms = extract_references_from_body(body)
    all_acronyms = BUILTIN_ACRONYMS | {a.upper() for a in dynamic_acronyms}

    normalized_items: List[Dict[str, Any]] = []
    skipped_addin = 0
    touched_doc = False
    touched_fn = False

    for p_idx, loc, p_elem, _ in _iter_document_paragraphs(pkg):
        coalesce_runs(p_elem)
        view = iter_logical_text_spans(p_elem)
        skipped_addin += len(view.addin_fields)
        if not view.text.strip():
            continue

        replacements: List[Tuple[int, int, str]] = []
        for m in _PAREN_CALL_RE.finditer(view.text):
            inner = m.group(1)
            if not (_YEAR_TOKEN_RE.search(inner) or re.search(r"\b(?:s\.d\.|no\s+prelo)\b", inner, re.IGNORECASE)):
                continue
            norm_inner, changed = normalize_parenthetical_call(inner, all_acronyms)
            if changed:
                replacements.append((m.start(1), m.end(1), norm_inner))
                normalized_items.append({
                    "paragrafo_indice": p_idx,
                    "localizacao": loc,
                    "antes": f"({inner})",
                    "depois": f"({norm_inner})",
                })

        if replacements:
            applied = replace_logical_span(p_elem, replacements)
            if applied > 0:
                if loc == "nota_rodape":
                    touched_fn = True
                else:
                    touched_doc = True

    if touched_doc:
        pkg.mark_dirty("word/document.xml")
    if touched_fn:
        pkg.mark_dirty("word/footnotes.xml")

    return {
        "chamadas_normalizadas": len(normalized_items),
        "detalhes": normalized_items,
        "campos_addin_preservados": skipped_addin,
    }


def format_report_markdown(report: Dict[str, Any], caminho: str) -> str:
    res = report["resumo"]
    lines = [
        f"# Auditoria de Citações e Referências — `{caminho}`",
        "",
        f"- **Sistema detectado**: `{report['sistema_detectado']}`",
        f"- **Citações detectadas**: {res['total_citacoes']}",
        f"- **Referências extraídas**: {res['total_referencias']}",
        f"- **Campos de gerenciador (`ADDIN`) preservados**: {res['campos_gerenciador_referencias']}",
        f"- **Citações sem referência correspondente**: {res['citacoes_sem_referencia']}",
        f"- **Referências não citadas**: {res['referencias_nao_citadas']}",
        f"- **Chamadas legadas em CAIXA ALTA (NBR 10520:2002)**: {res['chamadas_caixa_alta_legada']}",
        f"- **Citações diretas sem página/localizador**: {res['citacoes_diretas_sem_pagina']}",
        "",
    ]
    if report["chamadas_caixa_alta_legada"]:
        lines.append("## Chamadas em CAIXA ALTA")
        for item in report["chamadas_caixa_alta_legada"]:
            lines.append(f"- [pág/parágrafo {item['paragrafo_indice']}] `{item['original']}` -> `{item['proposta']}`")
        lines.append("")
    if report["citacoes_sem_referencia"]:
        lines.append("## Citações sem Referência")
        for item in report["citacoes_sem_referencia"]:
            lines.append(f"- [parágrafo {item['paragrafo_indice']}] `{item['chamada']}`")
        lines.append("")
    if report["referencias_nao_citadas"]:
        lines.append("## Referências não Citadas")
        for item in report["referencias_nao_citadas"]:
            lines.append(f"- [parágrafo {item['paragrafo_indice']}] {item['texto'][:120]}")
        lines.append("")
    if report["citacoes_diretas_sem_pagina"]:
        lines.append("## Citações Diretas sem Página")
        for item in report["citacoes_diretas_sem_pagina"]:
            lines.append(f"- [parágrafo {item['paragrafo_indice']}] `{item['chamada']}` — {item['motivo']}")
        lines.append("")
    return "\n".join(lines)


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_docx", help="Caminho do arquivo .docx de entrada")
    parser.add_argument("--format", choices=["json", "md"], default="json")
    parser.add_argument("--fix-out", help="Se informado, gera .docx com chamadas em caixa alta normalizadas (NBR 10520:2023)")
    args = parser.parse_args(argv)

    with DocxPackage(args.input_docx) as pkg:
        report = analyze_citations(pkg)
        if args.fix_out:
            fix_summary = normalize_citations_in_package(pkg)
            pkg.save(args.fix_out)
            report["normalizacao_aplicada"] = fix_summary
            report["arquivo_corrigido"] = args.fix_out

    if args.format == "md":
        print(format_report_markdown(report, args.input_docx))
    else:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
