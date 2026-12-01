"""Structural + ABNT compliance audit for .docx files (JSON / Markdown).

Stdlib-only. Backwards-compatible with original inventario.py keys while adding
detailed `abnt_auditoria` per profile (nbr14724, ufrj, nbr6022, nbr15287, nbr10719).
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter
from pathlib import Path
from typing import Any, Dict, List, Optional
from xml.etree import ElementTree as ET

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from check_citations import analyze_citations  # noqa: E402
from ooxml_lib import (  # noqa: E402
    A4_HEIGHT_TWIPS,
    A4_LANDSCAPE_HEIGHT_TWIPS,
    A4_LANDSCAPE_WIDTH_TWIPS,
    A4_WIDTH_TWIPS,
    BLACK,
    CM_2_TWIPS,
    CM_3_TWIPS,
    DocxPackage,
    LINE_10,
    LINE_15,
    PKG_REL,
    PROFILE_CONFIGS,
    R,
    VALID_PROFILES,
    W,
    classify_document,
    twips_to_cm,
)

_PRESERVE_PREFIXES = (
    "word/media/",
    "word/embeddings/",
    "word/footnotes",
    "word/endnotes",
    "word/comments",
    "word/header",
    "word/footer",
    "word/charts/",
    "customXml/",
)

_BODY_TAGS = (
    "sectPr",
    "tbl",
    "drawing",
    "footnoteReference",
    "hyperlink",
    "fldSimple",
    "fldChar",
    "ins",
    "del",
    "sdt",
)


def _header_has_page_field(pkg: DocxPackage, part_path: str) -> bool:
    if not pkg.part_exists(part_path):
        return False
    hdr_root, _ = pkg.get_xml(part_path)
    for it in hdr_root.iter(f"{W}instrText"):
        if "PAGE" in (it.text or "").upper():
            return True
    for fs in hdr_root.iter(f"{W}fldSimple"):
        if "PAGE" in (fs.get(f"{W}instr") or "").upper():
            return True
    return False


def _inspect_sections(pkg: DocxPackage, doc_root: ET.Element) -> List[Dict[str, Any]]:
    body = doc_root.find(f"{W}body")
    if body is None:
        return []

    rel_map: Dict[str, str] = {}
    if pkg.part_exists("word/_rels/document.xml.rels"):
        rels_root, _ = pkg.get_xml("word/_rels/document.xml.rels")
        for rel in rels_root.findall(f"{PKG_REL}Relationship"):
            rid = rel.get("Id")
            target = rel.get("Target")
            if rid and target:
                rel_map[rid] = f"word/{target.lstrip('/')}" if not target.startswith("word/") else target

    sect_prs: List[ET.Element] = []
    for p in body.findall(f"{W}p"):
        sp = p.find(f"{W}pPr/{W}sectPr")
        if sp is not None:
            sect_prs.append(sp)
    final_sp = body.find(f"{W}sectPr")
    if final_sp is not None:
        sect_prs.append(final_sp)

    sections: List[Dict[str, Any]] = []
    for idx, sp in enumerate(sect_prs, start=1):
        pg_sz = sp.find(f"{W}pgSz")
        w_tw = int(pg_sz.get(f"{W}w", "0") or 0) if pg_sz is not None else 0
        h_tw = int(pg_sz.get(f"{W}h", "0") or 0) if pg_sz is not None else 0
        orient = pg_sz.get(f"{W}orient") if pg_sz is not None else None
        is_landscape = orient == "landscape" or (w_tw > h_tw > 0)

        tol = 30
        if is_landscape:
            is_a4 = abs(w_tw - A4_LANDSCAPE_WIDTH_TWIPS) <= tol and abs(h_tw - A4_LANDSCAPE_HEIGHT_TWIPS) <= tol
        else:
            is_a4 = abs(w_tw - A4_WIDTH_TWIPS) <= tol and abs(h_tw - A4_HEIGHT_TWIPS) <= tol

        pg_mar = sp.find(f"{W}pgMar")
        top_tw = int(pg_mar.get(f"{W}top", "0") or 0) if pg_mar is not None else 0
        bottom_tw = int(pg_mar.get(f"{W}bottom", "0") or 0) if pg_mar is not None else 0
        left_tw = int(pg_mar.get(f"{W}left", "0") or 0) if pg_mar is not None else 0
        right_tw = int(pg_mar.get(f"{W}right", "0") or 0) if pg_mar is not None else 0
        hdr_tw = int(pg_mar.get(f"{W}header", "0") or 0) if pg_mar is not None else 0
        ftr_tw = int(pg_mar.get(f"{W}footer", "0") or 0) if pg_mar is not None else 0

        pg_num = sp.find(f"{W}pgNumType")
        pg_start = pg_num.get(f"{W}start") if pg_num is not None else None

        headers = []
        has_page_field = False
        for href in sp.findall(f"{W}headerReference"):
            rid = href.get(f"{R}id", "")
            htype = href.get(f"{W}type", "default")
            target = rel_map.get(rid, "")
            if target and _header_has_page_field(pkg, target):
                has_page_field = True
            headers.append({"type": htype, "rId": rid, "target": target})

        footers = []
        for fref in sp.findall(f"{W}footerReference"):
            rid = fref.get(f"{R}id", "")
            ftype = fref.get(f"{W}type", "default")
            footers.append({"type": ftype, "rId": rid, "target": rel_map.get(rid, "")})

        sec_type_el = sp.find(f"{W}type")
        sections.append({
            "indice": idx,
            "largura_cm": twips_to_cm(w_tw) if w_tw else None,
            "altura_cm": twips_to_cm(h_tw) if h_tw else None,
            "eh_a4": is_a4,
            "orientacao": "landscape" if is_landscape else "portrait",
            "tipo_quebra": sec_type_el.get(f"{W}val") if sec_type_el is not None else "nextPage",
            "margens_cm": {
                "superior": twips_to_cm(top_tw),
                "inferior": twips_to_cm(bottom_tw),
                "esquerda": twips_to_cm(left_tw),
                "direita": twips_to_cm(right_tw),
            },
            "distancia_cabecalho_cm": twips_to_cm(hdr_tw),
            "distancia_rodape_cm": twips_to_cm(ftr_tw),
            "cabecalhos": headers,
            "rodapes": footers,
            "tem_campo_page": has_page_field,
            "pg_num_start": int(pg_start) if (pg_start and pg_start.isdigit()) else pg_start,
        })
    return sections


def _inspect_doc_defaults(styles_root: Optional[ET.Element]) -> Dict[str, Any]:
    if styles_root is None:
        return {}
    dd = styles_root.find(f"{W}docDefaults")
    if dd is None:
        return {}
    rpr = dd.find(f"{W}rPrDefault/{W}rPr")
    ppr = dd.find(f"{W}pPrDefault/{W}pPr")
    info: Dict[str, Any] = {}
    if rpr is not None:
        rf = rpr.find(f"{W}rFonts")
        if rf is not None:
            info["font"] = rf.get(f"{W}ascii") or rf.get(f"{W}asciiTheme")
        sz = rpr.find(f"{W}sz")
        if sz is not None and (sz.get(f"{W}val") or "").isdigit():
            info["size_pt"] = int(sz.get(f"{W}val", "0")) / 2
        col = rpr.find(f"{W}color")
        if col is not None:
            info["color"] = col.get(f"{W}val")
    if ppr is not None:
        sp = ppr.find(f"{W}spacing")
        if sp is not None:
            info["spacing_line"] = sp.get(f"{W}line")
            info["spacing_after"] = sp.get(f"{W}after")
    return info


def inventariar(caminho: str, profile: str = "nbr14724") -> Dict[str, Any]:
    if profile not in PROFILE_CONFIGS:
        raise ValueError(f"Perfil inválido: {profile}")
    cfg = PROFILE_CONFIGS[profile]

    with DocxPackage(caminho) as pkg:
        partes = pkg.list_parts()
        doc_root, _ = pkg.get_xml("word/document.xml")
        styles_root: Optional[ET.Element] = None
        if pkg.part_exists("word/styles.xml"):
            styles_root, _ = pkg.get_xml("word/styles.xml")

        # Backwards-compatible counters
        estilos: Counter[str] = Counter()
        for p in doc_root.iter(f"{W}p"):
            estilo = p.find(f"{W}pPr/{W}pStyle")
            estilos[estilo.get(f"{W}val") if estilo is not None else "(padrão)"] += 1

        estruturas = {
            tag: sum(1 for _ in doc_root.iter(f"{W}{tag}"))
            for tag in _BODY_TAGS
        }
        partes_preservar = sorted(
            nome for nome in partes if nome.startswith(_PRESERVE_PREFIXES)
        )

        # Detailed ABNT audit
        sections = _inspect_sections(pkg, doc_root)
        doc_defaults = _inspect_doc_defaults(styles_root)
        analysis = classify_document(doc_root, styles_root=styles_root, profile=profile)
        cit_report = analyze_citations(pkg)

        fonts_counter: Counter[str] = Counter()
        body_sizes: Counter[str] = Counter()
        line_spacings: Counter[str] = Counter()
        first_line_indents: Counter[str] = Counter()
        alignments: Counter[str] = Counter()
        role_counts: Counter[str] = Counter()
        non_black_runs = 0
        titulos_detectados: List[Dict[str, Any]] = []
        pendencias: List[Dict[str, Any]] = []

        # Default fallbacks from docDefaults
        default_font = doc_defaults.get("font") or "(herdado)"
        default_size_pt = doc_defaults.get("size_pt")

        for cp in analysis.paragraphs:
            role_counts[cp.role] += 1
            p = cp.element
            ppr = p.find(f"{W}pPr")

            if cp.role in ("heading_1", "heading_2", "heading_3", "heading_4", "heading_5", "pretextual_heading", "posttextual_heading"):
                ol = ppr.find(f"{W}outlineLvl") if ppr is not None else None
                titulos_detectados.append({
                    "paragrafo_indice": cp.para_index,
                    "papel": cp.role,
                    "nivel": cp.heading_level,
                    "texto": cp.text,
                    "outline_lvl": int(ol.get(f"{W}val")) if (ol is not None and (ol.get(f"{W}val") or "").isdigit()) else None,
                })

            # Collect typography/spacing on non-empty runs
            for r in p.findall(f".//{W}r"):
                if r.find(f"{W}t") is None:
                    continue
                rpr = r.find(f"{W}rPr")
                rf = rpr.find(f"{W}rFonts") if rpr is not None else None
                f_name = None
                if rf is not None:
                    f_name = rf.get(f"{W}ascii") or rf.get(f"{W}hAnsi") or rf.get(f"{W}asciiTheme")
                fonts_counter[f_name or str(default_font)] += 1

                col = rpr.find(f"{W}color") if rpr is not None else None
                if col is not None:
                    cval = (col.get(f"{W}val") or "").upper()
                    if cval and cval not in ("000000", "AUTO"):
                        non_black_runs += 1

                if cp.role == "body":
                    sz = rpr.find(f"{W}sz") if rpr is not None else None
                    if sz is not None and (sz.get(f"{W}val") or "").isdigit():
                        body_sizes[f"{int(sz.get(f'{W}val')) / 2:g}pt"] += 1
                    elif default_size_pt is not None:
                        body_sizes[f"{default_size_pt:g}pt"] += 1

            if cp.role == "body" and not cp.is_empty:
                sp = ppr.find(f"{W}spacing") if ppr is not None else None
                if sp is not None and sp.get(f"{W}line"):
                    line_spacings[sp.get(f"{W}line", "")] += 1
                elif doc_defaults.get("spacing_line"):
                    line_spacings[str(doc_defaults["spacing_line"])] += 1

                ind = ppr.find(f"{W}ind") if ppr is not None else None
                if ind is not None and ind.get(f"{W}firstLine"):
                    fl_tw = int(ind.get(f"{W}firstLine", "0") or 0)
                    first_line_indents[f"{twips_to_cm(fl_tw)}cm"] += 1
                else:
                    first_line_indents["0cm"] += 1

                jc = ppr.find(f"{W}jc") if ppr is not None else None
                alignments[jc.get(f"{W}val", "left") if jc is not None else "(estilo/esquerda)"] += 1

        # Resumo / Abstract inspection
        resumo_words = sum(len(cp.text.split()) for cp in analysis.resumo_paragraphs)
        abstract_words = sum(len(cp.text.split()) for cp in analysis.abstract_paragraphs)
        resumo_spacings: List[str] = []
        for cp in analysis.resumo_paragraphs:
            sp = cp.element.find(f"{W}pPr/{W}spacing")
            if sp is not None and sp.get(f"{W}line"):
                resumo_spacings.append(sp.get(f"{W}line", ""))
            elif doc_defaults.get("spacing_line"):
                resumo_spacings.append(str(doc_defaults["spacing_line"]))

        # Build pendencias
        for sec in sections:
            if not sec["eh_a4"]:
                pendencias.append({
                    "severidade": "error",
                    "codigo": "FORMATO_NAO_A4",
                    "mensagem": f"Seção {sec['indice']} não está em A4 ({sec['largura_cm']}x{sec['altura_cm']} cm).",
                    "localizacao": f"seção {sec['indice']}",
                    "trecho": "",
                    "proposta": "Configurar página A4 (21 x 29,7 cm ou paisagem 29,7 x 21 cm).",
                })
            m = sec["margens_cm"]
            if (abs((m["superior"] or 0) - 3.0) > 0.15 or abs((m["esquerda"] or 0) - 3.0) > 0.15
                    or abs((m["inferior"] or 0) - 2.0) > 0.15 or abs((m["direita"] or 0) - 2.0) > 0.15):
                pendencias.append({
                    "severidade": "error",
                    "codigo": "MARGENS_FORA_ABNT",
                    "mensagem": f"Seção {sec['indice']} com margens {m} (esperado 3/3/2/2 cm).",
                    "localizacao": f"seção {sec['indice']}",
                    "trecho": "",
                    "proposta": "Aplicar margens ABNT: superior 3 cm, esquerda 3 cm, inferior 2 cm, direita 2 cm.",
                })

        expected_body_line = str(cfg["body_line_spacing"])
        if line_spacings and any(k != expected_body_line for k in line_spacings):
            pendencias.append({
                "severidade": "error",
                "codigo": "ESPACEJAMENTO_CORPO",
                "mensagem": f"Espaçamento do corpo ({dict(line_spacings)}) diverge do esperado para `{profile}` ({expected_body_line}).",
                "localizacao": "corpo textual",
                "trecho": "",
                "proposta": f"Aplicar espaçamento {expected_body_line} ({'1,0' if expected_body_line == '240' else '1,5'}) no corpo.",
            })

        if non_black_runs > 0:
            pendencias.append({
                "severidade": "warn",
                "codigo": "TEXTO_NAO_PRETO",
                "mensagem": f"Detectados {non_black_runs} trechos com cor diferente de preto (#000000).",
                "localizacao": "documento",
                "trecho": "",
                "proposta": "Normalizar cor de texto para #000000.",
            })

        # Profile-specific checks
        if profile == "ufrj":
            if analysis.has_capa and not analysis.institution_detected:
                pendencias.append({
                    "severidade": "warn",
                    "codigo": "UFRJ_INSTITUICAO_CAPA",
                    "mensagem": "Perfil UFRJ exige identificação da instituição na capa.",
                    "localizacao": "capa",
                    "trecho": "",
                    "proposta": "Incluir Universidade Federal do Rio de Janeiro (UFRJ) e unidade/programa na capa.",
                })
            if not analysis.has_ficha:
                pendencias.append({
                    "severidade": "warn",
                    "codigo": "UFRJ_FICHA_AUSENTE",
                    "mensagem": "Ficha catalográfica pós-folha de rosto não detectada (obrigatória para depósito UFRJ).",
                    "localizacao": "pós-folha de rosto",
                    "trecho": "",
                    "proposta": "Inserir ficha catalográfica oficial e excluí-la da contagem/numeração de páginas.",
                })
            if analysis.resumo_paragraphs:
                if not (cfg["abstract_min_words"] <= resumo_words <= cfg["abstract_max_words"]):
                    pendencias.append({
                        "severidade": "error",
                        "codigo": "UFRJ_RESUMO_EXTENSAO",
                        "mensagem": f"Resumo UFRJ tem {resumo_words} palavras (esperado 150–500 palavras).",
                        "localizacao": "resumo",
                        "trecho": "",
                        "proposta": "Ajustar extensão do resumo para 150–500 palavras.",
                    })
                if any(sp != str(LINE_15) for sp in resumo_spacings):
                    pendencias.append({
                        "severidade": "error",
                        "codigo": "UFRJ_RESUMO_ESPACAMENTO",
                        "mensagem": f"Resumo UFRJ deve usar entrelinha 1,5 (360); encontrado {resumo_spacings}.",
                        "localizacao": "resumo",
                        "trecho": "",
                        "proposta": "Aplicar espaçamento 1,5 (360) no resumo acadêmico UFRJ.",
                    })
                if analysis.resumo_keywords and ";" not in analysis.resumo_keywords:
                    pendencias.append({
                        "severidade": "warn",
                        "codigo": "UFRJ_PALAVRAS_CHAVE_SEPARADOR",
                        "mensagem": "Palavras-chave do resumo UFRJ devem ser separadas por ponto e vírgula (;).",
                        "localizacao": "resumo",
                        "trecho": analysis.resumo_keywords,
                        "proposta": "Separar palavras-chave com ponto e vírgula e encerrar com ponto.",
                    })
        elif profile == "nbr6022":
            if analysis.has_capa or analysis.has_folha_rosto or analysis.has_sumario:
                pendencias.append({
                    "severidade": "warn",
                    "codigo": "NBR6022_ESTRUTURA_MONOGRAFICA",
                    "mensagem": "Artigo NBR 6022 não utiliza capa, folha de rosto ou sumário.",
                    "localizacao": "pré-textual",
                    "trecho": "",
                    "proposta": "Remover capa/folha de rosto/sumário ou usar perfil nbr14724.",
                })
            if analysis.resumo_paragraphs and not (cfg["abstract_min_words"] <= resumo_words <= cfg["abstract_max_words"]):
                pendencias.append({
                    "severidade": "warn",
                    "codigo": "NBR6022_RESUMO_EXTENSAO",
                    "mensagem": f"Resumo de artigo NBR 6022 tem {resumo_words} palavras (recomendado 100–250 palavras).",
                    "localizacao": "resumo",
                    "trecho": "",
                    "proposta": "Ajustar resumo para 100–250 palavras.",
                })
        else:
            if analysis.resumo_paragraphs and not (cfg["abstract_min_words"] <= resumo_words <= cfg["abstract_max_words"]):
                pendencias.append({
                    "severidade": "warn",
                    "codigo": "RESUMO_EXTENSAO",
                    "mensagem": f"Resumo tem {resumo_words} palavras (recomendado {cfg['abstract_min_words']}–{cfg['abstract_max_words']}).",
                    "localizacao": "resumo",
                    "trecho": "",
                    "proposta": f"Ajustar resumo para {cfg['abstract_min_words']}–{cfg['abstract_max_words']} palavras.",
                })

        # Add citation pendencias
        for item in cit_report["chamadas_caixa_alta_legada"]:
            pendencias.append({
                "severidade": "error",
                "codigo": "NBR10520_CAIXA_ALTA",
                "mensagem": f"Chamada legada em caixa alta: {item['original']}",
                "localizacao": f"parágrafo {item['paragrafo_indice']} ({item['localizacao']})",
                "trecho": item["original"],
                "proposta": f"Converter para {item['proposta']} (NBR 10520:2023).",
            })
        for item in cit_report["citacoes_sem_referencia"]:
            pendencias.append({
                "severidade": "error",
                "codigo": "CITACAO_SEM_REFERENCIA",
                "mensagem": f"Citação sem correspondência em REFERÊNCIAS: {item['chamada']}",
                "localizacao": f"parágrafo {item['paragrafo_indice']} ({item['localizacao']})",
                "trecho": item["chamada"],
                "proposta": "Incluir referência completa na lista ou corrigir grafia/ano.",
            })
        for item in cit_report["referencias_nao_citadas"]:
            pendencias.append({
                "severidade": "warn",
                "codigo": "REFERENCIA_NAO_CITADA",
                "mensagem": "Referência listada mas não citada no corpo do trabalho.",
                "localizacao": f"parágrafo {item['paragrafo_indice']}",
                "trecho": item["texto"][:120],
                "proposta": "Citar no texto ou mover para bibliografia complementar se aplicável.",
            })
        for item in cit_report["citacoes_diretas_sem_pagina"]:
            pendencias.append({
                "severidade": "warn",
                "codigo": "CITACAO_DIRETA_SEM_PAGINA",
                "mensagem": f"Citação direta sem página/localizador: {item['chamada']}",
                "localizacao": f"parágrafo {item['paragrafo_indice']} ({item['localizacao']})",
                "trecho": item["trecho"][:120],
                "proposta": "Informar página (ex.: p. 17) ou localizador da fonte consultada.",
            })

        return {
            "arquivo": caminho,
            "parágrafos_por_estilo": dict(estilos),
            "estruturas_no_corpo": estruturas,
            "partes_a_preservar": partes_preservar,
            "abnt_auditoria": {
                "perfil": profile,
                "secoes": sections,
                "tipografia_e_espacamento": {
                    "fontes_detectadas": dict(fonts_counter),
                    "tamanhos_corpo_pt": dict(body_sizes),
                    "trechos_nao_pretos": non_black_runs,
                    "espacamentos_entre_linhas": dict(line_spacings),
                    "espacamento_esperado_corpo": cfg["body_line_spacing"],
                    "recuos_primeira_linha_cm": dict(first_line_indents),
                    "alinhamentos": dict(alignments),
                    "doc_defaults": doc_defaults,
                },
                "papeis_paragrafos": dict(role_counts),
                "titulos_detectados": titulos_detectados,
                "estrutura_pre_textual": {
                    "has_capa": analysis.has_capa,
                    "has_folha_rosto": analysis.has_folha_rosto,
                    "has_ficha": analysis.has_ficha,
                    "has_sumario": analysis.has_sumario,
                    "institution_detected": analysis.institution_detected,
                },
                "resumo_analise": {
                    "resumo_palavras": resumo_words,
                    "resumo_espacamentos": resumo_spacings,
                    "resumo_palavras_chave": analysis.resumo_keywords,
                    "abstract_palavras": abstract_words,
                    "abstract_keywords": analysis.abstract_keywords,
                    "limites_esperados": [cfg["abstract_min_words"], cfg["abstract_max_words"]],
                    "espacamento_esperado_resumo": cfg["abstract_line_spacing"],
                },
                "citacoes_e_referencias": {
                    "sistema_detectado": cit_report["sistema_detectado"],
                    "resumo": cit_report["resumo"],
                    "citacoes_sem_referencia": cit_report["citacoes_sem_referencia"],
                    "referencias_nao_citadas": cit_report["referencias_nao_citadas"],
                    "chamadas_caixa_alta_legada": cit_report["chamadas_caixa_alta_legada"],
                    "citacoes_diretas_sem_pagina": cit_report["citacoes_diretas_sem_pagina"],
                    "campos_gerenciador_referencias": cit_report["campos_gerenciador_referencias"],
                },
                "pendencias": pendencias,
            },
        }


def format_inventory_markdown(items: List[Dict[str, Any]]) -> str:
    blocks: List[str] = []
    for item in items:
        aud = item["abnt_auditoria"]
        cit_res = aud["citacoes_e_referencias"]["resumo"]
        lines = [
            f"# Inventário e Auditoria ABNT — `{item['arquivo']}`",
            "",
            f"- **Perfil**: `{aud['perfil']}`",
            f"- **Seções**: {len(aud['secoes'])}",
            f"- **Estilos de parágrafo**: {item['parágrafos_por_estilo']}",
            f"- **Papéis classificados**: {aud['papeis_paragrafos']}",
            f"- **Citações**: {cit_res['total_citacoes']} | **Referências**: {cit_res['total_referencias']} | **Campos ADDIN**: {cit_res['campos_gerenciador_referencias']}",
            f"- **Pendências**: {len(aud['pendencias'])}",
            "",
        ]
        if aud["pendencias"]:
            lines.append("## Pendências")
            for p in aud["pendencias"]:
                lines.append(f"- **[{p['severidade'].upper()}]** `{p['codigo']}` ({p['localizacao']}): {p['mensagem']}")
            lines.append("")
        blocks.append("\n".join(lines))
    return "\n---\n".join(blocks)


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", nargs="+", help="Arquivo(s) .docx a inventariar e auditar")
    parser.add_argument("--format", choices=["json", "md"], default="json")
    parser.add_argument("--profile", choices=list(VALID_PROFILES), default="nbr14724")
    args = parser.parse_args(argv)

    results = [inventariar(p, profile=args.profile) for p in args.docx]
    if args.format == "md":
        print(format_inventory_markdown(results))
    else:
        print(json.dumps(results, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
