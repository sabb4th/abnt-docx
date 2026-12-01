---
name: abnt-docx
description: Audita, formata e cria arquivos Word (.docx) nas normas ABNT vigentes (NBR 14724, NBR 10520:2023, NBR 6023:2025, NBR 6022, NBR 15287, NBR 10719) e perfil UFRJ. Use para TCC, monografia, dissertação, tese, artigo, projeto, relatório, citações, referências, resumos e sumário.
license: MIT
metadata:
  author: abnt-docx
  version: "2.0.0"
  standards: "NBR 14724:2024, NBR 10520:2023, NBR 6023:2025, NBR 6022:2018, NBR 15287:2025, NBR 10719:2015"
---

# ABNT DOCX — Formatação, Auditoria e Criação

Entregue uma cópia editável em caminho novo (ou crie do zero), preservando texto, dados, autoria, mídias, notas, equações e campos de gerenciadores (Zotero, Mendeley, EndNote). Localize `scripts/` e `references/` relativos a este `SKILL.md`, mesmo quando o `.docx` estiver em outro diretório.

## Árvore de Decisão

1. **Identifique gênero, escopo e destinatário.** Examine folha de rosto, sumário ou edital para escolher o `--profile` adequado. Se faltar dado essencial que altere a estrutura, pergunte; em ajustes pontuais, prossiga.
2. **Auditoria (somente leitura):**
   ```bash
   python3 scripts/inventario.py "entrada.docx" --format md --profile nbr14724
   python3 scripts/check_citations.py "entrada.docx" --format md
   ```
   Entregue achados com severidade, localização e correção proposta.
3. **Formatação de `.docx` existente:**
   ```bash
   python3 scripts/apply_abnt.py "entrada.docx" -o "saida-ABNT.docx" \
     --profile nbr14724 --font "Arial" --small-size 10 --indent-cm 1.25 \
     --normalize-citations --fix-references --page-numbers \
     --heading-numbering --page-break-h1 --insert-toc --report "relatorio.json"
   ```
   Use `--dry-run` para simular sem gravar arquivos.
4. **Criação do zero (`spec.json` ou `spec.md`):**
   ```bash
   python3 scripts/create_abnt.py "especificacao.json" -o "trabalho-ABNT.docx" --profile nbr14724
   ```
5. **Revisão pontual de citações e referências:**
   ```bash
   python3 scripts/check_citations.py "entrada.docx" --format md --fix-out "saida-citacoes.docx"
   ```
   Campos `ADDIN` de gerenciadores são preservados somente leitura e listados no relatório.

## Perfis (`--profile`)

| Perfil | Norma / Uso | Entrelinha corpo | Estrutura e paginação | Resumo |
|---|---|---|---|---|
| `nbr14724` | TCC, monografia, dissertação, tese | `1,5` (`360`) | Capa + Folha de Rosto + Sumário; 3 seções (capa sem contagem -> pré-textuais `start=1` sem número -> texto `PAGE` topo direito) | 150–500 palavras, `1,0` |
| `ufrj` | UFRJ (SiBI 9ª ed., 2026) | `1,5` (`360`) | Capa + Folha de Rosto + Ficha Catalográfica (fora da contagem) + Sumário | 150–500 palavras, **`1,5` (`360`)**, `;` |
| `nbr6022` | Artigo científico (NBR 6022:2018) | `1,5` (`360`) | Sem Capa, Folha de Rosto ou Sumário; `PAGE` visível desde a página 1 | 100–250 palavras, `1,0` |
| `nbr15287` | Projeto de pesquisa (NBR 15287:2025) | `1,5` (`360`) | Capa opcional + Folha de Rosto + Sumário; 3 seções se houver capa; natureza `~8 cm` | Opcional conforme edital |
| `nbr10719` | Relatório técnico/científico | **`1,0` (`240`)** | Capa opcional + Folha de Rosto + Resumo + Sumário; 3 seções se houver capa | Recomendado, `1,0` |

## Guias de Referência (carregar sob demanda)

- Escolha de perfil, gêneros e regras da instituição: [Tipos e elementos](references/tipos.md)
- Estrutura, ordem, estilos, paginação e UFRJ: [Apresentação](references/apresentacao.md)
- Regras da NBR 10520:2023 e notas: [Citações](references/citacoes.md)
- Modelos e transcrição da NBR 6023:2025: [Referências](references/referencias.md)
- Motor OOXML, os 7 scripts stdlib e QA visual: [Edição e verificação no Word](references/word.md)

## Portão Obrigatório de Verificação

Antes de entregar qualquer `.docx` gerado ou formatado, execute:

```bash
python3 scripts/validate_docx.py "saida-ABNT.docx" --original "entrada.docx" --allow-structural-additions
python3 scripts/inventario.py "entrada.docx" "saida-ABNT.docx" --format json
python3 scripts/render_verify.py "saida-ABNT.docx" --output-dir "/tmp/abnt_verify" --dpi 150
```

(Em criação do zero, omita `--original` e `--allow-structural-additions`.)

- **Inspeção visual:** abra os PNGs gerados (`page-01.png`, ...) para conferir quebras de seção, início da numeração, largura real de citações diretas (> 3 linhas), continuidade de tabelas e alinhamento do sumário. Se faltar LibreOffice/`pdftoppm`, registre explicitamente quais verificações visuais ficaram pendentes.
- **Relatório final:** informe o perfil e as edições aplicadas, diferencie exigência normativa de recomendação e escolha institucional, e liste pendências que dependam do autor (ex.: página ausente em transcrição, ano de defesa ou ficha catalográfica).
