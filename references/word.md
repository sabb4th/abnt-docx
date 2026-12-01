# Edição, OOXML e Verificação no Word

Este guia detalha o fluxo técnico para auditar, formatar, criar e verificar arquivos `.docx` preservando a integridade estrutural do OOXML (OpenXML).

## Arquitetura dos 7 scripts (Python stdlib puro)

Todos os scripts em `scripts/` usam **exclusivamente a biblioteca padrão do Python 3** (`zipfile`, `xml.etree.ElementTree`, `json`, `re`, `argparse`, `subprocess`, `tempfile`, `pathlib`, `shutil`), sem exigir `python-docx`, `lxml` ou pacotes externos:

1. **`scripts/ooxml_lib.py`** — Motor compartilhado OOXML: desempacotamento/empacotamento seguro (`safe_unpack`, `safe_pack`, `DocxPackage`), preservação dinâmica de `xmlns:*` e `mc:Ignorable` por parte XML, inserção ordenada (`set_child_ordered`), atualização de `<w:docDefaults>` (`update_doc_defaults`) e fontes (`set_run_font`), coalescência lógica de runs (`coalesce_runs`, `iter_logical_text_spans`), criação de cabeçalhos (`ensure_header_part`) e constantes de medidas ABNT em twips (A4 retrato `11906x16838`, A4 paisagem `16838x11906`, margens `3 cm` = `1701`, `2 cm` = `1134`, recuo `1,25 cm` = `709`, citação longa `4 cm` = `2268`, natureza do trabalho `~8 cm` = `4536`).
2. **`scripts/inventario.py`** — Auditoria não destrutiva e comparação estrutural:
   ```bash
   python3 scripts/inventario.py "entrada.docx" ["saida-ABNT.docx"] --format json|md --profile nbr14724|ufrj|nbr6022|nbr15287|nbr10719
   ```
   Mantém chaves compatíveis (`arquivo`, `parágrafos_por_estilo`, `estruturas_no_corpo`, `partes_a_preservar`) e adiciona `abnt_auditoria` (seções, A4/margens, tipografia/espaçamento, papéis editoriais, resumo de citações/referências e `pendencias` com severidade, localização e correção proposta).
3. **`scripts/apply_abnt.py`** — Formatação de `.docx` existente em novo caminho (padrão `<stem>-ABNT.docx` se `-o` for omitido; `--dry-run` não grava arquivos):
   ```bash
   python3 scripts/apply_abnt.py "entrada.docx" -o "saida-ABNT.docx" \
     --profile nbr14724 --font "Arial" --small-size 10 --indent-cm 1.25 \
     --normalize-citations --fix-references --page-numbers \
     --heading-numbering --page-break-h1 --insert-toc --report "relatorio.json"
   ```
4. **`scripts/create_abnt.py`** — Criação limpa de `.docx` do zero a partir de `spec.json` ou `spec.md`:
   ```bash
   python3 scripts/create_abnt.py "spec.json" -o "saida-ABNT.docx" --profile nbr14724
   ```
5. **`scripts/check_citations.py`** — Cruzamento NBR 10520:2023 × NBR 6023:2025:
   ```bash
   python3 scripts/check_citations.py "entrada.docx" --format json|md [--fix-out "saida.docx"]
   ```
   Relata `citacoes_sem_referencia`, `referencias_nao_citadas`, `chamadas_caixa_alta_legada`, `citacoes_diretas_sem_pagina` e `campos_gerenciador_referencias`. Trata partículas minúsculas (`de`, `da`, `do`, `das`, `dos`, `e`), algarismos romanos, siglas (embutidas + derivadas de `REFERÊNCIAS`), múltiplos anos `(Silva, 2019, 2021)`, múltiplos autores `(Costa, 2023; Reis, 2020)`, `et al.` e `apud`.
6. **`scripts/validate_docx.py`** — Portão estrutural OOXML:
   ```bash
   python3 scripts/validate_docx.py "saida-ABNT.docx" [--original "entrada.docx"] [--allow-structural-additions]
   ```
   Verifica segurança ZIP, parsing XML, `xmlns`/`mc:Ignorable`, `[Content_Types].xml`, alvos `.rels`, ordenação de elementos `<w:pPr>`, `<w:rPr>`, `<w:sectPr>` e preservação em relação ao original (`--allow-structural-additions` permite acréscimos esperados de `fldChar`, `sdt`, `sectPr` e `headerReference`).
7. **`scripts/render_verify.py`** — Renderização visual headless com LibreOffice + `pdftoppm`:
   ```bash
   python3 scripts/render_verify.py "saida-ABNT.docx" --output-dir "/tmp/abnt_verify" --dpi 150 [--emit-pdf]
   ```
   Usa `HOME` temporário isolado e `-env:UserInstallation=file://<tmp_profile>` para evitar colisão de perfil, gera PDF via `soffice --headless`, converte para `page-01.png`, ... via `pdftoppm -png` e imprime manifesto JSON (`page_count`, `pdf_path`, `png_paths`).

## Regras críticas de segurança OOXML

### Preservação dinâmica de `xmlns` e `mc:Ignorable`
Uma chamada simples a `xml.etree.ElementTree.tostring()` renomeia prefixos (`ns0`, `ns1`) e perde declarações de namespaces usados apenas dentro de atributos como `mc:Ignorable="w14 w15 wp14"`. Se um prefixo listado em `mc:Ignorable` desaparecer do elemento raiz, o Microsoft Word rejeita ou acusa arquivo corrompido. Por isso, `ooxml_lib.py` extrai os prefixos e atributos `xmlns:*` originais de cada parte XML antes da edição e os restaura dinamicamente na serialização via `DocxPackage`.

### Ordenação estrita de filhos no esquema OOXML
O Word e o LibreOffice exigem ordem exata dos filhos dentro de elementos compostos; inserir uma tag fora da sequência do esquema (ECMA-376) faz com que propriedades sejam ignoradas ou gerem erro de validação:
- **`<w:pPr>` (`PPR_ORDER`)**: `pStyle`, `keepNext`, `keepLines`, `pageBreakBefore`, ..., `numPr`, ..., `spacing`, `ind`, ..., `jc`, `outlineLvl`, ..., `sectPr`.
- **`<w:rPr>` (`RPR_ORDER`)**: `rStyle`, `rFonts`, `b`, `bCs`, `i`, `iCs`, ..., `color`, `spacing`, ..., `sz`, `szCs`, `u`, `vertAlign`, ...
- **`<w:sectPr>` (`SECTPR_ORDER`)**: `headerReference`, `footerReference`, `type`, `pgSz`, `pgMar`, `pgNumType`, `titlePg`, `cols`, `docGrid`, ...
- **`<w:style>` (`STYLE_ORDER`)**: `name`, `aliases`, `basedOn`, `next`, `link`, ..., `pPr`, `rPr`, `tblPr`, ...

Sempre utilize `set_child_ordered()` ao criar ou modificar propriedades.

### Tipografia, `<w:docDefaults>` e preservação semântica
1. Atualize `<w:docDefaults>` (`w:rPrDefault`/`w:rPr` e `w:pPrDefault`/`w:pPr`) em `word/styles.xml` além dos estilos `Normal`, `Heading1`–`Heading5` e estilos derivados.
2. Em cada parágrafo mapeado para um papel editorial (corpo, citação longa, título, legenda, fonte, referência), remova formatação direta conflitante (`rFonts`, `sz`, `szCs`, `spacing`, `ind`) **sem apagar** itálico semântico (`<w:i/>`), negrito intencional, sobrescrito/subscrito (`vertAlign`), hiperlinks (`<w:hyperlink>`) ou equações (`<m:oMath>`).

### Coalescência de runs, `<w:proofErr>` e campos `ADDIN`
O Word fragmenta chamadas como `(SILVA, 2020)` entre múltiplos `<w:r>` intercalados por marcadores de correção ortográfica (`<w:proofErr>`) ou revisões (`<w:ins>`, `<w:del>`).
- Use `iter_logical_text_spans()` e `coalesce_runs()` para localizar e normalizar chamadas sem destruir a estrutura XML.
- **Proteção de `ADDIN`:** campos do Zotero, Mendeley e EndNote ficam dentro de `<w:fldChar>` + `<w:instrText>` contendo `ADDIN ZOTERO_ITEM` / `ADDIN Mendeley` / `ADDIN EN.CITE`. Nunca reescreva o texto exibido dentro de um campo `ADDIN` via regex; preserve-os intactos e liste-os em `campos_gerenciador_referencias`.

### Paginação em 3 partes, `sectPr`, páginas em branco e Sumário
- **Estrutura de 3 seções (NBR 14724 / UFRJ / modelos com capa):**
  1. **Seção 1 (Capa):** `<w:pPr><w:sectPr>` no último parágrafo da capa, sem numeração nem contagem, cabeçalho vazio.
  2. **Seção 2 (Pré-textuais):** `<w:pPr><w:sectPr>` no último parágrafo pré-textual (após Sumário), com `<w:pgNumType w:start="1"/>` na folha de rosto e cabeçalho sem número visível (em `ufrj`, a ficha catalográfica permanece fora da contagem/exibição).
  3. **Seção 3 (Textuais e Pós-textuais):** `<w:sectPr>` final de `<w:body>`, herdando contagem contínua e inserindo campo `PAGE` no cabeçalho superior direito (`2 cm` das bordas superior e externa).
- **Supressão de páginas em branco:** ao usar quebras `nextPage` ou `pageBreakBefore`, remova parágrafos vazios redundantes imediatamente anteriores para evitar folhas em branco espúrias.
- **Exclusão de pré-textuais do Sumário:** aplique `<w:outlineLvl w:val="9"/>` em títulos pré-textuais (Resumo, Listas, Sumário, Folha de aprovação) para que não apareçam no campo `TOC`, mantendo níveis `0`–`4` (`Heading1`–`Heading5`) nos títulos textuais e nível `0` nos títulos pós-textuais sem indicativo numérico (Referências, Glossário, Apêndice, Anexo).
- **Seções paisagem:** preserve `pgSz` invertido (`16838x11906`) e margens correspondentes apenas em seções de tabelas ou ilustrações extensas.

## Fluxo prático de edição e verificação

1. **Inventário inicial:** rode `inventario.py` e `check_citations.py` na entrada para mapear seções, estilos, mídias, equações, notas e citações.
2. **Edição controlada:** aplique `apply_abnt.py` (ou gere com `create_abnt.py`), mantendo o original intocado.
3. **Portão estrutural:** valide com `validate_docx.py --original ... --allow-structural-additions` e compare inventários com `inventario.py "entrada.docx" "saida-ABNT.docx"`. Investigue qualquer perda em `partes_a_preservar`, `tbl`, `drawing`, `footnoteReference` ou equações.
4. **Inspeção visual (LibreOffice):** execute `render_verify.py` e examine os PNGs gerados:
   - Confira transições entre capa, folha de rosto, sumário e página 1 do texto (primeiro número exibido = total acumulado a partir da folha de rosto, salvo ficha catalográfica UFRJ).
   - Conte as linhas de citações diretas na largura final para decidir o limite de 3 linhas (não estime por palavras).
   - Confirme cabeçalhos repetidos em tabelas que quebram de página e alinhamento de títulos, legendas e fontes.
   - Se faltar LibreOffice ou `pdftoppm`, registre explicitamente as verificações visuais e atualizações de campos pendentes.

## Solução de problemas comuns

### Quando um título desaparece do sumário
No Word, ative o painel de navegação e localize o título ausente. Se o documento usar estilo próprio, verifique o elemento `<w:outlineLvl>` do parágrafo/estilo e os estilos incluídos nas opções do `TOC`. Associe títulos textuais aos níveis `0`–`4` (`Heading1`–`Heading5`), títulos pré-textuais a `outlineLvl="9"`, atualize o campo `TOC` no Word ou LibreOffice e confira o alinhamento à direita dos números de página nas tabulações dos estilos `TOC1`–`TOC5`.

### Quando uma chamada atravessa vários trechos formatados
Uma chamada como `(Silva, 2020)` pode estar dividida entre vários elementos `<w:r>` e `<w:proofErr>` mesmo quando aparece inteira na tela. O `check_citations.py` e o `apply_abnt.py` reconstroem o texto lógico via `iter_logical_text_spans()` antes de aplicar normalizações. Se a chamada pertencer a um campo `ADDIN` (Zotero, Mendeley, EndNote), atualize o estilo pelo gerenciador bibliográfico quando disponível e confirme no documento salvo que o campo continua íntegro.
