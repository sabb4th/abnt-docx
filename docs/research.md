# Pesquisa e Rastreabilidade Arquitetural (`abnt-docx`)

Este documento registra as referências analisadas no ecossistema de *Agent Skills* e formatação acadêmica ABNT, bem como a tradução concreta de cada prática para a arquitetura atual do `abnt-docx`.

## Ecossistemas e referências analisadas

| Origem | Foco principal | Pontos fortes observados | Lacunas / Riscos identificados |
|---|---|---|---|
| **`agentskills.io`** | Especificação aberta de *Agent Skills* | Frontmatter YAML enxuto (`name`, `description`, `license`, `metadata`), divulgação progressiva (*discovery* → *activation* → *execution*), separação entre `SKILL.md`, `scripts/`, `references/` e `agents/`. | Não define contratos internos de verificação para documentos complexos (OOXML). |
| **`anthropics/skills` (`skills/docx`)** | Manipulação geral de `.docx` em nível XML | Desempacotamento ZIP + edição XML direcionada preservando partes existentes; inspeção visual renderizada via LibreOffice + `pdftoppm`; regras rígidas de segurança OOXML (`mc:Ignorable`, ordenação de tags, preservação de revisões/comentários e runs divididos). | Voltado a documentos genéricos em inglês; depende de ferramentas externas (`pandoc`, Node `docx-js`, `defusedxml`/`lxml`) e não cobre normas ABNT brasileiras. |
| **OpenAI / Codex `documents` (`agents/openai.yaml`)** | Padronização multiagente e manifesto de interface | Uso de `agents/openai.yaml` (`display_name`, `short_description`, `default_prompt`) e portões explícitos de validação antes da entrega final. | Não traz automação específica para ABNT, paginação em 3 seções ou citações NBR 10520:2023. |
| **`carlosafjr-dev/abnt-academico-skill`** | Orientação normativa ABNT em português | Cobertura ampla das normas NBR 14724, NBR 10520:2023, NBR 6023, NBR 6022 e perfis institucionais brasileiros em linguagem operacional. | Predominantemente instrucional (baseado em prompt); carece de motor Python determinístico, auditoria estruturada e verificação OOXML/visual automatizada. |
| **`viniciusvcgprofssional/claude-skills-academic` & `SpecIR/specc-abnt`** | Fluxo de escrita acadêmica e compilação estruturada ABNT | Separação clara entre especificação do conteúdo/estrutura e geração padronizada; suporte a múltiplos perfis documentais (monografia, artigo, projeto, relatório). | Modelos rígidos orientados a criação do zero (`SpecCompiler`/templates), com pouca aderência à reformatação segura de `.docx` já existentes de usuários. |
| **`cardososampaio/rcs-skills-academicas`** | Fluxo de pesquisa científica em português | Ênfase em rastreabilidade bibliográfica, checagem cruzada entre citações no texto e referências, e reporte explícito de lacunas sem fabricar metadados. | Não implementa normalização OOXML automatizada de chamadas nem proteção de campos de gerenciadores (`ZOTERO`/`MENDELEY`/`ENDNOTE`). |

## Rastreabilidade: da pesquisa à implementação no `abnt-docx`

1. **Divulgação progressiva e portabilidade (`agentskills.io` + OpenAI/Codex)**
   - `SKILL.md` mantido abaixo de 150 linhas com árvore de decisão direta, frontmatter validável (`name`, `description`, `license`, `metadata`) e carregamento sob demanda dos 5 guias em `references/`.
   - Adição de `agents/openai.yaml` (`interface.display_name`, `short_description`, `default_prompt`) para compatibilidade com Codex/ChatGPT além de Claude Code, Gemini CLI e Antigravity.

2. **Edição OOXML sem destruição e zero dependências externas (`anthropics/skills/docx`)**
   - Em vez de `python-docx` ou `lxml` (que frequentemente descartam partes não mapeadas ou exigem instalação nativa), todo o motor em `scripts/ooxml_lib.py` usa exclusivamente a biblioteca padrão do Python 3 (`zipfile`, `xml.etree.ElementTree`).
   - Preservação dinâmica de `xmlns:*` e `mc:Ignorable` por parte XML, ordenação estrita (`PPR_ORDER`, `RPR_ORDER`, `SECTPR_ORDER`, `STYLE_ORDER`), atualização de `<w:docDefaults>` e portão obrigatório `scripts/validate_docx.py`.

3. **Inspeção visual isolada em PDF/PNG (`anthropics/skills/docx`)**
   - Implementado em `scripts/render_verify.py` com `HOME` temporário e `-env:UserInstallation=file://<tmp_profile>` para executar `soffice --headless` e `pdftoppm -png -r 150` com segurança em ambientes concorrentes.

4. **Perfis normativos brasileiros e extensão institucional (`abnt-academico-skill` + `specc-abnt`)**
   - Cinco perfis unificados via `--profile` em `inventario.py`, `apply_abnt.py` e `create_abnt.py`: `nbr14724`, `ufrj` (SiBI 9ª ed. 2026 com ficha catalográfica fora da contagem e resumo em `1,5`), `nbr6022` (artigo sem capa/sumário), `nbr15287` (projeto de pesquisa com natureza a `~8 cm`) e `nbr10719` (relatório com corpo em `1,0`).
   - Suporte tanto a reformatação de `.docx` existente (`apply_abnt.py`) quanto a criação limpa do zero a partir de `spec.json` ou `spec.md` (`create_abnt.py`), incluindo paginação ABNT em 3 partes e exclusão de pré-textuais do sumário (`outlineLvl="9"`).

5. **Confiabilidade bibliográfica e proteção de gerenciadores (`rcs-skills-academicas` + `anthropics/skills/docx`)**
   - Implementado em `scripts/check_citations.py` com reconstrução lógica de runs através de `<w:proofErr>`, detecção de chamadas legadas em caixa alta (NBR 10520:2023), preservação de partículas minúsculas (`de`, `da`, `do`, `das`, `dos`, `e`), algarismos romanos e siglas, cruzamento bidirecional com `REFERÊNCIAS`, reporte de citações diretas sem página e proteção estrita (somente leitura) de campos `ADDIN` do Zotero, Mendeley e EndNote.
