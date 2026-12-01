# abnt-docx

Skill compatível com o padrão aberto [Agent Skills](https://agentskills.io) para **auditar, formatar e criar arquivos Word (`.docx`)** segundo as normas ABNT vigentes, com motor OOXML em **Python 3 puro (zero dependências externas)**.

## Recursos principais

- **Auditoria estrutural e normativa (`scripts/inventario.py`)**: mapeia estilos, seções, margens A4, tipografia, papéis editoriais, mídias/equações/notas a preservar e pendências priorizadas (JSON ou Markdown).
- **Formatação segura de `.docx` existentes (`scripts/apply_abnt.py`)**: aplica regras ABNT em cópia editável preservando mídias, tabelas, notas, equações, links e campos Zotero/Mendeley/EndNote (`ADDIN`), com suporte a `--dry-run` e relatório JSON.
- **Criação do zero (`scripts/create_abnt.py`)**: gera `.docx` completo a partir de especificação estruturada em JSON (`spec.json`) ou Markdown (`spec.md`).
- **Verificação e normalização de citações (`scripts/check_citations.py`)**: aplica a **ABNT NBR 10520:2023** (migração de sobrenomes em CAIXA ALTA para caixa mista, preservando siglas, partículas minúsculas `de/da/do/das/dos/e` e algarismos romanos), cruza chamadas com `REFERÊNCIAS` (**NBR 6023:2025**) e sinaliza citações diretas sem página.
- **Portão OOXML (`scripts/validate_docx.py`)**: valida ZIP, XML, preservação dinâmica de `xmlns`/`mc:Ignorable`, ordenação estrita de elementos (`w:pPr`, `w:rPr`, `w:sectPr`), `[Content_Types].xml`, `.rels` e integridade frente ao original.
- **Inspeção visual headless (`scripts/render_verify.py`)**: renderiza via LibreOffice (`soffice --headless` com perfil isolado) + `pdftoppm` para imagens PNG página a página.

## Perfis disponíveis (`--profile`)

| Perfil | Norma / Instituição | Entrelinha corpo | Estrutura & Paginação | Resumo |
|---|---|---|---|---|
| `nbr14724` | ABNT NBR 14724:2024 (corr. 2025) | `1,5` (`360`) | Capa + Folha de Rosto + Sumário; paginação em 3 seções (capa sem contagem → pré-textuais `start=1` sem número → texto `PAGE` no topo direito) | 150–500 palavras, `1,0` |
| `ufrj` | Manual SiBI/UFRJ (9ª ed., 2026) | `1,5` (`360`) | Capa + Folha de Rosto + Ficha Catalográfica (excluída da contagem) + Sumário | 150–500 palavras, **`1,5` (`360`)**, palavras-chave com `;` |
| `nbr6022` | ABNT NBR 6022:2018 (Artigo) | `1,5` (`360`) | Sem Capa, Folha de Rosto ou Sumário; `PAGE` visível a partir da página 1 | 100–250 palavras, `1,0` |
| `nbr15287` | ABNT NBR 15287:2025 (Projeto) | `1,5` (`360`) | Capa opcional + Folha de Rosto + Sumário; 3 seções se houver capa; natureza com recuo `~8 cm` | Opcional conforme edital |
| `nbr10719` | ABNT NBR 10719:2015 (Relatório) | **`1,0` (`240`)** | Capa opcional + Folha de Rosto + Resumo + Sumário; 3 seções se houver capa | Recomendado, `1,0` |

## Instalação

### Requisitos
- **Python 3.10+** (somente biblioteca padrão — não requer `pip install`).
- **Opcional (para renderização visual `render_verify.py`):** LibreOffice (`soffice`) e `poppler-utils` (`pdftoppm`).

### Via `npx skills`
```bash
npx skills add sabb4th/abnt-docx
```

### Instalação manual via `git clone`

- **Antigravity / Gemini CLI:**
  ```bash
  git clone https://github.com/sabb4th/abnt-docx.git ~/.gemini/config/skills/abnt-docx
  # ou no diretório compartilhado de agentes:
  git clone https://github.com/sabb4th/abnt-docx.git ~/.agents/skills/abnt-docx
  ```
- **Codex CLI / OpenAI Agents:**
  ```bash
  git clone https://github.com/sabb4th/abnt-docx.git ~/.codex/skills/abnt-docx
  # ou:
  git clone https://github.com/sabb4th/abnt-docx.git ~/.agents/skills/abnt-docx
  ```

## Uso via CLI

Execute os comandos a partir da pasta da skill (`abnt-docx/`):

```bash
# 1. Auditar um .docx existente (somente leitura)
python3 scripts/inventario.py "trabalho.docx" --format md --profile nbr14724
python3 scripts/check_citations.py "trabalho.docx" --format md

# 2. Formatar um .docx existente em novo caminho
python3 scripts/apply_abnt.py "trabalho.docx" -o "trabalho-ABNT.docx" \
  --profile ufrj --font "Arial" --small-size 10 --indent-cm 1.25 \
  --normalize-citations --fix-references --page-numbers \
  --heading-numbering --page-break-h1 --insert-toc --report "relatorio.json"

# 3. Criar um .docx do zero a partir de JSON ou Markdown
python3 scripts/create_abnt.py "especificacao.json" -o "novo-ABNT.docx" --profile nbr14724

# 4. Validar integridade OOXML e comparar com o original
python3 scripts/validate_docx.py "trabalho-ABNT.docx" --original "trabalho.docx" --allow-structural-additions
python3 scripts/inventario.py "trabalho.docx" "trabalho-ABNT.docx" --format json

# 5. Renderizar páginas em PNG para inspeção visual
python3 scripts/render_verify.py "trabalho-ABNT.docx" --output-dir "/tmp/abnt_verify" --dpi 150
```

## Estrutura do repositório

```text
abnt-docx/
├── SKILL.md                  # Instruções principais da skill (< 150 linhas)
├── agents/
│   └── openai.yaml           # Metadados de interface para Codex / ChatGPT
├── scripts/
│   ├── ooxml_lib.py          # Motor OOXML stdlib (ZIP, namespaces, ordenação, runs, seções)
│   ├── inventario.py         # Inventário estrutural e auditoria ABNT
│   ├── apply_abnt.py         # Formatação não destrutiva de .docx existentes
│   ├── create_abnt.py        # Geração do zero via spec.json / spec.md
│   ├── check_citations.py    # Cruzamento NBR 10520:2023 × NBR 6023:2025 e proteção ADDIN
│   ├── validate_docx.py      # Validador estrutural OOXML
│   └── render_verify.py      # Renderização LibreOffice + pdftoppm isolada
├── references/               # Guias normativos e técnicos carregados sob demanda
│   ├── tipos.md
│   ├── apresentacao.md
│   ├── citacoes.md
│   ├── referencias.md
│   └── word.md
├── docs/
│   └── research.md           # Pesquisa comparativa e rastreabilidade arquitetural
├── tests/                    # Suíte de testes unitários e de integração
├── LICENSE
└── README.md
```

## Testes

```bash
python3 -m unittest discover -s tests -v
```

## Licença

Distribuído sob a licença MIT. Consulte [LICENSE](LICENSE).
