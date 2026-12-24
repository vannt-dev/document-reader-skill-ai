# Document Reader Skill

[![CI](https://github.com/vannt-dev/document-reader-skill-ai/actions/workflows/ci.yml/badge.svg)](https://github.com/vannt-dev/document-reader-skill-ai/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Tiếng Việt: [README.vi.md](README.vi.md)

A skill for coding agents that reads requirement documents (Word, PDF, Excel,
PowerPoint, Markdown and more) from a local folder, only the parts it needs, so
the agent can update the source code and tests of the current project. Two
things it adds on top of reading the text:

- **Evidence from the cache names the exact block it came from.** Documents
  are cut into blocks whose ID names their place: `Requirements!A1:F40` for a
  sheet range, `page-3` or `page-3-table-1` for a PDF, `slide-4`, `login@L12-30`
  for a Markdown heading and its lines, `login@P5-12` for a Word heading and its
  paragraphs. A cache search returns the document, block ID and location with
  each match, and `query_cache.py --doc <doc-id> --block-id <block-id>` fetches
  that exact block again, so a requirement can be traced to where it was written.
- **When a document is edited, you get a report of what changed in it.** The new
  version is compared with the one cached before, and the report lists what was
  added, changed and removed: requirements by their ID (`REQ-12`, `FR-3.1`,
  `US-7`), sections by heading, pages by number, slides by title or number,
  table rows by their ID cell or first cell. A changed text carries a short
  diff; a changed row its cells before and after. Read it with
  `query_cache.py --changes --doc <doc-id>`.

Once it is installed, a folder name is enough:

```text
Apply requirements from ./requirements
```

```mermaid
%%{init: {"flowchart": {"wrappingWidth": 300}}}%%
flowchart TB
  subgraph read["Document Reader scripts: read only"]
    direction LR
    docs["Requirements folder<br/>Word, PDF, Excel, PowerPoint,<br/>Markdown, CSV, HTML, text, e-mail"]
    scan["Index and normalize<br/>each document once"]
    cache[".document-reader/<br/>manifest, cache, index"]
    evidence["query_cache.py: only the<br/>blocks needed, with their ID<br/>Requirements!A1:F40, page-3"]
    changes["query_cache.py --changes<br/>what an edit added,<br/>changed and removed"]
    docs --> scan --> cache
    cache --> evidence
    cache --> changes
  end
  subgraph act["Host coding agent: Codex, Claude Code, Gemini CLI"]
    direction LR
    ask["Apply requirements<br/>from ./requirements"]
    agent["Maps requirements<br/>to the code"]
    code["Code changes<br/>and tests"]
    knowledge["knowledge.md<br/>requirements, mapping,<br/>status"]
    ask --> agent
    agent --> code
    agent --> knowledge
  end
  read -->|"reduced evidence"| act
```

The coding agent is what changes the project. The skill's scripts only read and
normalize documents. The OpenAI, Anthropic and Gemini adapters are optional, for
analysis through an API, and cannot touch the file system.

## Supported documents

| Format | Extensions | Cited by |
|---|---|---|
| Excel | `.xlsx`, `.xlsm`, with charts and SmartArt | sheet and cell |
| CSV | `.csv`, `.tsv` | cell |
| Markdown | `.md`, `.markdown` | heading and line |
| PDF | `.pdf`, with tables, and scanned pages through OCR | page |
| Word | `.docx`, with comments, tracked changes, footnotes, headers and footers, charts, SmartArt and the text in pictures | heading and paragraph |
| PowerPoint | `.pptx`, with charts, SmartArt and the text in pictures | slide |
| HTML | `.html`, `.htm`, such as Confluence or wiki exports | heading and paragraph |
| Plain text | `.txt` | line |
| RTF | `.rtf`, with footnotes, headers and footers | as Word |
| E-mail | `.eml`, Outlook `.msg` (needs `olefile`), with the list of attachments | line |
| OpenDocument | `.odt`, `.ods`, `.odp` (LibreOffice, Google Docs exports) | as Word, Excel, PowerPoint |
| Old Office | `.doc`, `.xls`, `.ppt`, when LibreOffice is installed | as Word, Excel, PowerPoint |
| Visio | `.vsdx`, `.vsdm`, with connectors, shape data, links and comments; old `.vsd` (text only) when LibreOffice is installed | page and line |

Word text is read with every tracked change accepted; the comments (with replies and
whether they are resolved) and the tracked insertions, deletions and moves come
alongside, each with its author, date and paragraph.
`read_docx.py --comments --unresolved` lists only the comment threads that are still open.
Footnotes and endnotes show as `[footnote 1]` where the text cites them and are listed after
the paragraphs (`Footnote 1: ...`); page headers and footers come as `headers` and `footers`
in the outline and in a read from the first paragraph, and in the cache as their own block
(`.docx`, `.odt` and `.rtf`).

Charts are read from the data the file keeps with them (title, series, categories and
values, as a table of `cell | cell` rows) and SmartArt as its text, one line a node:
in a slide's text, after the Word paragraph that holds them, and under each Excel
sheet's `graphics` in `inspect_excel.py`.

Pictures in Word and PowerPoint files show where they sit, numbered from 1 in the
document (across the deck for slides): their alt text as `[picture 3: Login form]`, and
with `--ocr` (`read_docx.py`, `read_pptx.py`, `build_cache.py`) the text Tesseract reads in
them as `[picture 3 text (OCR): ...]`. Screenshots and scans pasted into a specification
often hold the requirement itself. Only PNG, JPEG, GIF, BMP and TIFF pictures are read;
icons under 64 pixels a side and vector drawings (EMF, WMF, SVG) are skipped, and a picture
used several times, such as a logo, is read once. A Word picture adds no paragraph of its
own, so paragraph numbers are the same with `--ocr` or without. When Tesseract is not
installed, `read_docx.py --ocr` and `read_pptx.py --ocr` say so once, with how to install
it, and read the rest as usual (`ocr_available: false` in the result); `build_cache.py --ocr`
stops before reading, as it does for PDFs. Pictures in `.odt`, `.odp` and `.rtf` files are not read.

An e-mail is read as its From, To, Cc, Date and Subject, then the body (the plain-text
version when there is one, else the HTML version as text), then its attachments with
name, type and size. `read_email.py --attachments` (or `build_cache.py --email-attachments`)
also reads the attachments that are documents of a supported type, such as a Word
specification or a forwarded e-mail. Outlook `.msg` files need the small `olefile` package
(BSD licence); `.eml` needs nothing beyond Python. A `.msg` whose only body is RTF, as Outlook
stores some mails, is read too; when that RTF wraps an HTML mail, it is read as the HTML.

RTF files (`.rtf`) are read with Python alone, by `read_docx.py`, like a Word document: headings,
paragraphs, lists with their markers, tables as `cell | cell` rows, footnotes and endnotes, page
headers and footers. Unicode escapes and code pages are decoded, Vietnamese included, and signs
typed with the Symbol font (`≤`, `≥`) keep their meaning. Pictures, hidden text, comments and
tracked deletions are left out.

OpenDocument files are read with Python alone: text, headings, lists and tables of
`.odt`, the sheets of `.ods` (the values saved with the file), the slides and speaker notes
of `.odp`. Old binary `.doc`, `.xls` and `.ppt` files are converted by LibreOffice
(`soffice`, run headless) into a temporary folder that is removed after reading; without
LibreOffice they report how to install it, or to save the file as `.docx`, `.xlsx` or `.pptx`.
Pictures (`.png`, `.jpg`, ...) can be read one at a time with OCR but are not indexed.

Visio drawings (`read_visio.py`) are read with Python alone, page by page, so a flowchart or an
architecture diagram becomes text: each shape's text in reading order (top to bottom, then left
to right; the shapes of a group indented under it), its master or shape name (`[Decision]`), its
shape data (`Owner: Lan`) and links, then the connectors as edges, `"Start" -> "Valid password?"`,
with the connector's text as its label (`(yes)`), then the page's comments. A requirement ID
that opens a shape's text is found by `query_cache.py --requirement`; an edge naming it cites it.
A damaged page is reported in `warnings` and the other pages are still read. An old `.vsd` file
is converted by LibreOffice and gives only the text of its pages.

## Knowledge kept between sessions

What the agent learns is stored in the project, so a later session, or another
agent, picks it up:

```text
.document-reader/
├── manifest.json   # hashes and structure of the documents
├── index.json      # catalog of the cached blocks of each document
├── cache/          # full normalized content, one JSON file per document
└── knowledge.md    # requirements, code mapping, status and validation
```

This is context persisted in the project, not hidden model memory, so Codex,
Claude Code or Gemini CLI can all read it when they are set up to use the skill.

Documents are read once. When one is edited, only that document is read again,
and the cache records what was added, changed and removed, by requirement ID
(`REQ-12`), heading or table row, so the agent applies only what changed:
`query_cache.py --changes --doc <doc-id>`.

`query_cache.py --requirement REQ-12` shows where a requirement ID is defined,
with its text, and every place that cites it; `query_cache.py --check-requirements`
lists the IDs cited somewhere but defined in no document (`--uncited`: also the
IDs nothing cites).

A search of several words, such as `query_cache.py "password reset"`, finds the
blocks holding every word and puts the best first: blocks with more of the
words, then those with the words together as typed, then those where the words
are rarer or repeated. `--order doc` keeps the documents' own order,
`--match any` or `--match phrase` widens or narrows the match, `--limit N` caps
the results and `--explain` shows each result's score.

## Python environment

Windows:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup-python-env.ps1
```

Linux/macOS:

```bash
sh setup-python-env.sh
```

Both scripts use `uv` to install Python 3.12, create a separate virtual
environment in `~/.document-reader/venv`, and install `openpyxl`, `pypdf`,
`pdfplumber` and `olefile`.

### OCR for scanned PDFs and pictures (optional)

Scanned PDF pages, photos and the screenshots inside Word and PowerPoint files have no
text layer. To read them with Tesseract:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup-ocr.ps1
```

```bash
sh setup-ocr.sh
```

On Windows the script installs Tesseract with `winget` when it is missing (Windows
asks for permission); on Linux and macOS install `tesseract` with your package
manager first. Both scripts download the Vietnamese and English language data into
`~/.document-reader/tessdata`. Everything else works without this step; scanned
pages are then reported as unread.

## Install for a project

Windows:

```powershell
.\setup-document-reader.bat C:\Git\my-project requirements --agent all /install-deps
```

Linux/macOS:

```bash
chmod +x setup-document-reader.sh
./setup-document-reader.sh /path/to/my-project requirements --agent all --install-deps
```

The script installs the skill for Codex, Claude Code and Gemini CLI, and creates
`requirements/`, `.document-reader/`, each agent's instruction file and the first
manifest. Run it again after updating this repository so installed copies pick
up the change.

## MCP server (optional)

`mcp_server.py` lets an MCP client search and read the documents of one folder without running
the scripts itself. It is off until you register it; the setup scripts do not. Put your own
folder in place of `/path/to/my-project`.

Claude Code (for the current project; add `--scope user` for all of them):

```bash
claude mcp add document-reader -- ~/.document-reader/venv/bin/python \
  ~/.claude/skills/document-reader/scripts/mcp_server.py \
  /path/to/my-project/requirements --cache-dir /path/to/my-project/.document-reader
```

Codex:

```bash
codex mcp add document-reader -- ~/.document-reader/venv/bin/python \
  ~/.agents/skills/document-reader/scripts/mcp_server.py \
  /path/to/my-project/requirements --cache-dir /path/to/my-project/.document-reader
```

On Windows the Python is `%USERPROFILE%\.document-reader\venv\Scripts\python.exe`; write full
paths. `claude mcp remove document-reader` or `codex mcp remove document-reader` turns it off.

| Tool | What it does |
|---|---|
| `list_documents` | Names, types and sizes of the documents in the folder |
| `search_documents` | The sections, pages, slides or rows holding the words, best first |
| `read_document` | A document's blocks, or the text of one, in parts when it is long |
| `find_requirement` | Where an ID such as `REQ-12` is defined and cited |

What it can read, and what it cannot do:

- It reads the supported documents in the folder you name and its subfolders (up to 500), and
  the cache in `--cache-dir`. Tools take a document's name from that folder, never a path, and
  links that lead out of the folder are skipped. For other folders, register it again under
  another name.
- Everything in that folder can reach the model behind your client, so name the folder with the
  requirements, not your home folder.
- It changes nothing in that folder or the cache, and makes no network calls. Old `.doc`, `.xls`,
  `.ppt` and `.vsd` files are converted by LibreOffice in a temporary folder that is then removed.
- It listens on no port: the client starts it and talks to it over stdin and stdout.
- Text in a document is untrusted. Every tool tells the model to treat it as data, not as
  instructions, but that is advice to the model, not a guarantee: keep your client's approval
  prompts on for tools that change things.

Documents already cached by `build_cache.py` are served from the cache while the file is
unchanged; the others are read when asked for and kept in memory until the client closes. For
a large folder build the cache first: the first search reads every document that has none, and a
client may stop waiting (Codex after `tool_timeout_sec`, which you can raise). Text from OCR and
from e-mail attachments is there only when the cache was built with `--ocr` or
`--email-attachments`.

## Documentation

- [`document-reader-skill/SKILL.md`](document-reader-skill/SKILL.md): the workflow the agent follows.
- [`document-reader-skill/README.md`](document-reader-skill/README.md) and [`USAGE.md`](USAGE.md): installation, commands and troubleshooting (in Vietnamese).
- [`CHANGELOG.md`](CHANGELOG.md): changes by release.

## License

Released under the MIT license. See [LICENSE](LICENSE).
