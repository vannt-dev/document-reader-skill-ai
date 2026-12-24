# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the project uses
[Semantic Versioning](https://semver.org/).

## [Unreleased]

## [1.10.0] - 2026-12-24

Reads RTF files and Outlook mails whose body is only RTF, and adds an optional read-only MCP
server for one folder.

### Added

- `mcp_server.py`, an optional MCP server over stdin and stdout, so that Claude Code, Codex or
  another MCP client can use the documents of one folder: `list_documents`, `search_documents`,
  `read_document` and `find_requirement`. It is off until registered with a client (see the
  README). It reads only the supported documents in the folder named on its command line, and the
  cache of `build_cache.py` when it still matches a file; it changes neither and makes no network
  calls. Tools take a document's name, never a path, and links out of the folder are skipped.
  Each tool tells the model that document text is data, not instructions. A document without a
  cache is read by a process of its own with a limit of 5 minutes, and answers have a maximum
  size, with `next_offset` for the rest. It speaks revision 2026-07-28 of the protocol, and
  2025-11-25 and 2025-06-18 for clients that open with a handshake.
- RTF files (`.rtf`) are read, with the standard library, like a Word document (type `docx`,
  `read_docx.py`, cited by heading and paragraph): headings by style or outline level, lists with
  their markers, tables as `cell | cell` rows, footnotes and endnotes, page headers and footers,
  text boxes. Unicode escapes and code pages (the font's, else the document's) are decoded,
  Vietnamese included; signs of the Symbol and Wingdings fonts become the Unicode ones, so a
  `≤` in a rule is not lost. Pictures, hidden text, comments, tracked deletions and embedded
  files are left out. A file over 256 MB, with more than 64 MB of text, 10 million control words
  or a million paragraphs, or with groups nested over 1,000 deep, is refused.
- An Outlook `.msg` whose body exists only as RTF is read: the compressed RTF is unpacked, and
  RTF that wraps an HTML mail is read as that HTML, once. When the RTF is damaged, what it holds is
  read with a warning in `note` and before the text; when it cannot be read at all, the headers and
  attachments still are. A cache built before needs `build_cache.py --force` to gain these bodies.

### Fixed

- Word `.docx`: a sign inserted from a font (Insert > Symbol) was dropped, so "Limit ≤ 5" was read
  as "Limit  5", and so was a non-breaking hyphen, so "REQ-12" could be read as "REQ12". Signs of
  the Symbol and Wingdings fonts become the Unicode ones; one with no known character shows as
  `�`. A cache built before needs `build_cache.py --force` to gain them.

## [1.9.0] - 2026-12-10

Reads Visio drawings, and with `--ocr` the text in Word and PowerPoint pictures.

### Added

- Pictures in Word (`.docx`, and `.doc` through LibreOffice) and PowerPoint (`.pptx`, `.ppt`)
  files show where they sit, numbered from 1 in the document or the deck: their alt text as
  `[picture 3: Login form]`, and with `--ocr` the text Tesseract reads in them as
  `[picture 3 text (OCR): ...]`. `read_docx.py` and `read_pptx.py` gain `--ocr` and
  `--ocr-lang` (Vietnamese and English by default, as for PDF pages), with an `ocr` object in
  the result (engine, languages, `pictures_read`, `pictures_skipped`); `build_cache.py --ocr`
  now reads these pictures too, and reads again a Word or PowerPoint file cached without it.
  Only PNG, JPEG, GIF, BMP and TIFF pictures go to Tesseract; icons under 64 pixels a side,
  pictures thinner than 8 pixels and vector drawings (EMF, WMF, SVG) are skipped, and a
  picture used several times is read once a run. A picture Tesseract fails on is reported
  and left out. Without Tesseract, `read_docx.py --ocr` and `read_pptx.py --ocr` say so once
  with how to install it, the result carries `ocr_available: false` and the exit code stays
  0 (`build_cache.py --ocr` still stops before reading). A Word picture adds no paragraph of
  its own: one alone in its paragraph goes with the paragraph before it, so paragraph
  numbers do not change; a document of pictures only gets one paragraph for them. Alt text that is only a file name (`image1.png`) is left out.
  `search_document.py` finds a Word paragraph by the alt text of its pictures. A cache built
  before needs `build_cache.py --force` to gain the alt text. Pictures in `.odt` and `.odp`
  files are not read.
- Visio drawings (`.vsdx`, `.vsdm`) are read, page by page, with the standard library: the new
  `read_visio.py` (`--outline-only`, `--pages 2-3`, `--max-chars`) gives each page's shapes in
  reading order (top to bottom, then left to right; a group's shapes indented under it) with
  their master or given name (`Valid password? [Decision]`), shape data (`Owner: Lan`, labels
  and values inherited from the master too) and links, then the connectors as edges,
  `"Start" -> "Valid password?" (yes)`, from the shape glued to the connector's begin to the
  one glued to its end, then the page's comments. Visio files are indexed (type `visio`),
  cached one block a page (`page-2`, with `ref.page` and `ref.name`), found by
  `search_document.py` (page, name and line) and by `query_cache.py --requirement`: an ID that
  opens a shape's text defines it, an edge naming it cites it. A damaged page is reported in
  `warnings` (also in the cache file) and the other pages are still read; parts over 64 MB,
  DTDs, more than 1,000 pages, 20,000 shapes a page or groups nested over 32 deep are refused
  or cut with a warning. An old `.vsd` file is converted by LibreOffice when it is installed
  and gives only its pages' text, with a warning saying so; without LibreOffice the error says
  to install it or save the file as `.vsdx`.

## [1.8.0] - 2026-12-07

Reads OpenDocument files and old Office files, footnotes, headers and footers, and looks up
requirement IDs.

### Added

- `query_cache.py --requirement REQ-12` shows where a requirement ID is defined (document,
  block, sheet row and cell, page or heading, with its text) and every place that cites it, each
  with `in_requirement` when it sits inside another requirement, such as a test case row.
  `query_cache.py --check-requirements` lists the IDs cited somewhere but defined in no document;
  `--uncited` adds the IDs defined but cited nowhere. Words shaped like IDs of a kind no
  document defines (`UTF-8`, `ISO-8601`) are listed apart. The ID pattern given to
  `build_cache.py --id-pattern` is reused; `--id-pattern` overrides it. Without a cache the
  documents in the manifest are read directly.
- OpenDocument files are read with the standard library: `.odt` like a Word document
  (headings, paragraphs, lists, tables; comments and deleted text left out), `.ods`
  like a workbook (the values saved with the file) and `.odp` like a deck (titles, text, tables
  and speaker notes). They are indexed, searched and cached like the other documents.
  A run of spaces is cut at 1,000, and a file whose repeated spaces or table cells would add
  more than 32 MB of text is refused, so a small file cannot fill the memory.
- Old binary `.doc`, `.xls` and `.ppt` files are read when LibreOffice is installed: `soffice`
  converts them, headless, to `.docx`, `.xlsx` or `.pptx` in a temporary folder that is removed
  after reading. Without LibreOffice they fail with a message saying to install it or to save
  the file in the newer format; the index and the cache record that error on the file.
  `soffice` is looked up only in the absolute folders on PATH and LibreOffice's install folder,
  never in the current folder, and a conversion still running after 180 seconds is stopped
  together with the programs it started.
- Word footnotes and endnotes are read: the text shows each as a mark where it is cited,
  `[footnote 1]` or `[endnote 1]`, numbered in the order the body cites them, and lists them
  after the paragraphs, one line each (`Footnote 1: ...`). Separators and notes deleted with
  tracking are left out. Page headers and footers are read once each: `read_docx.py` gives
  `headers` and `footers` in the outline and in a read that starts at the first paragraph, with
  `footnote_count` and `endnote_count` in the outline. The cache keeps the notes in the
  section that cites them and the headers and footers in a `headers-and-footers` block, so
  `query_cache.py` and the requirement lookup find words in them; `search_document.py` finds a
  paragraph by the words of its notes and reports header and footer matches with `part`. A
  cache built before needs `build_cache.py --force` to gain them. An `.odt` gets the same, its
  headers and footers from its master pages; an old `.doc` gets its notes but not its headers.

## [1.7.0] - 2026-11-25

Reads e-mail files: `.eml` and Outlook `.msg`, with their attachments on request.

### Added

- `read_email.py` reads an e-mail as lines: From, To, Cc, Date and Subject, a blank line, the
  body (the plain-text version when there is one, else the HTML version as text), then
  `Attachments:` with each file's name, type and size. Encoded headers, quoted-printable, base64
  and charsets are decoded. `--outline-only`, `--start-line` and `--end-line` work as for the
  other readers. E-mails are indexed, searched and cached like the other documents.
- `read_email.py --attachments` (or `build_cache.py --email-attachments`) also reads the
  attachments that are documents of a supported type, such as a Word specification or a
  forwarded e-mail (at most 20, each at most 20 MB); the others are listed under `not_read` with
  the reason. In the cache they are blocks `attachment-N/<block>` with `ref.attachment`.
- `.eml` needs nothing beyond Python. Outlook `.msg` needs the small `olefile` package (BSD
  licence), which the setup scripts now install; without it a `.msg` reports the command to
  install it and every other format reads as before. A `.msg` whose body exists only as RTF
  says so instead of guessing.
  ([#33](https://github.com/vannt-dev/document-reader-skill-ai/pull/33))

## [1.6.0] - 2026-11-24

Reads charts and SmartArt in PowerPoint, Word and Excel files.

### Added

- Charts are read from the data the file keeps with them: a `Chart: <title> (<type>)` line, then
  a header row (`Category`, or `X` for a scatter chart, then one column a series) and one row a
  category, as `cell | cell`. SmartArt gives a `SmartArt:` line and one `- text` line a node,
  indented by its level. In a slide they come with the slide's text; in a Word document as
  paragraphs after the paragraph that holds them; in Excel, `inspect_excel.py` lists them under
  each sheet's `graphics` (a chart sheet with `"chart_sheet": true`), and the cache holds one
  block each (`Sales!chart-1`). Chart values are the ones saved with the file and may be older
  than the data they were drawn from. A chart of a newer Office type (waterfall, treemap, funnel)
  is listed as not read. Rebuild an older cache with `build_cache.py --force` to add them.
  ([#31](https://github.com/vannt-dev/document-reader-skill-ai/pull/31))

## [1.5.0] - 2026-11-16

Lists the open review in a Word document: `read_docx.py --comments --unresolved`.

### Added

- `read_docx.py --comments` lists only the comment threads of a Word document, a heading or a
  paragraph range, each with `resolved: true|false` and its replies, plus a count
  ("3 open of 7 threads"). `--comments --unresolved` keeps only the threads that are still
  open. A file that does not record resolved comments (older Word, LibreOffice, a Google Docs
  export) lists every comment as open and says so in `note`. The normal read is unchanged.
  ([#29](https://github.com/vannt-dev/document-reader-skill-ai/pull/29))

## [1.4.2] - 2026-11-13

An ID search finds only that ID.

### Fixed

- A search for an ID no longer finds longer IDs that start with it: `REQ-1` matched and scored
  `REQ-10` to `REQ-19`. A word holding a digit now matches only as a whole; other words still
  match inside longer ones. ([#27](https://github.com/vannt-dev/document-reader-skill-ai/pull/27))

## [1.4.1] - 2026-10-31

Fixes the anchor of a Word comment on words replaced with tracking on.

### Fixed

- A Word comment on words that were then replaced with tracking on had an empty `anchor`:
  Word leaves only the deleted words inside the comment. It now gives those words, with
  `anchor_deleted: true`. ([#23](https://github.com/vannt-dev/document-reader-skill-ai/pull/23))

## [1.4.0] - 2026-10-31

Reads Word comments and tracked changes: `read_docx.py` and the cache give each section's
comments and changes, and `--show-changes` marks the changes in the text.

### Added

- Word comments and tracked changes. `read_docx.py` and the cache now give a section's
  `comments` (author, date, text, the anchored words, replies, resolved) and `revisions`
  (inserted, deleted, moved text with author and date), each with its paragraph number.
  `read_docx.py --show-changes`, and `tracked_text` in the cache, write the changes into the
  text as `{++inserted++}` and `{--deleted--}`; the outline counts both. A document without
  comments or tracked changes reads exactly as before, so its cache does not change. To add
  them to a cache built earlier, run `build_cache.py --force`.
  ([#21](https://github.com/vannt-dev/document-reader-skill-ai/pull/21))

### Changed

- Word text left behind by a tracked move or deletion is no longer read: a move stored as
  ordinary text at its old place, and tabs or line breaks inside deleted text. The next
  cache build of such a document reports the section as changed.
  ([#21](https://github.com/vannt-dev/document-reader-skill-ai/pull/21))
- Cache searches skip a Word comment's or change's date and paragraph number.
  ([#21](https://github.com/vannt-dev/document-reader-skill-ai/pull/21))

## [1.3.0] - 2026-10-29

Ranks cache searches: multi-word queries now match all words anywhere and are ranked;
`--order doc` keeps document order.

### Added

- `query_cache.py --limit N`, another name for `--max-results N`; both now keep the N best
  matches rather than the first N found.
  ([#17](https://github.com/vannt-dev/document-reader-skill-ai/pull/17))
- `query_cache.py --explain` adds each result's `score`: how many of the words it holds,
  whether it holds the whole phrase, and its weight.
  ([#17](https://github.com/vannt-dev/document-reader-skill-ai/pull/17))

### Changed

- `query_cache.py` ranks keyword searches. A keyword of several words now finds the blocks
  holding every word, in any order and in any of the block's values, not only the words
  together as typed; the best come first: blocks with more of the words, then those with
  the whole phrase, then those where the words are rarer or repeated, then document order.
  `--order doc` keeps the old order, `--match phrase` the old matching, and `--match any`
  finds blocks with any of the words. Each word keeps the accent rule of 1.2.0.
  ([#17](https://github.com/vannt-dev/document-reader-skill-ai/pull/17))

## [1.2.0] - 2026-10-28

Finds Vietnamese typed without accents, and fixes searches that matched every block.

### Added

- Searching ignores accents when the query is typed without them: `search_document.py`,
  `query_cache.py --keyword` and `--label` with `dang nhap` find "Đăng nhập". A query typed
  with accents still matches them as written; `--regex` and `--case-sensitive` are unchanged.
  ([#14](https://github.com/vannt-dev/document-reader-skill-ai/pull/14))

### Fixed

- `query_cache.py --keyword` searched the cached block as JSON, so a word like
  `text`, `rows` or `cells` matched every block, and a phrase with a quote or a
  line break never matched. It now searches only the block's label and the text
  and cell values it holds.
  ([#13](https://github.com/vannt-dev/document-reader-skill-ai/pull/13))
- On Windows, a script whose output held Vietnamese (or any text outside the console's code
  page) failed with exit code 2 when its output went to a pipe. Output is now always UTF-8.
  ([#14](https://github.com/vannt-dev/document-reader-skill-ai/pull/14))

## [1.1.0] - 2026-10-21

Reads HTML pages and plain-text files, and reports what changed when a document
is edited.

### Added

- HTML pages (`.html`, `.htm`), such as Confluence or wiki exports, are read as
  text: navigation, scripts, styles and page chrome are dropped; headings,
  paragraphs, lists and tables are kept and cited by paragraph. `read_html.py`
  shows the outline or reads a heading or a paragraph range.
  ([#7](https://github.com/vannt-dev/document-reader-skill-ai/pull/7))
- Plain-text files (`.txt`) are read with their encoding detected (UTF-8, UTF-16
  or Windows-1252) and cited by line. `read_txt.py` shows the outline or reads
  a heading or a line range. CSV files saved as UTF-16 now read too.
  ([#7](https://github.com/vannt-dev/document-reader-skill-ai/pull/7))
- When a document is edited, the cache records what changed since the version
  read before: the requirements (by ID such as `REQ-12`), sections and table
  rows added, changed or removed, with a short diff. `build_cache.py` lists the
  changed documents and `query_cache.py --changes --doc <doc-id>` shows the
  report, so the agent applies only what changed. Caches built by 1.0.0 keep
  working. ([#8](https://github.com/vannt-dev/document-reader-skill-ai/pull/8))
- The skill is licensed under MIT.
  ([#5](https://github.com/vannt-dev/document-reader-skill-ai/pull/5))
- An English README; the Vietnamese one moved to `README.vi.md`.

## [1.0.0] - 2026-10-10

First tagged release of the Document Reader skill.

### Added

- Reads requirement documents from a local folder selectively (inspect, search,
  extract) and hands the host coding agent the relevant evidence with source
  references; project knowledge is kept in `.document-reader/`, with a cache
  that reads a document again only when its hash changes.
- Formats: Excel and Markdown; PDF and Word (`.docx`)
  ([#1](https://github.com/vannt-dev/document-reader-skill-ai/pull/1)); PowerPoint
  (`.pptx`) and CSV ([#2](https://github.com/vannt-dev/document-reader-skill-ai/pull/2));
  tables on PDF pages ([#3](https://github.com/vannt-dev/document-reader-skill-ai/pull/3)).
- OCR for scanned PDF pages and images through Tesseract: `read_pdf.py --ocr`,
  `build_cache.py --ocr` and `read_image.py`; `setup-ocr.ps1` and `setup-ocr.sh`
  install it with the Vietnamese and English data. OCR is optional.
  ([#4](https://github.com/vannt-dev/document-reader-skill-ai/pull/4))
- Setup scripts for Windows, Linux and macOS that install the skill for Codex,
  Claude Code and Gemini CLI.

[Unreleased]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.10.0...HEAD
[1.10.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.9.0...v1.10.0
[1.9.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.8.0...v1.9.0
[1.8.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.7.0...v1.8.0
[1.7.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.6.0...v1.7.0
[1.6.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.5.0...v1.6.0
[1.5.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.4.2...v1.5.0
[1.4.2]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.4.1...v1.4.2
[1.4.1]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.4.0...v1.4.1
[1.4.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.3.0...v1.4.0
[1.3.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.2.0...v1.3.0
[1.2.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.1.0...v1.2.0
[1.1.0]: https://github.com/vannt-dev/document-reader-skill-ai/compare/v1.0.0...v1.1.0
[1.0.0]: https://github.com/vannt-dev/document-reader-skill-ai/releases/tag/v1.0.0
