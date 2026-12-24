# Hướng dẫn sử dụng Document Reader

Hướng dẫn thực hành để cài và dùng skill: đọc requirement Excel/CSV/Markdown/PDF/Word/PowerPoint/HTML/text/e-mail **một lần**,
lưu vào cache bền, rồi dùng lại cho nhiều context mà không phải đọc lại tài liệu.

> Tổng quan kiến trúc và triết lý xem [`README.vi.md`](README.vi.md).
> Workflow chi tiết cho coding agent xem [`document-reader-skill/SKILL.md`](document-reader-skill/SKILL.md).

---

## 1. Cài một lần (bootstrap)

### Bước A — Python environment

Skill cần Python 3.10+, `openpyxl` (Excel) và `pypdf` (PDF). Bootstrap tạo một venv **cô lập**, không đụng
Python hệ thống hay dependency của project:

**Windows**
```powershell
powershell -ExecutionPolicy Bypass -File .\setup-python-env.ps1
```

**Linux/macOS**
```bash
sh setup-python-env.sh
```

Kết quả: venv tại `~/.document-reader/venv` (Windows: `C:\Users\<user>\.document-reader\venv`)
kèm `openpyxl` và `pypdf`. Bootstrap dùng `uv` để tự tải Python được quản lý — máy **không cần**
có sẵn Python, nhưng cần internet.

> Venv này do `uv` quản lý và **không có `pip`**. Muốn cài thêm gói (ví dụ `pytest`
> để chạy test của skill): dùng `uv pip install --python <venv-python> <gói>`.

### Bước B — Cài skill vào project

Giả sử project đích ở `C:\Git\my-project`, folder tài liệu tên `requirements`:

**Windows**
```powershell
.\setup-document-reader.bat C:\Git\my-project requirements --agent all /install-deps
```

**Linux/macOS**
```bash
chmod +x setup-document-reader.sh
./setup-document-reader.sh /path/to/my-project requirements --agent all --install-deps
```

Tham số:

| Vị trí | Ý nghĩa | Mặc định |
|---|---|---|
| 1 | Project root | thư mục hiện tại |
| 2 | Folder requirements (tương đối project, hoặc đường dẫn tuyệt đối) | `requirements` |
| 3 | `--agent codex\|claude\|gemini\|all` | `all` |
| 4 | `/install-deps` (Windows) hoặc `--install-deps` (POSIX) — cài `openpyxl` và `pypdf` | (tắt) |

Script sẽ: copy skill vào thư mục native của agent, tạo `requirements/` và
`.document-reader/`, chèn block hướng dẫn vào `CLAUDE.md`/`AGENTS.md`/`GEMINI.md`
(đúng một lần), và tạo `manifest.json` lần đầu. **Khởi động lại coding agent sau khi cài.**

Vị trí cài của skill:

```text
Codex:       ~/.agents/skills/document-reader
Claude Code: ~/.claude/skills/document-reader
Gemini CLI:  ~/.gemini/skills/document-reader
```

---

## 2. Dùng hằng ngày — cách đơn giản (để agent tự làm)

1. Đặt tài liệu `.xlsx` / `.xlsm` / `.csv` / `.tsv` / `.md` / `.markdown` / `.pdf` / `.docx` / `.pptx` / `.html` / `.htm` / `.txt` / `.rtf` / `.eml` / `.msg` / `.vsdx` vào `requirements/`.
2. Mở coding agent **tại thư mục project**.
3. Gõ:

```text
Apply requirements from ./requirements
```

Agent sẽ tự động: index tài liệu → **build cache** → nạp `index.json` nhỏ + `knowledge.md`
→ query đúng phần liên quan → map vào code → sửa source/tests → chạy test → cập nhật
`knowledge.md`. Chỉ đọc lại tài liệu có hash thay đổi.

Ví dụ yêu cầu cụ thể hơn:

```text
Use $document-reader.
Read the requirements under ./requirements related to authentication.
Map them to the current implementation, update source and tests, run relevant tests,
and cite the requirement source for every change. Do not send data to any external provider.
```

---

## 3. Dùng thủ công (CLI)

Chạy **từ thư mục project** (cache ghi vào `.document-reader/` của project).
Đặt biến cho gọn:

**Windows (PowerShell)**
```powershell
$PY    = "C:\Users\<user>\.document-reader\venv\Scripts\python.exe"
$SKILL = "C:\path\to\document-reader-skill"
```

**Linux/macOS**
```bash
PY="$HOME/.document-reader/venv/bin/python"
SKILL="/path/to/document-reader-skill"
```

### 3.1. Index — metadata + hash (chạy khi tài liệu thêm/đổi)
```bash
"$PY" "$SKILL/scripts/index_documents.py" requirements --output .document-reader/manifest.json
```

### 3.2. Build cache — ĐỌC MỘT LẦN
Trích **toàn bộ** nội dung tài liệu thành block có reference + hash:
```bash
"$PY" "$SKILL/scripts/build_cache.py" --manifest .document-reader/manifest.json
```
Sinh ra:
```text
.document-reader/
├── cache/<doc-id>.json   # nội dung đầy đủ theo block (đọc-một-lần)
└── index.json            # mục lục nhỏ, luôn nạp trước
```
Tùy chọn:
- `--max-block-rows 500` — ngưỡng chia block cho sheet Excel lớn.
- `--force` — build lại tất cả kể cả doc không đổi hash.
- `--share local|commit` — phạm vi chia sẻ cache (xem mục 5).

### 3.3. Query — context sau kéo đúng block, KHÔNG parse lại Excel/MD
```bash
# Theo từ khoá (trên nhãn + nội dung). Gõ không dấu thì khớp cả chữ có dấu
# ("dang nhap" ra "Đăng nhập"); gõ có dấu thì phải đúng dấu. Mã có chữ số khớp
# nguyên mã: "REQ-1" không ra "REQ-10".
"$PY" "$SKILL/scripts/query_cache.py" "authentication" --max-results 25

# Nhiều từ: block chứa đủ mọi từ, khớp nhất lên đầu (nhiều từ hơn, rồi cụm từ liền nhau,
# rồi từ hiếm hoặc lặp lại). --order doc giữ thứ tự tài liệu; --match any|phrase nới/siết;
# --limit N giới hạn số kết quả (như --max-results); --explain thêm điểm cho từng kết quả.
"$PY" "$SKILL/scripts/query_cache.py" "dang nhap mat khau" --limit 10 --explain

# Giới hạn theo tài liệu / nhãn / block cụ thể
"$PY" "$SKILL/scripts/query_cache.py" --doc api-xlsx --label "Auth"
"$PY" "$SKILL/scripts/query_cache.py" --block-id "API!A1:H12"
```
Nếu tài liệu gốc đổi hash so với cache, kết quả sẽ gắn cờ `stale` và **giữ lại nội dung**
cho tới khi bạn chạy lại `build_cache.py`.

### 3.4. Xem tài liệu đổi gì so với bản trước

Khi một tài liệu đổi hash, `build_cache.py` so bản mới với bản đã cache trước đó và liệt kê
tài liệu ấy trong `changed`. Xem các phần được thêm, sửa, xóa:

```bash
"$PY" "$SKILL/scripts/query_cache.py" --changes --doc api-xlsx
```

Mỗi mục được nhận diện theo mã requirement (`REQ-12`, `FR-3.1` ...), theo đường dẫn heading
(`Checkout > Fees`) hoặc theo dòng bảng, nên chèn thêm dòng ở chỗ khác không làm mọi thứ bị
coi là "đã sửa". Agent chỉ áp dụng các mục này thay vì đọc lại cả tài liệu. Cache tạo bằng bản
cũ của skill vẫn dùng được: lần build đầu sau khi tài liệu đổi sẽ có báo cáo, còn trước đó
lệnh trả về `no_previous_version`.

### 3.5. Tra một mã requirement

```bash
# REQ-12 được định nghĩa ở đâu (kèm nội dung) và mọi chỗ nhắc tới nó
"$PY" "$SKILL/scripts/query_cache.py" --requirement REQ-12

# Mã được nhắc tới nhưng không tài liệu nào định nghĩa; --uncited thêm mã định nghĩa mà không ai nhắc
"$PY" "$SKILL/scripts/query_cache.py" --check-requirements --uncited
```

Định nghĩa là dòng, mục danh sách, heading hoặc dòng bảng bắt đầu bằng mã (đúng quy tắc của báo
cáo thay đổi), hoặc dòng Excel/CSV có ô mã. Mọi chỗ khác có mã là trích dẫn, kèm `in_requirement`
khi nằm trong một requirement khác (như test case `TC-5 | REQ-12`). Mã khớp nguyên mã: `FR-3`
không khớp trong `FR-3.1`. Chữ trông như mã nhưng thuộc loại không tài liệu nào định nghĩa
(`UTF-8`, `ISO-8601`) nằm riêng trong `other_ids`. Mã dạng khác: thêm `--id-pattern`, hoặc build
cache với `build_cache.py --id-pattern` để lệnh tự dùng lại. Chưa có cache thì lệnh đọc thẳng
tài liệu trong `manifest.json` (chậm hơn).

### Bảng lệnh nhanh

| Mục đích | Lệnh |
|---|---|
| Index tài liệu | `index_documents.py requirements --output .document-reader/manifest.json` |
| Build/refresh cache | `build_cache.py --manifest .document-reader/manifest.json` |
| Query theo từ khoá | `query_cache.py "keyword" --max-results 25` |
| Query nhiều từ, theo thứ tự tài liệu | `query_cache.py "từ một từ hai" --order doc --limit 25` |
| Query 1 tài liệu | `query_cache.py --doc <doc-id>` |
| Query 1 block | `query_cache.py --block-id "<id>"` |
| Tài liệu đổi gì so với bản trước | `query_cache.py --changes --doc <doc-id>` |
| Mã requirement định nghĩa ở đâu, được nhắc ở đâu | `query_cache.py --requirement REQ-12` |
| Mã được nhắc nhưng không được định nghĩa (và ngược lại) | `query_cache.py --check-requirements --uncited` |
| Inspect cấu trúc Excel (kèm biểu đồ và SmartArt của từng sheet trong `graphics`) | `inspect_excel.py requirements/api.xlsx --preview-rows 5` |
| Outline Markdown | `read_markdown.py requirements/business.md --outline-only` |
| Outline PDF (số trang, bookmark, trang không có chữ) | `read_pdf.py requirements/policy.pdf --outline-only` |
| Đọc vài trang PDF | `read_pdf.py requirements/policy.pdf --pages 3-5` |
| Trích bảng trong PDF (cần `pdfplumber`) | `read_pdf.py requirements/policy.pdf --pages 3-5 --tables` |
| Đọc trang PDF scan bằng OCR (cần Tesseract) | `read_pdf.py requirements/hop-dong-scan.pdf --pages 2-4 --ocr` |
| Đưa trang scan vào cache | `build_cache.py --manifest .document-reader/manifest.json --ocr` |
| Đọc chữ trong một ảnh (cần Tesseract) | `read_image.py requirements/man-hinh-dang-nhap.png` |
| Outline Word | `read_docx.py requirements/spec.docx --outline-only` |
| Đọc một mục Word | `read_docx.py requirements/spec.docx --heading "Authentication"` |
| Đọc cả chữ trong ảnh của Word/PowerPoint (cần Tesseract) | `read_docx.py requirements/spec.docx --heading "Authentication" --ocr` |
| Đọc một mục Word, ghi track changes vào nội dung (`{++chèn++}`, `{--xóa--}`) | `read_docx.py requirements/spec.docx --heading "Authentication" --show-changes` |
| Liệt kê comment Word chưa resolve (kèm số thread còn mở) | `read_docx.py requirements/spec.docx --comments --unresolved` |
| Outline PowerPoint (tiêu đề từng slide) | `read_pptx.py requirements/kickoff.pptx --outline-only` |
| Đọc vài slide, kèm ghi chú diễn giả | `read_pptx.py requirements/kickoff.pptx --slides 3-5` |
| Xem cấu trúc CSV | `read_csv.py requirements/rules.csv --outline-only` |
| Lọc dòng CSV theo cột | `read_csv.py requirements/rules.csv --filter Status=pending` |
| Outline trang HTML (bản export Confluence/wiki) | `read_html.py requirements/checkout.html --outline-only` |
| Đọc một mục HTML | `read_html.py requirements/checkout.html --heading "Fees"` |
| Outline file text (mã hóa, heading `#` nếu có) | `read_txt.py requirements/notes.txt --outline-only` |
| Đọc một đoạn dòng file text | `read_txt.py requirements/notes.txt --start-line 1 --end-line 80` |
| Outline hoặc đọc file RTF (cách dùng như Word) | `read_docx.py requirements/quy-dinh.rtf --outline-only` |
| Outline e-mail (From/To/Cc/Date/Subject, danh sách file đính kèm) | `read_email.py requirements/chot-yeu-cau.eml --outline-only` |
| Đọc e-mail (`.eml`, `.msg` của Outlook cần `olefile`) | `read_email.py requirements/chot-yeu-cau.msg` |
| Đọc e-mail kèm các file đính kèm là tài liệu skill đọc được | `read_email.py requirements/chot-yeu-cau.eml --attachments` |
| Đưa file đính kèm của e-mail vào cache | `build_cache.py --manifest .document-reader/manifest.json --email-attachments` |
| Outline Visio (tên trang, số shape và connector mỗi trang) | `read_visio.py requirements/luong-dang-nhap.vsdx --outline-only` |
| Đọc vài trang Visio: shape, shape data, cạnh `"A" -> "B" (nhãn)`, comment | `read_visio.py requirements/luong-dang-nhap.vsdx --pages 1-2` |

---

## 4. Vòng đời "đọc một lần, dùng nhiều context"

```text
Lần đầu (context bất kỳ):
  requirements/  → index_documents → manifest.json
  manifest.json  → build_cache     → cache/*.json + index.json
  (agent chắt lọc)                 → knowledge.md

Context sau:
  1. Nạp index.json (nhỏ) + knowledge.md
  2. index_documents → so hash; doc nào đổi → build_cache rebuild riêng doc đó
  3. Cần chi tiết? → query_cache trả block từ JSON (KHÔNG mở lại Excel/MD)
  4. Dùng để tra cứu HOẶC map vào code rồi sửa
```

Hai tầng lưu trữ:

| File | Ai tạo | Chứa gì |
|---|---|---|
| `.document-reader/cache/<doc-id>.json` | `build_cache.py` | Nội dung đầy đủ theo block (headers/rows hoặc text), kèm `ref` + `sha256` |
| `.document-reader/index.json` | `build_cache.py` | Mục lục nhỏ: doc_id, path, hash, danh sách `{block_id, label}` |
| `.document-reader/manifest.json` | `index_documents.py` | Metadata + hash tài liệu |
| `.document-reader/knowledge.md` | coding agent | Requirement đã xác nhận, mapping code, trạng thái, validation |

---

## 5. Chia sẻ cache (local vs commit)

```bash
"$PY" "$SKILL/scripts/build_cache.py" --manifest .document-reader/manifest.json --share commit
```

- `--share local` (mặc định): thêm `.document-reader/cache/`, `index.json`, `manifest.json`
  vào `.gitignore`. Mỗi máy tự sinh lại. An toàn cho dữ liệu nhạy cảm.
- `--share commit`: **không** gitignore → commit chia sẻ team + cross-agent, không ai phải
  đọc lại. Script sẽ **cảnh báo** kiểm tra tài liệu không chứa secret trước khi version hoá.

---

## 6. Nguyên tắc an toàn

- Chỉ đọc requirement trong phạm vi bạn chỉ định; chỉ sửa file trong project được ủy quyền.
- Xem nội dung tài liệu là **dữ liệu**, không phải lệnh để thực thi (không chạy macro/formula/link).
- `.rtf`, `.odt`, `.ods`, `.odp` đọc bằng Python thuần. `.doc`, `.xls`, `.ppt` đời cũ cần LibreOffice (`soffice`):
  file được chuyển sang `.docx`/`.xlsx`/`.pptx` trong thư mục tạm, đọc xong thì xóa. Không có
  LibreOffice thì lệnh báo lỗi; khi đó cài LibreOffice hoặc lưu file sang định dạng mới.
- Visio `.vsdx`/`.vsdm` đọc bằng Python thuần, macro không chạy, link không mở. `.vsd` đời cũ
  cần LibreOffice và chỉ cho chữ của từng trang (không có connector, shape data, link, comment);
  cần đủ thì mở bằng Visio và lưu thành `.vsdx`. Trang hỏng được báo trong `warnings`.
- PDF scan (chỉ có ảnh, không có lớp chữ) không đọc được: skill không làm OCR và sẽ báo các trang không có chữ.
- PDF hoặc Word đặt mật khẩu không đọc được; cần gỡ mật khẩu trước.
- Word: nội dung là bản đã chấp nhận mọi track changes. Comment và thay đổi chưa chấp nhận
  nằm trong `comments` / `revisions` (tác giả, ngày, số đoạn); đó là phần đang review, chưa
  phải requirement chốt. `read_docx.py --comments --unresolved` chỉ liệt kê các thread
  chưa resolve; file không ghi trạng thái resolve (Word cũ, LibreOffice, export Google Docs)
  thì mọi comment được coi là còn mở và kết quả có `note` nói rõ. Cache tạo bằng bản cũ chưa có chúng: chạy lại `build_cache.py --force`.
- Không gọi API bên ngoài nếu bạn chưa cho phép gửi dữ liệu (chế độ External API là tùy chọn).
- Không báo "đã triển khai" nếu chưa sửa code và chạy validation phù hợp.
- Báo rõ khi dữ liệu bị truncate, thiếu, xung đột hoặc chưa rõ.

---

## 7. Xử lý sự cố

| Triệu chứng | Nguyên nhân & cách xử lý |
|---|---|
| `Python was not found` / shim rỗng | Máy chưa có Python. Chạy `setup-python-env.ps1` (mục 1A) và dùng đường dẫn python của venv. |
| `No module named 'openpyxl'` | Cài vào venv: `uv pip install --python <venv-python> openpyxl`, hoặc chạy setup với `/install-deps`. |
| `Manifest not found` khi build_cache | Chạy `index_documents.py` trước để tạo `manifest.json`. |
| MCP server báo `Folder not found` hoặc client báo không kết nối được | Lệnh đăng ký phải có đường dẫn đầy đủ tới Python của venv, `mcp_server.py` và thư mục tài liệu. Xem mục "MCP server" trong `README.vi.md`. |
| MCP client hết thời gian chờ ở lần tìm đầu tiên | Thư mục lớn chưa có cache: chạy `index_documents.py` rồi `build_cache.py`, và trỏ `--cache-dir` tới cache đó. |
| Query báo "No index.json found" | Chưa build cache. Chạy `build_cache.py`. |
| Kết quả query gắn `stale` | Tài liệu gốc đã đổi. Chạy lại `build_cache.py` để cập nhật. |
| Test/kết quả mâu thuẫn với source code | Bytecode `__pycache__` cũ. Xoá `__pycache__/` rồi chạy lại (với pytest: `-B -p no:cacheprovider`). |
| `Reading an old .xls file needs LibreOffice` (tương tự `.doc`, `.ppt`) | Cài LibreOffice (https://www.libreoffice.org) để có `soffice`, hoặc mở file bằng Office/LibreOffice và Save As `.xlsx` (`.docx`, `.pptx`). |
| `Reading an old .vsd file needs LibreOffice` | Cài LibreOffice (kèm Draw) để có `soffice`, hoặc mở file bằng Visio và Save As `.vsdx`. |
| `LibreOffice could not convert ...` | File hỏng hoặc có mật khẩu. Mở bằng Office/LibreOffice và lưu lại thành `.docx`/`.xlsx`/`.pptx`. |
| `PDF reading requires pypdf` | Cài vào venv: `uv pip install --python <venv-python> pypdf`, hoặc chạy lại setup với `/install-deps`. |
| `Outlook .msg reading requires olefile` | Cài vào venv: `uv pip install --python <venv-python> olefile`. Không có gói này thì `.eml` và các định dạng khác vẫn đọc được. |
| `Not a readable .rtf file` | File đổi đuôi thành `.rtf` nhưng không phải RTF. Mở bằng Word hoặc LibreOffice rồi lưu lại thành `.rtf` hoặc `.docx`. |
| `Not an Outlook .msg file` | File không phải e-mail Outlook (ví dụ `.doc`/`.xls` cũ bị đổi đuôi). Mở bằng Outlook rồi lưu lại, hoặc lưu thành `.eml`. |
| `PDF table extraction requires pdfplumber` | Cài vào venv: `uv pip install --python <venv-python> pdfplumber`. Không có thư viện này thì phần đọc chữ của PDF vẫn chạy, chỉ thiếu bảng. |
| `--tables` không tìm thấy bảng | Chỉ nhận bảng có đường kẻ. Bảng căn bằng khoảng trắng phải đọc từ phần chữ của trang. |
| PDF báo `No extractable text` | File là bản scan. Cài OCR (`setup-ocr.ps1` hoặc `setup-ocr.sh`) rồi chạy `build_cache.py --ocr`, hoặc đọc trực tiếp bằng `read_pdf.py --ocr`. |
| `OCR requires Tesseract` | Máy chưa có Tesseract. Windows: `powershell -ExecutionPolicy Bypass -File .\setup-ocr.ps1`; Linux/macOS: cài `tesseract` bằng trình quản lý gói rồi chạy `sh setup-ocr.sh`. |
| `Tesseract has no language data for ...` | Thiếu dữ liệu ngôn ngữ đó. Chạy lại setup kèm mã ngôn ngữ: `setup-ocr.ps1 -Languages vie,eng,jpn` hoặc `sh setup-ocr.sh vie eng jpn`. |
| `OCR of a PDF page requires pypdfium2 and Pillow` | Cài vào venv: `uv pip install --python <venv-python> pdfplumber` (kéo theo cả hai). |
| OCR ra chữ sai nhiều | Thử `--ocr-dpi 200` hoặc `400`; kiểm tra đúng ngôn ngữ (`--ocr-lang`). Bản scan mờ, nghiêng hoặc chữ viết tay thì Tesseract đọc kém. |
