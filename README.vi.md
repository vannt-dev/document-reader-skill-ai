# Document Reader Skill

[![CI](https://github.com/vannt-dev/document-reader-skill-ai/actions/workflows/ci.yml/badge.svg)](https://github.com/vannt-dev/document-reader-skill-ai/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

English: [README.md](README.md)

Skill dành cho coding agent đọc tài liệu requirement (Word, PDF, Excel,
PowerPoint, Markdown và các định dạng khác) trong một thư mục local, chỉ phần cần
dùng, để agent cập nhật source code và tests của project hiện tại. Ngoài việc
đọc nội dung, skill làm thêm hai việc:

- **Bằng chứng lấy từ cache ghi rõ đúng block mà nó được lấy ra.** Tài liệu được
  chia thành các block, ID của block cho biết vị trí: `Requirements!A1:F40` cho
  một vùng ô trong sheet, `page-3` hoặc `page-3-table-1` cho PDF, `slide-4`,
  `login@L12-30` cho một heading Markdown và các dòng của nó, `login@P5-12` cho
  một heading Word và các đoạn của nó. Tìm trong cache sẽ trả về tài liệu, ID
  block và vị trí kèm mỗi kết quả, và lệnh
  `query_cache.py --doc <doc-id> --block-id <block-id>` lấy lại đúng block đó,
  nên mỗi requirement đều lần lại được nơi nó được viết.
- **Khi một tài liệu được sửa, bạn có báo cáo phần đã thay đổi.** Phiên bản mới
  được so với bản đã cache trước đó, và báo cáo liệt kê phần được thêm, sửa, xóa:
  requirement theo mã (`REQ-12`, `FR-3.1`, `US-7`), section theo heading, trang
  theo số trang, slide theo tiêu đề hoặc số slide, dòng bảng theo ô chứa mã
  hoặc ô đầu tiên. Phần text bị sửa có kèm diff ngắn; dòng bảng bị sửa có giá
  trị các ô trước và sau. Xem bằng `query_cache.py --changes --doc <doc-id>`.

Sau khi cài đặt một lần, người dùng có thể chỉ cần đưa tên folder:

```text
Apply requirements from ./requirements
```

```text
Local requirements
        ↓
Document Reader scripts (inspect/search/extract)
        ↓
Relevant evidence with source references
        ↓
Host coding agent (Codex, Claude Code, Gemini CLI, ...)
        ↓
Project code changes + tests
```

Định dạng đọc được: Excel (`.xlsx`, `.xlsm`, kể cả biểu đồ và SmartArt), CSV (`.csv`, `.tsv`), Markdown,
PDF (kể cả bảng, và trang scan qua OCR), Word (`.docx`, kể cả comment, track
changes, biểu đồ, SmartArt và chữ trong ảnh qua OCR), PowerPoint (`.pptx`, kể cả biểu đồ,
SmartArt và chữ trong ảnh qua OCR),
HTML (`.html`, `.htm`, ví dụ bản export Confluence/wiki), text (`.txt`), e-mail
(`.eml`, `.msg` của Outlook), RTF (`.rtf`), OpenDocument (`.odt`, `.ods`, `.odp`, đọc bằng Python thuần)
và Office đời cũ (`.doc`, `.xls`, `.ppt`, cần cài LibreOffice: skill gọi `soffice` chạy ẩn để
chuyển sang `.docx`, `.xlsx`, `.pptx` trong thư mục tạm rồi xóa ngay sau khi đọc), và Visio
(`.vsdx`, `.vsdm`, đọc bằng Python thuần; `.vsd` đời cũ qua LibreOffice, chỉ có chữ).

Visio (`read_visio.py`) được đọc theo từng trang để flowchart hay sơ đồ kiến trúc thành chữ:
chữ của từng shape theo thứ tự đọc (trên xuống, trái sang; shape trong group thụt vào dưới
group), tên master hoặc tên shape (`[Decision]`), shape data (`Owner: Lan`) và link, rồi các
connector thành cạnh `"Start" -> "Valid password?"` với chữ trên connector làm nhãn (`(yes)`),
rồi comment của trang. Mã yêu cầu mở đầu chữ của một shape được `query_cache.py --requirement`
tìm thấy. Trang hỏng được báo trong `warnings`, các trang khác vẫn đọc bình thường.

E-mail được đọc thành From, To, Cc, Date, Subject, rồi nội dung (bản text khi có, nếu
không thì bản HTML chuyển thành chữ), rồi danh sách file đính kèm (tên, loại, kích
thước). `read_email.py --attachments` (hoặc `build_cache.py --email-attachments`) đọc
luôn các file đính kèm thuộc định dạng skill hỗ trợ, ví dụ file Word đặc tả hay một
e-mail được chuyển tiếp. File `.msg` cần gói nhỏ `olefile` (giấy phép BSD); `.eml` chỉ
dùng thư viện chuẩn của Python. File `.msg` chỉ có nội dung dạng RTF cũng đọc được; nếu RTF đó
bọc một mail HTML thì đọc theo bản HTML.

RTF (`.rtf`) đọc bằng Python thuần, dùng `read_docx.py` như Word: heading, đoạn, danh sách kèm
dấu đầu dòng, bảng thành dòng `cell | cell`, footnote, endnote, header và footer trang. Mã Unicode
và code page được giải mã, kể cả tiếng Việt; ký hiệu gõ bằng font Symbol (`≤`, `≥`) giữ đúng
nghĩa. Ảnh, chữ ẩn, comment và phần đã xóa trong track changes bị bỏ.

Word được đọc như khi đã chấp nhận mọi thay đổi track changes; comment (kèm trả lời
và trạng thái đã resolve) cùng các phần chèn, xóa, di chuyển được trả về riêng, mỗi
mục có tác giả, ngày và số đoạn.
`read_docx.py --comments --unresolved` chỉ liệt kê các thread comment chưa resolve.
Footnote và endnote hiện là `[footnote 1]` ở chỗ văn bản dẫn tới và được liệt kê sau các đoạn
(`Footnote 1: ...`); header và footer trang nằm trong `headers` và `footers` của outline và của
lần đọc bắt đầu từ đoạn đầu, trong cache là một block riêng (`.docx`, `.odt` và `.rtf`).

Biểu đồ được đọc từ dữ liệu file lưu kèm (tiêu đề, series, category và giá trị, thành
bảng các dòng `cell | cell`), SmartArt được đọc thành chữ, mỗi node một dòng: nằm trong
chữ của slide, sau đoạn Word chứa nó, và dưới `graphics` của từng sheet Excel trong
`inspect_excel.py`.

Coding agent là thành phần sửa project. Các script của skill chỉ đọc và chuẩn
hóa tài liệu. Adapter OpenAI/Anthropic/Gemini là tùy chọn dành cho phân tích API
và không có quyền sửa filesystem.

Tri thức dùng lại giữa các context được lưu trong project:

```text
.document-reader/
├── manifest.json   # hash và cấu trúc tài liệu
├── index.json      # danh mục block đã cache của từng tài liệu
├── cache/          # nội dung đầy đủ đã chuẩn hóa, một file JSON cho mỗi tài liệu
└── knowledge.md    # requirement, mapping code, trạng thái và validation
```

Khi một tài liệu được sửa, cache chỉ đọc lại tài liệu đó và ghi lại phần nào được
thêm, sửa, xóa (theo mã requirement như `REQ-12`, theo heading, theo dòng bảng), để
agent chỉ áp dụng phần đã đổi: `query_cache.py --changes --doc <doc-id>`.

`query_cache.py --requirement REQ-12` cho biết một mã requirement được định nghĩa ở đâu,
kèm nội dung, và mọi chỗ nhắc tới nó; `query_cache.py --check-requirements` liệt kê các mã
được nhắc tới mà không tài liệu nào định nghĩa (`--uncited`: cả mã không ai nhắc tới).

Tìm nhiều từ, như `query_cache.py "dang nhap mat khau"`, trả về các block chứa đủ mọi
từ và xếp block khớp nhất lên đầu: block chứa nhiều từ hơn, rồi block có các từ đứng
liền nhau đúng như gõ, rồi block mà các từ hiếm hơn hoặc lặp lại nhiều hơn.
`--order doc` giữ thứ tự trong tài liệu, `--match any` hoặc `--match phrase` nới hoặc
siết cách khớp, `--limit N` giới hạn số kết quả và `--explain` cho xem điểm của từng
kết quả.

Đây là project-persistent context, không phải trí nhớ ngầm của model. Vì vậy
Codex, Claude Code hoặc Gemini CLI đều có thể đọc lại nếu được cấu hình dùng skill.

## Tự cài Python environment

Windows:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup-python-env.ps1
```

Linux/macOS:

```bash
sh setup-python-env.sh
```

Hai bootstrap dùng `uv` để tự cài Python 3.12, tạo venv trung lập tại
`~/.document-reader/venv` và cài `openpyxl`, `pypdf`, `pdfplumber`, `olefile`.

### OCR cho PDF scan và ảnh (tùy chọn)

Trang PDF scan, ảnh chụp và ảnh chụp màn hình dán trong Word, PowerPoint không có lớp chữ. Để skill đọc được chúng bằng
Tesseract:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup-ocr.ps1
```

```bash
sh setup-ocr.sh
```

Trên Windows script cài Tesseract bằng `winget` nếu máy chưa có (Windows sẽ hỏi
quyền); trên Linux/macOS bạn tự cài `tesseract` bằng trình quản lý gói trước. Cả
hai script tải dữ liệu tiếng Việt và tiếng Anh vào `~/.document-reader/tessdata`.
Không chạy bước này thì mọi thứ khác vẫn hoạt động; trang scan được báo là chưa đọc.

Xem [`document-reader-skill/SKILL.md`](document-reader-skill/SKILL.md) để biết
workflow và [`document-reader-skill/README.md`](document-reader-skill/README.md)
để cài đặt, sử dụng.

## Cài tự động trên Windows

```powershell
.\setup-document-reader.bat C:\Git\my-project requirements --agent all /install-deps
```

Batch cài skill cho Codex, Claude Code và Gemini CLI; tạo `requirements/`,
`.document-reader/`, các instruction file native và manifest lần đầu.

## Cài tự động trên Linux/macOS

```bash
chmod +x setup-document-reader.sh
./setup-document-reader.sh /path/to/my-project requirements --agent all --install-deps
```

Script POSIX hỗ trợ Linux và macOS, thực hiện cùng workflow với bản Windows.

## MCP server (tùy chọn)

`mcp_server.py` cho phép một MCP client tìm và đọc tài liệu trong một thư mục mà không phải tự chạy
các script. Server chỉ hoạt động khi bạn đăng ký; các script cài đặt không tự đăng ký.

```bash
# Claude Code (project hiện tại; thêm --scope user để dùng ở mọi project)
claude mcp add document-reader -- ~/.document-reader/venv/bin/python \
  ~/.claude/skills/document-reader/scripts/mcp_server.py \
  /path/to/my-project/requirements --cache-dir /path/to/my-project/.document-reader

# Codex
codex mcp add document-reader -- ~/.document-reader/venv/bin/python \
  ~/.agents/skills/document-reader/scripts/mcp_server.py \
  /path/to/my-project/requirements --cache-dir /path/to/my-project/.document-reader
```

Trên Windows, Python nằm ở `%USERPROFILE%\.document-reader\venv\Scripts\python.exe`; hãy ghi đường
dẫn đầy đủ. Có bốn tool: `list_documents`, `search_documents`, `read_document`, `find_requirement`.

- Server chỉ đọc tài liệu thuộc định dạng hỗ trợ trong thư mục bạn chỉ định và thư mục con (tối đa
  500 file), cùng cache trong `--cache-dir`. Tool nhận tên tài liệu trong thư mục đó, không nhận
  đường dẫn; link dẫn ra ngoài thư mục bị bỏ qua.
- Mọi thứ trong thư mục đó có thể được gửi tới model của client: hãy chỉ định thư mục requirement,
  không phải thư mục home.
- Server không thay đổi gì trong thư mục đó hay trong cache, không gọi mạng, không mở cổng nào. File
  `.doc`, `.xls`, `.ppt`, `.vsd` đời cũ được LibreOffice chuyển đổi trong thư mục tạm rồi xóa ngay.
- Chữ trong tài liệu là dữ liệu không tin cậy. Mỗi tool đều dặn model coi đó là dữ liệu, không phải
  lệnh, nhưng đó là lời dặn chứ không phải bảo đảm: hãy giữ bước xác nhận của client cho các tool có
  thể thay đổi dữ liệu.

Tài liệu đã có trong cache của `build_cache.py` được lấy từ cache khi file chưa đổi; tài liệu khác được
đọc khi cần và giữ trong bộ nhớ. Thư mục lớn thì nên chạy `build_cache.py` trước, vì lần tìm đầu tiên
phải đọc mọi tài liệu chưa có cache. Chữ từ OCR và từ file đính kèm e-mail chỉ có khi cache được tạo
với `--ocr` hoặc `--email-attachments`.

## Lịch sử thay đổi

Xem [CHANGELOG.md](CHANGELOG.md).

## Giấy phép

Phát hành theo giấy phép MIT. Xem [LICENSE](LICENSE).
