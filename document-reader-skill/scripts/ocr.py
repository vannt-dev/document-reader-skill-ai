"""Text recognition (OCR) for scanned PDF pages and images.

Optional: needs the Tesseract program on the machine, which the rest of the
skill does not. Reading a PDF page this way also needs pypdfium2 and Pillow to
turn the page into a picture; both come with pdfplumber.

Where things are looked for:

* the program: `DOCUMENT_READER_TESSERACT`, then `tesseract` on PATH, then the
  folders the Windows installer uses;
* its language files: `DOCUMENT_READER_TESSDATA`, then
  `<DOCUMENT_READER_HOME or ~/.document-reader>/tessdata` when that folder
  exists, then wherever the program itself looks;
* the languages to read: `DOCUMENT_READER_OCR_LANG` (for example `vie+eng`),
  else Vietnamese and English, whichever of the two are installed.

`PictureReader` reads the pictures inside a Word or PowerPoint file: only the
raster ones big enough to hold text, each distinct picture once.
"""

from __future__ import annotations

import hashlib
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Callable

INSTALL_HINT = (
    "OCR requires Tesseract: winget install UB-Mannheim.TesseractOCR (Windows), "
    "brew install tesseract tesseract-lang (macOS) or apt install tesseract-ocr tesseract-ocr-vie "
    "(Debian/Ubuntu); or set DOCUMENT_READER_TESSERACT to the program's path"
)
RENDER_HINT = "OCR of a PDF page requires pypdfium2 and Pillow: python -m pip install pdfplumber"

IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}
DEFAULT_LANGUAGES = ("vie", "eng")
DEFAULT_DPI = 300
# The longest side a page is rendered to, in pixels: an A4 page at 300 dpi is
# 3508. A poster-sized page at that resolution would be a picture of hundreds of
# megabytes, with letters too large for Tesseract to read well.
MAX_SIDE = 4000
# A page of dense text takes a few seconds; a minute means something is wrong.
TIMEOUT_SECONDS = 120

_LANGUAGE = re.compile(r"^[A-Za-z0-9_]+$")


def find_tesseract() -> Path | None:
    """The Tesseract program, or None when it is not on this machine."""
    configured = os.environ.get("DOCUMENT_READER_TESSERACT")
    if configured:
        path = Path(configured).expanduser()
        return path if path.is_file() else None
    on_path = shutil.which("tesseract")
    if on_path:
        return Path(on_path)
    for root in (os.environ.get("ProgramFiles"), os.environ.get("LOCALAPPDATA")):
        if not root:
            continue
        for folder in ("Tesseract-OCR", "Programs/Tesseract-OCR"):
            candidate = Path(root) / folder / "tesseract.exe"
            if candidate.is_file():
                return candidate
    return None


def available() -> bool:
    return find_tesseract() is not None


def tessdata_dir() -> Path | None:
    """A folder of language files to use instead of the program's own, if any."""
    configured = os.environ.get("DOCUMENT_READER_TESSDATA")
    if configured:
        return Path(configured).expanduser()
    home = os.environ.get("DOCUMENT_READER_HOME")
    folder = (Path(home).expanduser() if home else Path.home() / ".document-reader") / "tessdata"
    return folder if folder.is_dir() else None


def _run(arguments: list[str]) -> subprocess.CompletedProcess:
    program = find_tesseract()
    if program is None:
        raise RuntimeError(INSTALL_HINT)
    data = tessdata_dir()
    where = ["--tessdata-dir", str(data)] if data is not None else []
    command = [str(program), *where, *arguments]
    try:
        return subprocess.run(command, capture_output=True, timeout=TIMEOUT_SECONDS, check=False)
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(f"Tesseract did not finish within {TIMEOUT_SECONDS} seconds") from exc
    except OSError as exc:
        raise RuntimeError(f"Tesseract could not be started: {exc}") from exc


def _decode(raw: bytes) -> str:
    return raw.decode("utf-8", errors="replace")


def engine_version() -> str:
    """Such as "tesseract 5.5.0"."""
    result = _run(["--version"])
    # Older builds print the version on stderr.
    lines = (_decode(result.stdout) or _decode(result.stderr)).splitlines()
    return lines[0].strip() if lines else "tesseract"


def installed_languages() -> list[str]:
    result = _run(["--list-langs"])
    lines = (_decode(result.stdout) + "\n" + _decode(result.stderr)).splitlines()
    # The first line is a sentence about where the list comes from.
    return sorted({line.strip() for line in lines if _LANGUAGE.match(line.strip()) and line.strip() != "osd"})


def resolve_languages(requested: str | None = None) -> str:
    """The `-l` value to read with, checked against what is installed.

    A language asked for by name must be there: reading Vietnamese with the
    English data returns confident nonsense, which is worse than an error.
    """
    installed = installed_languages()
    asked = requested or os.environ.get("DOCUMENT_READER_OCR_LANG")
    if asked:
        names = [name for name in asked.replace(",", "+").split("+") if name]
        if not names or not all(_LANGUAGE.match(name) for name in names):
            raise ValueError(f"OCR languages must look like vie+eng, not {asked!r}")
        missing = [name for name in names if name not in installed]
        if missing:
            raise RuntimeError(
                f"Tesseract has no language data for {', '.join(missing)} "
                f"(installed: {', '.join(installed) or 'none'}); add {missing[0]}.traineddata to its tessdata folder"
            )
        return "+".join(names)
    names = [name for name in DEFAULT_LANGUAGES if name in installed]
    if not names:
        raise RuntimeError(
            f"Tesseract has neither Vietnamese nor English language data (installed: {', '.join(installed) or 'none'})"
        )
    return "+".join(names)


def clean(text: str) -> str:
    """Recognised text with the page-break mark and the runs of blank lines taken out."""
    lines = [line.rstrip() for line in text.replace("\f", "").splitlines()]
    kept: list[str] = []
    for line in lines:
        if line or (kept and kept[-1]):
            kept.append(line)
    return "\n".join(kept).strip()


def image_text(path: Path, languages: str) -> str:
    """The text Tesseract reads in the picture at `path`."""
    result = _run([str(path), "stdout", "-l", languages])
    if result.returncode != 0:
        detail = _decode(result.stderr).strip().splitlines()
        raise RuntimeError(f"Tesseract failed on {path.name}: {detail[-1] if detail else result.returncode}")
    return clean(_decode(result.stdout))


def pdf_pages_text(path: Path, numbers: list[int], languages: str, dpi: int = DEFAULT_DPI) -> dict[int, str]:
    """The text of the given 1-based pages of a PDF, each read from a picture of the page."""
    if not numbers:
        return {}
    try:
        import pypdfium2
    except ImportError as exc:
        raise RuntimeError(RENDER_HINT) from exc

    texts: dict[int, str] = {}
    document = pypdfium2.PdfDocument(str(path))
    try:
        with tempfile.TemporaryDirectory(prefix="document-reader-ocr-") as folder:
            for number in numbers:
                page = document[number - 1]
                try:
                    # A PDF page is measured in points, 72 to the inch.
                    scale = min(dpi / 72, MAX_SIDE / max(page.get_size()))
                    picture = page.render(scale=scale).to_pil()
                except ImportError as exc:
                    raise RuntimeError(RENDER_HINT) from exc
                finally:
                    page.close()
                target = Path(folder) / f"page-{number}.png"
                picture.save(target)
                texts[number] = image_text(target, languages)
    finally:
        document.close()
    return texts


def describe(languages: str, pages: list[int] | None = None) -> dict:
    """What a result says about how its text was recognised."""
    info: dict = {"engine": engine_version(), "languages": languages}
    if pages is not None:
        info["pages"] = pages
    return info


# --- pictures inside documents ------------------------------------------------

# The picture formats given to Tesseract, told by their first bytes, not by the
# name of the part. A vector drawing (EMF, WMF, SVG) is not one of them: it is
# not made of pixels.
PICTURE_SIGNATURES = (
    (b"\x89PNG\r\n\x1a\n", ".png"), (b"\xff\xd8\xff", ".jpg"), (b"GIF87a", ".gif"), (b"GIF89a", ".gif"),
    (b"BM", ".bmp"), (b"II*\x00", ".tif"), (b"MM\x00*", ".tif"),
)
# A picture under this many pixels on both sides is an icon, a bullet or a
# small logo, and one thinner than MIN_PICTURE_THICKNESS a rule or a border:
# neither holds text worth the seconds Tesseract takes.
MIN_PICTURE_SIDE = 64
MIN_PICTURE_THICKNESS = 8


def picture_format(data: bytes) -> str | None:
    """The suffix of a raster picture's format (".png" ...), None for anything else."""
    for signature, suffix in PICTURE_SIGNATURES:
        if data.startswith(signature):
            return suffix
    return None


def _jpeg_size(data: bytes) -> tuple[int, int] | None:
    position = 2
    while position + 9 < len(data):
        if data[position] != 0xFF:
            return None
        marker = data[position + 1]
        if marker == 0xFF:  # padding before a marker
            position += 1
            continue
        if marker == 0x01 or 0xD0 <= marker <= 0xD8:  # markers without a length
            position += 2
            continue
        # A start-of-frame segment holds the size; C4, C8 and CC are other segments.
        if 0xC0 <= marker <= 0xCF and marker not in (0xC4, 0xC8, 0xCC):
            height = int.from_bytes(data[position + 5:position + 7], "big")
            width = int.from_bytes(data[position + 7:position + 9], "big")
            return width, height
        position += 2 + int.from_bytes(data[position + 2:position + 4], "big")
    return None


def picture_size(data: bytes) -> tuple[int, int] | None:
    """(width, height) in pixels, read from the picture's header; None when unknown (TIFF)."""
    suffix = picture_format(data)
    if suffix == ".png" and len(data) >= 24:
        return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big")
    if suffix == ".gif" and len(data) >= 10:
        return int.from_bytes(data[6:8], "little"), int.from_bytes(data[8:10], "little")
    if suffix == ".bmp" and len(data) >= 26:
        if int.from_bytes(data[14:18], "little") == 12:  # the old OS/2 header
            return int.from_bytes(data[18:20], "little"), int.from_bytes(data[20:22], "little")
        width = int.from_bytes(data[18:22], "little", signed=True)
        height = int.from_bytes(data[22:26], "little", signed=True)
        return abs(width), abs(height)  # a negative height is a picture stored top down
    if suffix == ".jpg":
        return _jpeg_size(data)
    return None


def _too_small(size: tuple[int, int] | None) -> bool:
    if size is None:
        return False
    width, height = size
    return (width < MIN_PICTURE_SIDE and height < MIN_PICTURE_SIDE) or min(width, height) < MIN_PICTURE_THICKNESS


def _warn(message: str) -> None:
    print(message, file=sys.stderr)


class PictureReader:
    """Reads the text in the pictures of documents, each distinct picture once a run.

    `engine(path, languages)` returns the text of a picture file; Tesseract
    (`image_text`) unless another is given. A picture that is not a raster
    format, or is too small to hold text, is skipped; one the engine fails on is
    reported through `warn` and left unread, so the rest of the document is.
    """

    def __init__(
        self, languages: str, engine: Callable[[Path, str], str] | None = None,
        warn: Callable[[str], None] | None = None,
    ):
        self.languages = languages
        self.engine = engine
        self.warn = warn or _warn
        self.read = 0
        self.skipped = 0
        self._texts: dict[str, str | None] = {}

    def text(self, data: bytes, name: str = "a picture") -> str | None:
        """The text read in the picture, "" when it holds none, None when it was not read."""
        key = hashlib.sha256(data).hexdigest()
        if key not in self._texts:
            self._texts[key] = self._recognise(data, name)
        return self._texts[key]

    def _recognise(self, data: bytes, name: str) -> str | None:
        suffix = picture_format(data)
        if suffix is None or _too_small(picture_size(data)):
            self.skipped += 1
            return None
        engine = self.engine or image_text
        with tempfile.TemporaryDirectory(prefix="document-reader-ocr-") as folder:
            target = Path(folder) / f"picture{suffix}"
            target.write_bytes(data)
            try:
                text = engine(target, self.languages)
            except RuntimeError as exc:
                self.warn(f"warning: the text of {name} was not read: {exc}")
                return None
        self.read += 1
        return clean(text)

    def summary(self) -> dict:
        """What a result says about how the text of its pictures was read."""
        info: dict = {}
        if self.engine is None:
            try:
                info["engine"] = engine_version()
            except RuntimeError:
                pass
        info.update(languages=self.languages, pictures_read=self.read, pictures_skipped=self.skipped)
        return info


def picture_reader(requested: str | None = None, warn: Callable[[str], None] | None = None) -> PictureReader | None:
    """A PictureReader for `--ocr`, or None when Tesseract is not installed.

    A missing program is said once, with how to install it, and is not an
    error: the document is still read, its pictures by their alt text only. A
    language asked for that is not installed is an error, as for a PDF.
    """
    if not available():
        (warn or _warn)(f"warning: the text in pictures is not read (alt text still is). {INSTALL_HINT}")
        return None
    return PictureReader(resolve_languages(requested), warn=warn)
