"""Visio drawings (.vsdx, .vsdm) as text, and old .vsd files through LibreOffice.

A .vsdx file is a zip archive of XML, read here with the standard library. Each page gives:

- its shapes in reading order, top to bottom then left to right (Visio's y grows upward),
  the shapes inside a group read the same way inside it, each with its text, the name of its
  master (Process, Decision ...) or the name given to it, its shape data (label: value) and
  its hyperlinks; a field or row the master defines and the shape leaves alone is inherited;
- its connectors as edges, `"A" -> "B" (label)`, from the shape glued to the connector's begin
  to the one glued to its end, the label being the connector's own text;
- the comments on the page.

An old binary .vsd file is converted by LibreOffice to an OpenDocument drawing and only the
text of its pages is read: connections, shape data and links are not kept by that conversion.
Nothing inside a drawing is run and no link is followed.
"""

from __future__ import annotations

import posixpath
import re
import zipfile
import zlib
from pathlib import Path
from xml.etree import ElementTree

from doc_text import _read_part

V = "{http://schemas.microsoft.com/office/visio/2012/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PACKAGE_RELATIONSHIP = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
PAGES_PART = "visio/pages/pages.xml"
MASTERS_PART = "visio/masters/masters.xml"
COMMENTS_PART = "visio/comments.xml"

# Bounds on what one drawing may make the reader do. Each part is also refused above
# doc_text.MAX_DOCX_PART_BYTES before it is inflated, and a part that declares a DTD is refused.
MAX_PAGES = 1000
MAX_SHAPES = 20_000  # per page, groups' shapes included
MAX_DEPTH = 32  # groups inside groups
MAX_TOTAL_BYTES = 512 * 1024 * 1024  # XML inflated for one drawing, all parts together
# Shapes whose centres are this close (in inches) vertically are on one row, read left to right.
ROW_TOLERANCE = 0.05
MAX_ENDPOINT_CHARS = 80
# A name Visio makes up for a shape nobody named: "Sheet.12".
AUTO_NAME = re.compile(r"^Sheet(\.\d+)?$")
NAME_NUMBER = re.compile(r"\.\d+$")
CONNECTOR_ENDS = {"BeginX": "begin", "EndX": "end"}


class _Archive:
    """The parts of a drawing, each read once, the bytes inflated counted against a limit."""

    def __init__(self, archive: zipfile.ZipFile):
        self.archive = archive
        self.left = MAX_TOTAL_BYTES
        self.parsed: dict[str, ElementTree.Element | None] = {}

    def xml(self, name: str):
        """The parsed part, None when the drawing has none. Raises ValueError for a part
        too large, declaring a DTD or that is not XML."""
        if name in self.parsed:
            return self.parsed[name]
        try:
            size = self.archive.getinfo(name).file_size
        except KeyError:
            self.parsed[name] = None
            return None
        self.left -= size
        if self.left < 0:
            raise ValueError(f"the drawing inflates to more than {MAX_TOTAL_BYTES // (1024 * 1024)} MB of XML")
        try:
            data = _read_part(self.archive, name)
        except (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError) as exc:
            raise ValueError(f"{name} is damaged ({exc})") from exc
        try:
            root = ElementTree.fromstring(data)
        except ElementTree.ParseError as exc:
            raise ValueError(f"{name} is not well-formed XML ({exc})") from exc
        self.parsed[name] = root
        return root

    def relationships(self, part: str) -> dict[str, str]:
        """Relationship id -> the part it points to, for the parts inside the drawing."""
        folder, name = posixpath.split(part)
        root = self.xml(f"{folder}/_rels/{name}.rels")
        found = {}
        for relationship in root.iter(PACKAGE_RELATIONSHIP) if root is not None else ():
            target = relationship.get("Target") or ""
            if relationship.get("TargetMode") == "External" or not target:
                continue
            path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
            found[relationship.get("Id")] = path
        return found


# --- cells, text, sections -------------------------------------------------------


def _cells(element) -> dict[str, str]:
    """The values of an element's own cells, by name."""
    return {cell.get("N"): cell.get("V") for cell in element.findall(f"{V}Cell") if cell.get("N")}


def _number(value: str | None) -> float | None:
    try:
        return float(value) if value is not None else None
    except ValueError:
        return None


def _text(shape) -> str | None:
    """A shape's own text, None when it has no <Text> (it then shows its master's).
    The markers inside the text (cp, pp, tp) are empty; a field (fld) holds the text it shows."""
    element = shape.find(f"{V}Text")
    if element is None:
        return None
    text = "".join(element.itertext()).replace("\r\n", "\n").replace("\r", "\n").replace(" ", "\n")
    lines = [line.strip() for line in text.replace(" ", "\n").split("\n")]
    return "\n".join(line for line in lines if line)


def _rows(shape, section: str) -> dict[str, dict]:
    """The rows of a section, by row name, each its cells; a row deleted on the shape is None."""
    rows: dict[str, dict] = {}
    for element in shape.findall(f"{V}Section"):
        if element.get("N") != section:
            continue
        for number, row in enumerate(element.findall(f"{V}Row")):
            key = row.get("N") or row.get("IX") or str(number)
            rows[key] = None if row.get("Del") == "1" else _cells(row)
    return rows


def _merged_rows(shape, master, section: str) -> list[dict]:
    """A section's rows as the shape shows them: the master's, each cell the shape sets
    replacing the master's, then the shape's own rows."""
    merged: dict[str, dict | None] = {}
    if master is not None:
        merged.update(_rows(master, section))
    for key, cells in _rows(shape, section).items():
        if cells is None or merged.get(key) is None:
            merged[key] = cells
        else:
            merged[key] = {**merged[key], **cells}
    return [cells for cells in merged.values() if cells is not None]


def _shape_data(shape, master) -> list[dict]:
    data = []
    for cells in _merged_rows(shape, master, "Property"):
        value = (cells.get("Value") or "").strip()
        if not value or cells.get("Invisible") == "1":
            continue
        data.append({"label": (cells.get("Label") or "").strip() or "Data", "value": value})
    return data


def _links(shape, master) -> list[dict]:
    links = []
    for cells in _merged_rows(shape, master, "Hyperlink"):
        address = (cells.get("Address") or "").strip()
        sub_address = (cells.get("SubAddress") or "").strip()
        if sub_address:
            address = f"{address}#{sub_address}" if address else sub_address
        if not address:
            continue
        link = {"address": address}
        description = (cells.get("Description") or "").strip()
        if description:
            link = {"description": description, **link}
        links.append(link)
    return links


# --- masters ------------------------------------------------------------------------


def _masters(parts: _Archive, warnings: list[str]) -> dict[str, dict]:
    """Master id -> its name, its top shape and its shapes by id."""
    root = parts.xml(MASTERS_PART)
    if root is None:
        return {}
    targets = parts.relationships(MASTERS_PART)
    masters = {}
    for master in root.findall(f"{V}Master"):
        entry = {"name": master.get("Name") or master.get("NameU"), "top": None, "shapes": {}}
        masters[master.get("ID")] = entry
        relation = master.find(f"{V}Rel")
        target = targets.get(relation.get(f"{R}id")) if relation is not None else None
        if target is None:
            continue
        try:
            contents = parts.xml(target)
        except ValueError as exc:
            warnings.append(f"The master {entry['name']!r} could not be read: {exc}")
            continue
        shapes = contents.find(f"{V}Shapes") if contents is not None else None
        if shapes is None:
            continue
        top = shapes.findall(f"{V}Shape")
        entry["top"] = top[0] if top else None
        entry["shapes"] = {element.get("ID"): element for element in shapes.iter(f"{V}Shape")}
    return masters


# --- pages ------------------------------------------------------------------------


class _Page:
    """The shapes of one page, read with their masters, before they are put in order."""

    def __init__(self, masters: dict[str, dict], warnings: list[str], label: str):
        self.masters = masters
        self.warnings = warnings
        self.label = label
        self.shapes: dict[str, dict] = {}  # every shape on the page by id, groups' shapes too
        self.count = 0
        self.full = self.too_deep = False

    def read(self, container, master_id: str | None, depth: int, parent: dict | None) -> list[dict]:
        """The shapes of a <Shapes> element, each with its own shapes under `children`."""
        found = []
        for element in container.findall(f"{V}Shape"):
            if self.count >= MAX_SHAPES:
                if not self.full:
                    self.full = True
                    self.warnings.append(f"{self.label}: only the first {MAX_SHAPES} shapes were read")
                break
            self.count += 1
            entry = self._shape(element, master_id, depth, parent)
            found.append(entry)
            inner = element.find(f"{V}Shapes")
            if inner is None:
                continue
            if depth + 1 >= MAX_DEPTH:
                if not self.too_deep:
                    self.too_deep = True
                    self.warnings.append(f"{self.label}: groups nested more than {MAX_DEPTH} deep were not read")
                continue
            entry["children"] = self.read(inner, entry["master_id"], depth + 1, entry)
        return found

    def _shape(self, element, master_id: str | None, depth: int, parent: dict | None) -> dict:
        own_master = element.get("Master")
        master_id = own_master or master_id
        master = self.masters.get(master_id) if master_id is not None else None
        master_shape = None
        if master is not None:
            reference = element.get("MasterShape")
            master_shape = master["shapes"].get(reference) if reference else master["top"]
        cells = {**(_cells(master_shape) if master_shape is not None else {}), **_cells(element)}
        text = _text(element)
        if text is None and master_shape is not None:
            text = _text(master_shape)
        if own_master is not None and master is not None and master["name"]:
            name = master["name"]
        else:
            name = element.get("Name") or element.get("NameU") or (
                master_shape.get("Name") if master_shape is not None else None
            )
            name = NAME_NUMBER.sub("", name) if name else None
            if name and AUTO_NAME.match(name):
                name = None
        entry = {
            "id": element.get("ID"), "name": name, "text": text or "", "master_id": master_id,
            "x": _number(cells.get("PinX")), "y": _number(cells.get("PinY")), "depth": depth,
            "data": _shape_data(element, master_shape), "links": _links(element, master_shape),
            "parent": parent, "children": [],
        }
        if entry["id"] is not None:
            self.shapes.setdefault(entry["id"], entry)
        return entry


def _reading_order(shapes: list[dict]) -> list[dict]:
    """Top to bottom, rows of shapes at about the same height left to right; a shape with no
    position keeps its place after those that have one."""
    placed = [shape for shape in shapes if shape["y"] is not None]
    unplaced = [shape for shape in shapes if shape["y"] is None]
    placed.sort(key=lambda shape: -shape["y"])  # stable: equal heights keep the file's order
    rows: list[list[dict]] = []
    for shape in placed:
        if rows and rows[-1][0]["y"] - shape["y"] <= ROW_TOLERANCE:
            rows[-1].append(shape)
        else:
            rows.append([shape])
    ordered = []
    for row in rows:
        row.sort(key=lambda shape: shape["x"] if shape["x"] is not None else float("inf"))
        ordered += row
    return ordered + unplaced


def _endpoint(shape: dict | None, sheet: str | None) -> str:
    """How an edge names a shape: its first line of text, or its group's, or its name."""
    if shape is None:
        return f"shape {sheet}" if sheet else "?"
    current = shape
    while current is not None:
        if current["text"]:
            line = current["text"].split("\n")[0]
            return line if len(line) <= MAX_ENDPOINT_CHARS else line[:MAX_ENDPOINT_CHARS - 3] + "..."
        current = current["parent"]
    return shape["name"] or f"shape {shape['id']}"


def _visio_page(contents, masters: dict[str, dict], warnings: list[str], label: str) -> dict:
    """The shapes in reading order with their depth, and the connections, of a page's XML;
    `known` holds every shape of the page by id, to name the shape a comment is on."""
    page = _Page(masters, warnings, label)
    container = contents.find(f"{V}Shapes")
    top = page.read(container, None, 0, None) if container is not None else []
    glued: dict[str, dict[str, str]] = {}
    connects = contents.find(f"{V}Connects")
    for row in connects.findall(f"{V}Connect") if connects is not None else ():
        end = CONNECTOR_ENDS.get(row.get("FromCell"))
        if end and row.get("FromSheet") and row.get("ToSheet"):
            glued.setdefault(row.get("FromSheet"), {})[end] = row.get("ToSheet")

    shapes: list[dict] = []

    def visit(entries: list[dict], depth: int) -> None:
        for entry in _reading_order([entry for entry in entries if entry["id"] not in glued]):
            shown = bool(entry["text"] or entry["data"] or entry["links"])
            if shown:
                shapes.append({
                    "id": entry["id"], "name": entry["name"], "text": entry["text"],
                    "data": entry["data"], "links": entry["links"], "depth": depth,
                })
            visit(entry["children"], depth + 1 if shown else depth)

    visit(top, 0)
    order = {shape["id"]: number for number, shape in enumerate(shapes)}
    connections = []
    for number, (connector_id, ends) in enumerate(glued.items()):
        connector = page.shapes.get(connector_id)
        begin, end = page.shapes.get(ends.get("begin")), page.shapes.get(ends.get("end"))
        edge = {
            "from": _endpoint(begin, ends.get("begin")), "to": _endpoint(end, ends.get("end")),
            "label": " ".join(connector["text"].split("\n")) if connector and connector["text"] else None,
        }
        if connector and connector["data"]:
            edge["data"] = connector["data"]
        if connector and connector["links"]:
            edge["links"] = connector["links"]
        place = tuple(
            _place(page.shapes.get(ends.get(side)), order) for side in ("begin", "end")
        )
        connections.append((place, number, edge))
    connections.sort(key=lambda item: (item[0], item[1]))
    return {"shapes": shapes, "connections": [edge for _, _, edge in connections], "known": page.shapes}


def _place(shape: dict | None, order: dict[str, int]) -> float:
    """Where a shape, or the nearest group around it that is shown, comes in reading order."""
    while shape is not None:
        if shape["id"] in order:
            return order[shape["id"]]
        shape = shape["parent"]
    return float("inf")


def _comments(parts: _Archive, warnings: list[str]) -> dict[str, list[dict]]:
    """Page id -> its comments: author, date, the shape they are on, text."""
    try:
        root = parts.xml(COMMENTS_PART)
    except ValueError as exc:
        warnings.append(f"The comments could not be read: {exc}")
        return {}
    if root is None:
        return {}
    authors = {entry.get("ID"): entry.get("Name") for entry in root.iter(f"{V}AuthorEntry")}
    found: dict[str, list[dict]] = {}
    for entry in root.iter(f"{V}CommentEntry"):
        text = "".join(entry.itertext()).strip()
        if not text:
            continue
        found.setdefault(entry.get("PageID"), []).append({
            "author": authors.get(entry.get("AuthorID")), "date": (entry.get("Date") or "")[:10] or None,
            "shape_id": entry.get("ShapeID"), "text": text,
        })
    return found


def _vsdx_document(path: Path) -> dict:
    try:
        archive = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError("Not a readable Visio drawing (.vsdx); password-protected files are not supported") from exc
    warnings: list[str] = []
    with archive:
        parts = _Archive(archive)
        index = parts.xml(PAGES_PART)
        if index is None:
            raise ValueError(f"Not a Visio drawing: {PAGES_PART} is missing")
        targets = parts.relationships(PAGES_PART)
        try:
            masters = _masters(parts, warnings)
        except ValueError as exc:
            # Shapes still have their own text; only names and inherited fields are lost.
            warnings.append(f"The masters could not be read: {exc}")
            masters = {}
        comments = _comments(parts, warnings)
        listed = index.findall(f"{V}Page")
        if len(listed) > MAX_PAGES:
            warnings.append(f"Only the first {MAX_PAGES} of {len(listed)} pages were read")
        pages = []
        used: set[str] = set()
        for number, element in enumerate(listed[:MAX_PAGES], 1):
            name = element.get("Name") or element.get("NameU") or f"Page-{number}"
            page = {
                "page": number, "name": name, "background": element.get("Background") == "1",
                "shapes": [], "connections": [],
            }
            label = f"Page {number} ({name})"
            relation = element.find(f"{V}Rel")
            target = targets.get(relation.get(f"{R}id")) if relation is not None else None
            try:
                # Visio gives every page a part of its own; pages pointing at one part would
                # make the reader build the same shapes again and again.
                if target in used:
                    raise ValueError("its part is the one of an earlier page")
                contents = parts.xml(target) if target else None
                if contents is None:
                    raise ValueError("its part is missing")
                used.add(target)
                page.update(_visio_page(contents, masters, warnings, label))
            except ValueError as exc:
                page["warning"] = f"{label} could not be read: {exc}"
                warnings.append(page["warning"])
            known = page.pop("known", {})
            page["comments"] = [
                {
                    "author": comment["author"], "date": comment["date"],
                    "shape": _endpoint(known[comment["shape_id"]], None) if comment["shape_id"] in known else None,
                    "text": comment["text"],
                }
                for comment in comments.get(element.get("ID"), [])
            ]
            pages.append(page)
    return {"pages": pages, "warnings": warnings}


def _vsd_document(path: Path) -> dict:
    """The page names and text of an old .vsd file, through an OpenDocument drawing."""
    from office_formats import OFFICE, DRAW, _Budget, _blocks, _content, converted

    with converted(path) as copy:
        drawing = _content(copy, "drawing (.odg)").find(f"{OFFICE}drawing")
        if drawing is None:
            raise ValueError("LibreOffice gave a drawing with no pages")
        budget = _Budget()
        pages = []
        for number, element in enumerate(drawing.findall(f"{DRAW}page")[:MAX_PAGES], 1):
            pages.append({
                "page": number, "name": element.get(f"{DRAW}name") or f"Page-{number}", "background": False,
                "shapes": [
                    {"id": None, "name": None, "text": block[2], "data": [], "links": [], "depth": 0}
                    for block in _blocks(element, budget)
                ],
                "connections": [], "comments": [],
            })
    return {"pages": pages, "warnings": [
        "An old .vsd file is read through LibreOffice: page text only, without connections, shape data, "
        "links or comments. Save it as .vsdx in Visio to read those."
    ]}


def visio_document(path: Path) -> dict:
    """{pages, warnings}: each page's number, name, background flag, shapes (id, name, text,
    data, links, depth) in reading order, connections (from, to, label, data) and comments
    (author, date, shape, text). A page that cannot be read has no shapes and a `warning`,
    also listed in `warnings`; the other pages are read."""
    path = Path(path)
    if path.suffix.lower() == ".vsd":
        return _vsd_document(path)
    return _vsdx_document(path)


def visio_render(page: dict) -> str:
    """A page as text: its shapes, one blank line apart (a requirement ID opening a shape's
    text starts its own line), then its connections and comments."""
    entries = []
    for shape in page["shapes"]:
        indent = "  " * shape["depth"]
        lines = shape["text"].split("\n") if shape["text"] else []
        name = shape["name"]
        if name and name != shape["text"]:
            if lines:
                lines[0] = f"{lines[0]} [{name}]"
            else:
                lines = [f"[{name}]"]
        elif not lines:
            lines = [f"[shape {shape['id']}]"]
        lines = [indent + line for line in lines]
        lines += [f"{indent}  {item['label']}: {item['value']}" for item in shape["data"]]
        lines += [f"{indent}  Link: {_link(link)}" for link in shape["links"]]
        entries.append("\n".join(lines))
    if page["connections"]:
        # An edge opens with a quote mark: a requirement ID it names is cited, not defined.
        lines = ["Connections:"]
        for edge in page["connections"]:
            line = f'"{edge["from"]}" -> "{edge["to"]}"'
            if edge["label"]:
                line += f" ({edge['label']})"
            lines.append(line)
            lines += [f"  {item['label']}: {item['value']}" for item in edge.get("data", [])]
            lines += [f"  Link: {_link(link)}" for link in edge.get("links", [])]
        entries.append("\n".join(lines))
    if page.get("comments"):
        lines = ["Comments:"]
        for comment in page["comments"]:
            who = comment["author"] or "Someone"
            if comment["date"]:
                who += f" ({comment['date']})"
            if comment["shape"]:
                who += f' on "{comment["shape"]}"'
            lines.append(f"{who}: {comment['text']}")
        entries.append("\n".join(lines))
    return "\n\n".join(entries)


def _link(link: dict) -> str:
    return f"{link['description']} ({link['address']})" if link.get("description") else link["address"]


def visio_heading(page: dict) -> str:
    """The line that opens a page in read_visio.py's text: `--- page 2: Architecture ---`."""
    background = " (background)" if page["background"] else ""
    return f"--- page {page['page']}: {page['name']}{background} ---"
