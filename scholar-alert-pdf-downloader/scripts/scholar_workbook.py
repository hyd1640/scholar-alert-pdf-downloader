"""Small OOXML reader/writer for Scholar lists. Preserve other cells and package parts."""

from __future__ import annotations

import os
import posixpath
import re
import shutil
import tempfile
from contextlib import contextmanager
from pathlib import Path
from xml.dom import minidom
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from scholar_routes import publisher, target_url

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
REL_ID = f"{{{NS_REL}}}id"

TITLE = "\u6807\u9898"
AUTHORS = "\u4f5c\u8005"
JOURNAL = "\u671f\u520a"
LINK = "\u94fe\u63a5"
STATUS = "PDF\u4e0b\u8f7d\u72b6\u6001"
HEADERS = [TITLE, AUTHORS, JOURNAL, LINK, STATUS]
SUCCESS = "\u6210\u529f"
FAIL = "\u5931\u8d25"
UNMARKED = "\u672a\u6807\u8bb0"
ALL_DONE = "\u5168\u90e8\u5b8c\u6210"

RESEARCHGATE_STATUS = f"{FAIL}: 查询正常来源 (ResearchGate is not a journal source)"
ALIASES = {
    TITLE: ("标题", "题目", "论文标题", "title", "paper title"),
    AUTHORS: ("作者", "authors", "author"),
    JOURNAL: ("期刊", "来源", "journal", "source"),
    LINK: ("链接", "论文链接", "link", "url", "paper url"),
    STATUS: ("pdf下载状态", "下载状态", "pdf status", "pdf download status"),
}
SHEET = "xl/worksheets/sheet1.xml"


@contextmanager
def atomic_output(path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as tmp:
        temp = Path(tmp.name)
    try:
        yield temp
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def col_name(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def col_number(name: str) -> int:
    n = 0
    for c in name:
        n = n * 26 + ord(c) - 64
    return n


def clean(value: str) -> str:
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", value)[:32767]


def rich_text(node):
    return "".join(t.text or "" for t in node.iter(f"{{{NS_MAIN}}}t"))


def cell_text(cell, shared):
    kind = cell.get("t")
    if kind == "inlineStr":
        return rich_text(cell)
    value = cell.findtext(f"{{{NS_MAIN}}}v", "")
    if kind == "s" and value:
        return shared[int(value)]
    return value


def first_sheet(files):
    book = ET.fromstring(files["xl/workbook.xml"])
    first = book.find(f"{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet")
    if first is None:
        raise ValueError("No worksheet found")
    rels = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    for rel in rels:
        if rel.get("Id") == first.get(REL_ID) and rel.get("Type", "").endswith("/worksheet"):
            return posixpath.normpath(posixpath.join("xl", rel.get("Target"))).lstrip("/")
    raise ValueError("First sheet must be a worksheet")


def load_records(xlsx: Path):
    with ZipFile(xlsx) as zin:
        if sum(item.file_size for item in zin.infolist()) > 256 * 1024 * 1024:
            raise ValueError("Workbook exceeds the 256 MiB uncompressed size limit")
        files = {name: zin.read(name) for name in zin.namelist()}
    name = first_sheet(files)
    sheet = ET.fromstring(files[name])
    parent, leaf = posixpath.split(name)
    rels = ET.fromstring(files.get(f"{parent}/_rels/{leaf}.rels", b"<Relationships/>"))
    rel_map = {r.get("Id"): r.get("Target") for r in rels if r.get("Type", "").endswith("/hyperlink")}
    links = {h.get("ref"): rel_map.get(h.get(REL_ID)) for h in sheet.iter(f"{{{NS_MAIN}}}hyperlink")}
    shared = [rich_text(s) for s in ET.fromstring(files.get("xl/sharedStrings.xml", b"<sst/>"))]
    rows = sheet.findall(f"{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row")
    columns, records = {}, []
    last_col = 0
    for row in rows:
        row_id = row.attrib["r"]
        values = {}
        formulas = {}
        for cell in row.findall(f"{{{NS_MAIN}}}c"):
            letter = re.match("[A-Z]+", cell.attrib["r"])[0]
            last_col = max(last_col, col_number(letter))
            values[letter] = cell_text(cell, shared).strip()
            formula = cell.findtext(f"{{{NS_MAIN}}}f", "")
            if formula:
                literal = re.match(
                    r'^\s*=?\s*(?:_xlfn\.)?HYPERLINK\(\s*"([^"]+)"\s*[,;)]', formula, re.IGNORECASE
                )
                formulas[letter] = literal[1] if literal else ""
        if not columns:
            if not any(values.values()):
                continue
            for letter, value in values.items():
                for key, aliases in ALIASES.items():
                    if value.casefold() in aliases:
                        if key in columns:
                            raise ValueError(f"Ambiguous column: {key}")
                        columns[key] = letter
            if TITLE not in columns or LINK not in columns:
                raise ValueError("First sheet needs Title and Link (标题、链接) headers")
            header_row = row_id
            continue
        record = {k: values.get(columns.get(k), "") for k in HEADERS}
        raw = links.get(columns[LINK] + row_id) or formulas.get(columns[LINK], record[LINK])
        if not record[TITLE] and not raw and not record[LINK]:
            continue
        target = target_url(raw)
        record[LINK] = record[LINK] or target
        record.update(excel_row=row_id, _target_url=target, _publisher=publisher(target))
        records.append(record)
    if not columns:
        raise ValueError("Empty worksheet")
    if STATUS not in columns and last_col >= 16384:
        raise ValueError("No free column for PDF status")
    return Workbook(files, name, header_row, columns.get(STATUS, col_name(last_col + 1)), records), records


class Workbook:
    """Patch status cells only. Keep namespace prefixes used by Excel extensions."""

    def __init__(self, files, sheet, header, column, records):
        self.files, self.sheet, self.header, self.column = files, sheet, header, column
        self.original = {r["excel_row"]: r[STATUS] for r in records}

    def patch(self, changes):
        doc = minidom.parseString(self.files[self.sheet])
        root = doc.documentElement
        prefix = root.prefix + ":" if root.prefix else ""

        def element(local):
            return doc.createElementNS(NS_MAIN, prefix + local)

        rows = {e.getAttribute("r"): e for e in root.getElementsByTagNameNS(NS_MAIN, "row")}
        changes[self.header] = STATUS
        for number, value in changes.items():
            row = rows[number]
            ref = self.column + number
            cells = row.getElementsByTagNameNS(NS_MAIN, "c")
            cell = next((c for c in cells if c.getAttribute("r") == ref), None)
            if cell is None:
                cell = element("c")
                cell.setAttribute("r", ref)
                following = next(
                    (
                        c
                        for c in cells
                        if col_number(re.match("[A-Z]+", c.getAttribute("r"))[0]) > col_number(self.column)
                    ),
                    None,
                )
                row.insertBefore(cell, following)
            elif cell.getElementsByTagNameNS(NS_MAIN, "f"):
                raise ValueError(f"Refusing to replace formula in {ref}")
            elif number == self.header:
                continue
            for child in list(cell.childNodes):
                cell.removeChild(child)
            cell.setAttribute("t", "inlineStr")
            text = cell.appendChild(element("is")).appendChild(element("t"))
            text.appendChild(doc.createTextNode(clean(value)))
        dimensions = root.getElementsByTagNameNS(NS_MAIN, "dimension")
        if dimensions:
            bounds = dimensions[0].getAttribute("ref").split(":")
            end = re.fullmatch(r"([A-Z]+)(\d+)", bounds[-1])
            if end and col_number(end[1]) < col_number(self.column):
                dimensions[0].setAttribute("ref", f"{bounds[0]}:{self.column}{end[2]}")
        return doc.toxml(encoding="utf-8")


def backup_path(xlsx):
    return xlsx.with_suffix(".before_pdf_status.xlsx")


def save_package(path, files, expected_rows, original=None):
    with atomic_output(path) as temp:
        with ZipFile(temp, "w", ZIP_DEFLATED) as zout:
            for name, data in files.items():
                zout.writestr(name, data)
        if len(load_records(temp)[1]) != expected_rows:
            raise ValueError("Worksheet row count changed during write")
        if original is None:
            if path.exists():
                raise FileExistsError(f"Output already exists: {path}")
        else:
            with ZipFile(path) as source:
                if set(source.namelist()) != set(original) or any(
                    source.read(n) != data for n, data in original.items()
                ):
                    raise ValueError("Workbook changed since it was read. Reload before updating.")
            backup = backup_path(path)
            if not backup.exists():
                with atomic_output(backup) as temp_backup:
                    shutil.copy2(path, temp_backup)


def write_records(xlsx, book, records):
    changes = {r["excel_row"]: r[STATUS] for r in records if r[STATUS] != book.original[r["excel_row"]]}
    if not changes:
        return
    updated = {**book.files, book.sheet: book.patch(changes.copy())}
    save_package(xlsx, updated, len(records), book.files)
    book.files = updated
    book.original.update(changes)


def create_workbook(path, papers):
    """Create a simple first sheet with frozen headers, filters and real hyperlinks."""
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Output must be .xlsx")
    files = {
        "[Content_Types].xml": b"""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>""",
        "_rels/.rels": f'<Relationships xmlns="{NS_PKG_REL}"><Relationship Id="rId1" Type="{NS_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>'.encode(),
        "xl/workbook.xml": f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL}"><sheets><sheet name="Papers" sheetId="1" r:id="rId1"/></sheets></workbook>'.encode(),
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{NS_PKG_REL}"><Relationship Id="rId1" Type="{NS_REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'.encode(),
    }
    sheet = ET.Element("worksheet", xmlns=NS_MAIN, **{"xmlns:r": NS_REL})
    view = ET.SubElement(ET.SubElement(sheet, "sheetViews"), "sheetView", workbookViewId="0")
    ET.SubElement(view, "pane", ySplit="1", topLeftCell="A2", activePane="bottomLeft", state="frozen")
    widths = ET.SubElement(sheet, "cols")
    for i, width in enumerate([72, 40, 36, 60, 55], 1):
        ET.SubElement(widths, "col", min=str(i), max=str(i), width=str(width), customWidth="1")
    data = ET.SubElement(sheet, "sheetData")
    ET.SubElement(sheet, "autoFilter", ref=f"A1:E{len(papers) + 1}")
    links = ET.SubElement(sheet, "hyperlinks")
    rels = ET.Element("Relationships", xmlns=NS_PKG_REL)
    for i, paper in enumerate([{key: key for key in HEADERS}, *papers], 1):
        row = ET.SubElement(data, "row", r=str(i))
        for j, field in enumerate(HEADERS, 1):
            cell = ET.SubElement(row, "c", r=col_name(j) + str(i), t="inlineStr")
            ET.SubElement(ET.SubElement(cell, "is"), "t").text = clean(paper.get(field, ""))
        if i > 1:
            target = target_url(paper[LINK])
            if not target:
                raise ValueError(f"Invalid link on row {i}")
            ET.SubElement(links, "hyperlink", ref=f"D{i}", **{"r:id": f"rId{i}"})
            ET.SubElement(
                rels,
                "Relationship",
                Id=f"rId{i}",
                Type=NS_REL + "/hyperlink",
                Target=target,
                TargetMode="External",
            )
    files[SHEET] = ET.tostring(sheet, encoding="utf-8")
    files["xl/worksheets/_rels/sheet1.xml.rels"] = ET.tostring(rels, encoding="utf-8")
    save_package(path, files, len(papers))
