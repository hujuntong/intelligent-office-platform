# -*- coding: utf-8 -*-
"""零依赖 xlsx 读取器：仅用标准库把 xlsx 转成 markdown 表格文本。
用法：xlsx_to_markdown(bytes_or_path) -> str（每个 sheet 一段 markdown 表格）
"""
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta

NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "rel": "http://schemas.openxmlformats.org/package/2006/relationships"}

EXCEL_EPOCH = datetime(1899, 12, 30)

_BUILTIN_DATE_FMTS = set(list(range(14, 23)) + list(range(27, 37)) + list(range(45, 48)) + list(range(50, 59)))


def _col_index(cell_ref):
    m = re.match(r"([A-Z]+)", cell_ref or "")
    if not m:
        return None
    idx = 0
    for ch in m.group(1):
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def _is_date_format(fmt_code):
    if not fmt_code:
        return False
    code = re.sub(r"\[[^\]]*\]", "", fmt_code)
    code = re.sub(r'"[^"]*"', "", code)
    code = re.sub(r"\\.", "", code)
    return bool(re.search(r"[ymdhs]", code)) and not re.search(r"[#0]", code)


def _load_date_formats(zf):
    date_ids = set(_BUILTIN_DATE_FMTS)
    try:
        root = ET.fromstring(zf.read("xl/styles.xml"))
    except KeyError:
        return {}, date_ids
    custom = {}
    for nf in root.findall(".//main:numFmts/main:numFmt", NS):
        fid = int(nf.get("numFmtId", "0"))
        custom[fid] = nf.get("formatCode", "")
        if _is_date_format(custom[fid]):
            date_ids.add(fid)
    cellxfs = []
    for xf in root.findall(".//main:cellXfs/main:xf", NS):
        cellxfs.append(int(xf.get("numFmtId", "0")))
    return cellxfs, date_ids


def _serial_to_text(serial):
    try:
        dt = EXCEL_EPOCH + timedelta(days=float(serial))
    except (ValueError, OverflowError):
        return str(serial)
    if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
        return dt.strftime("%Y-%m-%d")
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def _load_shared_strings(zf):
    strings = []
    try:
        root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    except KeyError:
        return strings
    for si in root.findall("main:si", NS):
        parts = []
        t = si.find("main:t", NS)
        if t is not None and t.text is not None:
            parts.append(t.text)
        else:
            for r in si.findall("main:r", NS):
                rt = r.find("main:t", NS)
                if rt is not None and rt.text is not None:
                    parts.append(rt.text)
        strings.append("".join(parts))
    return strings


def _sheet_targets(zf):
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_map = {}
    for rel in rels.findall("rel:Relationship", NS):
        rel_map[rel.get("Id")] = rel.get("Target")
    out = []
    for sh in wb.findall(".//main:sheets/main:sheet", NS):
        name = sh.get("name")
        rid = sh.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        target = rel_map.get(rid, "")
        if target.startswith("/"):
            target = target[1:]
        elif not target.startswith("xl/"):
            target = "xl/" + target
        out.append((name, target))
    return out


def read_xlsx_sheets(source, only_first=False):
    """返回 [(sheet_name, [[cell,...], ...]), ...]，cell 均为字符串。
    only_first=True 时只解析第一个工作表（大文件提速）。"""
    if isinstance(source, (str,)) or hasattr(source, "__fspath__"):
        zf = zipfile.ZipFile(source)
    else:
        import io
        zf = zipfile.ZipFile(io.BytesIO(source))
    with zf:
        shared = _load_shared_strings(zf)
        cellxfs, date_ids = _load_date_formats(zf)
        sheets = []
        for name, target in _sheet_targets(zf):
            try:
                root = ET.fromstring(zf.read(target))
            except KeyError:
                continue
            rows_out = []
            for row in root.findall(".//main:sheetData/main:row", NS):
                row_cells = {}
                max_idx = -1
                for c in row.findall("main:c", NS):
                    ref = c.get("r")
                    idx = _col_index(ref)
                    if idx is None:
                        idx = max_idx + 1
                    ctype = c.get("t", "")
                    v = c.find("main:v", NS)
                    text = ""
                    if ctype == "s":
                        if v is not None and v.text:
                            i = int(v.text)
                            text = shared[i] if i < len(shared) else ""
                    elif ctype == "inlineStr":
                        is_node = c.find("main:is", NS)
                        if is_node is not None:
                            text = "".join(t.text or "" for t in is_node.findall(".//main:t", NS))
                    elif ctype == "str":
                        text = v.text if v is not None and v.text else ""
                    elif ctype == "b":
                        text = "TRUE" if v is not None and v.text == "1" else "FALSE"
                    else:
                        if v is not None and v.text:
                            raw = v.text
                            style_idx = int(c.get("s", "0") or 0)
                            fmt_id = cellxfs[style_idx] if style_idx < len(cellxfs) else 0
                            if fmt_id in date_ids:
                                text = _serial_to_text(raw)
                            else:
                                f = float(raw)
                                text = str(int(f)) if f == int(f) else str(f)
                    row_cells[idx] = text.replace("\n", " ").replace("|", "/")
                    max_idx = max(max_idx, idx)
                if not row_cells:
                    rows_out.append([])
                    continue
                rows_out.append([row_cells.get(i, "") for i in range(max_idx + 1)])
            sheets.append((name, rows_out))
            if only_first:
                break
    return sheets


def xlsx_to_markdown(source):
    blocks = []
    for name, rows in read_xlsx_sheets(source):
        lines = ["===== %s =====" % name]
        for cells in rows:
            while cells and cells[-1] == "":
                cells.pop()
            if not cells:
                continue
            lines.append("| " + " | ".join(cells) + " |")
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks)
