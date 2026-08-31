# -*- coding: utf-8 -*-
"""纯 Python 最小 .xls (OLE2/BIFF8) 读取器：返回 [(sheet_name, rows)]，rows 为二维列表。
仅覆盖常见导出文件所需记录（SST/LABELSST/LABEL/NUMBER/RK/MULRK/BOUNDSHEET）。"""
import struct


def is_xls(b):
    return b[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class _ChunkReader:
    """跨 CONTINUE 记录的字节读取器；跨记录切到字符串字符数组时读取 1 字节新 flags"""

    def __init__(self, chunks):
        self.chunks = chunks
        self.ci = 0
        self.pos = 0

    def _avail(self):
        return self.ci < len(self.chunks)

    def read(self, n, string_cont=False):
        out = bytearray()
        while n > 0 and self._avail():
            c = self.chunks[self.ci]
            take = min(n, len(c) - self.pos)
            out += c[self.pos:self.pos + take]
            self.pos += take
            n -= take
            if self.pos >= len(c):
                self.ci += 1
                self.pos = 0
                if string_cont and n > 0 and self._avail():
                    # 字符串字符数组被记录边界切断：下一个记录首字节是新 flags
                    self._pending_grbit = self.chunks[self.ci][0] if len(self.chunks[self.ci]) else 0
                    self.chunks[self.ci] = self.chunks[self.ci][1:]
        return bytes(out)

    def peek_grbit(self):
        return getattr(self, "_pending_grbit", None)

    def clear_grbit(self):
        self._pending_grbit = None


def _read_string(rd, cch=None, force_flags=None):
    """XLUnicodeString：uint16 cch + flags + 字符数据（SST 内联时 cch 由外部给出）"""
    if cch is None:
        cch = struct.unpack("<H", rd.read(2))[0]
    if force_flags is not None:
        flags = force_flags
    else:
        flags = rd.read(1)[0]
    crun = 0
    cbext = 0
    if flags & 0x08:
        crun = struct.unpack("<H", rd.read(2))[0]
    if flags & 0x04:
        cbext = struct.unpack("<I", rd.read(4))[0]
    high = bool(flags & 0x01)
    nb = cch * 2 if high else cch
    raw = rd.read(nb, string_cont=True)
    # 跨记录时编码可能切换：简化处理（本读取器面向简单导出表）
    if high:
        s = raw.decode("utf-16-le", "ignore")
    else:
        s = raw.decode("latin-1", "ignore")
    if crun:
        rd.read(crun * 4)
    if cbext:
        rd.read(cbext)
    return s


def _parse_sst(chunks):
    rd = _ChunkReader(chunks)
    total, unique = struct.unpack("<II", rd.read(8))
    strings = []
    for _ in range(unique):
        cch = struct.unpack("<H", rd.read(2))[0]
        strings.append(_read_string(rd, cch=cch))
    return strings


def _rk_val(v):
    if v & 2:
        val = float(v >> 2)
    else:
        val = struct.unpack("<d", struct.pack("<II", 0, v & 0xFFFFFFFC))[0]
    if v & 1:
        val /= 100.0
    return val


def read_xls_sheets(b):
    """返回 [(sheet_name, rows)]"""
    assert is_xls(b)
    ssz = 1 << struct.unpack_from("<H", b, 30)[0]
    mssz = 1 << struct.unpack_from("<H", b, 32)[0]
    n_fat = struct.unpack_from("<I", b, 44)[0]
    dir_start = struct.unpack_from("<i", b, 48)[0]
    minifat_start = struct.unpack_from("<i", b, 60)[0]
    n_minifat = struct.unpack_from("<I", b, 64)[0]
    difat = list(struct.unpack_from("<109i", b, 76))
    fat = []
    for s in difat:
        if 0 <= s:
            off = (s + 1) * ssz
            fat += list(struct.unpack_from("<%di" % (ssz // 4), b, off))

    def chain(start, fat_table):
        secs, s, guard = [], start, 0
        while 0 <= s < len(fat_table) and guard < 1000000:
            secs.append(s)
            s = fat_table[s]
            guard += 1
        return secs

    def read_big(start, size):
        out = bytearray()
        for s in chain(start, fat):
            out += b[(s + 1) * ssz:(s + 2) * ssz]
        return bytes(out[:size])

    # 目录
    direntries = []
    dirdata = read_big(dir_start, 1 << 24)
    for i in range(0, len(dirdata), 128):
        e = dirdata[i:i + 128]
        namelen = struct.unpack_from("<H", e, 64)[0]
        if namelen == 0:
            continue
        name = e[:namelen].decode("utf-16-le", "ignore").rstrip("\x00")
        etype = e[66]
        start = struct.unpack_from("<i", e, 116)[0]
        size = struct.unpack_from("<I", e, 120)[0]
        direntries.append({"name": name, "type": etype, "start": start, "size": size})
    root = next((d for d in direntries if d["type"] == 5), None)
    ministream = read_big(root["start"], root["size"]) if root else b""
    mfat = []
    s = minifat_start
    while 0 <= s and len(mfat) < n_minifat + 1:
        off = (s + 1) * ssz
        mfat += list(struct.unpack_from("<%di" % (ssz // 4), b, off))
        s = fat[s] if s < len(fat) else -1

    def read_stream(entry):
        if entry["size"] < 4096:
            out = bytearray()
            s = entry["start"]
            while 0 <= s < len(mfat):
                out += ministream[s * mssz:(s + 1) * mssz]
                s = mfat[s]
            return bytes(out[:entry["size"]])
        return read_big(entry["start"], entry["size"])

    results = []
    for d in direntries:
        if d["type"] != 2 or d["name"] not in ("Workbook", "Book"):
            continue
        wb = read_stream(d)
        results = _parse_biff(wb)
    return results


def _parse_biff(wb):
    recs = []
    i, n = 0, len(wb)
    while i + 4 <= n:
        rid, rlen = struct.unpack_from("<HH", wb, i)
        recs.append((rid, wb[i + 4:i + 4 + rlen]))
        i += 4 + rlen

    sheet_names = []
    for rid, data in recs:
        if rid == 0x0085:  # BOUNDSHEET
            cch = data[6]
            flags = data[7]
            if flags & 1:
                sheet_names.append(data[8:8 + cch * 2].decode("utf-16-le", "ignore"))
            else:
                sheet_names.append(data[8:8 + cch].decode("latin-1", "ignore"))

    sheets = []
    cur_rows = None
    sst = []
    si = 0
    idx = 0
    while idx < len(recs):
        rid, data = recs[idx]
        if rid == 0x0809:
            if cur_rows is not None:
                pass
        if rid == 0x00FC:  # SST（合并后续 CONTINUE）
            chunks = [data]
            j = idx + 1
            while j < len(recs) and recs[j][0] == 0x003C:
                chunks.append(recs[j][1])
                j += 1
            sst = _parse_sst(chunks)
            idx = j
            continue
        if rid == 0x0809 and len(sheets) <= si and (len(data) >= 4) and struct.unpack_from("<H", data, 2)[0] == 0x10:
            cur_rows = {}
            name = sheet_names[si] if si < len(sheet_names) else ("Sheet%d" % (si + 1))
            sheets.append((name, cur_rows))
            si += 1
        elif rid == 0x00FD:  # LABELSST
            row, col, _xf, isst = struct.unpack("<HHHI", data)
            if cur_rows is not None and isst < len(sst):
                cur_rows.setdefault(row, {})[col] = sst[isst]
        elif rid == 0x0208:  # LABEL
            row, col = struct.unpack_from("<HH", data, 0)
            cch = struct.unpack_from("<H", data, 6)[0]
            flags = data[8]
            raw = data[9:]
            s = raw.decode("utf-16-le", "ignore") if flags & 1 else raw.decode("latin-1", "ignore")
            if cur_rows is not None:
                cur_rows.setdefault(row, {})[col] = s[:cch]
        elif rid == 0x0203:  # NUMBER
            row, col = struct.unpack_from("<HH", data, 0)
            val = struct.unpack_from("<d", data, 6)[0]
            if cur_rows is not None:
                cur_rows.setdefault(row, {})[col] = val
        elif rid == 0x027E:  # RK
            row, col = struct.unpack_from("<HH", data, 0)
            val = _rk_val(struct.unpack_from("<i", data, 6)[0])
            if cur_rows is not None:
                cur_rows.setdefault(row, {})[col] = val
        elif rid == 0x00BD:  # MULRK
            row, col_first = struct.unpack_from("<HH", data, 0)
            col_last = struct.unpack_from("<H", data, -2)[0]
            off = 4
            for c in range(col_first, col_last + 1):
                val = _rk_val(struct.unpack_from("<i", data, off + 2)[0])
                off += 6
                if cur_rows is not None:
                    cur_rows.setdefault(row, {})[c] = val
        idx += 1

    out = []
    for name, rows in sheets:
        if not rows:
            continue
        maxr = max(rows.keys())
        maxc = max(max(cols.keys()) for cols in rows.values()) if rows else 0
        grid = []
        for r in range(maxr + 1):
            line = []
            for c in range(maxc + 1):
                line.append(rows.get(r, {}).get(c, ""))
            grid.append(line)
        out.append((name, grid))
    return out
