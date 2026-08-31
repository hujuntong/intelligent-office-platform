# -*- coding: utf-8 -*-
"""办公用品领用：申购汇总表解析、仓库/部门汇总、Excel 导出"""
import io
from collections import OrderedDict

import xlsx_reader
import xls_reader

# 8月表备注列特殊取值 -> 部门归属
REMAP = {
    "加急（三楼办公室已经无法正常打印）": "三楼办公室",
    "生产室和现场班组": "生产室",
    "用于数控程序作业指导书": "未注明部门",
    "质量部总计": "质量部",
    "未注明": "未注明部门",
}


def _norm(s):
    return ("" if s is None else str(s)).replace(" ", "").strip()


def _spec(s):
    s = _norm(s)
    return "" if s in ("/", "——", "-", "—", "无") else s


def _num(v):
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return None


def _header(rows):
    for i, r in enumerate(rows[:12]):
        cells = [_norm(v) for v in r]
        joined = set(cells)
        if ("名称" in joined or "办公用品名称" in joined) and \
           ("数量" in joined or "采购数量" in joined or "需求数量" in joined):
            m = {}
            for j, c in enumerate(cells):
                if c and c not in m:
                    m[c] = j
            return i, m
    return None, None


def _col(m, *names):
    for n in names:
        if n in m:
            return m[n]
    return None


def _cell(r, i):
    if i is None or i >= len(r):
        return ""
    return _norm(r[i])


def parse_workbook(b, file_name=""):
    """解析一个月度申购汇总表，返回 {stock, dept, not_bought}"""
    if xls_reader.is_xls(b):
        sheets = xls_reader.read_xls_sheets(b)
    else:
        sheets = xlsx_reader.read_xlsx_sheets(b)
    if not sheets:
        raise ValueError("文件为空或不是有效的表格文件")
    cands = []
    for name, rows in sheets:
        hr, m = _header(rows)
        if m is None:
            continue
        title = _norm(rows[0][0]) if rows and rows[0] else ""
        if "2024" in title or "2025" in title:
            continue
        if "采购数量" in m:
            kind = "buy"
        elif "部门" in m:
            kind = "dept"
        elif name in ("汇总表", "合并版本") or "采购" in name or "合并" in name:
            kind = "buy"
        elif "备注" in m and "数量" in m:
            kind = "dept_remark"
        else:
            continue
        cands.append({"name": name, "rows": rows, "hr": hr, "m": m, "kind": kind})
    buy = next((c for c in cands if c["kind"] == "buy"), None)
    dept = next((c for c in cands if c["kind"] == "dept" and c["name"] not in ("合并",)), None) \
        or next((c for c in cands if c["kind"] == "dept"), None) \
        or next((c for c in cands if c["kind"] == "dept_remark"), None)
    if buy is None and dept is None:
        raise ValueError("未识别到领用/采购工作表，请确认是办公用品申购汇总表")

    stock, not_bought = [], []
    if buy:
        m, rows, hr = buy["m"], buy["rows"], buy["hr"]
        c_name = _col(m, "办公用品名称", "名称")
        c_spec = _col(m, "规格")
        c_unit = _col(m, "单位")
        c_buy = _col(m, "采购数量")
        c_need = _col(m, "需求数量")
        c_qty = _col(m, "数量")
        c_flag = _col(m, "是否购买", "是否按需购买")
        for r in rows[hr + 1:]:
            name = _cell(r, c_name)
            if not name or name in ("总计", "合计"):
                continue
            spec = _spec(r[c_spec]) if c_spec is not None and c_spec < len(r) else ""
            unit = _cell(r, c_unit)
            if c_buy is not None:
                qty = _num(r[c_buy]) if c_buy < len(r) else None
                need = _num(r[c_need]) if (c_need is not None and c_need < len(r)) else None
            else:
                qty = _num(r[c_qty]) if (c_qty is not None and c_qty < len(r)) else None
                need = qty
            if qty and qty > 0:
                stock.append({"name": name, "spec": spec, "unit": unit, "qty": qty})
            elif need and need > 0:
                not_bought.append({"name": name, "spec": spec, "unit": unit, "qty": need,
                                   "flag": _cell(r, c_flag)})

    dept_rows = []
    if dept:
        m, rows, hr = dept["m"], dept["rows"], dept["hr"]
        c_name = _col(m, "办公用品名称", "名称")
        c_spec = _col(m, "规格")
        c_unit = _col(m, "单位")
        c_qty = _col(m, "数量")
        c_dept = _col(m, "部门")
        c_remark = _col(m, "备注")
        for r in rows[hr + 1:]:
            name = _cell(r, c_name)
            if not name or name in ("总计", "合计"):
                continue
            qty = _num(r[c_qty]) if (c_qty is not None and c_qty < len(r)) else None
            if not qty:
                continue
            spec = _spec(r[c_spec]) if c_spec is not None and c_spec < len(r) else ""
            unit = _cell(r, c_unit)
            if c_dept is not None and _cell(r, c_dept):
                d = _cell(r, c_dept)
            else:
                d = REMAP.get(_cell(r, c_remark), _cell(r, c_remark) or "未注明部门")
            dept_rows.append({"dept": d, "name": name, "spec": spec, "unit": unit, "qty": qty})

    return {"stock": stock, "dept": dept_rows, "not_bought": not_bought}


def aggregate(months):
    """months: 按月份排序的 rec 列表 -> 汇总结构"""
    labels = [m.get("label") or m["month"] for m in months]
    stock_map = OrderedDict()
    for m in months:
        lb = m.get("label") or m["month"]
        for it in m.get("stock", []):
            key = (it["name"], it["spec"], it["unit"])
            d = stock_map.setdefault(key, {})
            d[lb] = d.get(lb, 0) + it["qty"]
    stock_list = []
    for (name, spec, unit), per in stock_map.items():
        stock_list.append({"name": name, "spec": spec, "unit": unit,
                           "per": per, "total": sum(per.values())})
    stock_list.sort(key=lambda x: (-x["total"], x["name"]))

    dept_map = OrderedDict()
    for m in months:
        lb = m.get("label") or m["month"]
        for it in m.get("dept", []):
            dd = dept_map.setdefault(it["dept"], {})
            key = (it["name"], it["spec"], it["unit"])
            d = dd.setdefault(key, {})
            d[lb] = d.get(lb, 0) + it["qty"]
    dept_totals = []
    for dept, dd in dept_map.items():
        dept_totals.append({"dept": dept, "kinds": len(dd),
                            "total": sum(sum(p.values()) for p in dd.values())})
    dept_totals.sort(key=lambda x: -x["total"])
    dept_detail = {}
    for dept, dd in dept_map.items():
        items = []
        for (name, spec, unit), per in dd.items():
            items.append({"name": name, "spec": spec, "unit": unit,
                          "per": per, "total": sum(per.values())})
        items.sort(key=lambda x: (-x["total"], x["name"]))
        dept_detail[dept] = items

    not_bought = []
    for m in months:
        lb = m.get("label") or m["month"]
        for it in m.get("not_bought", []):
            nb = dict(it)
            nb["month"] = lb
            not_bought.append(nb)

    return {"labels": labels, "stock": stock_list, "dept_totals": dept_totals,
            "dept_detail": dept_detail, "not_bought": not_bought,
            "stock_total": sum(s["total"] for s in stock_list)}


def _fmt(v):
    return int(v) if v == int(v) else round(v, 2)


def build_xlsx(agg):
    """生成汇总 Excel，返回 bytes"""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, Reference
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="1A3A5C")
    head_font = Font(bold=True, color="FFFFFF", size=11)
    title_font = Font(bold=True, size=14, color="1A3A5C")
    sec_fill = PatternFill("solid", fgColor="DCE6F1")
    labels = agg["labels"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "仓库汇总"
    ws["A1"] = "办公用品仓库汇总（%s 累计采购入库，按数量降序）" % "、".join(labels)
    ws["A1"].font = title_font
    headers = ["序号", "名称", "规格", "单位"] + labels + ["总数量"]
    ws.append([])
    ws.append(headers)
    hr = ws.max_row
    for j in range(1, len(headers) + 1):
        c = ws.cell(row=hr, column=j)
        c.fill, c.font, c.border = head_fill, head_font, border
        c.alignment = Alignment(horizontal="center")
    for i, s in enumerate(agg["stock"], 1):
        ws.append([i, s["name"], s["spec"] or "/", s["unit"] or "/"] +
                  [_fmt(s["per"].get(lb)) if s["per"].get(lb) else "" for lb in labels] +
                  [_fmt(s["total"])])
        for j in range(1, len(headers) + 1):
            ws.cell(row=ws.max_row, column=j).border = border
    for j, w in enumerate([6, 24, 16, 7] + [8] * len(labels) + [9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    top = agg["stock"][:30]
    ws_c = wb.create_sheet("仓库柱状图(前30)")
    ws_c["A1"], ws_c["B1"], ws_c["C1"] = "名称", "规格", "总数量"
    for i, s in enumerate(top, 2):
        ws_c.cell(row=i, column=1, value=s["name"])
        ws_c.cell(row=i, column=2, value=s["spec"] or "/")
        ws_c.cell(row=i, column=3, value=_fmt(s["total"]))
    ch = BarChart()
    ch.type, ch.style = "bar", 10
    ch.title = "仓库物资数量前30"
    ch.legend = None
    ch.add_data(Reference(ws_c, min_col=3, min_row=1, max_row=len(top) + 1), titles_from_data=True)
    ch.set_categories(Reference(ws_c, min_col=1, min_row=2, max_row=len(top) + 1))
    ch.width, ch.height = 30, 42
    ws_c.add_chart(ch, "E2")

    if agg["not_bought"]:
        ws_nb = wb.create_sheet("申购未购")
        ws_nb.append(["月份", "名称", "规格", "单位", "需求数量", "标记"])
        for j in range(1, 7):
            c = ws_nb.cell(row=1, column=j)
            c.fill, c.font, c.border = head_fill, head_font, border
        for it in agg["not_bought"]:
            ws_nb.append([it["month"], it["name"], it["spec"] or "/", it["unit"] or "/",
                          _fmt(it["qty"]), it.get("flag", "")])

    ws_dt = wb.create_sheet("部门合计")
    ws_dt.append(["排名", "部门", "领用物品种类数", "领用总数量"])
    for j in range(1, 5):
        c = ws_dt.cell(row=1, column=j)
        c.fill, c.font, c.border = head_fill, head_font, border
    for i, d in enumerate(agg["dept_totals"], 1):
        ws_dt.append([i, d["dept"], d["kinds"], _fmt(d["total"])])

    ws_d = wb.create_sheet("各部门领用明细")
    headers2 = ["名称", "规格", "单位"] + labels + ["合计"]
    r = 1
    for d in agg["dept_totals"]:
        ws_d.cell(row=r, column=1, value="部门：%s（%d 种，共 %s 件）" % (d["dept"], d["kinds"], _fmt(d["total"])))
        ws_d.cell(row=r, column=1).font = Font(bold=True, size=12, color="1A3A5C")
        ws_d.cell(row=r, column=1).fill = sec_fill
        r += 1
        for j, h in enumerate(headers2, 1):
            c = ws_d.cell(row=r, column=j, value=h)
            c.fill, c.font, c.border = head_fill, head_font, border
        r += 1
        for it in agg["dept_detail"][d["dept"]]:
            for j, v in enumerate([it["name"], it["spec"] or "/", it["unit"] or "/"] +
                                  [_fmt(it["per"].get(lb)) if it["per"].get(lb) else "" for lb in labels] +
                                  [_fmt(it["total"])], 1):
                ws_d.cell(row=r, column=j, value=v).border = border
            r += 1
        r += 1
    ws_d.column_dimensions["A"].width = 26
    ws_d.column_dimensions["B"].width = 16

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
