# -*- coding: utf-8 -*-
"""接待物品领用：出库表解析、部门/货品汇总、Excel 导出"""
import io
from collections import OrderedDict

import xlsx_reader
import xls_reader


def _norm(s):
    return ("" if s is None else str(s)).replace(" ", "").strip()


def _num(v):
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return None


def _read_sheets(b):
    if xls_reader.is_xls(b):
        return xls_reader.read_xls_sheets(b)
    return xlsx_reader.read_xlsx_sheets(b)


def parse_reception(b, file_name=""):
    """解析接待物品出库表，返回 {"items": [...]}"""
    sheets = _read_sheets(b)
    if not sheets:
        raise ValueError("文件为空或不是有效的表格文件")
    items = []
    for name, rows in sheets:
        hr, m = None, None
        for i, r in enumerate(rows[:12]):
            cells = [_norm(v) for v in r]
            if "货品名称" in cells and "数量" in cells:
                m = {}
                for j, c in enumerate(cells):
                    if c and c not in m:
                        m[c] = j
                hr = i
                break
        if m is None:
            continue
        c_dept = m.get("领用部门")
        c_name = m.get("货品名称")
        c_spec = m.get("货品规格")
        c_unit = m.get("单位")
        c_price = m.get("单价")
        c_qty = m.get("数量")
        c_amt = m.get("金额")
        for r in rows[hr + 1:]:
            def g(idx):
                if idx is None or idx >= len(r):
                    return ""
                return _norm(r[idx])
            nm = g(c_name)
            dept = g(c_dept)
            if not nm or not dept or "汇总" in dept or "总计" in dept or "总计" in nm:
                continue
            qty = _num(r[c_qty]) if c_qty is not None and c_qty < len(r) else None
            if not qty:
                continue
            price = _num(r[c_price]) if c_price is not None and c_price < len(r) else None
            amount = _num(r[c_amt]) if c_amt is not None and c_amt < len(r) else None
            if amount is None and price is not None:
                amount = round(price * qty, 2)
            items.append({"dept": dept, "name": nm, "spec": g(c_spec), "unit": g(c_unit),
                          "price": price, "qty": qty, "amount": amount or 0})
    if not items:
        raise ValueError("未识别到接待物品领用数据，请确认表头包含 领用部门/货品名称/数量")
    return {"items": items}


def aggregate(months):
    labels = [m.get("label") or m["month"] for m in months]
    dept_map = OrderedDict()
    goods_map = OrderedDict()
    for m in months:
        lb = m.get("label") or m["month"]
        for it in m.get("items", []):
            d = dept_map.setdefault(it["dept"], {})
            key = (it["name"], it["spec"], it["unit"])
            row = d.setdefault(key, {"name": it["name"], "spec": it["spec"], "unit": it["unit"],
                                     "price": it.get("price"), "qty": 0, "amount": 0, "per": {}})
            row["qty"] += it["qty"]
            row["amount"] += it.get("amount") or 0
            row["per"][lb] = (row["per"].get(lb) or 0) + (it.get("amount") or 0)
            gk = (it["name"], it["spec"], it["unit"])
            g = goods_map.setdefault(gk, {"name": it["name"], "spec": it["spec"], "unit": it["unit"],
                                          "qty": 0, "amount": 0})
            g["qty"] += it["qty"]
            g["amount"] += it.get("amount") or 0
    dept_totals = []
    for dept, dd in dept_map.items():
        dept_totals.append({"dept": dept, "kinds": len(dd),
                            "qty": sum(r["qty"] for r in dd.values()),
                            "amount": round(sum(r["amount"] for r in dd.values()), 2)})
    dept_totals.sort(key=lambda x: -x["amount"])
    dept_detail = {}
    for dept, dd in dept_map.items():
        dept_detail[dept] = sorted(dd.values(), key=lambda r: -r["amount"])
    goods = sorted(goods_map.values(), key=lambda g: -g["amount"])
    total_amount = round(sum(g["amount"] for g in goods), 2)
    total_qty = sum(g["qty"] for g in goods)
    return {"labels": labels, "dept_totals": dept_totals, "dept_detail": dept_detail,
            "goods": goods, "total_amount": total_amount, "total_qty": total_qty}


def _fmt(v):
    if v is None:
        return ""
    return int(v) if v == int(v) else round(v, 2)


def build_xlsx(agg):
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
    ws.title = "部门汇总"
    ws["A1"] = "接待物品领用部门汇总（%s，按金额降序）" % "、".join(labels)
    ws["A1"].font = title_font
    ws.append([])
    ws.append(["排名", "部门", "领用种类", "领用数量", "金额合计"])
    for j in range(1, 6):
        c = ws.cell(row=3, column=j)
        c.fill, c.font, c.border = head_fill, head_font, border
    for i, d in enumerate(agg["dept_totals"], 1):
        ws.append([i, d["dept"], d["kinds"], _fmt(d["qty"]), _fmt(d["amount"])])
        for j in range(1, 6):
            ws.cell(row=ws.max_row, column=j).border = border
    ws.append(["", "总计", "", _fmt(agg["total_qty"]), _fmt(agg["total_amount"])])
    for j in range(1, 6):
        c = ws.cell(row=ws.max_row, column=j)
        c.border = border
        c.font = Font(bold=True)
    for j, w in enumerate([7, 20, 10, 10, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    top = agg["dept_totals"]
    ws_c = wb.create_sheet("部门金额柱状图")
    ws_c["A1"], ws_c["B1"] = "部门", "金额"
    for i, d in enumerate(top, 2):
        ws_c.cell(row=i, column=1, value=d["dept"])
        ws_c.cell(row=i, column=2, value=_fmt(d["amount"]))
    ch = BarChart()
    ch.type, ch.style = "col", 10
    ch.title = "各部门接待物品领用金额"
    ch.legend = None
    ch.add_data(Reference(ws_c, min_col=2, min_row=1, max_row=len(top) + 1), titles_from_data=True)
    ch.set_categories(Reference(ws_c, min_col=1, min_row=2, max_row=len(top) + 1))
    ch.width, ch.height = 26, 14
    ws_c.add_chart(ch, "D2")

    ws_g = wb.create_sheet("货品汇总")
    ws_g.append(["名称", "规格", "单位", "总数量", "金额合计"])
    for j in range(1, 6):
        c = ws_g.cell(row=1, column=j)
        c.fill, c.font, c.border = head_fill, head_font, border
    for g in agg["goods"]:
        ws_g.append([g["name"], g["spec"] or "/", g["unit"] or "/", _fmt(g["qty"]), _fmt(g["amount"])])
        for j in range(1, 6):
            ws_g.cell(row=ws_g.max_row, column=j).border = border
    for j, w in enumerate([22, 16, 7, 9, 12], 1):
        ws_g.column_dimensions[get_column_letter(j)].width = w

    ws_d = wb.create_sheet("各部门领用明细")
    headers = ["名称", "规格", "单位", "单价"] + labels + ["数量合计", "金额合计"]
    r = 1
    for d in agg["dept_totals"]:
        ws_d.cell(row=r, column=1, value="部门：%s（%d 种，金额 %s 元）" % (d["dept"], d["kinds"], _fmt(d["amount"])))
        ws_d.cell(row=r, column=1).font = Font(bold=True, size=12, color="1A3A5C")
        ws_d.cell(row=r, column=1).fill = sec_fill
        r += 1
        for j, h in enumerate(headers, 1):
            c = ws_d.cell(row=r, column=j, value=h)
            c.fill, c.font, c.border = head_fill, head_font, border
        r += 1
        for it in agg["dept_detail"][d["dept"]]:
            vals = [it["name"], it["spec"] or "/", it["unit"] or "/", _fmt(it["price"])]
            vals += [_fmt(it["per"].get(lb)) if it["per"].get(lb) else "" for lb in labels]
            vals += [_fmt(it["qty"]), _fmt(it["amount"])]
            for j, v in enumerate(vals, 1):
                ws_d.cell(row=r, column=j, value=v).border = border
            r += 1
        r += 1
    ws_d.column_dimensions["A"].width = 22
    ws_d.column_dimensions["B"].width = 16

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
