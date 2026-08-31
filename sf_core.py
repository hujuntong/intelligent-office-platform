# -*- coding: utf-8 -*-
"""顺丰寄件审核汇总核心（零第三方依赖）

输入：
  bill_bytes       顺丰官网导出账单 xlsx（每月一个文件，可含多段费用）
  approval_bytes   企业微信导出「顺丰寄（收）件申请」审批明细 xlsx

规则（与差旅审核一致的思路）：
  1. 账单费用全量进入汇总，审批状态只作为审核标记（保证与顺丰账单总额可对账）
  2. 账单支持多段结构：快递运单费用 / 城配费用明细 / 同城服务费用，
     每段用自己的合计行做自我校验，对不上会写入 anomalies
  3. 部门归属：优先按匹配到的审批"申请人部门"首段归口（代寄件归实际申请人），
     否则按账单"经手人"在审批表中的部门，均无则记"其他"
  4. 两级审批匹配：
     a) 本人匹配：经手人==申请人，日期差<=5天，寄付需"发件"审批，
        到付可为"收件"或"发件"审批
     b) 对方匹配（代寄场景，如快递对接人代寄）：对方名称吻合且日期差<=7天
  5. 未匹配到已通过审批的运单标记为"未审批"，单独列出但金额仍计入总额
"""
import io
import json
import os
import re
import zipfile
from datetime import datetime

import xlsx_reader

# 部门主列表（与《2026年现场部门拆分表》一致）
DEPT_MASTER = ["高管", "综合管理部", "技术研发中心", "质量部", "市场运营部",
               "财务部", "叶片事业部", "物资采购部", "内审部", "保密办",
               "标准件事业部", "结构件事业部", "机匣事业部", "成都办事处",
               "热表事业部"]

DATE_WINDOW_DAYS = 5
DATE_WINDOW_DAYS_TARGET = 7

# 账单"对方公司名称"含 config.json 中配置的本公司关键词时，说明是寄给本公司的到付件
_OUR_COMPANY_KEYWORDS_CACHE = None


def _our_company_keywords():
    global _OUR_COMPANY_KEYWORDS_CACHE
    if _OUR_COMPANY_KEYWORDS_CACHE is None:
        kws = []
        try:
            cfg_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
            with open(cfg_path, encoding="utf-8") as f:
                cfg = json.load(f)
            raw = cfg.get("our_company_keywords")
            if isinstance(raw, list):
                kws = [str(k).strip() for k in raw if str(k).strip()]
        except (OSError, ValueError):
            pass
        _OUR_COMPANY_KEYWORDS_CACHE = kws
    return _OUR_COMPANY_KEYWORDS_CACHE


def parse_float(s):
    if s is None:
        return 0.0
    t = str(s).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "")
    if t in ("", "nan", "None", "-", "--"):
        return 0.0
    try:
        return float(t)
    except ValueError:
        m = re.search(r"-?\d+(?:\.\d+)?", t)
        return float(m.group()) if m else 0.0


def clean_dept_seg(seg):
    """把申请人部门首段映射到 15 个部门主列表。"""
    if not seg:
        return "其他"
    d = str(seg).strip()
    if d in DEPT_MASTER:
        return d
    if "质量" in d:
        return "质量部"
    if "市场" in d or "运营" in d:
        return "市场运营部"
    if "综合" in d or "行政" in d or "人力" in d:
        return "综合管理部"
    if "采购" in d or "物资" in d:
        return "物资采购部"
    if "成都" in d:
        return "成都办事处"
    if "标准件" in d:
        return "标准件事业部"
    if "叶片" in d:
        return "叶片事业部"
    if "机匣" in d:
        return "机匣事业部"
    if "结构件" in d:
        return "结构件事业部"
    if "热表" in d:
        return "热表事业部"
    if "研发" in d or "技术" in d:
        return "技术研发中心"
    if "财务" in d:
        return "财务部"
    if "保密" in d:
        return "保密办"
    if "内审" in d or "审计" in d:
        return "内审部"
    return "其他"


def parse_iso_date(s):
    """支持 2026-08-12 / 2026/8/12 / 2026年8月12日 -> datetime 或 None"""
    if not s:
        return None
    t = str(s).strip()
    m = re.search(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", t)
    if not m:
        return None
    try:
        return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def norm_name(s):
    t = re.sub(r"[\s（）()【】\[\]·、,，.。]", "", str(s or ""))
    return t.lower()


def _target_tokens(s):
    parts = re.split(r"[、,，;；/\s]+", str(s or ""))
    return [norm_name(p) for p in parts if len(norm_name(p)) >= 2]


def _target_match(a_target, b_target):
    for a in _target_tokens(a_target):
        for b in _target_tokens(b_target):
            if a in b or b in a:
                return True
    return False


def _is_our_company(s):
    t = str(s or "")
    return any(k in t for k in _our_company_keywords())


# ============================================================
# 审批表解析
# ============================================================
def parse_approval(approval_bytes):
    """返回 (records, person_dept)"""
    sheets = xlsx_reader.read_xlsx_sheets(approval_bytes)
    if not sheets:
        raise ValueError("审批文件为空或不是有效的 xlsx")
    name, rows = sheets[0]
    header_idx = None
    for i, r in enumerate(rows[:10]):
        joined = [str(c).strip() for c in r]
        if "申请人" in joined and "日期" in joined:
            header_idx = i
            break
    if header_idx is None:
        raise ValueError("审批表中未找到表头（需包含 申请人/日期 列）")
    header = [str(c).strip() for c in rows[header_idx]]

    def col(*names):
        for n in names:
            for i, h in enumerate(header):
                if h == n or n in h:
                    return i
        return None

    c_appr = col("审批编号")
    c_person = col("申请人")
    c_dept = col("申请人部门")
    c_date = col("日期")
    c_type = col("类型")
    c_target = col("对方名称")
    c_pay = col("付款方式")
    c_status = col("当前审批状态")

    records = []
    person_dept_count = {}
    for r in rows[header_idx + 1:]:
        if not any(str(c).strip() for c in r):
            continue

        def g(idx):
            if idx is None or idx >= len(r):
                return ""
            return str(r[idx]).strip()

        person = g(c_person)
        if not person:
            continue
        dept_path = g(c_dept)
        seg = dept_path.split("/")[0].strip() if dept_path else ""
        dept = clean_dept_seg(seg)
        d = parse_iso_date(g(c_date))
        rec = {
            "approval_no": g(c_appr),
            "person": person,
            "dept_path": dept_path,
            "dept": dept,
            "date": d,
            "type": g(c_type),
            "target": g(c_target),
            "pay": g(c_pay),
            "status": g(c_status),
        }
        records.append(rec)
        if dept and dept != "其他":
            person_dept_count.setdefault(person, {})
            person_dept_count[person][dept] = person_dept_count[person].get(dept, 0) + 1
    person_dept = {}
    for p, dm in person_dept_count.items():
        person_dept[p] = max(dm.items(), key=lambda kv: kv[1])[0]
    return records, person_dept


# ============================================================
# 账单解析（多段通用）
# ============================================================
def _find_detail_sheet(sheets):
    for name, rows in sheets:
        if "明细" in name:
            return name, rows
    for name, rows in sheets:
        for r in rows[:10]:
            if any("运单号" in str(c) for c in r):
                return name, rows
    raise ValueError("账单中未找到『账单明细』工作表")


def _find_bill_month(sheets, fallback_name=""):
    for name, rows in sheets:
        if "总览" in name or "月结" in name:
            for r in rows:
                for i, c in enumerate(r):
                    if "账单周期" in str(c):
                        for cc in r[i + 1:i + 3]:
                            m = re.search(r"(\d{4})(\d{2})\d{2}", str(cc))
                            if m:
                                return "%s-%s" % (m.group(1), m.group(2))
    m = re.search(r"(\d{4})(\d{2})", fallback_name)
    if m:
        return "%s-%s" % (m.group(1), m.group(2))
    return ""


def _col_index(header, *names):
    for n in names:
        nn = n.replace(" ", "")
        for i, h in enumerate(header):
            if h.replace(" ", "") == nn:
                return i
    for n in names:
        nn = n.replace(" ", "")
        for i, h in enumerate(header):
            if nn in h.replace(" ", ""):
                return i
    return None


def _section_service(title):
    if "同城" in title:
        return "同城急送"
    if "城配" in title:
        return "城配"
    return "运费"


def parse_bill(bill_bytes, file_name=""):
    """返回 (month, items)。自动解析账单明细中的所有费用段，并用各段
    合计行做自我校验（不一致时抛 ValueError）。"""
    sheets = xlsx_reader.read_xlsx_sheets(bill_bytes)
    if not sheets:
        raise ValueError("账单文件为空或不是有效的 xlsx")
    month = _find_bill_month(sheets, file_name)
    year = month[:4] if month else ""
    sheet_name, rows = _find_detail_sheet(sheets)

    # 找出所有表头行（含 序号 + 某种运单列 + 应付金额）
    headers = []
    for i, r in enumerate(rows[:600]):
        joined = [str(c).strip() for c in r]
        if "序号" in joined and any("运单号" in c for c in joined) \
                and any("应付金额" in c for c in joined):
            title = ""
            if i > 0 and rows[i - 1]:
                title = str(rows[i - 1][0]).strip()
            headers.append((i, title, joined))
    if not headers:
        raise ValueError("账单明细中未找到费用表头（需包含 序号/运单号/应付金额 列）")

    items = []
    checks = []
    for hi, (hidx, title, header) in enumerate(headers):
        end = len(rows) if hi + 1 == len(headers) else headers[hi + 1][0] - 1
        c_date = _col_index(header, "日期", "下单时间")
        c_no = _col_index(header, "运单号码", "运单号")
        c_from = _col_index(header, "寄件地区", "寄件城市")
        c_to = _col_index(header, "到件地区", "收件城市")
        c_target = _col_index(header, "对方公司名称", "收件人姓名", "收件人")
        c_weight = _col_index(header, "计费重量", "重量(kg)", "重量（kg）")
        c_prod = _col_index(header, "产品类型")
        c_pay = _col_index(header, "付款方式")
        c_fee = _col_index(header, "费用(元)", "费用（元）", "费用")
        c_disc = _col_index(header, "折扣/促销", "折扣")
        c_due = _col_index(header, "应付金额")
        c_person = _col_index(header, "经手人", "寄件人姓名")
        c_svc = _col_index(header, "服务")
        c_city = _col_index(header, "订单城市")

        section_service = _section_service(title)
        section_items = []
        total_row_vals = None
        for r in rows[hidx + 1:end]:
            def g(idx):
                if idx is None or idx >= len(r):
                    return ""
                return str(r[idx]).strip()

            first = g(0)
            if "合" in first and "计" in first:
                total_row_vals = r
                break
            waybill = g(c_no)
            if not waybill:
                continue
            raw_date = g(c_date)
            iso = raw_date if re.match(r"\d{4}-\d{2}-\d{2}", raw_date) else ""
            if not iso:
                m = re.match(r"(\d{1,2})-(\d{1,2})", raw_date)
                if m and year:
                    iso = "%s-%02d-%02d" % (year, int(m.group(1)), int(m.group(2)))
            pay_raw = g(c_pay)
            pay = "到付" if "到付" in pay_raw and "寄付" not in pay_raw else "寄付"
            svc = g(c_svc) or section_service
            from_area = g(c_from) or g(c_city)
            to_area = g(c_to) or g(c_city)
            item = {
                "date": iso,
                "waybill_no": waybill,
                "from_area": from_area,
                "to_area": to_area,
                "target": g(c_target),
                "weight": parse_float(g(c_weight)),
                "product": g(c_prod),
                "pay": pay,
                "fee": parse_float(g(c_fee)),
                "discount": parse_float(g(c_disc)),
                "payable": parse_float(g(c_due)),
                "person": g(c_person),
                "service": svc,
                "section": title or "快递运单费用",
            }
            section_items.append(item)
        # 合计行自我校验：取合计行最后一个正数作为文件侧应付合计
        if total_row_vals is not None:
            nums = [parse_float(x) for x in total_row_vals]
            nums = [x for x in nums if x > 0]
            file_due = nums[-1] if nums else 0.0
            parsed_due = round(sum(it["payable"] for it in section_items), 2)
            checks.append((title or "快递运单费用", file_due, parsed_due))
        items.extend(section_items)

    for sec, file_due, parsed_due in checks:
        if abs(file_due - parsed_due) > 0.02:
            raise ValueError("账单段『%s』合计对不上：文件合计 %.2f，解析 %.2f" % (
                sec, file_due, parsed_due))
    return month, items


def _service_bucket(svc):
    if "同城" in svc or "城配" in svc:
        return "samecity"
    if "运费" in svc:
        return "freight"
    if "保价" in svc or "保险" in svc:
        return "insurance"
    if "包装" in svc:
        return "packing"
    return "other_fee"


# ============================================================
# 审核主流程
# ============================================================
def _type_ok(waybill, a):
    if waybill["pay"] == "寄付":
        return a["type"] == "发件"
    return a["type"] in ("收件", "发件")


def match_approval(waybill, approvals_by_person, all_approved):
    """两级匹配，返回 (status, matched_record_or_None, match_type)

    1) 本人匹配：经手人==申请人 且日期差<=5天
    2) 对方匹配：代寄场景，对方名称吻合 且日期差<=7天（部门归实际申请人）
    """
    cands = approvals_by_person.get(waybill["person"], [])
    w_date = parse_iso_date(waybill["date"])
    best = None
    best_diff = None
    if w_date is not None:
        for a in cands:
            if a["date"] is None:
                continue
            diff = abs((a["date"] - w_date).days)
            if diff > DATE_WINDOW_DAYS:
                continue
            if not _type_ok(waybill, a):
                continue
            if best_diff is None or diff < best_diff:
                best, best_diff = a, diff
    if best and best["status"] == "已通过":
        return "已审批", best, "person"
    if w_date is not None and not _is_our_company(waybill["target"]):
        best2 = None
        best2_diff = None
        for a in all_approved:
            if a["date"] is None:
                continue
            diff = abs((a["date"] - w_date).days)
            if diff > DATE_WINDOW_DAYS_TARGET:
                continue
            if not _type_ok(waybill, a):
                continue
            if not _target_match(a["target"], waybill["target"]):
                continue
            if best2_diff is None or diff < best2_diff:
                best2, best2_diff = a, diff
        if best2:
            return "已审批", best2, "proxy"
    if best and best["status"] == "审批中":
        return "审批中", best, "person"
    pending = [a for a in cands if a["status"] == "审批中"]
    if pending:
        return "审批中", pending[0], "person"
    return "未审批", best, "person"


def audit_month(bill_bytes, approval_records, person_dept, file_name="", month_hint=""):
    """对单个账单文件做审核，返回月份汇总 dict"""
    month, items = parse_bill(bill_bytes, file_name)
    if not month:
        month = month_hint
    if not re.fullmatch(r"\d{4}-\d{2}", month or ""):
        raise ValueError("无法识别账单月份，请手动指定月份（文件名：%s）" % file_name)

    approvals_by_person = {}
    for a in approval_records:
        approvals_by_person.setdefault(a["person"], []).append(a)
    all_approved = [a for a in approval_records if a["status"] == "已通过"]

    waybills = {}
    order = []
    for it in items:
        w = waybills.get(it["waybill_no"])
        if w is None:
            w = {
                "waybill_no": it["waybill_no"],
                "date": it["date"],
                "person": it["person"],
                "target": it["target"],
                "pay": it["pay"],
                "from_area": it["from_area"],
                "to_area": it["to_area"],
                "fee": 0.0, "discount": 0.0, "payable": 0.0,
                "freight": 0.0, "packing": 0.0, "insurance": 0.0, "samecity": 0.0,
                "other_fee": 0.0, "lines": 0,
            }
            waybills[it["waybill_no"]] = w
            order.append(it["waybill_no"])
        w["fee"] += it["fee"]
        w["discount"] += it["discount"]
        w["payable"] += it["payable"]
        w[_service_bucket(it["service"])] += it["payable"]
        w["lines"] += 1
        if it["person"]:
            w["person"] = it["person"]
        if it["date"] and not w["date"]:
            w["date"] = it["date"]
        if it["pay"]:
            w["pay"] = it["pay"]

    by_dept = {}
    unapproved_list = []
    approved_cnt = 0
    unapproved_cnt = 0
    pending_cnt = 0
    unapproved_amount = 0.0
    anomalies = []

    for no in order:
        w = waybills[no]
        status, matched, match_type = match_approval(w, approvals_by_person, all_approved)
        if matched is not None and matched["dept"] and matched["dept"] != "其他":
            dept = matched["dept"]
        else:
            dept = person_dept.get(w["person"], "")
            if not dept:
                recs = approvals_by_person.get(w["person"], [])
                dept = recs[0]["dept"] if recs else "其他"
        w["dept"] = dept
        w["status"] = status
        w["match_type"] = match_type
        if status == "已审批":
            approved_cnt += 1
        elif status == "审批中":
            pending_cnt += 1
        else:
            unapproved_cnt += 1
            unapproved_amount += w["payable"]
            unapproved_list.append({
                "waybill_no": w["waybill_no"],
                "date": w["date"],
                "person": w["person"],
                "dept": dept,
                "target": w["target"],
                "pay": w["pay"],
                "amount": round(w["payable"], 2),
            })
        d = by_dept.setdefault(dept, {
            "amount": 0.0, "freight": 0.0, "packing": 0.0, "insurance": 0.0,
            "samecity": 0.0, "other_fee": 0.0, "count": 0, "unapproved_amount": 0.0,
        })
        d["amount"] += w["payable"]
        d["freight"] += w["freight"]
        d["packing"] += w["packing"]
        d["insurance"] += w["insurance"]
        d["samecity"] += w["samecity"]
        d["other_fee"] += w["other_fee"]
        d["count"] += 1
        if status != "已审批":
            d["unapproved_amount"] += w["payable"]

    unknown_persons = sorted({w["person"] for w in waybills.values()
                              if w["person"] and w["status"] != "已审批"
                              and w["person"] not in person_dept
                              and not any(a["person"] == w["person"] for a in approval_records)})
    if unknown_persons:
        anomalies.append("以下经手人未出现在审批表中（多为快递代寄人员），其未匹配运单已列入未审批：%s"
                         % "、".join(unknown_persons))

    total_payable = sum(w["payable"] for w in waybills.values())
    total_fee = sum(w["fee"] for w in waybills.values())
    total_discount = sum(w["discount"] for w in waybills.values())

    by_dept_rounded = {}
    for k in DEPT_MASTER + ["其他"]:
        if k in by_dept:
            v = by_dept[k]
            by_dept_rounded[k] = {kk: (round(vv, 2) if isinstance(vv, float) else vv)
                                  for kk, vv in v.items()}
    summary = "%s 顺丰寄件共 %d 单，应付合计 %.2f 元；已审批 %d 单，未审批 %d 单（%.2f 元）" % (
        month, len(order), total_payable, approved_cnt, unapproved_cnt, unapproved_amount)

    return {
        "month": month,
        "total_fee": round(total_fee, 2),
        "total_discount": round(total_discount, 2),
        "total_payable": round(total_payable, 2),
        "waybill_count": len(order),
        "approved_count": approved_cnt,
        "pending_count": pending_cnt,
        "unapproved_count": unapproved_cnt,
        "unapproved_amount": round(unapproved_amount, 2),
        "by_dept": by_dept_rounded,
        "unapproved_waybills": unapproved_list,
        "anomalies": anomalies,
        "audit_summary": summary,
    }


# ============================================================
# 零依赖 xlsx 写出（汇总导出用）
# ============================================================
def _xml_escape(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def _col_letter(n):
    s = ""
    n += 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def _sheet_xml(rows, merges=None):
    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>']
    for ri, row in enumerate(rows, start=1):
        parts.append('<row r="%d">' % ri)
        for ci, val in enumerate(row):
            ref = "%s%d" % (_col_letter(ci), ri)
            if isinstance(val, (int, float)):
                parts.append('<c r="%s"><v>%s</v></c>' % (ref, repr(val) if isinstance(val, float) else str(val)))
            else:
                parts.append('<c r="%s" t="inlineStr"><is><t>%s</t></is></c>' % (ref, _xml_escape(val)))
        parts.append('</row>')
    parts.append('</sheetData>')
    if merges:
        parts.append('<mergeCells count="%d">%s</mergeCells>' % (
            len(merges), "".join('<mergeCell ref="%s"/>' % m for m in merges)))
    parts.append('</worksheet>')
    return "".join(parts)


def _nz(v):
    """0 显示为空白（与携程拆分表一致），非0保留两位小数"""
    v = round(v, 2)
    return v if v else ""


def build_summary_xlsx(month_records):
    """生成仿《部门拆分表》版式的 xlsx：大标题 + 序号 + 15部门全列 +
    空单元格 + 公司小计/其他/总合计行。
    Sheet1 汇总（部门×月份），其后每月一个 sheet（费用构成）。"""
    months = [r["month"] for r in month_records]

    def dept_amount(rec, dept):
        return (rec["by_dept"].get(dept) or {}).get("amount", 0.0)

    # ---------- Sheet1：部门×月份 汇总 ----------
    last_col = _col_letter(2 + len(months))
    title = "顺丰寄件费用拆分表（%s~%s）" % (
        months[0].replace("-", "."), months[-1].replace("-", "."))
    rows = [[title], [],
            ["序号", "部门"] + [m.replace("-", ".") for m in months] + ["合计"]]
    month_sums = {m: 0.0 for m in months}
    all_sum = 0.0
    for idx, dept in enumerate(DEPT_MASTER, 1):
        row = [idx, dept]
        row_total = 0.0
        for m in months:
            rec = next(r for r in month_records if r["month"] == m)
            v = dept_amount(rec, dept)
            row.append(_nz(v))
            row_total += v
            month_sums[m] += v
        row.append(round(row_total, 2) if row_total else "")
        all_sum += row_total
        rows.append(row)
    hf = [round(month_sums[m], 2) if month_sums[m] else "" for m in months]
    rows.append(["", "公司小计"] + hf + [round(all_sum, 2)])
    other = []
    other_total = 0.0
    for m in months:
        rec = next(r for r in month_records if r["month"] == m)
        v = dept_amount(rec, "其他")
        other.append(_nz(v))
        other_total += v
    rows.append(["", "其他"] + other + [round(other_total, 2) if other_total else ""])
    grand = [round(month_sums[m] + (next(r for r in month_records if r["month"] == m)
             ["by_dept"].get("其他", {}).get("amount", 0.0)), 2) for m in months]
    rows.append(["", "总合计"] + grand + [round(all_sum + other_total, 2)])
    sheets = [(_sheet_xml(rows, merges=["A1:%s1" % last_col]), "汇总拆分表")]

    # ---------- 每月 sheet：费用构成 ----------
    for rec in month_records:
        y, mo = rec["month"].split("-")
        title = "顺丰寄件费用拆分表（%s年%s月）" % (y, int(mo))
        rows = [[title], [],
                ["序号", "部门", "运费", "同城/城配", "包装费", "保价费", "其他费用",
                 "合计", "运单数", "未审批金额"]]
        sums = [0.0] * 7
        cnt_sum = 0
        for idx, dept in enumerate(DEPT_MASTER, 1):
            v = rec["by_dept"].get(dept)
            if not v:
                rows.append([idx, dept, "", "", "", "", "", "", "", ""])
                continue
            vals = [v["freight"], v["samecity"], v["packing"], v["insurance"],
                    v["other_fee"], v["amount"]]
            for k in range(6):
                sums[k] += vals[k]
            sums[6] += v["unapproved_amount"]
            cnt_sum += v["count"]
            rows.append([idx, dept, _nz(v["freight"]), _nz(v["samecity"]),
                         _nz(v["packing"]), _nz(v["insurance"]), _nz(v["other_fee"]),
                         round(v["amount"], 2), v["count"], _nz(v["unapproved_amount"])])
        ov = rec["by_dept"].get("其他", {})
        rows.append(["", "公司小计"] + [round(sums[k], 2) if sums[k] else "" for k in range(6)]
                    + [cnt_sum or "", round(sums[6], 2) if sums[6] else ""])
        rows.append(["", "其他"] + [_nz(ov.get(k, 0)) for k in
                    ("freight", "samecity", "packing", "insurance", "other_fee", "amount")]
                    + [ov.get("count", "") or "", _nz(ov.get("unapproved_amount", 0))])
        rows.append(["", "总合计"] + [_nz(sums[k] + ov.get(key, 0)) for k, key in
                    zip(range(6), ("freight", "samecity", "packing", "insurance",
                                   "other_fee", "amount"))]
                    + [(cnt_sum + ov.get("count", 0)) or "",
                       _nz(sums[6] + ov.get("unapproved_amount", 0))])
        sheets.append((_sheet_xml(rows, merges=["A1:J1"]), rec["month"]))

    ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          '<Default Extension="xml" ContentType="application/xml"/>',
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>']
    rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>',
            '</Relationships>']
    wb_rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    wb_sheets = []
    for i, (sx, name) in enumerate(sheets):
        ct.append('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % (i + 1))
        wb_rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i + 1, i + 1))
        wb_sheets.append('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (name, i + 1, i + 1))
    ct.append('</Types>')
    wb_rels.append('</Relationships>')
    workbook = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main'
                '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets>%s</sheets></workbook>' % "".join(wb_sheets))

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(ct))
        z.writestr("_rels/.rels", "".join(rels))
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))
        for i, (sx, name) in enumerate(sheets):
            z.writestr("xl/worksheets/sheet%d.xml" % (i + 1), sx)
    return buf.getvalue()
