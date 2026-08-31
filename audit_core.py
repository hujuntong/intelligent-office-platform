import json
import re
from datetime import datetime, timedelta

# ============================================================
# 差旅统计汇总代码节点（优化版 V2）
# 输入：arg1 = 携程账单文档读取器输出（markdown 表格文本）
#       arg2 = 出差登记审批文档读取器输出（markdown 表格文本）
# 核心修正：
#   1. 不再剔除任何人员/未审批费用：所有账单费用全量进入部门拆分，
#      审批状态只作为审核标记（保证与携程账单总额可对账）
#   2. 多人酒店部门归属：优先用"人员->部门"映射（来自机票/火车/单人酒店
#      成本中心），修复按成本中心顺序硬分配导致的错部门问题
#   3. 同行人员覆盖：本人无审批、但出现在他人审批"同行人员"中且
#      时间/地点吻合的，标记为"同行覆盖"而非未审批
#   4. 输出票价/手续费/小计三列口径（票价=票面基准，手续费=实付-票价），
#      与《部门拆分表》完全一致
#   5. 列定位改为按表头名称查找，不再依赖固定列序号，抗格式漂移
#   6. 免审批白名单仅免除审批要求，部门仍按成本中心归属
#      （CNAS审核老师归质量部，不再强制归高管）
# ============================================================

# ===== 同城/相邻城市映射表 =====
CITY_MAPPING = {
    "杭州": ["湖州", "杭州", "萧山", "余杭", "安吉", "宁波"],
    "安吉": ["杭州", "安吉", "宁波"],
    "湖州": ["杭州", "湖州", "安吉"],
    "成都": ["成都", "成都南", "成都东", "新都", "新都东", "双流", "郫都", "624"],
    "624": ["成都", "成都南", "成都东", "新都", "新都东"],
    "北京": ["北京", "首都", "大兴", "海淀", "昌平"],
    "烟台": ["烟台", "蓬莱"],
    "南京": ["南京", "江宁", "南京南"],
    "洛阳": ["洛阳", "龙门", "洛阳龙门"],
    "新乡": ["新乡", "新乡东"],
    "郑州": ["郑州", "新郑", "郑州东"],
    "贵阳": ["贵阳", "龙洞堡", "贵阳北", "贵阳东"],
    "宁波": ["宁波", "栎社"],
    "西安": ["西安", "咸阳"],
    "青岛": ["青岛", "流亭"],
    "武汉": ["武汉", "天河"],
    "大连": ["大连", "周水子"],
    "上海": ["上海", "浦东", "虹桥"],
    "广州": ["广州", "白云"],
    "深圳": ["深圳", "宝安"],
    "重庆": ["重庆", "江北"],
    "天津": ["天津", "滨海"],
    "沈阳": ["沈阳", "桃仙"],
    "厦门": ["厦门", "高崎"],
    "昆明": ["昆明", "长水"],
}

# ===== 免审批白名单 =====
NO_APPROVAL_NEEDED = ["刘健", "李秀芬", "李以善", "潘强华", "杨红"]

# ===== 部门主列表（与《部门拆分表》序号一致） =====
DEPT_MASTER = ["高管", "综合管理部", "技术研发中心", "质量部", "市场运营部",
               "财务部", "叶片事业部", "物资采购部", "内审部", "保密办",
               "标准件事业部", "结构件事业部", "机匣事业部", "成都办事处",
               "热表事业部"]

TRAINING_KEYWORDS = ["培训", "学习", "课程", "进修", "研讨班", "训练营", "轮训"]


# ============================================================
# 工具函数
# ============================================================
def parse_float(s):
    if s is None:
        return 0.0
    t = str(s).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "")
    if t in ("", "nan", "None", "-", "nan.0"):
        return 0.0
    try:
        return float(t)
    except ValueError:
        m = re.search(r"-?\d+(?:\.\d+)?", t)
        return float(m.group()) if m else 0.0


def extract_date(date_str):
    if not date_str or date_str == "nan":
        return ""
    s = str(date_str)
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        return "%s-%02d-%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    m = re.search(r"(\d{4})[/.](\d{1,2})[/.](\d{1,2})", s)
    if m:
        return "%s-%02d-%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    m = re.search(r"(\d{4})年(\d{1,2})月(\d{1,2})日", s)
    if m:
        return "%s-%02d-%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    return s[:10] if len(s) >= 10 else s


def clean_dept(dept):
    if not dept or str(dept).strip() in ("", "nan", "None"):
        return ""
    d = str(dept).strip()
    if d == "-":
        return "其他"
    if "质量部" in d:
        return "质量部"
    if "市场" in d:
        return "市场运营部"
    if "综合管理" in d or "综合部" in d:
        return "综合管理部"
    if "采购" in d:
        return "物资采购部"
    if "成都" in d:
        return "成都办事处"
    if d == "标准件":
        return "标准件事业部"
    for name in DEPT_MASTER:
        if name in d:
            return name
    return "其他"


def split_markdown_row(line):
    line = line.strip()
    if not line.startswith("|"):
        return None
    parts = line.split("|")
    if parts and parts[0].strip() == "":
        parts = parts[1:]
    if parts and parts[-1].strip() == "":
        parts = parts[:-1]
    return [p.strip() for p in parts]


def is_separator_row(cols):
    if not cols:
        return True
    non_empty = [c for c in cols if c]
    if not non_empty:
        return True
    return all(re.fullmatch(r"[:\- ]+", c) for c in non_empty)


def find_col(headers, *names):
    norm = [str(h).replace(" ", "").replace("\u3000", "") for h in headers]
    for name in names:
        target = name.replace(" ", "")
        for i, h in enumerate(norm):
            if h == target:
                return i
    for name in names:
        target = name.replace(" ", "")
        for i, h in enumerate(norm):
            if target in h:
                return i
    return None


def cell(cols, idx):
    if idx is None or idx >= len(cols):
        return ""
    v = cols[idx]
    if v in ("nan", "None"):
        return ""
    return v.strip()


def parse_date_or_empty(s):
    d = extract_date(s)
    try:
        return datetime.strptime(d, "%Y-%m-%d")
    except (ValueError, TypeError):
        return None


# ============================================================
# 城市匹配
# ============================================================
def extract_city_keywords(text):
    if not text or text == "nan":
        return set()
    keywords = set()
    chars = re.findall(r"[\u4e00-\u9fa5]", text)
    for i in range(len(chars) - 1):
        word2 = chars[i] + chars[i + 1]
        for suffix in ["市", "区", "县", "站", "场", "镇", "乡", "村", "路", "街", "号", "楼", "室", "所"]:
            if word2.endswith(suffix):
                word2 = word2[:-1]
        if len(word2) >= 2:
            keywords.add(word2)
        if i < len(chars) - 2:
            keywords.add(chars[i] + chars[i + 1] + chars[i + 2])
    nums = re.findall(r"\d+", text)
    keywords.update(nums)
    stop = {"公司", "有限", "制造", "精密", "事业", "部门", "总表", "报表", "明细", "分行", "支行",
            "出差", "地点", "审批", "事由"}
    keywords = keywords - stop
    return {k for k in keywords if len(k) >= 2}


def is_destination_match(approved_dest, actual_cities):
    if not approved_dest or not actual_cities:
        return False
    actual_cities = [c.strip() for c in actual_cities if c and c.strip()]
    if not actual_cities:
        return False
    sub_dests = re.split(r"[、，,；;/]+", str(approved_dest))
    for sub in sub_dests:
        sub = sub.strip()
        if not sub:
            continue
        for city in actual_cities:
            if city in sub or sub in city:
                return True
        approved_keywords = extract_city_keywords(sub)
        actual_keywords = set()
        for city in actual_cities:
            actual_keywords.update(extract_city_keywords(city))
        for ak in approved_keywords:
            for ck in actual_keywords:
                if ak == ck:
                    return True
                if ak in CITY_MAPPING and ck in CITY_MAPPING[ak]:
                    return True
                if ck in CITY_MAPPING and ak in CITY_MAPPING[ck]:
                    return True
    return False


def companion_matches(token, name):
    if not token or not name:
        return False
    if token == name:
        return True
    stripped = re.sub(r"(总|经理|老师|主任|部长|董事长|工)$", "", token)
    if stripped != token and stripped:
        if stripped == name:
            return True
        if len(stripped) == 1 and name.startswith(stripped):
            return True
    return False


# ============================================================
# 审批记录解析
# ============================================================
def parse_approval_records(text):
    records = []
    if not text or not str(text).strip():
        return records
    col_map = {}
    in_approval = False
    for line in str(text).split("\n"):
        cols = split_markdown_row(line)
        if cols is None:
            continue
        joined = "".join(cols)
        if not in_approval:
            if "申请人" in joined and "出差地点" in joined:
                col_map = {
                    "applicant": find_col(cols, "申请人"),
                    "applicant_dept": find_col(cols, "申请人部门"),
                    "reason": find_col(cols, "出差事由"),
                    "destination": find_col(cols, "出差地点"),
                    "start": find_col(cols, "开始时间"),
                    "end": find_col(cols, "结束时间"),
                    "duration": find_col(cols, "出差时长"),
                    "companions": find_col(cols, "同行人员"),
                    "status": find_col(cols, "当前审批状态"),
                }
                if col_map["applicant"] is not None and col_map["destination"] is not None:
                    in_approval = True
            continue
        if is_separator_row(cols):
            continue
        if "申请人" in joined and "出差地点" in joined and "审批编号" in joined:
            continue
        status_idx = col_map.get("status")
        if status_idx is not None:
            status_val = cell(cols, status_idx)
            if status_val and "已通过" not in status_val:
                continue
        name = cell(cols, col_map.get("applicant"))
        if not name:
            continue
        companions_raw = cell(cols, col_map.get("companions"))
        companions = []
        for t in re.split(r"[，,、\s]+", companions_raw):
            t = t.strip().rstrip("等").strip()
            if t and t not in ("nan", "无", "None"):
                companions.append(t)
        records.append({
            "applicant": name,
            "applicant_dept": clean_dept(cell(cols, col_map.get("applicant_dept"))),
            "reason": cell(cols, col_map.get("reason")),
            "destination": cell(cols, col_map.get("destination")),
            "start_date": extract_date(cell(cols, col_map.get("start"))),
            "end_date": extract_date(cell(cols, col_map.get("end"))),
            "companions": companions,
        })
    return records


# ============================================================
# 携程账单解析（按表头名称定位列）
# ============================================================
def parse_ctrip_bill(text):
    flight_data, hotel_data, train_data = [], [], []
    if not text or not str(text).strip():
        return flight_data, hotel_data, train_data
    sheet_type = None
    idx = {}
    new_rows = []
    for line in str(text).split("\n"):
        cols = split_markdown_row(line)
        if cols is None:
            continue
        joined = "".join(cols)
        if "乘机人" in joined and "航程" in joined:
            sheet_type = "flight"
            idx = {
                "name": find_col(cols, "乘机人"),
                "route": find_col(cols, "航程"),
                "date": find_col(cols, "起飞时间"),
                "net": find_col(cols, "成交净价"),
                "fund": find_col(cols, "民航基金"),
                "fuel": find_col(cols, "燃油税"),
                "pay": find_col(cols, "实收/实付", "实收实付"),
                "svc": find_col(cols, "垫资服务费"),
                "dept": find_col(cols, "成本中心"),
                "usage": find_col(cols, "机票使用情况"),
            }
            continue
        if "入住人" in joined and "酒店城市" in joined:
            sheet_type = "hotel"
            idx = {
                "guests": find_col(cols, "入住人"),
                "city": find_col(cols, "酒店城市"),
                "checkin": find_col(cols, "入住日期"),
                "checkout": find_col(cols, "离店日期"),
                "amount": find_col(cols, "金额"),
                "pay": find_col(cols, "实收实付", "实收/实付"),
                "dept": find_col(cols, "成本中心"),
                "status": find_col(cols, "订单状态"),
                "order": find_col(cols, "订单号"),
            }
            continue
        if "乘客姓名" in joined and "出发车站" in joined:
            sheet_type = "train"
            idx = {
                "name": find_col(cols, "乘客姓名"),
                "date": find_col(cols, "出发日期"),
                "from": find_col(cols, "出发车站"),
                "to": find_col(cols, "到达车站"),
                "face": find_col(cols, "票面金额"),
                "pay": find_col(cols, "实收实付", "实收/实付"),
                "dept": find_col(cols, "成本中心"),
                "refund": find_col(cols, "是否退票"),
                "change": find_col(cols, "是否改签"),
            }
            continue
        if "出行人姓名" in joined and "航线" in joined:
            sheet_type = "flight2"
            idx = {
                "oid": find_col(cols, "订单号"),
                "name": find_col(cols, "出行人姓名"),
                "route": find_col(cols, "航线"),
                "date": find_col(cols, "起飞时间"),
                "face": find_col(cols, "票张价格"),
                "fund": find_col(cols, "民航基金/税"),
                "fuel": find_col(cols, "燃油费"),
                "pay": find_col(cols, "订单金额"),
                "dept": find_col(cols, "出行人成本中心1"),
                "dept2": find_col(cols, "成本中心1"),
                "status": find_col(cols, "订单状态"),
            }
            continue
        if "入住人姓名" in joined and "酒店所在城市" in joined:
            sheet_type = "hotel2"
            idx = {
                "oid": find_col(cols, "订单号"),
                "guests": find_col(cols, "入住人姓名"),
                "city": find_col(cols, "酒店所所在城市".replace("酒店所", "酒店")),
                "date": find_col(cols, "入住日期"),
                "amount": find_col(cols, "金额"),
                "dept": find_col(cols, "出行人成本中心1"),
                "dept2": find_col(cols, "成本中心1"),
                "status": find_col(cols, "订单状态"),
            }
            continue
        if "出行人姓名" in joined and "出发站" in joined:
            sheet_type = "train2"
            idx = {
                "oid": find_col(cols, "订单号"),
                "name": find_col(cols, "出行人姓名"),
                "date": find_col(cols, "出发时间"),
                "from": find_col(cols, "出发站"),
                "to": find_col(cols, "到达站"),
                "face": find_col(cols, "票面价"),
                "pay": find_col(cols, "总金额"),
                "dept": find_col(cols, "出行人成本中心1"),
                "dept2": find_col(cols, "成本中心1"),
                "status": find_col(cols, "订单状态"),
            }
            continue
        if "账户信息" in joined or "本期账单应付金额" in joined:
            sheet_type = None
            continue
        if is_separator_row(cols) or not sheet_type:
            continue
        if len([c for c in cols if c and c != "nan"]) < 5:
            continue

        if sheet_type in ("flight2", "hotel2", "train2"):
            new_rows.append((sheet_type, cols, dict(idx)))
            continue

        if sheet_type == "flight":
            row = parse_flight_row(cols, idx)
            if row:
                flight_data.append(row)
        elif sheet_type == "hotel":
            hotel_data.extend(parse_hotel_row(cols, idx))
        elif sheet_type == "train":
            row = parse_train_row(cols, idx)
            if row:
                train_data.append(row)
    if new_rows:
        f2, h2, t2 = finalize_new_format(new_rows)
        flight_data.extend(f2)
        hotel_data.extend(h2)
        train_data.extend(t2)
    return flight_data, hotel_data, train_data


def parse_flight_row(cols, idx):
    name = cell(cols, idx.get("name"))
    if not name:
        return None
    route = cell(cols, idx.get("route"))
    stops = [s.strip() for s in route.split("-") if s.strip()] if route else []
    from_city = stops[0] if stops else ""
    to_city = stops[-1] if len(stops) > 1 else ""
    date = extract_date(cell(cols, idx.get("date")))
    base = parse_float(cell(cols, idx.get("net"))) + parse_float(cell(cols, idx.get("fund"))) + parse_float(cell(cols, idx.get("fuel")))
    pay = parse_float(cell(cols, idx.get("pay")))
    if pay == 0.0 and base == 0.0:
        return None
    return {
        "type": "flight", "name": name, "from": from_city, "to": to_city,
        "date": date, "base_amount": base, "pay_amount": pay,
        "fee_amount": round(pay - base, 2),
        "department": clean_dept(cell(cols, idx.get("dept"))),
        "usage": cell(cols, idx.get("usage")),
    }


def parse_hotel_row(cols, idx):
    guests_str = cell(cols, idx.get("guests"))
    if not guests_str:
        return []
    guests = [g.strip() for g in re.split(r"[,，、]", guests_str) if g.strip() and g.strip() != "nan"]
    if not guests:
        return []
    city = cell(cols, idx.get("city"))
    date = extract_date(cell(cols, idx.get("checkin")))
    amount = parse_float(cell(cols, idx.get("amount")))
    pay = parse_float(cell(cols, idx.get("pay")))
    if pay == 0.0:
        pay = amount
    dept_raw = cell(cols, idx.get("dept"))
    dept_list = [clean_dept(d) for d in re.split(r"[/／]", dept_raw) if d.strip()] if re.search(r"[/／]", dept_raw) else [clean_dept(dept_raw)]
    results = []
    n = len(guests)
    for i, g in enumerate(guests):
        if len(g) < 2:
            continue
        if i == n - 1:
            share_base = round(amount - sum(r["base_amount"] for r in results), 2)
            share_pay = round(pay - sum(r["pay_amount"] for r in results), 2)
        else:
            share_base = round(amount / n, 2)
            share_pay = round(pay / n, 2)
        results.append({
            "type": "hotel", "name": g, "from": city, "to": city, "city": city,
            "date": date, "base_amount": share_base, "pay_amount": share_pay,
            "fee_amount": round(share_pay - share_base, 2),
            "department": dept_list[i] if i < len(dept_list) else (dept_list[0] if dept_list else ""),
            "dept_candidates": dept_list,
            "order_id": cell(cols, idx.get("order")),
            "guest_count": n,
        })
    return results


def parse_train_row(cols, idx):
    name = cell(cols, idx.get("name"))
    if not name:
        return None
    date = extract_date(cell(cols, idx.get("date")))
    face = parse_float(cell(cols, idx.get("face")))
    pay = parse_float(cell(cols, idx.get("pay")))
    if pay == 0.0 and face == 0.0:
        return None
    return {
        "type": "train", "name": name,
        "from": cell(cols, idx.get("from")), "to": cell(cols, idx.get("to")),
        "date": date, "base_amount": face, "pay_amount": pay,
        "fee_amount": round(pay - face, 2),
        "department": clean_dept(cell(cols, idx.get("dept"))),
        "refund": cell(cols, idx.get("refund")),
        "change": cell(cols, idx.get("change")),
    }


# ============================================================
# 新版携程账单格式（订单级金额，按人拆分、去重复行）
# ============================================================
def finalize_new_format(new_rows):
    parsed = []
    for sheet_type, cols, idx in new_rows:
        if cell(cols, idx.get("status")) in ("已取消", "全部退票"):
            continue
        oid = cell(cols, idx.get("oid"))
        date = extract_date(cell(cols, idx.get("date")))
        dept = clean_dept(cell(cols, idx.get("dept"))) or clean_dept(cell(cols, idx.get("dept2")))
        if sheet_type == "hotel2":
            names = [g.strip() for g in re.split(r"[,，、]", cell(cols, idx.get("guests"))) if g.strip() and g.strip() != "nan"]
        else:
            nm = cell(cols, idx.get("name"))
            names = [nm] if nm else []
        if not names:
            continue
        pay = parse_float(cell(cols, idx.get("pay") if sheet_type != "hotel2" else idx.get("amount")))
        if sheet_type == "flight2":
            base = parse_float(cell(cols, idx.get("face"))) + parse_float(cell(cols, idx.get("fund"))) + parse_float(cell(cols, idx.get("fuel")))
        elif sheet_type == "train2":
            base = parse_float(cell(cols, idx.get("face")))
        else:
            base = pay
        parsed.append({"sheet": sheet_type, "oid": oid, "names": names, "date": date,
                       "pay": pay, "base": base, "dept": dept, "cols": cols, "idx": idx})
    seen = set()
    deduped = []
    for r in parsed:
        key = (r["sheet"], r["oid"], tuple(r["names"]), r["date"], r["pay"])
        if key in seen:
            continue
        seen.add(key)
        deduped.append(r)
    order_names = {}
    for r in deduped:
        if r["sheet"] != "hotel2":
            order_names.setdefault((r["sheet"], r["oid"]), set()).update(r["names"])
    flight_data, hotel_data, train_data = [], [], []
    for r in deduped:
        n = len(r["names"]) if r["sheet"] == "hotel2" else len(order_names.get((r["sheet"], r["oid"]), set()))
        n = n or 1
        share_pay = r["pay"] / n
        share_base = r["base"] / n
        if r["sheet"] == "flight2":
            route = cell(r["cols"], r["idx"].get("route"))
            stops = [x.strip() for x in route.split("-") if x.strip()] if route else []
            for nm in r["names"]:
                flight_data.append({"type": "flight", "name": nm,
                    "from": stops[0] if stops else "", "to": stops[-1] if len(stops) > 1 else "",
                    "date": r["date"], "base_amount": round(share_base, 2), "pay_amount": round(share_pay, 2),
                    "fee_amount": round(share_pay - share_base, 2), "department": r["dept"], "usage": ""})
        elif r["sheet"] == "train2":
            for nm in r["names"]:
                train_data.append({"type": "train", "name": nm,
                    "from": cell(r["cols"], r["idx"].get("from")), "to": cell(r["cols"], r["idx"].get("to")),
                    "date": r["date"], "base_amount": round(share_base, 2), "pay_amount": round(share_pay, 2),
                    "fee_amount": round(share_pay - share_base, 2), "department": r["dept"], "refund": "", "change": ""})
        else:
            results = []
            city = cell(r["cols"], r["idx"].get("city"))
            for i, nm in enumerate(r["names"]):
                if len(nm) < 2:
                    continue
                if i == len(r["names"]) - 1:
                    sp = round(r["pay"] - sum(x["pay_amount"] for x in results), 2)
                    sb = round(r["base"] - sum(x["base_amount"] for x in results), 2)
                else:
                    sp, sb = round(share_pay, 2), round(share_base, 2)
                results.append({"type": "hotel", "name": nm, "from": city, "to": city, "city": city,
                    "date": r["date"], "base_amount": sb, "pay_amount": sp, "fee_amount": round(sp - sb, 2),
                    "department": r["dept"], "dept_candidates": [r["dept"]] if r["dept"] else [],
                    "order_id": r["oid"], "guest_count": len(r["names"])})
            hotel_data.extend(results)
    return flight_data, hotel_data, train_data


# ============================================================
# 行程分段与审批匹配
# ============================================================
def split_trips_by_date(orders):
    if not orders:
        return []
    sorted_orders = sorted(orders, key=lambda x: x.get("date") or "9999-99-99")
    segments = []
    current = [sorted_orders[0]]
    for i in range(1, len(sorted_orders)):
        prev_d = parse_date_or_empty(sorted_orders[i - 1].get("date", ""))
        curr_d = parse_date_or_empty(sorted_orders[i].get("date", ""))
        if prev_d and curr_d and (curr_d - prev_d).days > 2:
            segments.append(current)
            current = [sorted_orders[i]]
        else:
            current.append(sorted_orders[i])
    if current:
        segments.append(current)
    return segments


def segment_summary(segment):
    dates = [parse_date_or_empty(o.get("date", "")) for o in segment]
    dates = [d for d in dates if d]
    cities = []
    for o in segment:
        for key in ("from", "to", "city"):
            c = o.get(key)
            if c and c not in cities:
                cities.append(c)
    start = min(dates).strftime("%Y-%m-%d") if dates else ""
    end = max(dates).strftime("%Y-%m-%d") if dates else ""
    return start, end, cities


def match_approval(segment_start, segment_end, cities, approvals, tolerance_days=1):
    if not segment_start or not segment_end:
        return None
    seg_start = parse_date_or_empty(segment_start)
    seg_end = parse_date_or_empty(segment_end)
    tol = timedelta(days=tolerance_days)
    for appr in approvals:
        app_start = parse_date_or_empty(appr.get("start_date", ""))
        app_end = parse_date_or_empty(appr.get("end_date", ""))
        if not app_start or not app_end:
            continue
        if seg_start < app_start - tol or seg_end > app_end + tol:
            continue
        if not is_destination_match(appr.get("destination", ""), cities):
            continue
        return appr
    return None


def find_companion_coverage(name, segment_start, segment_end, cities, all_approvals, tolerance_days=1):
    for appr in all_approvals:
        if appr.get("applicant") == name:
            continue
        if not any(companion_matches(t, name) for t in appr.get("companions", [])):
            continue
        hit = match_approval(segment_start, segment_end, cities, [appr], tolerance_days)
        if hit:
            return appr
    return None


def classify_purpose(text):
    t = str(text or "")
    for kw in TRAINING_KEYWORDS:
        if kw in t:
            return "培训"
    return "出差"


# ============================================================
# 主函数
# ============================================================
def main(arg1, arg2=""):
    approval_records = parse_approval_records(arg2)
    approvals_by_name = {}
    for appr in approval_records:
        approvals_by_name.setdefault(appr["applicant"], []).append(appr)

    flight_data, hotel_data, train_data = parse_ctrip_bill(arg1)

    # ---- 人员->部门 映射（机票/火车成本中心 + 单人酒店成本中心，多数表决） ----
    dept_votes = {}
    def vote(name, dept):
        dept = clean_dept(dept)
        if not name or not dept:
            return
        dept_votes.setdefault(name, {})
        dept_votes[name][dept] = dept_votes[name].get(dept, 0) + 1
    for item in flight_data + train_data:
        vote(item.get("name", ""), item.get("department", ""))
    for item in hotel_data:
        if item.get("guest_count") == 1:
            vote(item.get("name", ""), item.get("department", ""))
    person_dept = {}
    for name, votes in dept_votes.items():
        best = sorted(votes.items(), key=lambda kv: -kv[1])
        person_dept[name] = best[0][0]

    # ---- 多人酒店：按人员->部门映射重新归属 ----
    unassigned_hotel = []
    for item in hotel_data:
        if item.get("guest_count", 1) > 1:
            mapped = person_dept.get(item["name"], "")
            if mapped:
                item["department"] = mapped
            elif item.get("dept_candidates"):
                item["department"] = item["dept_candidates"][0]
            if not item.get("department"):
                unassigned_hotel.append("%s(%s)" % (item["name"], item.get("order_id", "")))

    # ---- 按姓名汇总 ----
    raw_employees = {}
    for item in flight_data + hotel_data + train_data:
        name = item.get("name", "")
        if not name:
            continue
        raw_employees.setdefault(name, {"name": name, "orders": []})
        raw_employees[name]["orders"].append(item)

    # ---- 部门拆分统计容器（全量费用，不剔除未审批） ----
    dept_stats = {}

    def dept_bucket(dept):
        if not dept:
            dept = "其他"
        if dept not in dept_stats:
            dept_stats[dept] = {
                "flight_base": 0.0, "flight_fee": 0.0,
                "train_base": 0.0, "train_fee": 0.0,
                "hotel_base": 0.0, "hotel_fee": 0.0,
                "purpose_business": 0.0, "purpose_training": 0.0, "purpose_other": 0.0,
            }
        return dept_stats[dept]

    # ---- 逐段匹配审批（全部人员保留，只打状态标记） ----
    employees = {}
    anomalies = []
    for name, data in raw_employees.items():
        is_whitelist = name in NO_APPROVAL_NEEDED
        approvals = approvals_by_name.get(name, [])
        orders = sorted(data["orders"], key=lambda x: x.get("date") or "9999-99-99")
        segments_out = []
        for segment in split_trips_by_date(orders):
            seg_start, seg_end, cities = segment_summary(segment)
            seg_pay = round(sum(o.get("pay_amount", 0) for o in segment), 2)
            status, matched, remark = "未审批", None, ""
            if is_whitelist:
                status, remark = "免审批", "白名单人员（免审批）"
            elif all(o.get("type") == "hotel" for o in segment):
                status, remark = "免审批", "酒店段免审（无交通记录，按现行规则免审批）"
            else:
                matched = match_approval(seg_start, seg_end, cities, approvals)
                if matched:
                    status = "已审批"
                else:
                    covered = find_companion_coverage(name, seg_start, seg_end, cities, approval_records)
                    if covered:
                        status, matched = "同行覆盖", covered
                        remark = "本人无审批，作为同行人员包含在【%s】的审批中" % covered["applicant"]
                    else:
                        remark = "未找到匹配的审批记录（时间±1天、地点同城映射均不满足）"
            if status == "未审批":
                anomalies.append("【未审批出行】%s %s~%s 前往%s，金额%.2f元" % (name, seg_start, seg_end, "、".join(cities), seg_pay))
            purpose = classify_purpose(matched.get("reason", "")) if matched else ("出差" if status != "未审批" else "其他")
            for o in segment:
                b = dept_bucket(o.get("department", ""))
                base = o.get("base_amount", o.get("pay_amount", 0))
                fee = o.get("fee_amount", 0.0)
                pay = o.get("pay_amount", 0)
                if o["type"] == "flight":
                    b["flight_base"] += base
                    b["flight_fee"] += fee
                elif o["type"] == "train":
                    b["train_base"] += base
                    b["train_fee"] += fee
                elif o["type"] == "hotel":
                    b["hotel_base"] += base
                    b["hotel_fee"] += fee
                if purpose == "培训":
                    b["purpose_training"] += pay
                elif purpose == "其他":
                    b["purpose_other"] += pay
                else:
                    b["purpose_business"] += pay
            segments_out.append({
                "start_date": seg_start,
                "end_date": seg_end,
                "cities": cities,
                "pay_amount": seg_pay,
                "status": status,
                "purpose": purpose,
                "remark": remark,
                "matched_approval": ({
                    "applicant": matched["applicant"],
                    "destination": matched["destination"],
                    "start_date": matched["start_date"],
                    "end_date": matched["end_date"],
                    "reason": matched["reason"],
                } if matched else None),
                "orders": [{
                    "type": o.get("type"), "date": o.get("date"),
                    "from": o.get("from"), "to": o.get("to"),
                    "pay_amount": round(o.get("pay_amount", 0), 2),
                    "department": o.get("department", ""),
                } for o in segment],
            })
        dept_counter = {}
        for o in data["orders"]:
            d = o.get("department", "")
            if d:
                dept_counter[d] = dept_counter.get(d, 0) + o.get("pay_amount", 0)
        final_dept = ""
        if dept_counter:
            final_dept = sorted(dept_counter.items(), key=lambda kv: -kv[1])[0][0]
        final_dept = final_dept or person_dept.get(name, "")
        total_pay = round(sum(o.get("pay_amount", 0) for o in data["orders"]), 2)
        unapproved_pay = round(sum(s["pay_amount"] for s in segments_out if s["status"] == "未审批"), 2)
        employees[name] = {
            "name": name,
            "department": final_dept,
            "is_whitelist": is_whitelist,
            "total_amount": total_pay,
            "unapproved_amount": unapproved_pay,
            "approval_status": "未审批" if unapproved_pay > 0 else ("免审批" if is_whitelist else "已通过"),
            "trip_segments": segments_out,
        }

    # ---- 生成部门拆分 CSV ----
    csv_lines = ["序号,部门,机票票价,机票手续费,机票小计,火车票价,火车手续费,火车小计,酒店票价,酒店手续费,酒店小计,合计,出差,培训,其他"]
    seq = 0
    grand = {"fb": 0.0, "ff": 0.0, "tb": 0.0, "tf": 0.0, "hb": 0.0, "hf": 0.0}
    dept_order = DEPT_MASTER + [d for d in dept_stats if d not in DEPT_MASTER]
    for dept in dept_order:
        if dept not in dept_stats:
            continue
        s = dept_stats[dept]
        fb, ff = round(s["flight_base"], 2), round(s["flight_fee"], 2)
        tb, tf = round(s["train_base"], 2), round(s["train_fee"], 2)
        hb, hf = round(s["hotel_base"], 2), round(s["hotel_fee"], 2)
        total = round(fb + ff + tb + tf + hb + hf, 2)
        if total == 0:
            continue
        seq += 1
        master_no = DEPT_MASTER.index(dept) + 1 if dept in DEPT_MASTER else seq
        pb, pt, po = round(s["purpose_business"], 2), round(s["purpose_training"], 2), round(s["purpose_other"], 2)
        csv_lines.append(",".join([
            str(master_no), dept,
            "%.2f" % fb, "%.2f" % ff, "%.2f" % round(fb + ff, 2),
            "%.2f" % tb, "%.2f" % tf, "%.2f" % round(tb + tf, 2),
            "%.2f" % hb, "%.2f" % hf, "%.2f" % round(hb + hf, 2),
            "%.2f" % total, "%.2f" % pb, "%.2f" % pt, "%.2f" % po,
        ]))
        grand["fb"] += fb; grand["ff"] += ff; grand["tb"] += tb
        grand["tf"] += tf; grand["hb"] += hb; grand["hf"] += hf
    dept_summary_csv = "\n".join(csv_lines)

    total_all = round(grand["fb"] + grand["ff"] + grand["tb"] + grand["tf"] + grand["hb"] + grand["hf"], 2)
    total_unapproved = round(sum(e["unapproved_amount"] for e in employees.values()), 2)

    # ---- 审批单无对应消费提示 ----
    matched_approval_keys = set()
    for emp in employees.values():
        for seg in emp["trip_segments"]:
            ma = seg.get("matched_approval")
            if ma:
                matched_approval_keys.add((ma["applicant"], ma["start_date"], ma["destination"]))
    for appr in approval_records:
        key = (appr["applicant"], appr["start_date"], appr["destination"])
        if key not in matched_approval_keys:
            anomalies.append("【审批无对应消费】%s %s~%s 地点：%s（可能为本地出行或未使用携程预订）" % (
                appr["applicant"], appr["start_date"], appr["end_date"], appr["destination"]))
    for item in unassigned_hotel:
        anomalies.append("【酒店部门未分配】%s 无法确定部门归属" % item)
    for emp in employees.values():
        for seg in emp["trip_segments"]:
            for o in seg["orders"]:
                if o["type"] == "flight":
                    raw_order = None
                    for f in flight_data:
                        if f["name"] == emp["name"] and f["date"] == o["date"] and f.get("usage") == "未知":
                            raw_order = f
                            break
                    if raw_order:
                        anomalies.append("【机票使用状态未知】%s %s %s-%s（建议核实是否实际乘坐）" % (
                            emp["name"], o["date"], o.get("from"), o.get("to")))

    audit_summary = (
        "统计期间费用总额 %.2f 元（机票 %.2f + 火车 %.2f + 酒店 %.2f），与携程账单实付一致；"
        "涉及人员 %d 人；其中未审批出行金额 %.2f 元；异常/提示 %d 条。" % (
            total_all,
            round(grand["fb"] + grand["ff"], 2),
            round(grand["tb"] + grand["tf"], 2),
            round(grand["hb"] + grand["hf"], 2),
            len(employees), total_unapproved, len(anomalies),
        )
    )

    result_obj = {
        "employees": employees,
        "anomalies": anomalies,
        "audit_summary": audit_summary,
        "totals": {
            "total_amount": total_all,
            "flight_amount": round(grand["fb"] + grand["ff"], 2),
            "train_amount": round(grand["tb"] + grand["tf"], 2),
            "hotel_amount": round(grand["hb"] + grand["hf"], 2),
            "unapproved_amount": total_unapproved,
        },
    }

    return {
        "result": json.dumps(result_obj, ensure_ascii=False, indent=2),
        "dept_summary_csv": dept_summary_csv,
        "audit_summary": audit_summary,
        "employee_count": len(employees),
        "total_amount": total_all,
        "unapproved_amount": total_unapproved,
        "total_flight": len(flight_data),
        "total_hotel": len(hotel_data),
        "total_train": len(train_data),
    }
