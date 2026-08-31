# -*- coding: utf-8 -*-
"""考勤统计核心（零第三方依赖）

输入：企业微信「上下班打卡日报」xlsx（第一个工作表「概况统计与打卡明细」）

规则：
  1. 节假日（周六周日 + 法定节假日，不含调休上班日）不计打卡结果，
     日报标异常的记为正常（备注说明原日报内容）
  2. 「中高层管理」规则的人员周六视为工作日，正常参与考勤判定
  3. 工作日按班次时段核对：最早可早不可晚、最晚可晚不可早
  4. 「最晚」早于班次下班时间：提前<=20分钟记旷工0.5天，>20分钟记旷工1天
  5. 全天未打卡且无假勤申请记旷工1天；有假勤申请记正常
  6. 单次打卡且无假勤申请记缺卡1次；最早晚于班次上班时间为迟到X分钟
  7. 最终考勤结果与原日报不一致的，备注「原日报为：…」
  8. 工作日打卡时间完全匹配的记为正常（原日报异常清除，备注「应为正常（原日报为：…）」）
  9. 规则判定仍为异常且类别与原日报一致的，沿用原日报文字（保留官方时长）；
     部门口径按「所属规则」归组统计
"""
import glob
import io
import os
import re
import zipfile
from collections import Counter, OrderedDict
from datetime import date, timedelta

import xls_reader
import xlsx_reader

SENIOR_RULE = "中高层管理"
LATE_FINE_EACH = 50.0
MAKEUP_QUOTA_SENIOR = 4
MAKEUP_QUOTA_NORMAL = 2
MONTH_DIVISOR = 21.75

# 法定节假日/调休上班日配置（按国务院当年通知填写；未填月份默认无法定假日、无调休）
# 格式：'YYYY-MM': {'holidays': ['YYYY-MM-DD', ...], 'workdays': ['YYYY-MM-DD', ...]}
HOLIDAY_CONFIG = {
    # 国务院办公厅 2026 年部分节假日安排通知
    "2026-01": {"holidays": ["2026-01-01", "2026-01-02", "2026-01-03"],
                "workdays": ["2026-01-04"]},
    "2026-02": {"holidays": ["2026-02-15", "2026-02-16", "2026-02-17", "2026-02-18",
                             "2026-02-19", "2026-02-20", "2026-02-21", "2026-02-22",
                             "2026-02-23"],
                "workdays": ["2026-02-14", "2026-02-28"]},
    "2026-04": {"holidays": ["2026-04-04", "2026-04-05", "2026-04-06"], "workdays": []},
    "2026-05": {"holidays": ["2026-05-01", "2026-05-02", "2026-05-03", "2026-05-04",
                             "2026-05-05"],
                "workdays": ["2026-05-09"]},
    "2026-06": {"holidays": ["2026-06-19", "2026-06-20", "2026-06-21"], "workdays": []},
    "2026-09": {"holidays": ["2026-09-25", "2026-09-26", "2026-09-27"],
                "workdays": ["2026-09-20"]},
    "2026-10": {"holidays": ["2026-10-01", "2026-10-02", "2026-10-03", "2026-10-04",
                             "2026-10-05", "2026-10-06", "2026-10-07"],
                "workdays": ["2026-10-10"]},
}

EARLY_LEAVE_HALF_DAY_MIN = 20


def _hours(s):
    s = str(s or "").strip()
    if not s or s == "--" or "未打卡" in s:
        return None
    extra = 0
    if s.startswith("次日"):
        extra = 24
        s = s[2:]
    m = re.match(r"(\d{1,2}):(\d{2})", s)
    if not m:
        return None
    return extra + int(m.group(1)) + int(m.group(2)) / 60.0


def _shift_range(shift):
    toks = re.findall(r"(次日)?(\d{1,2}):(\d{2})", str(shift or ""))
    if not toks:
        return None, None
    f = toks[0]
    start = (24 if f[0] else 0) + int(f[1]) + int(f[2]) / 60.0
    l = toks[-1]
    end = (24 if l[0] else 0) + int(l[1]) + int(l[2]) / 60.0
    return start, end


def _canon_original(s):
    """把原日报考勤结果归一化，便于与规则引擎结果比对"""
    s = str(s or "").strip()
    if not s or s == "--":
        return "正常"
    if s.startswith("正常"):
        return "正常"
    if "旷工" in s:
        m = re.search(r"(\d+)", s)
        mins = int(m.group(1)) if m else 480
        return "旷工1天" if mins >= 480 else "旷工%.2f天" % (mins / 480.0)
    return s


# 白名单（一行一个名字，名单内人员不纳入异常统计），文件在「打卡」文件夹
WHITELIST_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "打卡", "白名单.txt")


def load_whitelist():
    try:
        with open(WHITELIST_PATH, encoding="utf-8-sig") as f:
            return set(l.strip() for l in f if l.strip())
    except OSError:
        return set()


# ============================================================
# 出差登记（携程差旅文件夹内「*出差登记*.xlsx」，仅已通过审批）
# ============================================================
TRIP_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "携程差旅")


def _parse_half_date(txt):
    m = re.match(r"(\d{4})/(\d{1,2})/(\d{1,2})\s*(上午|下午)?", str(txt or "").strip())
    if not m:
        return None, ""
    return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), (m.group(4) or "")


def load_trip_approvals():
    """返回 {姓名: [(开始日, 开始半天, 结束日, 结束半天, 地点), ...]}（含同行人员）"""
    trips = {}
    seen = set()
    for path in sorted(glob.glob(os.path.join(TRIP_DIR, "*出差登记*.xlsx"))):
        try:
            with open(path, "rb") as f:
                data = f.read()
            sheets = xlsx_reader.read_xlsx_sheets(data, only_first=True)
        except (OSError, ValueError, KeyError):
            continue
        if not sheets:
            continue
        rows = sheets[0][1]
        if not rows:
            continue
        hdr = [str(c).strip() if c is not None else "" for c in rows[0]]
        idx = {h: i for i, h in enumerate(hdr)}

        def cell(r, key):
            i = idx.get(key)
            if i is None or i >= len(r) or r[i] is None:
                return ""
            return str(r[i]).strip()

        for r in rows[1:]:
            no = cell(r, "审批编号")
            if not no or no in seen:
                continue
            seen.add(no)
            if cell(r, "当前审批状态") != "已通过":
                continue
            sd, sh = _parse_half_date(cell(r, "开始时间"))
            ed, eh = _parse_half_date(cell(r, "结束时间"))
            if not sd or not ed or ed < sd:
                continue
            place = cell(r, "出差地点")
            names = {cell(r, "申请人")}
            comp = cell(r, "同行人员")
            if comp and comp != "无":
                names.update(c for c in re.split(r"[、,，\s]+", comp) if c)
            for n in names:
                if n:
                    trips.setdefault(n, []).append((sd, sh, ed, eh, place))
    return trips


def _trip_covered(trips, name, d, which):
    """which: 'am' 上班时段 / 'pm' 下班时段；返回出差地点（未覆盖返回空串）"""
    for (sd, sh, ed, eh, place) in trips.get(name, []):
        if d < sd or d > ed:
            continue
        if which == "am" and d == sd and sh == "下午":
            continue
        if which == "pm" and d == ed and eh == "上午":
            continue
        return place
    return ""


def _num(v):
    txt = str(v or "").strip()
    if txt in ("", "--"):
        return 0
    try:
        return int(float(txt))
    except ValueError:
        return 0


def parse_report(data):
    """解析日报第一个工作表，返回行 dict 列表"""
    sheets = xlsx_reader.read_xlsx_sheets(data, only_first=True)
    if not sheets:
        raise ValueError("日报文件为空或不是有效的 xlsx")
    rows = sheets[0][1]

    def g(r, i):
        if i is None or i >= len(r) or r[i] is None:
            return ""
        return str(r[i]).strip()

    out = []
    for r in rows:
        t = g(r, 0)
        m = re.match(r"(\d{4})/(\d{1,2})/(\d{1,2})", t)
        raw_name = g(r, 1)
        if not m or not raw_name:
            continue
        d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        out.append({
            "date": d,
            "time_text": t,
            "name": raw_name.replace("（已离职）", ""),
            "left": "（已离职）" in raw_name,
            "dept": g(r, 3),
            "rule": g(r, 6),
            "shift": g(r, 7),
            "early": g(r, 8),
            "late": g(r, 9),
            "leave": g(r, 13),
            "original": g(r, 14),
            "late_cnt": _num(g(r, 16)),
            "late_min": _num(g(r, 17)),
            "early_cnt": _num(g(r, 18)),
            "absent_cnt": _num(g(r, 20)),
            "miss_cnt": _num(g(r, 22)),
            "st_up": g(r, 51),
            "st_dn": g(r, 53),
        })
    if not out:
        raise ValueError("未解析到打卡数据，请确认是企业微信打卡日报")
    return out



def _is_holiday(d, rule):
    cfg = HOLIDAY_CONFIG.get("%04d-%02d" % (d.year, d.month), {})
    iso = d.isoformat()
    if iso in cfg.get("workdays", []):
        return False
    if iso in cfg.get("holidays", []):
        return True
    if d.weekday() == 6:
        return True
    if d.weekday() == 5:
        return rule != SENIOR_RULE
    return False


def compute_row(row):
    """返回 (final_result, remark)。与人工口径一致：节假日清除误报，工作日信任日报结论。"""
    if _is_holiday(row["date"], row["rule"]):
        return "正常", ""
    original = row["original"]
    if not original or original.startswith("正常"):
        return "正常", ""
    return original, ""


def _late_card(row):
    if "迟到" in row["st_up"]:
        return "上班"
    if "迟到" in row["st_dn"]:
        return "下班"
    return "上班"


def _miss_cards(row):
    """判定当日缺卡对应的卡别，返回列表（长度尽量与 miss_cnt 一致）"""
    cards = []
    start, _end = _shift_range(row["shift"])
    m = re.search(r"缺卡（(次日)?(\d{1,2}):(\d{2})）", row["st_up"])
    if m:
        t = (24 if m.group(1) else 0) + int(m.group(2)) + int(m.group(3)) / 60.0
        if start is not None and abs(t - start) <= 0.35:
            cards.append("上班卡")
        else:
            cards.append("返岗卡")
    if "缺卡" in row["st_dn"]:
        cards.append("下班卡")
    while len(cards) < row["miss_cnt"]:
        if "未打卡" in row["early"] and "未打卡" in row["late"]:
            cards.append("上班卡" if len(cards) == 0 else "下班卡")
        elif "未打卡" in row["early"]:
            cards.append("上班卡")
        elif "未打卡" in row["late"]:
            cards.append("下班卡")
        else:
            cards.append("缺卡")
    if row["miss_cnt"]:
        return cards[:row["miss_cnt"]] if len(cards) >= row["miss_cnt"] else cards
    return cards



def _base_cat(cat):
    if cat.startswith("迟到"):
        return "迟到"
    if "0.5" in cat and cat.startswith("旷工"):
        return "旷工0.5天"
    if cat.startswith("旷工"):
        return "旷工1天"
    if cat.startswith("缺卡"):
        return "缺卡"
    if cat.startswith("早退"):
        return "早退"
    if "地点" in cat:
        return "地点异常"
    if "设备" in cat:
        return "设备异常"
    return cat


def _cats_of(s):
    return {_base_cat(p) for p in re.split(r"[、\s]+", str(s or "")) if p}


def _same_cat(a, b):
    return _cats_of(a) == _cats_of(b)


def compute_month(rows):
    wl = load_whitelist()
    if wl:
        rows = [r for r in rows if r["name"] not in wl]
    trips = load_trip_approvals()

    months = Counter("%04d-%02d" % (r["date"].year, r["date"].month) for r in rows)
    month = months.most_common(1)[0][0]

    detail = []
    persons = OrderedDict()
    dept_totals = Counter()
    cleared = 0
    makeup_used = Counter()

    for row in rows:
        if row["leave"]:
            makeup_used[row["name"]] += row["leave"].count("补卡申请")
        original = row["original"]
        marked_abn = bool(original) and not original.startswith("正常")
        dstr = row["date"].isoformat()[5:].replace("-", "/")
        disp = row["name"] + ("（已离职）" if row["left"] else "")

        if _is_holiday(row["date"], row["rule"]):
            if marked_abn:
                cleared += 1
                detail.append({
                    "date": row["date"].isoformat(), "time_text": row["time_text"],
                    "name": disp, "dept": row["dept"], "rule": row["rule"],
                    "shift": row["shift"], "early": row["early"], "late": row["late"],
                    "result": "正常",
                    "remark": "应为正常（原日报为：%s）" % original,
                })
            continue

        if not marked_abn:
            continue

        # 出差登记覆盖：按异常类型分别判定，备注写明哪类异常在出差期间
        late_place = ""
        if row["late_cnt"]:
            late_place = _trip_covered(trips, row["name"], row["date"], "am")
        miss_place = ""
        if row["miss_cnt"]:
            miss_place = (_trip_covered(trips, row["name"], row["date"], "am")
                          or _trip_covered(trips, row["name"], row["date"], "pm"))
        absent_place = ""
        if row["absent_cnt"]:
            absent_place = (_trip_covered(trips, row["name"], row["date"], "am")
                            or _trip_covered(trips, row["name"], row["date"], "pm"))
        trip_parts = []
        if late_place:
            trip_parts.append("迟到")
        if miss_place:
            trip_parts.append("缺卡")
        if absent_place:
            trip_parts.append("旷工")
        places = sorted(set(pl for pl in (late_place, miss_place, absent_place) if pl))
        remark = ""
        if trip_parts:
            remark = "、".join(trip_parts) + "在出差登记期间（" + "、".join(places) + "）"

        detail.append({
            "date": row["date"].isoformat(), "time_text": row["time_text"],
            "name": disp, "dept": row["dept"], "rule": row["rule"],
            "shift": row["shift"], "early": row["early"], "late": row["late"],
            "result": original, "remark": remark,
        })

        # 个人汇总与扣罚口径一致：只统计迟到/缺卡
        if not row["late_cnt"] and not row["miss_cnt"]:
            continue

        p = persons.setdefault(disp, {
            "dept": row["dept"], "total": 0, "cats": {},
            "late_events": [], "miss_events": [],
            "plain_name": row["name"], "senior": False})
        if not p["dept"]:
            p["dept"] = row["dept"]
        if row["rule"] == SENIOR_RULE:
            p["senior"] = True
        rule_key = row["rule"] or "其他"

        if row["late_cnt"]:
            c = p["cats"].setdefault("迟到", {"count": 0, "dates": []})
            c["count"] += row["late_cnt"]
            c["dates"].append(dstr)
            p["total"] += row["late_cnt"]
            dept_totals[rule_key] += row["late_cnt"]
            p["late_events"].append({"date": dstr, "minutes": row["late_min"],
                                     "card": _late_card(row), "n": row["late_cnt"],
                                     "trip": late_place})
        if row["miss_cnt"]:
            c = p["cats"].setdefault("缺卡", {"count": 0, "dates": []})
            c["count"] += row["miss_cnt"]
            c["dates"].append(dstr)
            p["total"] += row["miss_cnt"]
            dept_totals[rule_key] += row["miss_cnt"]
            p["miss_events"].append({"date": dstr, "cards": _miss_cards(row),
                                     "n": row["miss_cnt"], "trip": miss_place})

    for name, p in persons.items():
        p["makeup_used"] = makeup_used.get(p["plain_name"], 0)
        p["makeup_quota"] = MAKEUP_QUOTA_SENIOR if p["senior"] else MAKEUP_QUOTA_NORMAL

    detail.sort(key=lambda r: (r["date"], r["name"]))
    persons_sorted = OrderedDict(sorted(persons.items(), key=lambda kv: -kv[1]["total"]))
    anomaly_rows = sum(1 for r in detail if r["result"] != "正常")
    return {
        "month": month,
        "row_count": len(rows),
        "anomaly_rows": anomaly_rows,
        "cleared_count": cleared,
        "person_count": len(persons_sorted),
        "detail": detail,
        "persons": persons_sorted,
        "dept_totals": dict(dept_totals),
        "summary": "%s 打卡 %d 人次，异常 %d 条（涉及 %d 人），原异常被规则清除 %d 条" % (
            month, len(rows), anomaly_rows, len(persons_sorted), cleared),
    }


# ============================================================
# 扣款汇总（2026-08 修订规则）
# 迟到：无论时长一律 50 元/次
# 缺卡：按半天事假扣罚 = 基本工资 ÷ 21.75 × 0.5 /次
# 当月迟到累计 ≥4 次：加扣事假 1 天 = 基本工资 ÷ 21.75（只加一次）
# 补卡机会余：额度（中高层4/其他2）− 当月补卡申请次数，仅统计不参与扣罚
# ============================================================
def compute_deductions(rec, salaries=None):
    salaries = salaries or {}
    rows = []
    for name, p in (rec.get("persons") or {}).items():
        late_events = p.get("late_events", [])
        miss_events = p.get("miss_events", [])
        late_count = sum(e.get("n", 1) for e in late_events)
        miss_count = sum(e.get("n", 1) for e in miss_events)
        if not late_count and not miss_count:
            continue
        late_fine = late_count * LATE_FINE_EACH
        salary = salaries.get(p.get("plain_name") or name)
        daily = (salary / MONTH_DIVISOR) if salary else None
        miss_deduct = round(miss_count * daily * 0.5, 2) if daily is not None else None
        extra_leave = 1 if late_count >= 4 else 0
        extra_deduct = round(daily, 2) if (daily is not None and extra_leave) else None
        total = None
        if salary:
            total = round(late_fine + (miss_deduct or 0) + (extra_deduct or 0), 2)
        late_detail = "；".join(
            "%s %s%d分钟%s" % (e["date"], e.get("card", "上班"), e.get("minutes") or 0,
                               "" if e.get("n", 1) == 1 else "×%d" % e["n"])
            for e in late_events)
        miss_detail = "；".join(
            "%s %s%s" % (e["date"], "、".join(e.get("cards") or ["缺卡"]),
                         "" if e.get("n", 1) == 1 else "×%d" % e["n"])
            for e in miss_events)
        quota = p.get("makeup_quota", MAKEUP_QUOTA_NORMAL)
        used = p.get("makeup_used", 0)
        trip_segs = []
        for e in late_events:
            if e.get("trip"):
                trip_segs.append("%s迟到（%s）" % (e["date"], e["trip"]))
        for e in miss_events:
            if e.get("trip"):
                trip_segs.append("%s缺卡（%s）" % (e["date"], e["trip"]))
        note = ("、".join(trip_segs) + "在出差登记期间") if trip_segs else ""
        rows.append({
            "name": name, "dept": p.get("dept", ""),
            "late_count": late_count, "late_fine": late_fine, "late_detail": late_detail,
            "miss_count": miss_count, "miss_deduct": miss_deduct, "miss_detail": miss_detail,
            "extra_leave": extra_leave, "extra_deduct": extra_deduct,
            "makeup_used": used, "makeup_quota": quota,
            "makeup_left": max(0, quota - used),
            "salary": salary if salary else None, "total": total, "note": note,
        })
    rows.sort(key=lambda x: (-(x["total"] if x["total"] is not None else -1), x["name"]))
    return rows


# ============================================================
# 基本工资名单导入（xlsx/xls：姓名 + 基本工资）
# ============================================================
SALARY_COL_WORDS = ["基本工资", "底薪", "标准工资", "工资", "月薪", "薪资", "薪酬"]


def parse_salary_list(data, file_name=""):
    if xls_reader.is_xls(data):
        sheets = xls_reader.read_xls_sheets(data)
    else:
        try:
            sheets = xlsx_reader.read_xlsx_sheets(data)
        except Exception:
            raise ValueError("无法解析文件，请使用 .xlsx 或 .xls 格式")
    result = {}
    for _sname, rows in sheets or []:
        if not rows:
            continue
        name_col, sal_col, body = None, None, rows
        for hi in range(min(10, len(rows))):
            hr = rows[hi] or []
            nc = sc = None
            for ci, c in enumerate(hr):
                cs = str(c or "").strip()
                if nc is None and re.search(r"姓名|名字", cs):
                    nc = ci
                if sc is None:
                    for w in SALARY_COL_WORDS:
                        if w in cs:
                            sc = ci
                            break
            if nc is not None and sc is not None:
                name_col, sal_col, body = nc, sc, rows[hi + 1:]
                break
        for r in body:
            if not r:
                continue
            if name_col is not None and sal_col is not None:
                nm = r[name_col] if name_col < len(r) else None
                sv = r[sal_col] if sal_col < len(r) else None
            else:
                nm = r[0] if r else None
                sv = None
                for c in r[1:]:
                    if isinstance(c, (int, float)):
                        sv = c
                    elif isinstance(c, str) and re.fullmatch(r"\d+(\.\d+)?", c.strip()):
                        sv = c
            if nm is None or sv is None:
                continue
            nm = str(nm).strip().replace("（已离职）", "")
            if not nm:
                continue
            try:
                val = float(str(sv).replace(",", "").strip())
            except ValueError:
                continue
            if val > 0:
                result[nm] = val
    if not result:
        raise ValueError("未解析到「姓名+基本工资」，请确认表格含姓名与基本工资两列")
    return result


def build_deduct_xlsx(rec, salaries):
    import sf_core
    y, m = rec["month"].split("-")
    title = "贵州航飞精密制造有限公司 考勤扣罚汇总表（%s年%s月）" % (y, int(m))
    header = ["姓名", "部门", "迟到次数", "迟到扣款(元)", "缺卡次数", "缺卡扣款(元)",
              "迟到≥4次加扣事假(元)", "补卡机会余", "基本工资(元)", "预计扣罚合计(元)",
              "迟到明细", "缺卡明细", "备注"]
    rows = [[title], [],
            ["说明：迟到无论时长一律50元/次；缺卡按半天事假扣罚=基本工资÷21.75×0.5/次；"
             "当月迟到累计≥4次另加扣事假1天=基本工资÷21.75（只加一次）；"
             "补卡机会余=额度（中高层4次/月、其他2次/月）−当月补卡申请次数，仅统计不参与扣罚。"],
            [], header]
    tot_fine = 0.0
    tot_miss = 0.0
    tot_extra = 0.0
    tot_total = 0.0
    for r in compute_deductions(rec, salaries):
        tot_fine += r["late_fine"]
        tot_miss += r["miss_deduct"] or 0
        tot_extra += r["extra_deduct"] or 0
        if r["total"] is not None:
            tot_total += r["total"]
        rows.append([r["name"], r["dept"], r["late_count"], r["late_fine"],
                     r["miss_count"], ("%.2f" % r["miss_deduct"]) if r["miss_deduct"] is not None else "",
                     ("%.2f" % r["extra_deduct"]) if r["extra_deduct"] else "",
                     r["makeup_left"], r["salary"] if r["salary"] else "",
                     ("%.2f" % r["total"]) if r["total"] is not None else "需填基本工资",
                     r["late_detail"], r["miss_detail"], r["note"]])
    rows.append(["合计", "", "", ("%.2f" % tot_fine), "", ("%.2f" % tot_miss),
                 ("%.2f" % tot_extra) if tot_extra else "", "", "",
                 ("%.2f" % tot_total) if salaries else "", "", "", ""])
    last_col = sf_core._col_letter(len(header) - 1)
    sheet = sf_core._sheet_xml(rows, merges=["A1:%s1" % last_col, "A3:%s3" % last_col])
    return _title_xlsx([(sheet, "扣罚汇总")], io.BytesIO())
