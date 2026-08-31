# -*- coding: utf-8 -*-
"""按月份拆分导入历史携程账单 -> data/<月份>.json（可重复运行；删除后可用本脚本再加回）
用法：python import_history.py [--dry] [--force] [--months 2026-01,2026-02]
兼容新旧两种携程导出格式。
"""
import io, json, os, sys, argparse
from datetime import datetime

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
import audit_core, xlsx_reader

BILL = os.path.join(BASE, "..", "携程差旅", "69318099.xlsx")
APPR = os.path.join(BASE, "..", "携程差旅", "【审批】出差登记2026.01.01-2026.08.12.xlsx")


def split_bill_by_month(text):
    buckets, headers, nodate = {}, {}, []
    cur, date_idx = None, None
    for line in text.split("\n"):
        cols = audit_core.split_markdown_row(line)
        if cols is None:
            continue
        joined = "".join(cols)
        if ("乘机人" in joined and "航程" in joined) or ("出行人姓名" in joined and "航线" in joined):
            cur = "flight"
            date_idx = audit_core.find_col(cols, "起飞时间")
            headers["flight"] = line
            continue
        if ("入住人" in joined and "酒店城市" in joined) or ("入住人姓名" in joined and "酒店所在城市" in joined):
            cur = "hotel"
            date_idx = audit_core.find_col(cols, "入住日期")
            headers["hotel"] = line
            continue
        if ("乘客姓名" in joined and "出发车站" in joined) or ("出行人姓名" in joined and "出发站" in joined):
            cur = "train"
            date_idx = audit_core.find_col(cols, "出发日期")
            if date_idx is None:
                date_idx = audit_core.find_col(cols, "出发时间")
            headers["train"] = line
            continue
        if "账户信息" in joined or "本期账单应付金额" in joined or "用车类型" in joined:
            cur = None
            continue
        if audit_core.is_separator_row(cols) or not cur:
            continue
        if len([c for c in cols if c and c != "nan"]) < 5:
            continue
        d = audit_core.extract_date(audit_core.cell(cols, date_idx))
        m = d[:7] if d else ""
        if not m:
            nodate.append((cur, joined[:40]))
            continue
        buckets.setdefault(m, {}).setdefault(cur, []).append(line)
    return buckets, headers, nodate


def build_text(month_rows, headers):
    parts = []
    for t in ("flight", "hotel", "train"):
        rows = month_rows.get(t)
        if rows:
            parts.append(headers[t])
            parts.extend(rows)
    return "\n".join(parts)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry", action="store_true")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--months", default="", help="只导入指定月份，逗号分隔，如 2026-01,2026-02")
    args = ap.parse_args()
    only = set(x.strip() for x in args.months.split(",") if x.strip())

    bill_text = xlsx_reader.xlsx_to_markdown(open(BILL, "rb").read())
    appr_text = xlsx_reader.xlsx_to_markdown(open(APPR, "rb").read())
    buckets, headers, nodate = split_bill_by_month(bill_text)
    if nodate:
        print("警告：%d 行日期无法识别已跳过，示例：%s" % (len(nodate), nodate[0]))
    for m in sorted(buckets):
        if only and m not in only:
            continue
        cnt = {t: len(v) for t, v in buckets[m].items()}
        text = build_text(buckets[m], headers)
        out = audit_core.main(text, appr_text)
        total = 0.0
        for line in out["dept_summary_csv"].split("\n")[1:]:
            cols = line.split(",")
            total += float(cols[11]) if len(cols) > 11 else 0
        print("%s 行数=%s 总额=%.2f" % (m, cnt, total))
        if args.dry:
            continue
        fp = os.path.join(BASE, "data", m + ".json")
        if os.path.exists(fp) and not args.force:
            print("  -> 已存在 %s，跳过（加 --force 覆盖）" % m)
            continue
        rec = {"month": m, "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
               "dept_csv": out["dept_summary_csv"], "audit_summary": out["audit_summary"],
               "result": json.loads(out["result"])}
        with io.open(fp, "w", encoding="utf-8") as f:
            json.dump(rec, f, ensure_ascii=False)
        print("  -> 已写入 data/%s.json" % m)


if __name__ == "__main__":
    main()
