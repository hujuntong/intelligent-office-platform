# -*- coding: utf-8 -*-
"""把顺丰账单与审批文件批量导入系统。

用法（在项目目录下运行）：
  python import_sf_history.py                  导入所有能找到的月份（已有月份跳过）
  python import_sf_history.py --src D:/账单     指定源文件夹（默认为项目内的 顺丰寄件 文件夹）
  python import_sf_history.py --force          强制覆盖已有月份
  python import_sf_history.py --dry            只计算打印，不写文件
  python import_sf_history.py --months 2026-01,2026-03   只导入指定月份
"""
import argparse
import glob
import json
import os
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import sf_core

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_SF_DIR = os.path.join(BASE_DIR, "顺丰寄件")
OUT_DIR = os.path.join(BASE_DIR, "sfdata")


def find_source_files(sf_dir):
    approval_dir = os.path.join(sf_dir, "顺邮寄丰", "企业微信导出邮寄申请审批明细")
    bill_dir = os.path.join(sf_dir, "顺邮寄丰", "顺丰官网导出账单明细")
    approvals = [p for p in glob.glob(os.path.join(approval_dir, "*.xlsx"))
                 if not os.path.basename(p).startswith("~$")]
    bills = [p for p in glob.glob(os.path.join(bill_dir, "*.xlsx"))
             if not os.path.basename(p).startswith("~$")]
    if not approvals:
        approvals = [p for p in glob.glob(os.path.join(sf_dir, "**", "*审批*.xlsx"), recursive=True)
                     if not os.path.basename(p).startswith("~$")]
    if not bills:
        bills = [p for p in glob.glob(os.path.join(sf_dir, "**", "*851ZHH*.xlsx"), recursive=True)
                 if not os.path.basename(p).startswith("~$")]
    return approvals, bills


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=DEFAULT_SF_DIR, help="源文件夹，默认项目内的 顺丰寄件 文件夹")
    ap.add_argument("--dry", action="store_true", help="只计算不写文件")
    ap.add_argument("--force", action="store_true", help="覆盖已有月份")
    ap.add_argument("--months", default="", help="逗号分隔的月份，如 2026-01,2026-02")
    args = ap.parse_args()

    approvals, bills = find_source_files(args.src)
    if not approvals:
        print("未找到企业微信审批文件，请检查源文件夹（--src）")
        return 1
    if not bills:
        print("未找到顺丰账单文件，请检查源文件夹（--src）")
        return 1
    approval_path = approvals[0]
    print("审批文件：%s" % approval_path)
    with open(approval_path, "rb") as f:
        records, person_dept = sf_core.parse_approval(f.read())
    print("审批记录 %d 条，人员->部门映射 %d 人" % (len(records), len(person_dept)))

    want = set(m.strip() for m in args.months.split(",") if m.strip())
    os.makedirs(OUT_DIR, exist_ok=True)
    results = []
    for bp in sorted(bills):
        with open(bp, "rb") as f:
            data = f.read()
        try:
            res = sf_core.audit_month(data, records, person_dept, file_name=os.path.basename(bp))
        except Exception as e:
            print("跳过 %s：%s" % (os.path.basename(bp), e))
            continue
        if want and res["month"] not in want:
            continue
        results.append(res)
        out_path = os.path.join(OUT_DIR, res["month"] + ".json")
        if os.path.exists(out_path) and not args.force and not args.dry:
            print("%s 已存在，跳过（--force 可覆盖）" % res["month"])
            continue
        if not args.dry:
            rec = dict(res)
            rec["saved_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            rec["source"] = {"bill": os.path.basename(bp), "approval": os.path.basename(approval_path)}
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(rec, f, ensure_ascii=False)
        print(res["audit_summary"] + ("  [dry]" if args.dry else ""))

    results.sort(key=lambda r: r["month"])
    first_half = [r for r in results if r["month"][:4] == "2026" and r["month"][5:7] in
                  ("01", "02", "03", "04", "05", "06")]
    print("-" * 60)
    print("上半年（2026-01 ~ 2026-06）合计：%.2f 元，共 %d 单，未审批 %d 单（%.2f 元）" % (
        sum(r["total_payable"] for r in first_half),
        sum(r["waybill_count"] for r in first_half),
        sum(r["unapproved_count"] for r in first_half),
        sum(r["unapproved_amount"] for r in first_half)))
    print("全部导入月份合计：%.2f 元" % sum(r["total_payable"] for r in results))
    return 0


if __name__ == "__main__":
    sys.exit(main())