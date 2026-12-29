#!/usr/bin/env python3
"""从人员底层数据模板 Excel 更新 personnel.json / tangxia_personnel.json。"""
import os
import sys
import json
import re
import openpyxl
from datetime import datetime

PROJ_DIR = "/Users/mr.g/Documents/Codex/Workspace/projects/project-002-personnel-work-benchmark"
ALLOWED_ROLES = {"装维经理", "片区经理", "营业员"}
REQUIRED = ["姓名", "揽装编码", "岗位"]


def num(v, default=0.0):
    if v is None or v == "":
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def normalize_code(v):
    """规范揽装编码：Excel 数字格式补足 8 位，避免丢失前导 0。"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v).zfill(8)
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v)).zfill(8)
        return str(v).strip()
    s = str(v).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    if s.isdigit() and len(s) < 8:
        s = s.zfill(8)
    return s


def read_sheet(ws):
    headers = [str(c.value or "").strip() for c in ws[1]]
    missing = [h for h in REQUIRED if h not in headers]
    if missing:
        raise ValueError(f"Sheet {ws.title} 缺少列: {missing}")
    people = []
    seen = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        rec = dict(zip(headers, row))
        name = str(rec.get("姓名") or "").strip()
        code = normalize_code(rec.get("揽装编码"))
        role = str(rec.get("岗位") or "").strip()
        if not name and not code:
            continue
        if not name or not code:
            raise ValueError(f"{ws.title} 存在姓名或编码为空的记录: 姓名={name} 编码={code}")
        if role not in ALLOWED_ROLES:
            raise ValueError(f"{ws.title} 岗位不合法: {name} -> {role}（只能为 {'/'.join(sorted(ALLOWED_ROLES))}）")
        if code in seen:
            raise ValueError(f"{ws.title} 揽装编码重复: {code} {name}")
        seen.add(code)
        people.append({
            "name": name,
            "code": code,
            "role": role,
            "cp": str(rec.get("CP") or "").strip(),
            "target_value": num(rec.get("价值积分目标")),
            "target_total": num(rec.get("增存高套目标")),
            "target_daliang": num(rec.get("达量目标")),
        })
    if not people:
        raise ValueError(f"{ws.title} 没有有效人员数据")
    return people


def read_target_month(wb):
    ws = wb["填写说明"]
    for row in ws.iter_rows(values_only=True):
        if not row or "目标月份" not in str(row[0] or ""):
            continue
        raw = str(row[1] or "") if len(row) > 1 else ""
        m = re.search(r"20\d{2}-\d{1,2}", raw) if raw else None
        if not m:
            m = re.search(r"20\d{2}-\d{1,2}", str(row[0] or ""))
        if m:
            year, month = m.group(0).split("-")
            return f"{year}-{int(month):02d}"
    return datetime.now().strftime("%Y-%m")


def read_store_sheet(ws):
    headers = [str(c.value or "").strip() for c in ws[1]]
    missing = [h for h in ["姓名", "揽装编码", "门店名称"] if h not in headers]
    if missing:
        raise ValueError(f"Sheet {ws.title} 缺少列: {missing}")
    people = []
    seen = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        rec = dict(zip(headers, row))
        name = str(rec.get("姓名") or "").strip()
        code = normalize_code(rec.get("揽装编码"))
        if not name and not code:
            continue
        store = str(rec.get("门店名称") or "").strip()
        if not name or not code or not store:
            raise ValueError(f"{ws.title} 存在必填项为空: 姓名={name} 编码={code} 门店={store}")
        if code in seen:
            raise ValueError(f"{ws.title} 揽装编码重复: {code} {name}")
        seen.add(code)
        people.append({
            "name": name,
            "code": code,
            "store": store,
            "role": str(rec.get("岗位") or "").strip(),
            "target_value": num(rec.get("新装积分目标"), 1500.0) or 1500.0,
            "target_total": num(rec.get("增存高套目标")),
            "note": str(rec.get("备注") or "").strip(),
        })
    return people


def main():
    if len(sys.argv) < 2:
        print("用法: python3 src/update_personnel.py <模板Excel路径>")
        return 1
    fp = sys.argv[1]
    wb = openpyxl.load_workbook(fp, data_only=True)
    satai = read_sheet(wb["沙太人员"])
    tangxia = read_sheet(wb["棠下人员"])
    store_people = read_store_sheet(wb["专营店人员"]) if "专营店人员" in wb.sheetnames else []
    target_month = read_target_month(wb)
    today = datetime.now().strftime("%Y-%m-%d")
    archive_dir = os.path.join(PROJ_DIR, "data", "targets")
    os.makedirs(archive_dir, exist_ok=True)
    for fn, people in [("personnel.json", satai), ("tangxia_personnel.json", tangxia)]:
        path = os.path.join(PROJ_DIR, "data", fn)
        with open(path, encoding="utf-8") as f:
            old = json.load(f)
        old["data_date"] = old.get("data_date") or today
        old["target_month"] = target_month
        old["personnel"] = people
        with open(path, "w", encoding="utf-8") as f:
            json.dump(old, f, ensure_ascii=False, indent=2)
        archive = {
            "target_month": target_month,
            "data_date": today,
            "personnel": people,
        }
        archive_path = os.path.join(archive_dir, f"{os.path.splitext(fn)[0]}_{target_month}.json")
        with open(archive_path, "w", encoding="utf-8") as f:
            json.dump(archive, f, ensure_ascii=False, indent=2)
        print(f"✅ {fn}: {len(people)} 人，目标月份 {target_month}")
        print(f"   归档: {archive_path}")
    if store_people:
        fn = "store_personnel.json"
        path = os.path.join(PROJ_DIR, "data", fn)
        old = {}
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                old = json.load(f)
        old["target_month"] = target_month
        old["personnel"] = store_people
        with open(path, "w", encoding="utf-8") as f:
            json.dump(old, f, ensure_ascii=False, indent=2)
        archive_path = os.path.join(archive_dir, f"store_personnel_{target_month}.json")
        with open(archive_path, "w", encoding="utf-8") as f:
            json.dump({"target_month": target_month, "data_date": today, "personnel": store_people}, f, ensure_ascii=False, indent=2)
        print(f"✅ {fn}: {len(store_people)} 人，目标月份 {target_month}")
        print(f"   归档: {archive_path}")
    print("✅ 当前生效名单与目标已更新")
    return 0


if __name__ == "__main__":
    sys.exit(main())
