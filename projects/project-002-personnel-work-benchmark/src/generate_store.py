#!/usr/bin/env python3
"""专营店工作看板生成脚本（新装积分/新装折算/杠保/质态）。"""
import calendar
import json
import os
import openpyxl
from datetime import datetime, date
from collections import defaultdict

PROJ_DIR = "/Users/mr.g/Documents/Codex/Workspace/projects/project-002-personnel-work-benchmark"
DATA_DIR = os.path.join(PROJ_DIR, "data")
OUTPUT_DIR = os.path.join(PROJ_DIR, "docs")


def safe_float(v):
    if v is None:
        return None
    s = str(v).strip().lower()
    if s in ('', '-', '/', '#n/a', 'null', '<null>', 'none'):
        return None
    try:
        return float(v)
    except ValueError:
        return None


def _parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, int) and 19000000 <= v <= 21000000:
        try:
            return datetime.strptime(str(v), '%Y%m%d').date()
        except ValueError:
            return None
    if isinstance(v, str) and len(v) >= 10:
        for fmt in ('%Y-%m-%d', '%Y-%m-%d %H:%M:%S'):
            try:
                return datetime.strptime(v[:19] if fmt == '%Y-%m-%d %H:%M:%S' else v[:10], fmt).date()
            except ValueError:
                continue
    return None


def _list_month(fp):
    if not os.path.exists(fp):
        return None
    best = None
    try:
        wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
        for ws in wb.worksheets[:3]:
            date_cols = set()
            for r in range(1, 4):
                for c in range(1, min(ws.max_column, 60) + 1):
                    h = str(ws.cell(r, c).value or '').strip()
                    if h in ('录入时间', '统计日期', '竣工日期'):
                        date_cols.add(c)
            if not date_cols:
                continue
            for c in date_cols:
                for row in ws.iter_rows(min_row=2, max_row=30, min_col=c, max_col=c, values_only=True):
                    v = row[0]
                    m = None
                    if isinstance(v, (datetime, date)):
                        m = v.strftime('%Y-%m')
                    elif isinstance(v, int) and 20250101 <= v <= 20261231:
                        m = f"{v // 10000:04d}-{(v // 100) % 100:02d}"
                    elif isinstance(v, str):
                        s = v.strip()
                        if len(s) >= 7 and s[4] == '-' and s[:4].isdigit():
                            m = s[:7]
                        elif len(s) == 8 and s.isdigit() and 20250101 <= int(s) <= 20261231:
                            m = f"{int(s) // 10000:04d}-{(int(s) // 100) % 100:02d}"
                    if m and (not best or m > best):
                        best = m
        wb.close()
    except Exception:
        return None
    return best


def _infer_data_month():
    fp = os.path.join(DATA_DIR, "新装高套竣工清单.xlsx")
    if not os.path.exists(fp):
        return datetime.now().strftime('%Y-%m')
    wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
    latest = None
    try:
        ws = wb.active
        for row in ws.iter_rows(min_row=2, min_col=8, max_col=8, values_only=True):
            d = _parse_date(row[0])
            if d and d >= date(2026, 1, 1) and (not latest or d > latest):
                latest = d
    finally:
        wb.close()
    return latest.strftime('%Y-%m') if latest else datetime.now().strftime('%Y-%m')


def _header_cols(ws, aliases, rows=(1, 2, 3)):
    out = {}
    for r in rows:
        for c in range(1, ws.max_column + 1):
            key = aliases.get(str(ws.cell(r, c).value or '').strip())
            if key:
                out.setdefault(key, c)
    return out


def _last_date_str(fp, headers=('竣工日期', '统计日期', '录入时间'), skip=2):
    if not os.path.exists(fp):
        return '-'
    try:
        wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
    except Exception:
        return '-'
    best = None
    for ws in wb.worksheets[:3]:
        col = None
        for r in range(1, 4):
            for c in range(1, min(ws.max_column, 60) + 1):
                if str(ws.cell(r, c).value or '').strip() in headers:
                    col = c
                    break
            if col:
                break
        if not col:
            continue
        for row in ws.iter_rows(min_row=skip, max_row=30, min_col=col, max_col=col, values_only=True):
            d = _parse_date(row[0])
            if d and (not best or d > best):
                best = d
    wb.close()
    return best.strftime('%m/%d') if best else '-'


def fmt_score(v):
    if v is None:
        return '<td class="tr na">-</td>'
    cls = 'p' if v > 0 else ('n' if v < 0 else '')
    return f'<td class="tr {cls}">{v:.2f}</td>'


def fmt_int(v):
    if v is None:
        return '-'
    return str(int(v))


def fmt_mom(v):
    if v is None:
        return '<td class="tr na">-</td>'
    cls = 'p' if v >= 0 else 'n'
    return f'<td class="tr {cls}">{v*100:+.1f}%</td>'


def pct(v):
    if v is None:
        return '-'
    return f'{v*100:.1f}%'


def main():
    pd_json = json.load(open(os.path.join(DATA_DIR, "store_personnel.json"), encoding="utf-8"))
    personnel = pd_json["personnel"]
    target_month = str(pd_json.get("target_month", "") or "")
    benchmark = _infer_data_month()
    bench_y, bench_m = int(benchmark[:4]), int(benchmark[5:7])
    last_key = f"{bench_y}-{bench_m - 1:02d}" if bench_m > 1 else f"{bench_y - 1}-12"
    last_y, last_m = int(last_key[:4]), int(last_key[5:7])
    t0_key = benchmark.replace("-", "")
    t1_key = last_key.replace("-", "")
    cal_days = calendar.monthrange(bench_y, bench_m)[1]
    last_cal_days = calendar.monthrange(last_y, last_m)[1]
    gb_ok = _list_month(os.path.join(DATA_DIR, "杠保清单.xlsx")) == benchmark
    zt_ok = _list_month(os.path.join(DATA_DIR, "质态相关清单.xlsx")) == benchmark
    print(f"  专营店基准月份: {benchmark} 杠保={gb_ok} 质态={zt_ok}")

    # ---- 新装 / 上月新装 ----
    new_install = defaultdict(lambda: {"score": 0.0, "gaotao": 0.0})
    last_new = defaultdict(float)
    cur_dates, last_dates = [], []
    fp = os.path.join(DATA_DIR, "新装高套竣工清单.xlsx")
    wb = openpyxl.load_workbook(fp, data_only=True)
    ws = wb.active
    cols = _header_cols(ws, {"揽装人": "name", "套餐价值": "value", "折算后": "gaotao", "竣工日期": "date"})
    cn, cv, cg, cd = cols.get("name", 11), cols.get("value", 15), cols.get("gaotao", 26), cols.get("date", 8)
    tech = any(str(ws.cell(2, c).value or "").strip() == "sales_name" for c in range(1, ws.max_column + 1))
    for r in range(3 if tech else 2, ws.max_row + 1):
        name = str(ws.cell(r, cn).value or "").strip()
        if not name:
            continue
        d = _parse_date(ws.cell(r, cd).value)
        if d is not None and d.strftime("%Y-%m") != benchmark:
            continue
        new_install[name]["score"] += safe_float(ws.cell(r, cv).value) or 0
        new_install[name]["gaotao"] += safe_float(ws.cell(r, cg).value) or 0
        if d:
            cur_dates.append(d)
    wb.close()

    fp = os.path.join(DATA_DIR, "上月新装高套清单.xlsx")
    wb = openpyxl.load_workbook(fp, data_only=True)
    ws = wb.active
    for r in range(3, ws.max_row + 1):
        name = str(ws.cell(r, 11).value or "").strip()
        if not name:
            continue
        d = _parse_date(ws.cell(r, 8).value)
        if d is not None and d.strftime("%Y-%m") != last_key:
            continue
        last_new[name] += safe_float(ws.cell(r, 15).value) or 0
        if d:
            last_dates.append(d)
    wb.close()
    cur_days = (max(cur_dates) - min(cur_dates)).days + 1 if cur_dates else cal_days
    last_days = (max(last_dates) - min(last_dates)).days + 1 if last_dates else last_cal_days

    # ---- 杠保 ----
    gb = defaultdict(lambda: {"total": 0, "success": 0})
    if gb_ok:
        wb = openpyxl.load_workbook(os.path.join(DATA_DIR, "杠保清单.xlsx"), data_only=True)
        ws = wb.active
        for r in range(3, ws.max_row + 1):
            name = str(ws.cell(r, 8).value or "").strip()
            if not name or name == "sales_name":
                continue
            d = _parse_date(ws.cell(r, 4).value)
            if d is not None and d.strftime("%Y-%m") != benchmark:
                continue
            gb[name]["total"] += 1
            if (safe_float(ws.cell(r, 20).value) or 0) == 1:
                gb[name]["success"] += 1
        wb.close()

    # ---- 质态 T0/T1 ----
    zt = {}
    if zt_ok:
        wb = openpyxl.load_workbook(os.path.join(DATA_DIR, "质态相关清单.xlsx"), data_only=True)
        for sheet in wb.sheetnames:
            if sheet.startswith("融合质态T+0") or sheet.startswith("融合质态T+1"):
                ws = wb[sheet]
                for r in range(3, ws.max_row + 1):
                    name = str(ws.cell(r, 10).value or "").strip()
                    if not name:
                        continue
                    month = str(ws.cell(r, 3).value or "").strip()
                    rec = zt.setdefault(name, {"t0_notfull": 0, "t0_invalid": 0, "t0_notrust": 0, "t1_invalid": 0, "t1_notrust": 0, "t5_invalid": 0})
                    if month == t0_key:
                        if (safe_float(ws.cell(r, 5).value) or 0) == 0:
                            rec["t0_invalid"] += 1
                        if (safe_float(ws.cell(r, 7).value) or 0) == 0:
                            rec["t0_notrust"] += 1
                    elif month == t1_key:
                        if (safe_float(ws.cell(r, 5).value) or 0) == 0:
                            rec["t1_invalid"] += 1
                        if (safe_float(ws.cell(r, 7).value) or 0) == 0:
                            rec["t1_notrust"] += 1
            elif "未满卡" in sheet:
                ws = wb[sheet]
                for r in range(3, ws.max_row + 1):
                    name = str(ws.cell(r, 8).value or "").strip()
                    if not name or name == "sales_name":
                        continue
                    if str(ws.cell(r, 4).value or "").strip() in ("是", "1"):
                        continue
                    zt.setdefault(name, {"t0_notfull": 0, "t0_invalid": 0, "t0_notrust": 0, "t1_invalid": 0, "t1_notrust": 0, "t5_invalid": 0})["t0_notfull"] += 1
        wb.close()

    # ---- T+5 质态 ----
    t5_invalid = defaultdict(int)
    t5_date = "-"
    t5_path = os.path.join(DATA_DIR, "沙太T5质态清单.xlsx")
    t5_ok = os.path.exists(t5_path)
    if t5_ok:
        try:
            wb = openpyxl.load_workbook(t5_path, data_only=True)
            ws = wb["T5"] if "T5" in wb.sheetnames else wb.active
            hdr = {str(ws.cell(1, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
            c_acc, c_time = hdr.get("号码"), hdr.get("加载时间")
            c_prod, c_name, c_code, c_status = hdr.get("移动产品中类"), hdr.get("揽装人名称"), hdr.get("揽装人编码"), hdr.get("使用状态")
            code_to_name = {str(p["code"]).strip(): p["name"] for p in personnel}
            latest = None
            for r in range(2, ws.max_row + 1):
                if c_time:
                    d = _parse_date(ws.cell(r, c_time).value)
                    if d and (not latest or d > latest):
                        latest = d
                if str(ws.cell(r, c_prod).value or "").strip() not in ("后付费单产品", "融合"):
                    continue
                code = str(ws.cell(r, c_code).value or "").strip() if c_code else ""
                if code.endswith(".0"):
                    code = code[:-2]
                name = code_to_name.get(code) or (str(ws.cell(r, c_name).value or "").strip() if c_name else "")
                if not name:
                    continue
                status = str(ws.cell(r, c_status).value or "").strip()
                if status and status != "在用":
                    t5_invalid[name] += 1
            wb.close()
            t5_date = latest.strftime("%m/%d") if latest else "-"
        except Exception as e:
            print(f"  ⚠️ T+5质态读取失败: {e}")
            t5_ok = False

    # ---- 组装 ----
    rows = []
    for p in personnel:
        name = p["name"]
        ni = new_install.get(name, {})
        new_score = round(ni.get("score", 0), 2)
        new_gaotao = round(ni.get("gaotao", 0), 2)
        target_value = float(p.get("target_value", 0) or 1500)
        target_total = float(p.get("target_total", 0) or 0)
        last_score = round(last_new.get(name, 0), 2)
        mom = None
        if last_score and last_score != 0:
            mom = round((new_score / cur_days - last_score / last_days) / abs(last_score / last_days), 4)
        g = gb.get(name, {})
        z = zt.get(name, {"t0_notfull": 0, "t0_invalid": 0, "t0_notrust": 0, "t1_invalid": 0, "t1_notrust": 0, "t5_invalid": 0})
        rows.append({
            "name": name,
            "store": p.get("store", ""),
            "new_score": new_score,
            "target_value": target_value,
            "completion": round(new_score / target_value, 4) if target_value > 0 else None,
            "last_score": last_score,
            "mom": mom,
            "new_gaotao": new_gaotao,
            "target_total": target_total,
            "gaotao_rate": round(new_gaotao / target_total, 4) if target_total > 0 else None,
            "gb_success": g.get("success", 0) if gb_ok else None,
            "gb_total": g.get("total", 0) if gb_ok else None,
            "gb_rate": round(g.get("success", 0) / g["total"], 4) if gb_ok and g.get("total") else None,
            "t0_notfull": z.get("t0_notfull", 0) if zt_ok else None,
            "t0_invalid": z.get("t0_invalid", 0) if zt_ok else None,
            "t0_notrust": z.get("t0_notrust", 0) if zt_ok else None,
            "t1_invalid": z.get("t1_invalid", 0) if zt_ok else None,
            "t1_notrust": z.get("t1_notrust", 0) if zt_ok else None,
            "t5_invalid": t5_invalid.get(name, 0) if t5_ok else None,
        })

    stores = []
    for r in rows:
        if r["store"] not in stores:
            stores.append(r["store"])

    gb_date = _last_date_str(os.path.join(DATA_DIR, "杠保清单.xlsx")) if gb_ok else "-"
    zt_date = _last_date_str(os.path.join(DATA_DIR, "质态相关清单.xlsx")) if zt_ok else "-"
    new_date = _last_date_str(os.path.join(DATA_DIR, "新装高套竣工清单.xlsx"))
    date_status = f"新装~{new_date} 杠保~{gb_date} 质态{zt_date} T5质态~{t5_date} 目标月份~{target_month or '未设置'}"

    html = f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>专营店工作看板 - {benchmark}</title>
<style>
*{{margin:0;padding:0;box-sizing:border-box}}
body{{font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;background:#eef1f6;color:#1a1a2e;padding:20px}}
.page{{max-width:1400px;margin:0 auto}}
.topbar{{background:linear-gradient(135deg,#0d1b4a,#1a237e,#283593);color:#fff;padding:14px 24px;border-radius:10px;margin-bottom:16px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px}}
.topbar h1{{font-size:18px;font-weight:700;letter-spacing:1px}}
.topbar .meta{{font-size:12px;opacity:.85;display:flex;gap:10px;align-items:center}}
.topbar a{{color:#fff;border:1px solid rgba(255,255,255,.55);border-radius:6px;padding:3px 10px;font-size:12px;text-decoration:none}}
.date-status{{width:100%;font-size:10px;color:rgba(255,255,255,.75);margin-top:5px;border-top:1px solid rgba(255,255,255,.12);padding-top:4px}}
.panel{{background:#fff;border-radius:10px;box-shadow:0 1px 6px rgba(0,0,0,.05);overflow:hidden;margin-bottom:14px}}
.store-header{{background:#e8eaf6;padding:9px 14px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap}}
.store-header .name{{font-size:14px;font-weight:700;color:#1a237e}}
.store-header .sum{{font-size:11px;color:#555}}
.tbl-wrap{{overflow-x:auto}}
table{{width:100%;border-collapse:collapse;font-size:11.5px;min-width:1150px}}
th{{background:#e8eaf6;color:#1a237e;font-weight:600;padding:6px;text-align:center;font-size:11px;border-right:1px solid #ddd;border-bottom:2px solid #9fa8da;white-space:nowrap}}
th:last-child{{border-right:none}}
td{{padding:5px 6px;border-bottom:1px solid #f0f0f0;text-align:center;white-space:nowrap}}
tr:hover td{{background:#f8f9ff}}
.tl{{text-align:left}}
.tr{{text-align:right;font-variant-numeric:tabular-nums;font-family:'Menlo',monospace;font-size:11px}}
.p{{color:#2e7d32}}.n{{color:#c62828}}.na{{color:#ccc}}
.hl-name{{font-weight:600;color:#1a237e}}
.cat-header{{background:#283593!important;color:#fff!important;font-size:11px;letter-spacing:1px}}
.cat-sub{{background:#e8eaf6!important;font-size:10px;color:#1a237e;font-weight:600;border-bottom:2px solid #9fa8da!important}}
.rate-bg{{display:inline-block;padding:2px 6px;border-radius:4px;font-weight:600}}
.rate-high{{background:#e8f5e9;color:#2e7d32}}
.rate-mid{{background:#fff3e0;color:#e65100}}
.rate-low{{background:#fce4ec;color:#c62828}}
.warn-cell{{background:#ffecb3;color:#e65100;font-weight:700}}
.footer{{text-align:center;font-size:11px;color:#bbb;margin:16px 0 4px}}
</style>
</head>
<body>
<div class="page">
<div class="topbar">
  <h1>🏪 专营店工作看板</h1>
  <div class="meta">
    <span>📅 {benchmark}</span>
    <span>👤 {len(rows)} 人</span>
    <span>🏬 {len(stores)} 家门店</span>
    <a href="personnel-dashboard.html">← 沙太人员看板</a>
  </div>
  <div class="date-status">📡 {date_status}</div>
</div>
'''

    for store in stores:
        group = [r for r in rows if r["store"] == store]
        total_score = sum(r["new_score"] for r in group)
        reached = sum(1 for r in group if r["completion"] is not None and r["completion"] >= 1)
        avg_rate = sum(r["completion"] or 0 for r in group) / len(group) if group else 0
        html += f'''<div class="panel">
<div class="store-header">
  <span class="name">{store}</span>
  <span class="sum">新装积分合计 <b>{total_score:.1f}</b> · 达标 {reached}/{len(group)} 人 · 平均完成率 {avg_rate*100:.1f}%</span>
</div>
<div class="tbl-wrap"><table>
<thead>
<tr class="cat-header">
  <th rowspan="2">姓名</th>
  <th colspan="5">① 新装积分</th>
  <th colspan="3">② 增存高套（看新装）</th>
  <th colspan="3">③ 杠保</th>
  <th colspan="6">④ 质态相关</th>
</tr>
<tr class="cat-sub">
  <th>新装积分</th><th>目标</th><th>完成率</th><th>上月</th><th>环比</th>
  <th>新装折算</th><th>高套目标</th><th>完成率</th>
  <th>杠保成功量</th><th>总业务量</th><th>成功率</th>
  <th>T0未满卡</th><th>T0无效</th><th>T0无托收</th><th>T1无效</th><th>T1无托收</th><th>T5异常</th>
</tr>
</thead><tbody>
'''
        for r in group:
            rate = r["completion"]
            rate_cls = 'rate-high' if rate and rate >= 0.8 else ('rate-mid' if rate and rate >= 0.5 else 'rate-low')
            rate_html = f'<span class="rate-bg {rate_cls}">{pct(rate)}</span>' if rate is not None else '-'
            gr = r["gaotao_rate"]
            gr_html = f'<span class="rate-bg {"rate-high" if gr >= 0.8 else ("rate-mid" if gr >= 0.5 else "rate-low")}">{pct(gr)}</span>' if gr is not None else '<span class="na">-</span>'
            gb_rate_html = f'<span class="rate-bg {"rate-high" if r["gb_rate"] >= 0.5 else ("rate-mid" if r["gb_rate"] >= 0.2 else "rate-low")}">{pct(r["gb_rate"])}</span>' if r["gb_rate"] is not None else '<span class="na">-</span>'
            gt_txt = f'{r["target_total"]:.1f}' if r["target_total"] else '-'
            html += f'''<tr>
<td class="tl hl-name">{r["name"]}</td>
{fmt_score(r["new_score"])}
<td class="tr">{r["target_value"]:.1f}</td>
<td class="tr">{rate_html}</td>
{fmt_score(r["last_score"])}
{fmt_mom(r["mom"])}
{fmt_score(r["new_gaotao"])}
<td class="tr">{gt_txt}</td>
<td class="tr">{gr_html}</td>
<td class="tr">{fmt_int(r["gb_success"])}</td>
<td class="tr">{fmt_int(r["gb_total"])}</td>
<td class="tr">{gb_rate_html}</td>
<td class="tr{" warn-cell" if (r["t0_notfull"] or 0) > 0 else ""}">{fmt_int(r["t0_notfull"])}</td>
<td class="tr{" warn-cell" if (r["t0_invalid"] or 0) > 0 else ""}">{fmt_int(r["t0_invalid"])}</td>
<td class="tr{" warn-cell" if (r["t0_notrust"] or 0) > 0 else ""}">{fmt_int(r["t0_notrust"])}</td>
<td class="tr{" warn-cell" if (r["t1_invalid"] or 0) > 0 else ""}">{fmt_int(r["t1_invalid"])}</td>
<td class="tr{" warn-cell" if (r["t1_notrust"] or 0) > 0 else ""}">{fmt_int(r["t1_notrust"])}</td>
<td class="tr{" warn-cell" if (r["t5_invalid"] or 0) > 0 else ""}">{fmt_int(r["t5_invalid"])}</td>
</tr>'''
        html += '</tbody></table></div></div>'

    html += '''
<div class="panel" style="padding:10px 14px;font-size:11px;color:#666;">
  <b>说明：</b>专营店新装积分目标默认 1500 分，完成率=新装积分/目标，环比按日均计算；增存高套仅看新装折算；杠保为成功量/总业务量/成功率；质态含 T0/T1 异常及 T+5 异常。
</div>
<div class="footer">专营店工作看板 · 数据来自月度清单</div>
</div>
</body>
</html>'''

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    out = os.path.join(OUTPUT_DIR, "store_dashboard.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"\n✅ 专营店看板已生成: {out}")
    print(f"   文件大小: {os.path.getsize(out) / 1024:.0f} KB")


if __name__ == "__main__":
    main()
