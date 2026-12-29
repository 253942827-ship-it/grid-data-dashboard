#!/usr/bin/env python3
"""人员数据看板自动更新"""
import os, sys, time, json, imaplib, email, re, subprocess, datetime, shutil, openpyxl, base64, urllib.error, urllib.request
from email.header import decode_header
from datetime import datetime as dt, date
import update_shangke

CONFIG = "/Users/mr.g/Documents/Codex/Workspace/projects/project-005-broadband-distribution-system/src/email_config.json"
DATA_DIR = "/Users/mr.g/Documents/Codex/Workspace/projects/project-002-personnel-work-benchmark/data"
PROJ_DIR = "/Users/mr.g/Documents/Codex/Workspace/projects/project-002-personnel-work-benchmark"
WS_DIR = "/Users/mr.g/Documents/Codex/Workspace"
BACKUP_DIR = os.path.join(PROJ_DIR, "data_archive")

def ds(s):
    if not s: return ''
    parts = decode_header(s)
    return ''.join([p.decode(c or 'utf-8', errors='replace') if isinstance(p, bytes) else str(p) for p, c in parts])

def fetch_headers(conn, mids):
    """批量获取邮件头，避免逐封请求触发邮箱服务端连接限制。"""
    status, data = conn.fetch(b','.join(mids), '(BODY.PEEK[HEADER.FIELDS (SUBJECT FROM DATE)])')
    if status != 'OK':
        return {}
    headers = {}
    for item in data:
        if isinstance(item, tuple) and len(item) > 1:
            seq = int(item[0].split(b' ', 1)[0])
            headers[seq] = email.message_from_bytes(item[1])
    return headers

def connect_inbox(cfg):
    """建立只读收件箱连接，下载大附件时保留足够读超时。"""
    conn = imaplib.IMAP4_SSL(cfg['imap_server'], cfg['imap_port'], timeout=180)
    conn.login(cfg['email'], cfg['password'])
    status, _ = conn.select('INBOX', readonly=True)
    if status != 'OK':
        raise RuntimeError(f"打开收件箱失败: {status}")
    return conn

def fetch_message(cfg, mid, attempts=4):
    """下载完整邮件；邮箱服务端偶发 EOF 时通过新连接重试。"""
    last_error = None
    for attempt in range(1, attempts + 1):
        conn = None
        try:
            conn = connect_inbox(cfg)
            status, data = conn.fetch(mid, '(RFC822)')
            if status != 'OK':
                raise RuntimeError(f"FETCH 状态异常: {status}")
            for item in data:
                if isinstance(item, tuple) and len(item) > 1:
                    return item[1]
            raise RuntimeError("FETCH 未返回邮件正文")
        except Exception as e:
            last_error = e
            if attempt < attempts:
                time.sleep(attempt * 2)
        finally:
            if conn is not None:
                try:
                    conn.logout()
                except Exception:
                    pass
    raise RuntimeError(f"邮件 {mid.decode(errors='ignore')} 下载失败: {last_error}")

def match_target(orig):
    name = re.sub(r'[（(]\d+[）)]', '', orig)
    name = re.sub(r'^\d+', '', name).strip()
    for kw, t in {'沙太质态':'沙太T5质态清单.xlsx','新装高套':'新装高套竣工清单.xlsx','存量高套':'存量高套竣工清单.xlsx',
        '关键一单':'关键一单清单.xlsx','杠保':'杠保清单.xlsx','质态':'质态相关清单.xlsx',
        '宽带离网':'宽带离网清单.xlsx'}.items():
        if kw in name: return t
    return None

def attach_date_token(fn):
    """从附件名解析日期：返回 (kind, 'YYYY-MM-DD' 或 'YYYY-MM')。"""
    m = re.search(r'[（(](\d{4}|\d{6}|\d{8})[）)]', fn)
    if not m:
        m = re.match(r'^(\d{4}|\d{6}|\d{8})', fn)
    if not m:
        m = re.search(r'_(\d{6}|\d{8})(?:\.|$)', fn)
    if not m:
        m = re.search(r'(20\d{2})(0[1-9]|1[0-2])\.xlsx$', fn, re.I)
    if not m:
        return None
    if m.lastindex == 2:
        return ('month', f"{m.group(1)}-{m.group(2)}")
    t = m.group(1)
    if len(t) == 8:
        try:
            return ('day', dt.strptime(t, '%Y%m%d').strftime('%Y-%m-%d'))
        except ValueError:
            return None
    if len(t) == 6:
        try:
            return ('month', dt.strptime(t, '%Y%m').strftime('%Y-%m'))
        except ValueError:
            return None
    mm, dd = int(t[:2]), int(t[2:])
    if 1 <= mm <= 12 and 1 <= dd <= 31:
        return ('day', f"{dt.now().year}-{mm:02d}-{dd:02d}")
    return None

def classify_attachment(fn):
    """区分当月清单与上月整月文件，返回 (目标文件名, 日期信息)。"""
    base = match_target(fn)
    if not base:
        return None, None
    info = attach_date_token(fn)
    if base == '沙太T5质态清单.xlsx':
        return base, info
    if info and info[0] == 'month':
        if base == '新装高套竣工清单.xlsx':
            return '上月新装高套清单.xlsx', info
        if base == '存量高套竣工清单.xlsx':
            return '上月存量高套清单.xlsx', info
        return None, info
    return base, info

def get_data_month(fp):
    """读取文件的最新数据月份"""
    try:
        wb = openpyxl.load_workbook(fp, data_only=True)
        ws = wb.active
        # 找日期列
        for col in range(1, min(ws.max_column+1, 20)):
            h = str(ws.cell(1, col).value or '').strip()
            if '日期' in h:
                for r in range(2, min(ws.max_row+1, 10)):
                    dv = ws.cell(r, col).value
                    if isinstance(dv, (dt, date)):
                        wb.close()
                        return dv.month if isinstance(dv, date) else dv.date().month
                    elif isinstance(dv, int) and dv > 20260000:
                        wb.close()
                        return int(str(dv)[4:6])
        wb.close()
    except: pass
    return None

def get_file_month(fp):
    """返回清单文件报表日期列的最新月份（YYYY-MM），无日期或文件缺失返回 None。"""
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
                    if isinstance(v, (dt, date)):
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

def github_api_request(method, path, token, payload=None):
    req = urllib.request.Request(
        'https://api.github.com' + path,
        method=method,
        data=json.dumps(payload).encode('utf-8') if payload is not None else None,
        headers={
            'Authorization': 'Bearer ' + token,
            'Accept': 'application/vnd.github+json',
            'User-Agent': 'personnel-dashboard-automation',
            'Content-Type': 'application/json',
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return json.loads(resp.read().decode('utf-8')), None
    except urllib.error.HTTPError as e:
        return None, f"HTTP {e.code}: {e.read().decode('utf-8', 'replace')}"
    except Exception as e:
        return None, str(e)

def publish_via_github_api(files):
    remote_url = subprocess.check_output(
        ['git', '-C', WS_DIR, 'config', '--get', 'remote.origin.url'],
        text=True,
    ).strip()
    token = remote_url.split('https://', 1)[1].split('@', 1)[0]
    repo = remote_url.split('github.com/', 1)[1].removesuffix('.git')
    repo_path = '/repos/' + repo

    head, err = github_api_request('GET', repo_path + '/commits/main', token)
    if err:
        raise RuntimeError(f"获取远端 main 失败: {err}")

    entries = []
    for src, dst in files:
        with open(os.path.join(WS_DIR, src), 'rb') as f:
            content = f.read()
        blob, err = github_api_request(
            'POST', repo_path + '/git/blobs', token,
            {'content': base64.b64encode(content).decode('ascii'), 'encoding': 'base64'},
        )
        if err:
            raise RuntimeError(f"上传 {dst} blob 失败: {err}")
        entries.append({'path': dst, 'mode': '100644', 'type': 'blob', 'sha': blob['sha']})

    tree, err = github_api_request(
        'POST', repo_path + '/git/trees', token,
        {'base_tree': head['commit']['tree']['sha'], 'tree': entries},
    )
    if err:
        raise RuntimeError(f"创建 tree 失败: {err}")

    commit, err = github_api_request(
        'POST', repo_path + '/git/commits', token,
        {
            'message': f"自动更新 {dt.now().strftime('%Y-%m-%d')}",
            'tree': tree['sha'],
            'parents': [head['sha']],
        },
    )
    if err:
        raise RuntimeError(f"创建 commit 失败: {err}")

    ref, err = github_api_request(
        'PATCH', repo_path + '/git/refs/heads/main', token,
        {'sha': commit['sha'], 'force': False},
    )
    if err:
        raise RuntimeError(f"更新 main 失败: {err}")
    print(f"  ✅ GitHub API 上传成功: {ref['object']['sha']}")

def main():
    today = dt.now()
    print(f"=== 自动更新 {today.strftime('%Y-%m-%d %H:%M')} ===")
    
    # 先保存当前数据为备份（防止下载到旧数据）
    tmp_backup = {}
    for f in ['新装高套竣工清单.xlsx','存量高套竣工清单.xlsx','关键一单清单.xlsx',
              '杠保清单.xlsx','质态相关清单.xlsx','宽带离网清单.xlsx','沙太T5质态清单.xlsx']:
        fp = os.path.join(DATA_DIR, f)
        if os.path.exists(fp):
            tmp_backup[f] = open(fp, 'rb').read()
    backup_month = get_data_month(os.path.join(DATA_DIR, '新装高套竣工清单.xlsx'))
    
    # 连接邮箱下载
    cfg = json.load(open(CONFIG))
    conn = None
    try:
        conn = connect_inbox(cfg)
        status, mids = conn.search(None, 'ALL')
        if status != 'OK': print("❌ 搜索失败"); return 1
        all_ids = mids[0].split()
        # 按数据日期选最新版本：区分当月日报（0907）与上月整月文件（202608）
        candidates = {}
        current_targets = {
            '新装高套竣工清单.xlsx', '存量高套竣工清单.xlsx', '关键一单清单.xlsx',
            '杠保清单.xlsx', '质态相关清单.xlsx', '宽带离网清单.xlsx',
        }
        subject_keywords = ('新装高套', '存量高套', '关键一单', '杠保', '质态', '宽带离网')
        recent_ids = list(reversed(all_ids[-120:]))
        headers = {}
        for start in range(0, len(recent_ids), 40):
            chunk = recent_ids[start:start + 40]
            headers.update(fetch_headers(conn, chunk))
        try:
            conn.logout()
        except Exception:
            pass
        conn = None
        for idx, mid in enumerate(recent_ids):
            header = headers.get(int(mid))
            if not header:
                continue
            subject = ds(header.get('Subject', ''))
            if not any(kw in subject for kw in subject_keywords):
                continue
            try:
                message_bytes = fetch_message(cfg, mid)
            except Exception as e:
                print(f"  ⚠️ 跳过邮件 {mid.decode(errors='ignore')}: {e}")
                continue
            msg = email.message_from_bytes(message_bytes)
            if not msg.is_multipart():
                continue
            for part in msg.walk():
                if part.get_content_maintype() == 'multipart':
                    continue
                fn = ds(part.get_filename())
                if not fn:
                    continue
                target, info = classify_attachment(fn)
                if not target:
                    continue
                date_str = info[1] if info else ''
                rank = (date_str, -idx)
                if target not in candidates or rank > candidates[target][0]:
                    payload = part.get_payload(decode=True)
                    if payload:
                        candidates[target] = (rank, fn, payload)
            if current_targets.issubset(candidates) and ('沙太T5质态清单.xlsx' in candidates or idx >= 60):
                break
        for target, (rank, fn, payload) in candidates.items():
            fp = os.path.join(DATA_DIR, target)
            if target.startswith('上月') and os.path.exists(fp):
                old_month = get_file_month(fp)
                if old_month:
                    archive = os.path.join(DATA_DIR, target.replace('.xlsx', f"_{old_month.replace('-', '')}.xlsx"))
                    if not os.path.exists(archive):
                        shutil.copy2(fp, archive)
                        print(f"  📦 归档旧上月文件: {os.path.basename(archive)}")
            with open(fp, 'wb') as f:
                f.write(payload)
            print(f'  ✅ {target} <- {fn} ({len(payload)/1024:.0f}KB)')
            if target == '沙太T5质态清单.xlsx':
                m = (rank[0] or '')[:7] or dt.now().strftime('%Y-%m')
                arc = os.path.join(DATA_DIR, f"沙太T5质态清单_{m.replace('-', '')}.xlsx")
                if not os.path.exists(arc):
                    shutil.copy2(fp, arc)
        if conn is not None:
            try:
                conn.logout()
            except Exception as e:
                print(f"  ⚠️ 邮箱连接关闭异常，已保留下载结果: {e}")
    except Exception as e:
        print(f"❌ 邮箱下载失败: {e}")
        if conn is not None:
            try:
                conn.logout()
            except Exception:
                pass
        # 恢复备份
        for fname, content in tmp_backup.items():
            with open(os.path.join(DATA_DIR, fname), 'wb') as f:
                f.write(content)
        print("  已恢复原始数据")
    
    # ★ 月份检查：只回退比原备份更旧的数据，月初允许使用上月清单
    test_file = os.path.join(DATA_DIR, '新装高套竣工清单.xlsx')
    data_month = get_data_month(test_file)
    if data_month and backup_month and data_month < backup_month:
        print(f"⚠️ 检测到下载了 {data_month}月数据（原备份为{backup_month}月），恢复为备份数据")
        for fname, content in tmp_backup.items():
            with open(os.path.join(DATA_DIR, fname), 'wb') as f:
                f.write(content)
        # 如果备份也是旧数据，尝试从存档恢复
        if get_data_month(test_file) and backup_month and get_data_month(test_file) < backup_month:
            archive_dir = os.path.join(BACKUP_DIR, f"2026-{backup_month:02d}")
            if os.path.exists(archive_dir):
                for fn in os.listdir(archive_dir):
                    if fn.endswith('.xlsx'):
                        shutil.copy2(os.path.join(archive_dir, fn), os.path.join(DATA_DIR, fn))
                print(f"✅ 从存档 {archive_dir} 恢复数据")

    # ★ 清单月份一致性：以新装竣工清单月份为基准，其他清单跨月则回退或留空
    bench_month = get_data_month(os.path.join(DATA_DIR, '新装高套竣工清单.xlsx'))
    if bench_month:
        expected = f"2026-{bench_month:02d}"
        for f in ['新装高套竣工清单.xlsx', '存量高套竣工清单.xlsx', '关键一单清单.xlsx',
                  '杠保清单.xlsx', '质态相关清单.xlsx', '宽带离网清单.xlsx']:
            fp = os.path.join(DATA_DIR, f)
            if not os.path.exists(fp):
                continue
            fm = get_file_month(fp)
            if fm is None or fm == expected:
                continue
            print(f"⚠️ {f} 数据月份 {fm} 与基准 {expected} 不一致")
            restored = False
            if f in tmp_backup:
                tmp = os.path.join(DATA_DIR, '_monthcheck_tmp.xlsx')
                with open(tmp, 'wb') as t:
                    t.write(tmp_backup[f])
                if get_file_month(tmp) == expected:
                    shutil.move(tmp, fp)
                    restored = True
                    print("  ✅ 已回退到基准月份版本（原备份）")
                else:
                    os.remove(tmp)
            if not restored:
                arc = os.path.join(BACKUP_DIR, expected, f)
                if os.path.exists(arc) and get_file_month(arc) == expected:
                    shutil.copy2(arc, fp)
                    restored = True
                    print(f"  ✅ 已从存档回退: {arc}")
            if not restored:
                dated = os.path.join(DATA_DIR, f.replace('.xlsx', f'_{expected.replace("-", "")}.xlsx'))
                if os.path.exists(dated) and get_file_month(dated) == expected:
                    shutil.copy2(dated, fp)
                    restored = True
                    print(f"  ✅ 已从按月归档回退: {dated}")
            if not restored:
                print(f"  ⚠️ 无{expected}月版本，保留当前文件，看板对应板块将留空")

    # 商客发展情况：下载最新全渠道做商客战报并提取
    print("🔄 商客发展情况...")
    try:
        sk_rc = update_shangke.main(download=True)
        if sk_rc != 0:
            print("  ⚠️ 商客战报无更新，继续使用现有数据")
    except Exception as e:
        print(f"  ⚠️ 商客战报处理失败: {e}")
    
    # 生成看板
    gen_failed = False
    for gen in ['generate_dashboard.py', 'generate_tangxia.py', 'generate_personal.py', 'generate_store.py']:
        fp = os.path.join(PROJ_DIR, 'src', gen)
        print(f"🔄 {gen}...")
        try:
            r = subprocess.run(['python3', fp], capture_output=True, text=True, timeout=120)
        except subprocess.TimeoutExpired:
            print(f"❌ {gen} 生成超时")
            gen_failed = True
            continue
        if r.returncode != 0:
            gen_failed = True
            print(f"❌ {gen}: {r.stderr[-200:]}")
        else:
            print(r.stdout[-80:])
    if gen_failed:
        print("❌ 看板生成失败，未上传 GitHub Pages")
        return 1
    
    # 上传GitHub：基于远端 main 创建非强制提交，避免 force push 覆盖网格看板提交
    print("📤 上传到 GitHub Pages...")
    try:
        shutil.copy2(
            os.path.join(PROJ_DIR, 'docs', 'dashboard.html'),
            os.path.join(WS_DIR, 'docs', 'personnel-dashboard.html'),
        )
        shutil.copy2(
            os.path.join(PROJ_DIR, 'docs', 'tangxia_dashboard.html'),
            os.path.join(WS_DIR, 'docs', 'tangxia_dashboard.html'),
        )
        shutil.copy2(
            os.path.join(PROJ_DIR, 'docs', 'personal.html'),
            os.path.join(WS_DIR, 'docs', 'personal.html'),
        )
        shutil.copy2(
            os.path.join(PROJ_DIR, 'docs', 'store_dashboard.html'),
            os.path.join(WS_DIR, 'docs', 'store_dashboard.html'),
        )
        publish_via_github_api([
            ('docs/personnel-dashboard.html', 'docs/personnel-dashboard.html'),
            ('docs/tangxia_dashboard.html', 'docs/tangxia_dashboard.html'),
            ('docs/personal.html', 'docs/personal.html'),
            ('docs/store_dashboard.html', 'docs/store_dashboard.html'),
        ])
    except Exception as e:
        print(f"❌ GitHub API 上传失败: {e}")
        return 1
    print("  ✅ GitHub API 上传成功")
    return 0

if __name__ == '__main__':
    sys.exit(main())
