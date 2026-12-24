#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
K Bank 看板 · 从 Excel 同步 GAP / Action item 到 Firebase
用法：python3 sync_excel.py
"""

import json, sys, re, zipfile, urllib.request, urllib.error
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta

# ============ 配置 ============
EXCEL_PATH = '/Users/danafeng/Desktop/HSG/K Bank/【HSG】KBank GAP 差异需求文档_20261224_cleaned.xlsx'
API_BASE = "https://hisun--k-bank-default-rtdb.asia-southeast1.firebasedatabase.app"
GAPS_URL = f"{API_BASE}/kbank-gaps.json"
ACTIONS_URL = f"{API_BASE}/kbank-actions.json"
STATUS_URL = f"{API_BASE}/kbank-status.json"

ns = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

# 模块名归一（和 index.html 的 MODULE_ALIASES 保持一致）
MODULE_ALIASES = {
    'gl': 'General Ledger',
    'generalledger': 'General Ledger',
    'credit': 'Credit &Collateral',
    'creditcollateral': 'Credit &Collateral',
}

def norm_module(m):
    raw = str(m or '').strip()
    if not raw:
        return ''
    key = raw.lower().replace(' ', '').replace('&', '').replace('_', '').replace('-', '')
    return MODULE_ALIASES.get(key, raw)

# Excel 序列号 → YYYY-MM-DD
def excel_date(s):
    if not s or s.strip() == '':
        return ''
    try:
        n = float(s)
        if n < 30000 or n > 60000:
            return str(s)
        return (datetime(1899, 12, 30) + timedelta(days=int(n))).strftime('%Y-%m-%d')
    except (ValueError, TypeError):
        return str(s).strip()

def fb_put(url, data):
    body = json.dumps(data, ensure_ascii=False).encode('utf-8')
    req = urllib.request.Request(url, data=body, method='PUT',
                                  headers={'Content-Type': 'application/json; charset=utf-8'})
    with urllib.request.urlopen(req) as r:
        return r.status

def fb_get(url):
    req = urllib.request.Request(url)
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read().decode())

# ============ 解析 Excel ============
def parse_xlsx(path):
    with zipfile.ZipFile(path) as z:
        # shared strings
        shared = []
        try:
            ss = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in ss.findall('main:si', ns):
                t = si.find('main:t', ns)
                if t is not None:
                    shared.append(t.text or '')
                else:
                    shared.append(''.join(r.find('main:t', ns).text or ''
                                          for r in si.findall('main:r', ns)))
        except KeyError:
            pass

        wb = ET.fromstring(z.read('xl/workbook.xml'))
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rid_to_target = {r.get('Id'): r.get('Target') for r in rels}
        sheets = wb.find('main:sheets', ns)

        def read_sheet(target):
            ws = ET.fromstring(z.read(target))
            rows = []
            for row in ws.find('main:sheetData', ns).findall('main:row', ns):
                row_vals = {}
                for c in row.findall('main:c', ns):
                    ref = c.get('r')
                    col = re.match(r'[A-Z]+', ref).group()
                    t = c.get('t')
                    v = c.find('main:v', ns)
                    val = ''
                    if t == 's' and v is not None:
                        idx = int(v.text)
                        val = shared[idx] if idx < len(shared) else ''
                    elif t == 'inlineStr':
                        tis = c.find('main:is', ns)
                        if tis is not None:
                            t2 = tis.find('main:t', ns)
                            val = t2.text if t2 is not None else ''
                    elif v is not None:
                        val = v.text or ''
                    row_vals[col] = val
                if row_vals:
                    rows.append(row_vals)
            return rows

        result = {}
        for s in sheets:
            name = s.get('name')
            if name not in ['Gap Requirement List', 'Gap Action item', 'Status Overview']:
                continue
            rid = s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
            target = rid_to_target[rid]
            if not target.startswith('xl/'):
                target = 'xl/' + target
            result[name] = read_sheet(target)

        return result

# ============ GAP 解析 ============
def parse_gaps(rows):
    """rows[0]=表头, rows[1:]=数据"""
    gaps = []
    for r in rows[1:]:
        # A=Module, B=Gap ID, C=REQ No, D=Raised Date, E=Support,
        # F=Requirement Description, G=Customization, H=HSG BA,
        # I=pending action, J=Action Item ID, K=system design solution,
        # L=English Solution, N=Screenshots, P=UseCase, Q=Scope,
        # R=Complexity, S=Status, T=HSG Owner, U=Phase, V=mandays,
        # W=Actual mandays, X=Remark, Y=docNo, Z=planSubmitDate,
        # AA=confirmDate, AB=uatDate, AC=contractNo, AD=remark2, AE=devComplexity
        if not r.get('A', '').strip():
            continue
        gap = {
            'module':        norm_module(r.get('A', '')),
            'gapId':         r.get('B', '').strip(),
            'reqNo':         r.get('C', '').strip(),
            'raisedDate':    excel_date(r.get('D', '')),
            'support':       r.get('E', '').strip(),
            'description':   r.get('F', '').strip(),
            'customization': r.get('G', '').strip(),
            'ba':            r.get('H', '').strip(),
            'pendingAction': r.get('I', '').strip(),
            'actionIds':     r.get('J', '').strip(),
            'solutionCn':    r.get('K', '').strip(),
            'solutionEn':    r.get('L', '').strip(),
            'imageDemo':     r.get('N', '').strip(),
            'useCase':       r.get('P', '').strip(),
            'scope':         r.get('Q', '').strip(),
            'complexity':    r.get('R', '').strip(),
            'status':        r.get('S', '').strip(),
            'hsgOwner':      r.get('T', '').strip(),
            'phase':         r.get('U', '').strip(),
            'mandays':       r.get('V', '').strip(),
            'actualMandays': r.get('W', '').strip(),
            'remark':        r.get('X', '').strip(),
            'docNo':         r.get('Y', '').strip(),
            'planSubmitDate': excel_date(r.get('Z', '')),
            'confirmDate':   excel_date(r.get('AA', '')),
            'uatDate':       excel_date(r.get('AB', '')),
            'contractNo':    r.get('AC', '').strip(),
            'remark2':       r.get('AD', '').strip(),
            'devComplexity': r.get('AE', '').strip(),
        }
        gaps.append(gap)
    return gaps

# ============ Action 解析 ============
def parse_actions(rows):
    """rows[0]=表头, rows[1:]=数据"""
    actions = []
    for r in rows[1:]:
        # A=Action ID, B=Module, C=Req ID, D=Req Description,
        # E=Action Item, F=Follow-up Required, G=Owner, H=Department,
        # I=Contact Person, J=Developer, K=Logged Date, L=Target Date,
        # M=Priority, N=Status, O=Remark, P=Remark, Q=IF Duplicate
        if not r.get('A', '').strip():
            continue
        act = {
            'actionId':      r.get('A', '').strip(),
            'module':        norm_module(r.get('B', '')),
            'reqId':         r.get('C', '').strip(),
            'reqDescription': r.get('D', '').strip(),
            'content':       r.get('E', '').strip(),
            'followUp':      r.get('F', '').strip(),
            'owner':         r.get('G', '').strip(),
            'department':    r.get('H', '').strip(),
            'contact':       r.get('I', '').strip(),
            'developer':     r.get('J', '').strip(),
            'loggedDate':    excel_date(r.get('K', '')),
            'targetDate':    excel_date(r.get('L', '')),
            'priority':      r.get('M', '').strip(),
            'status':        r.get('N', '').strip(),
            'remark':        r.get('O', '').strip(),
            'remark2':       r.get('P', '').strip(),
            'duplicate':     r.get('Q', '').strip(),
        }
        actions.append(act)
    return actions

# ============ Status Overview 两张汇总表解析 ============
# 中文模块名 → 看板统一英文名（与其余模块保持一致）
SO_MODULE_MAP = {
    '存款': 'Deposit', '外汇': 'FX', '外汇报表': 'FX Report', '客户信息': 'CIF',
    '总账': 'General Ledger', '信贷额度抵押': 'Credit &Collateral', '公共': 'Common',
    '支付': 'Payment', '资金': 'Treasury&MM', '贸融': 'Trade Finance',
    '贸易融资': 'Trade Finance', '债券': 'Bond',
    'CIF': 'CIF', 'Common': 'Common', 'Credit': 'Credit &Collateral',
    'Deposit': 'Deposit', 'FX': 'FX', 'GL': 'General Ledger',
    'FX Report': 'FX Report', 'Payment': 'Payment',
}

# 第一张表列位：B=模块 C=总需求项 D=GAP项 E=待澄清 F=取消/重复 G=待设计 H=已完成 I=已完GAP文档
SO_REQ_COLS = {
    'total': 'C', 'gap': 'D', 'pendingAction': 'E', 'cancel': 'F',
    'pendingSA': 'G', 'solution': 'H', 'gapDoc': 'I',
}
# 第二张表列位：B=模块 C=Total Items D=Supported E=Customization F=Pending Bank G=Dropped
SO_FS_COLS = {
    'total': 'C', 'supported': 'D', 'customization': 'E',
    'pendingBank': 'F', 'dropped': 'G',
}


def _so_num(v):
    s = str(v or '').strip().replace(',', '')
    try:
        return int(float(s))
    except (ValueError, TypeError):
        return 0


def parse_status_overview(rows, updated_at):
    """从 Status Overview sheet 抽出两张汇总表（按表头定位，不依赖固定行号）"""
    req_rows, fs_rows = [], []
    mode = None
    fs_date = ''
    last_date = ''

    for r in rows:
        joined = ' '.join(str(v) for v in r.values())
        if '总需求项' in joined:
            mode = 'req'
            continue
        if 'Total Items' in joined:
            mode = 'fs'
            fs_date = last_date
            continue
        if mode is None:
            continue

        name = str(r.get('B', '')).strip()
        if not name:
            continue
        # 表格之间的日期单元格（Excel 序列号）→ 记为下一张表的统计日期
        if re.fullmatch(r'\d{5}', name):
            last_date = excel_date(name)
            continue
        module = SO_MODULE_MAP.get(name, name)

        if mode == 'req':
            # 表一 8 列结构，缺列视为 0；全 0 行（如贸融空行）跳过
            item = {'module': module, 'moduleCn': name}
            for k, col in SO_REQ_COLS.items():
                item[k] = _so_num(r.get(col, ''))
            if item['total'] or item['gap']:
                req_rows.append(item)
        else:
            item = {'module': module, 'moduleCn': name}
            for k, col in SO_FS_COLS.items():
                item[k] = _so_num(r.get(col, ''))
            if item['total']:
                fs_rows.append(item)

    return {
        'updatedAt': updated_at,
        'requirement': {'rows': req_rows},
        'functional': {'date': fs_date, 'rows': fs_rows},
    }


# ============ 主流程 ============
def main():
    print(f'📂 解析 Excel: {EXCEL_PATH}')
    sheets = parse_xlsx(EXCEL_PATH)
    print(f'   找到 sheet: {list(sheets.keys())}')

    # 1. GAP
    gap_rows = sheets.get('Gap Requirement List', [])
    gaps = parse_gaps(gap_rows)
    print(f'\n📋 Gap Requirement List → {len(gaps)} 条')
    mods = {}
    for g in gaps:
        mods[g['module']] = mods.get(g['module'], 0) + 1
    for m, c in sorted(mods.items(), key=lambda x: -x[1]):
        print(f'   {m}: {c}')

    # 2. Action
    action_rows = sheets.get('Gap Action item', [])
    actions = parse_actions(action_rows)
    print(f'\n📝 Gap Action item → {len(actions)} 条')
    mods2 = {}
    for a in actions:
        mods2[a['module']] = mods2.get(a['module'], 0) + 1
    for m, c in sorted(mods2.items(), key=lambda x: -x[1]):
        print(f'   {m}: {c}')

    # 3. Status Overview 两张汇总表
    so_rows = sheets.get('Status Overview', [])
    status_ov = parse_status_overview(so_rows, datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z'))
    rq_n = len(status_ov['requirement']['rows'])
    fs_n = len(status_ov['functional']['rows'])
    print(f'\n📊 Status Overview → 需求项全貌 {rq_n} 个模块 / 功能清单覆盖 {fs_n} 个模块')
    for r in status_ov['requirement']['rows']:
        print(f"   {r['module']}: 需求 {r['total']} · GAP {r['gap']} · 待澄清 {r['pendingAction']} "
              f"· 取消 {r['cancel']} · 待设计 {r['pendingSA']} · 已完成 {r['solution']}")
    if fs_n:
        print(f"   （功能清单统计日期：{status_ov['functional'].get('date') or '—'}）")
        for r in status_ov['functional']['rows']:
            print(f"   {r['module']}: {r['total']} · Supported {r['supported']} "
                  f"· 客制化 {r['customization']} · 待行方 {r['pendingBank']} · Dropped {r['dropped']}")

    # 4. 对比云端（只看条数/模块）
    print(f'\n🔍 对比云端数据...')
    for name, url, local_count in [
        ('kbank-gaps', GAPS_URL, len(gaps)),
        ('kbank-actions', ACTIONS_URL, len(actions)),
    ]:
        try:
            raw = fb_get(url) or {}
            if isinstance(raw, dict):
                remote_count = len([v for v in raw.values() if v])
            else:
                remote_count = len([v for v in raw if v])
            flag = '✅' if remote_count == local_count else '⚠️'
            print(f'   {flag} {name}: 云端 {remote_count} → Excel {local_count}')
        except Exception as e:
            print(f'   ❌ {name}: 拉取失败 {e}')

    # 4. 构建 Firebase 对象（带 id）
    now_iso = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')

    gap_obj = {}
    for i, g in enumerate(gaps, 1):
        gap_id = f"gaps-{i:03d}"
        g['id'] = gap_id
        g['createdAt'] = now_iso
        g['updatedAt'] = now_iso
        gap_obj[gap_id] = g

    action_obj = {}
    for i, a in enumerate(actions, 1):
        act_id = f"actions-{i:03d}"
        a['id'] = act_id
        a['createdAt'] = now_iso
        a['updatedAt'] = now_iso
        action_obj[act_id] = a

    # 5. 确认推送
    print(f'\n🚀  将推送:')
    print(f'   GAP: {len(gap_obj)} 条 → {GAPS_URL}')
    print(f'   Action: {len(action_obj)} 条 → {ACTIONS_URL}')
    print(f'   Status Overview: 需求项 {rq_n} 行 / 功能清单 {fs_n} 行 → {STATUS_URL}')

    # 先预览第一条 GAP 和 Action
    first_gap = gaps[0] if gaps else {}
    first_action = actions[0] if actions else {}
    print(f'\n   GAP 样例: {json.dumps(first_gap, ensure_ascii=False)[:300]}')
    print(f'   Action 样例: {json.dumps(first_action, ensure_ascii=False)[:300]}')

    ans = input(f'\n确认推送？(y/N): ').strip().lower()
    if ans != 'y':
        print('⏭️  已取消')
        return

    # 6. 推送
    for name, url, obj in [
        ('GAP', GAPS_URL, gap_obj),
        ('Action', ACTIONS_URL, action_obj),
        ('Status Overview', STATUS_URL, status_ov),
    ]:
        try:
            status = fb_put(url, obj)
            if status == 200:
                cnt = len(obj) if isinstance(obj, dict) and 'rows' not in obj else '汇总表'
                print(f'   ✅ {name}: 推送成功 ({cnt})')
            else:
                print(f'   ❌ {name}: HTTP {status}')
        except urllib.error.HTTPError as e:
            print(f'   ❌ {name}: HTTP {e.code}')
            if e.code in (401, 403):
                print('      👉 请检查 Firebase 规则: Realtime Database → Rules → {"read": true, "write": true}')
        except Exception as e:
            print(f'   ❌ {name}: {e}')

    print(f'\n🎉 完成！')

if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print('\n👋 已取消')
        sys.exit(0)
