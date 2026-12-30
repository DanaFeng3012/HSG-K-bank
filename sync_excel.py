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
EXCEL_PATH = sys.argv[1] if len(sys.argv) > 1 else '/Users/danafeng/Desktop/HSG/K Bank/【HSG】KBank GAP 差异需求文档1225.xlsx'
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

def fb_delete(url):
    req = urllib.request.Request(url, method='DELETE')
    with urllib.request.urlopen(req) as r:
        return r.status

def prune_snapshots(keep=6):
    """云端快照只保留最近 keep 周，更早的删除。"""
    snaps = fb_get(f"{API_BASE}/kbank-snapshots.json") or {}
    keys = sorted(snaps)
    old = keys[:-keep] if len(keys) > keep else []
    for k in old:
        st = fb_delete(f"{API_BASE}/kbank-snapshots/{k}.json")
        print(f"   🧹 清理旧快照 {k}（HTTP {st}）")
    if not old:
        print(f"   🧹 快照 {len(keys)} 个，未超过 {keep} 周，无需清理")

# ============ 大盘基数：Post-GA Mandatory（排除 IF Duplicate） ============
def post_ga_by_module(action_rows):
    """按模块统计 Action Item List 中 Column M(IF Duplicate)≠Y 且 Column Q(Post-GA Mandatory)=Mandatory 的条数"""
    if len(action_rows) < 2:
        return {}
    hdr = action_rows[0]
    def col_of(name, default):
        for c, v in hdr.items():
            if str(v).strip().lower() == name:
                return c
        return default
    c_mod = col_of('module', 'B')
    c_dup = col_of('if duplicate', 'M')
    c_pga = col_of('post-ga mandatory', 'Q')
    out = {}
    for r in action_rows[1:]:
        m = str(r.get(c_mod, '')).strip()
        if not m:
            continue
        out.setdefault(m, 0)
        if str(r.get(c_dup, '')).strip().upper() == 'Y':
            continue
        if str(r.get(c_pga, '')).strip().lower() != 'mandatory':
            continue
        out[m] += 1
    return out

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

# ============ 表头驱动的列定位（原表列序会变，不写死列字母） ============
def _norm_hdr(v):
    return re.sub(r'\s+', ' ', str(v or '')).strip().lower()


def build_colmap(header_row, spec):
    """spec: {field: [候选表头...]} → {field: 列字母}；先精确匹配，再前缀匹配"""
    norm = {}
    for col, val in header_row.items():
        h = _norm_hdr(val)
        if h:
            norm.setdefault(h, col)
    out = {}
    for field, keys in spec.items():
        for k in keys:
            if _norm_hdr(k) in norm:
                out[field] = norm[_norm_hdr(k)]
                break
        if field in out:
            continue
        for k in keys:
            for h, col in norm.items():
                if h.startswith(_norm_hdr(k)):
                    out[field] = col
                    break
            if field in out:
                break
    return out


GAP_COL_SPEC = {
    'module':        ['module'],
    'gapId':         ['gap id 差异需求编号', 'gap id'],
    'reqNo':         ['req no rfp文档编号', 'req no'],
    'raisedDate':    ['raised date'],
    'support':       ['support'],
    'description':   ['requirement description 需求描述', 'requirement description'],
    'customization': ['customization gap客制化', 'customization'],
    'ba':            ['hsg ba'],
    'pendingAction': ['if have pending action'],
    'actionIds':     ['action item id'],
    'solutionCn':    ['system design solution 系统设计方案', 'system design solution'],
    'solutionEn':    ['english solution 英文解决方案', 'english solution'],
    'imageDemo':     ['relevant screenshots or swimlane diagrams 交易', 'relevant screenshots'],
    'useCase':       ['business scenarios or use case 业务场景或用例', 'business scenarios'],
    'scope':         ['scope 范围', 'scope'],
    'complexity':    ['ccomplexity 复杂度', 'ccomplexity', 'complexity'],
    'status':        ['status 状态', 'status'],
    'hsgOwner':      ['hsg owner hsg负责人', 'hsg owner'],
    'phase':         ['phase 实施阶段', 'phase'],
    'mandays':       ['工作量评估 mandays', '工作量评估'],
    'actualMandays': ['实际收工作量 actual mandays', '实际'],
    'remark':        ['备注 remark', 'remark'],
    'docNo':         ['方案文档编号'],
    'planSubmitDate': ['计划方案提交日期'],
    'confirmDate':   ['需求确认日期'],
    'uatDate':       ['计划更新uat日期'],
    'contractNo':    ['合同编号'],
    'remark2':       ['备注'],
    'devComplexity': ['supported? （y/c/n/f）', 'supported'],
    'gapSolution':   ['gap requiremnt and solution', 'gap requirement and solution'],
    'fsdNote':       ['fsd更新说明'],
    'supported':     ['supported? （y/c/n/f）', 'supported'],
}

ACTION_COL_SPEC = {
    'actionId':       ['action id'],
    'module':         ['module'],
    'reqId':          ['req id'],
    'reqDescription': ['req description'],
    'content':        ['action item(pending requirement in brief', 'action item'],
    'followUp':       ['follow-up required'],
    'owner':          ['owner'],
    'department':     ['department'],
    'contact':        ['contact person'],
    'developer':      ['developer'],
    'loggedDate':     ['logged date'],
    'targetDate':     ['target date'],
    'priority':       ['priority'],
    'status':         ['status'],
    'remark':         ['remark'],
    'remark2':        ['備註', '备注'],
    'duplicate':      ['if duplicate'],
    'historicRemark': ['historic remark'],
    'supported':      ['supported?', 'supported'],
    'ifGap':          ['if gap'],
    'hsgFunctionCode': ['hsg function code'],
}

DATE_FIELDS = {'raisedDate', 'planSubmitDate', 'confirmDate', 'uatDate', 'loggedDate', 'targetDate'}


def _row_to_dict(r, cmap):
    d = {}
    for field, col in cmap.items():
        v = str(r.get(col, '') or '').strip()
        d[field] = excel_date(v) if field in DATE_FIELDS else v
    return d


# ============ GAP 解析 ============
def parse_gaps(rows):
    """rows[0]=表头, rows[1:]=数据；按表头名定位列"""
    if not rows:
        return []
    cmap = build_colmap(rows[0], GAP_COL_SPEC)
    missing = [k for k in ('module', 'gapId') if k not in cmap]
    if missing:
        print(f'   ⚠️ GAP 表缺少必要列: {missing}')
    gaps = []
    for r in rows[1:]:
        if not str(r.get(cmap.get('module', 'A'), '')).strip():
            continue
        gap = _row_to_dict(r, cmap)
        gap['module'] = norm_module(gap.get('module', ''))
        gaps.append(gap)
    return gaps

# ============ Action 解析 ============
def parse_actions(rows):
    """rows[0]=表头, rows[1:]=数据；按表头名定位列"""
    if not rows:
        return []
    cmap = build_colmap(rows[0], ACTION_COL_SPEC)
    missing = [k for k in ('actionId', 'module') if k not in cmap]
    if missing:
        print(f'   ⚠️ Action 表缺少必要列: {missing}')
    actions = []
    for r in rows[1:]:
        if not str(r.get(cmap.get('actionId', 'A'), '')).strip():
            continue
        act = _row_to_dict(r, cmap)
        act['module'] = norm_module(act.get('module', ''))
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


def week_friday(d=None):
    """最近一个已发生的周五（今天就是周五则取今天），不写未来日期"""
    d = d or datetime.now().date()
    return d - timedelta(days=(d.weekday() - 4) % 7)


def build_snapshot(gaps, actions, date_str):
    """按 GAP/Action 当前状态生成一条周快照"""
    solution_keys = ('待行方确认方案', '方案已内部确认', '方案已完成内部评审')
    sol = sum(1 for g in gaps if any(k in str(g.get('status') or '') for k in solution_keys))
    todo = sum(1 for g in gaps if '待分析' in str(g.get('status') or ''))
    closed = sum(1 for a in actions if 'closed' in str(a.get('status') or '').lower())
    kb = hsg = 0
    for a in actions:
        if 'closed' in str(a.get('status') or '').lower():
            continue
        o = str(a.get('owner') or '').strip().lower().replace(' ', '')
        if 'kbank' in o:
            kb += 1
        elif 'hsg' in o:
            hsg += 1
    dated = sum(1 for a in actions if str(a.get('loggedDate') or '').strip())
    return {
        'date': date_str, 'gaps': len(gaps), 'sol': sol, 'todo': todo,
        'ai': len(actions), 'closed': closed, 'open': len(actions) - closed,
        'kb': kb, 'hsg': hsg, 'dated': dated, 'source': 'excel-sync',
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
    post_ga = post_ga_by_module(action_rows)
    status_ov['postGa'] = post_ga
    print(f'\n🎯 大盘基数（Post-GA Mandatory，排除 IF Duplicate）→ {sum(post_ga.values())} 条')
    for m, c in sorted(post_ga.items(), key=lambda x: -x[1]):
        print(f'   {m}: {c}')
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

    # 7. 周环比快照（以本周五为基准，同周多次同步覆盖，取最后一次）
    try:
        wk = week_friday().isoformat()
        snap = build_snapshot(gaps, actions, wk)
        st = fb_put(f"{API_BASE}/kbank-snapshots/{wk}.json", snap)
        print(f"   🗓️  周快照 {wk}（周五基准）HTTP {st} · GAP {snap['gaps']} · "
              f"Action {snap['ai']} · 已关闭 {snap['closed']} · Solution {snap['sol']}")
        prune_snapshots()
    except Exception as e:
        print(f"   ⚠️  周快照写入失败: {e}")

    print(f'\n🎉 完成！')

if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print('\n👋 已取消')
        sys.exit(0)
