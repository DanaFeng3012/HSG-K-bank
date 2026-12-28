#!/usr/bin/env python3
"""KBank 周环比快照：读取最新 GAP 工作簿 -> 追加周快照 -> 重生成趋势看板。

用法：
  python3 weekly_snapshot.py                 # 取目录内最新 GAP 工作簿，按今天日期记录
  python3 weekly_snapshot.py --date 2026-12-25
  python3 weekly_snapshot.py --file <xlsx>   # 指定工作簿（用于补历史快照）
"""
import argparse
import datetime as dt
import glob
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile

import openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE, 'data')
HISTORY = os.path.join(DATA_DIR, 'weekly_history.json')
TEMPLATE = os.path.join(BASE, 'template.html')
PROJECT_DIR = os.path.dirname(os.path.dirname(BASE))
OUTPUT = os.path.join(PROJECT_DIR, 'KBank_周环比趋势.html')
SOURCE_DIR = '/Users/danafeng/Desktop/HSG/K Bank'
SOLUTION = {'待行方确认方案', '方案已内部确认', '方案已完成内部评审'}


def norm_header(value):
    return re.sub(r'\s+', '', str(value or '')).lower()


def find_col(header, *names):
    for name in names:
        target = norm_header(name)
        for idx, cell in enumerate(header):
            if norm_header(cell).startswith(target):
                return idx
    raise KeyError(f'找不到列：{names}')


def norm_owner(value):
    s = re.sub(r'\s+', '', str(value or '')).lower()
    if s in ('kbank', 'kbank'):
        return 'KBank'
    if s == 'hsg':
        return 'HSG'
    return 'N/A'


def latest_workbook(explicit=None):
    if explicit:
        return os.path.abspath(explicit)
    pattern = os.path.join(SOURCE_DIR, '【HSG】KBank GAP 差异需求文档*.xlsx')
    files = [f for f in glob.glob(pattern) if not os.path.basename(f).startswith('~$')]
    if not files:
        sys.exit(f'未找到 GAP 工作簿：{pattern}')
    return max(files, key=os.path.getmtime)


def sanitized_copy(src):
    """修正 <fill/> 导致 openpyxl 解析失败的问题，返回临时文件路径。"""
    fd, tmp = tempfile.mkstemp(suffix='.xlsx')
    os.close(fd)
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/styles.xml':
                data = data.decode('utf-8').replace(
                    '<fill/>', '<fill><patternFill patternType="none"/></fill>').encode('utf-8')
            zout.writestr(item, data)
    return tmp


def compute_snapshot(path, snap_date):
    tmp = sanitized_copy(path)
    try:
        wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
        gh = next(wb['Gap Requirement List'].iter_rows(min_row=1, max_row=1, values_only=True))
        gaps = [r for r in wb['Gap Requirement List'].iter_rows(min_row=2, values_only=True) if r[0]]
        g_status = find_col(gh, 'Status')
        status_count = {}
        for r in gaps:
            key = str(r[g_status]).strip() if r[g_status] else '(空)'
            status_count[key] = status_count.get(key, 0) + 1

        ah = next(wb['Gap Action item'].iter_rows(min_row=1, max_row=1, values_only=True))
        actions = [r for r in wb['Gap Action item'].iter_rows(min_row=2, values_only=True) if r[0]]
        a_status = find_col(ah, 'Status')
        a_owner = find_col(ah, 'Owner')
        a_logged = find_col(ah, 'Logged Date')

        opened = [r for r in actions if str(r[a_status]).strip().lower() == 'open']
        closed = [r for r in actions if str(r[a_status]).strip().lower() == 'closed']
        open_by = {'KBank': 0, 'HSG': 0, 'N/A': 0}
        for r in opened:
            open_by[norm_owner(r[a_owner])] += 1

        weekly = {}
        dated = 0
        for r in actions:
            value = r[a_logged]
            if isinstance(value, dt.datetime):
                dated += 1
                d = value.date()
                # 周区间＝上周六 ~ 本周五，key 取该周周五日期（与快照 key 一致）
                friday = (d + dt.timedelta(days=(4 - d.weekday()) % 7)).isoformat()
                bucket = weekly.setdefault(friday, {'KBank': 0, 'HSG': 0, 'N/A': 0})
                bucket[norm_owner(r[a_owner])] += 1
        wb.close()
    finally:
        os.unlink(tmp)

    sol = sum(v for k, v in status_count.items() if k in SOLUTION)
    return {
        'date': snap_date,
        'gaps': len(gaps),
        'sol': sol,
        'todo': status_count.get('待分析', 0),
        'ai': len(actions),
        'closed': len(closed),
        'open': len(opened),
        'kb': open_by['KBank'],
        'hsg': open_by['HSG'],
        'na': open_by['N/A'],
        'dated': dated,
        'statusCount': status_count,
        'source': os.path.basename(path),
        'weeklyNew': weekly,
    }


def fill_weeks(weekly):
    if not weekly:
        return []
    weeks = sorted(weekly)
    start = dt.date.fromisoformat(weeks[0])
    end = dt.date.fromisoformat(weeks[-1])
    out = []
    cur = start
    while cur <= end:
        key = cur.isoformat()
        b = weekly.get(key, {'KBank': 0, 'HSG': 0, 'N/A': 0})
        out.append({'week': key, 'kbank': b['KBank'], 'hsg': b['HSG'], 'na': b['N/A']})
        cur += dt.timedelta(days=7)
    return out


def load_history():
    if os.path.exists(HISTORY):
        with open(HISTORY, encoding='utf-8') as f:
            return json.load(f)
    return {'snapshots': [], 'weeklyNew': [], 'meta': {}}


def render(history):
    snapshots = sorted(history['snapshots'], key=lambda s: s['date'])
    latest = snapshots[-1]
    payload = {
        'snapshots': [{
            'date': s['date'], 'gaps': s['gaps'], 'sol': s['sol'], 'todo': s['todo'],
            'ai': s['ai'], 'closed': s['closed'], 'open': s['open'],
            'kb': s['kb'], 'hsg': s['hsg'], 'dated': s['dated'], 'source': s['source'],
        } for s in snapshots],
        'weeklyNew': fill_weeks(latest['weeklyNew']),
        'meta': {
            'source': latest['source'],
            'latest': latest['date'],
            'generated': dt.datetime.now().strftime('%Y-%m-%d %H:%M'),
            'snapshotCount': len(snapshots),
            'dated': latest['dated'],
            'aiTotal': latest['ai'],
            'statusCount': latest['statusCount'],
        },
    }
    with open(TEMPLATE, encoding='utf-8') as f:
        html = f.read()
    html = html.replace('__DATA__', json.dumps(payload, ensure_ascii=False))
    with open(OUTPUT, 'w', encoding='utf-8') as f:
        f.write(html)
    return payload


def patch_index(payload):
    """把同一份数据写进看板 index.html 的「需求进度趋势分析」tab。"""
    index = os.path.join(PROJECT_DIR, 'index.html')
    if not os.path.exists(index):
        return False
    with open(index, encoding='utf-8') as f:
        html = f.read()
    pattern = re.compile(r'/\* TREND_DATA_START \*/.*?/\* TREND_DATA_END \*/', re.S)
    if not pattern.search(html):
        return False
    block = ('/* TREND_DATA_START */\nconst TREND_DATA = '
             + json.dumps(payload, ensure_ascii=False) + ';\n/* TREND_DATA_END */')
    with open(index, 'w', encoding='utf-8') as f:
        f.write(pattern.sub(lambda m: block, html, count=1))
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--file')
    ap.add_argument('--date')
    args = ap.parse_args()

    path = latest_workbook(args.file)
    snap_date = args.date or dt.date.today().isoformat()
    snap = compute_snapshot(path, snap_date)

    os.makedirs(DATA_DIR, exist_ok=True)
    history = load_history()
    history['snapshots'] = [s for s in history['snapshots'] if s['date'] != snap_date]
    history['snapshots'].append(snap)
    history['snapshots'].sort(key=lambda s: s['date'])
    history['meta'] = {'lastRun': dt.datetime.now().isoformat(timespec='seconds'), 'source': snap['source']}
    with open(HISTORY, 'w', encoding='utf-8') as f:
        json.dump(history, f, ensure_ascii=False, indent=2)

    payload = render(history)
    patched = patch_index(payload)
    print(f"[{snap_date}] {snap['source']}")
    print(f"  GAP {snap['gaps']} | Solution {snap['sol']} | 待分析 {snap['todo']}")
    print(f"  Action {snap['ai']} | 关闭 {snap['closed']} | 剩余 {snap['open']} (KBank {snap['kb']} / HSG {snap['hsg']})")
    print(f"  快照数 {len(payload['snapshots'])} | 看板 -> {OUTPUT}")
    print(f"  index.html 趋势 tab 已同步: {patched}")


if __name__ == '__main__':
    main()
