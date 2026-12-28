#!/usr/bin/env python3
"""从 Firebase 读取当前数据，生成一条当日快照并写入 kbank-snapshots。

用途：云端定时（GitHub Actions）自动积累周环比数据，不依赖本地 Excel。
用法：
  python3 snapshot_from_firebase.py              # 按今天写入
  python3 snapshot_from_firebase.py --date 2026-12-25
  python3 snapshot_from_firebase.py --dry-run    # 只打印不写入
"""
import argparse
import datetime as dt
import json
import sys
import urllib.request

API_BASE = "https://hisun--k-bank-default-rtdb.asia-southeast1.firebasedatabase.app"

# Solution Provided 口径：待行方确认方案 / 方案已内部确认 / 方案已完成内部评审（行方已确认方案算 sign-off，不计入）
SOLUTION_KEYWORDS = ("待行方确认方案", "方案已内部确认", "方案已完成内部评审")


def fb_get(path):
    url = f"{API_BASE}/{path}.json"
    with urllib.request.urlopen(url, timeout=30) as r:
        return json.loads(r.read().decode() or "null")


def fb_put(path, data):
    url = f"{API_BASE}/{path}.json"
    body = json.dumps(data, ensure_ascii=False).encode()
    req = urllib.request.Request(url, data=body, method="PUT",
                                headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.status


KEEP_WEEKS = 6  # 云端只保留最近 6 周快照，更早的清理掉


def fb_delete(path):
    url = f"{API_BASE}/{path}.json"
    req = urllib.request.Request(url, method="DELETE")
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.status


def prune_snapshots(keep=KEEP_WEEKS, dry_run=False):
    """删除超过 keep 周的旧快照。"""
    snaps = fb_get("kbank-snapshots") or {}
    keys = sorted(snaps)
    old = keys[:-keep] if len(keys) > keep else []
    if not old:
        print(f"🧹 快照共 {len(keys)} 个，未超过 {keep} 周，无需清理")
        return old
    for k in old:
        if dry_run:
            print(f"（dry-run）将删除 kbank-snapshots/{k}")
        else:
            st = fb_delete(f"kbank-snapshots/{k}")
            print(f"🧹 已清理旧快照 kbank-snapshots/{k}（HTTP {st}）")
    return old


def as_list(v):
    if isinstance(v, list):
        return [x for x in v if x]
    if isinstance(v, dict):
        return [x for x in v.values() if x]
    return []


def owner_bucket(owner):
    s = str(owner or "").strip().lower().replace(" ", "")
    if "hsg" in s:
        return "HSG"
    if "kbank" in s or "k bank" in s:
        return "KBank"
    return "N/A"


def build_snapshot(date_str):
    gaps = as_list(fb_get("kbank-gaps"))
    acts = as_list(fb_get("kbank-actions"))

    sol = todo = 0
    for g in gaps:
        st = str(g.get("status") or "")
        if any(k in st for k in SOLUTION_KEYWORDS):
            sol += 1
        if "待分析" in st:
            todo += 1

    closed = 0
    open_kb = open_hsg = 0
    dated = 0
    for a in acts:
        is_closed = "closed" in str(a.get("status") or "").lower()
        if is_closed:
            closed += 1
        else:
            b = owner_bucket(a.get("owner"))
            if b == "KBank":
                open_kb += 1
            elif b == "HSG":
                open_hsg += 1
        if str(a.get("loggedDate") or "").strip():
            dated += 1

    return {
        "date": date_str,
        "gaps": len(gaps),
        "sol": sol,
        "todo": todo,
        "ai": len(acts),
        "closed": closed,
        "open": len(acts) - closed,
        "kb": open_kb,
        "hsg": open_hsg,
        "dated": dated,
        "source": "firebase-auto",
    }


def week_friday(d=None):
    """最近一个已发生的周五（今天就是周五则取今天），不写未来日期"""
    d = d or dt.date.today()
    return d - dt.timedelta(days=(d.weekday() - 4) % 7)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", default=None,
                    help="指定日期；缺省取本周周五（周五基准口径）")
    ap.add_argument("--raw-date", action="store_true",
                    help="按传入/当天日期原样写入，不归到周五")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--prune-only", action="store_true",
                    help="只清理超过 6 周的旧快照，不写新快照")
    args = ap.parse_args()

    if args.prune_only:
        prune_snapshots(dry_run=args.dry_run)
        return 0

    if args.date:
        base = dt.date.fromisoformat(args.date)
    else:
        base = dt.date.today()
    date_str = base.isoformat() if args.raw_date else week_friday(base).isoformat()

    snap = build_snapshot(date_str)
    print(json.dumps(snap, ensure_ascii=False, indent=2))
    print(f"口径：以 {date_str}（本周五）为基准")

    if args.dry_run:
        print("（dry-run，未写入）")
        return 0

    status = fb_put(f"kbank-snapshots/{date_str}", snap)
    print(f"✅ 已写入 kbank-snapshots/{date_str}（HTTP {status}）")
    prune_snapshots(dry_run=args.dry_run)
    return 0


if __name__ == "__main__":
    sys.exit(main())
