#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
K Bank 项目进度自动生成脚本
用法：python3 progress_report.py             # 生成 PROGRESS.md（追加当日快照到末尾）
     python3 progress_report.py --full       # 全量重算（覆盖 PROGRESS.md，从 0 开始写）
"""

import json, subprocess, urllib.request, sys
from datetime import datetime, timedelta
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent
REPORT = ROOT / "PROGRESS.md"
API_BASE = "https://hisun--k-bank-default-rtdb.asia-southeast1.firebasedatabase.app"


def fetch_fb(path):
    req = urllib.request.Request(f"{API_BASE}/{path}.json")
    raw = json.loads(urllib.request.urlopen(req, timeout=10).read().decode())
    if isinstance(raw, dict):
        return [v for v in raw.values() if v]
    return [v for v in raw if v] if raw else []


def bucket_owner(o):
    s = str(o or "").lower()
    if "kbank" in s or "k bank" in s:
        return "KBank"
    if "hsg" in s:
        return "HSG"
    return "N/A"


def git_info():
    def sh(cmd):
        return subprocess.run(cmd, shell=True, capture_output=True, text=True, cwd=str(ROOT)).stdout.strip()
    commits = sh("git log --oneline -n 15").splitlines() or []
    last_commit = commits[0] if commits else "(无)"
    branches = sh("git branch --show-current")
    remote = sh("git remote get-url origin")
    ahead = sh("git rev-list --count origin/main..HEAD")
    behind = sh("git rev-list --count HEAD..origin/main")
    return {
        "last_commit": last_commit,
        "branch": branches,
        "remote": remote,
        "ahead": int(ahead or 0),
        "behind": int(behind or 0),
        "recent_commits": commits[:10],
    }


def section_firebase(gaps, acts):
    open_acts = [a for a in acts if "closed" not in str(a.get("status", "")).lower()]
    closed_count = len(acts) - len(open_acts)
    close_rate = closed_count / len(acts) * 100 if acts else 0
    total_open_owner = dict(Counter(bucket_owner(a.get("owner")) for a in open_acts))
    mods = Counter(g.get("module", "?") for g in gaps)
    statuss = Counter(g.get("status", "(空)") for g in gaps)
    phase = Counter(g.get("phase", "(空)") for g in gaps)
    owner_act = Counter(bucket_owner(a.get("owner")) for a in acts)
    open_by_mod = Counter(a.get("module", "?") for a in open_acts)

    return {
        "gaps_total": len(gaps),
        "actions_total": len(acts),
        "actions_open": len(open_acts),
        "actions_closed": closed_count,
        "close_rate": round(close_rate, 1),
        "open_by_owner": total_open_owner,
        "total_by_owner": dict(owner_act),
        "modules_gap": dict(sorted(mods.items(), key=lambda x: -x[1])),
        "statuses": dict(sorted(statuss.items(), key=lambda x: -x[1])),
        "phases": dict(sorted(phase.items(), key=lambda x: -x[1])),
        "open_by_mod": dict(sorted(open_by_mod.items(), key=lambda x: -x[1])),
        "last_update": max((g.get("updatedAt", "") for g in gaps), default="(unknown)"),
    }


def render(now, fb, git):
    lines = []
    lines.append("# K Bank 需求追踪看板 · 项目进度日报")
    lines.append("")
    lines.append(f"> 自动生成于 **{now.strftime('%Y-%m-%d %H:%M:%S')}**")
    lines.append(f"> 数据源：Firebase Realtime Database（实时拉取）+ git 本地仓库")
    lines.append(f"> 部署地址：https://danafeng3012.github.io/HSG-K-bank/index.html")
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 一、核心指标")
    lines.append("")
    lines.append("| 指标 | 数值 |")
    lines.append("|------|------|")
    lines.append(f"| GAP 总数 | **{fb['gaps_total']}** |")
    lines.append(f"| Action 总数 | **{fb['actions_total']}** |")
    lines.append(f"| Action 未关闭 | **{fb['actions_open']}** · KBank {fb['open_by_owner'].get('KBank', 0)} · HSG {fb['open_by_owner'].get('HSG', 0)} · N/A {fb['open_by_owner'].get('N/A', 0)} |")
    lines.append(f"| Action 关闭率 | {fb['close_rate']}% ({fb['actions_closed']}/{fb['actions_total']}) |")
    lines.append(f"| Firebase 最近数据刷新 | {fb['last_update']} |")
    lines.append("")

    lines.append("## 二、GAP 模块分布")
    lines.append("")
    lines.append("| 模块 | GAP 数 |")
    lines.append("|------|-------:|")
    for m, c in fb["modules_gap"].items():
        lines.append(f"| {m} | {c} |")
    lines.append("")

    lines.append("## 三、GAP 状态分布")
    lines.append("")
    lines.append("| 状态 | 数量 |")
    lines.append("|------|-----:|")
    for s, c in fb["statuses"].items():
        lines.append(f"| {s} | {c} |")
    lines.append("")

    lines.append("## 四、Open Action 按模块拆分")
    lines.append("")
    lines.append("| 模块 | Open 数 |")
    lines.append("|------|-------:|")
    for m, c in fb["open_by_mod"].items():
        lines.append(f"| {m} | {c} |")
    lines.append("")

    lines.append("## 五、Action Owner 分布（含 Open/Closed）")
    lines.append("")
    lines.append("| Owner | 总数 | Open | Closed |")
    lines.append("|-------|-----:|-----:|-------:|")
    all_buckets = ["KBank", "HSG", "N/A"]
    for b in all_buckets:
        total = fb["total_by_owner"].get(b, 0)
        # open_by_owner 里的 N/A 可能有差异，这里重新算一次
        lines.append(f"| {b} | {total} | {fb['open_by_owner'].get(b, 0)} | {total - fb['open_by_owner'].get(b, 0)} |")
    lines.append("")

    lines.append("## 六、Git 仓库状态")
    lines.append("")
    lines.append(f"| 项 | 值 |")
    lines.append("|----|----|")
    lines.append(f"| 当前分支 | `{git['branch']}` |")
    lines.append(f"| Remote | {git['remote']} |")
    lines.append(f"| 最新提交 | `{git['last_commit']}` |")
    lines.append(f"| 与 origin/main 差 | ahead {git['ahead']} / behind {git['behind']} |")
    lines.append("")
    lines.append("**最近 10 次提交：**")
    lines.append("")
    for c in git["recent_commits"]:
        lines.append(f"- `{c}`")
    lines.append("")

    lines.append("## 七、已实现功能清单")
    lines.append("")
    lines.append("- 数据大盘（首屏）：5 张 KPI 卡 · 模块 GAP 占比饼图 · GAP Status Overview 表（热力）· GAP 阶段分布表（热力）· 各模块 GAP 状态构成卡片 · Action Owner × 状态卡片 · 各模块 Action 关闭进度卡 · Open Action × 模块 × Owner 卡")
    lines.append("- 差异需求清单：Gap ID / REQ No 独立输入 · 状态/模块下拉 · 顶部 4 张统计卡 · 筛选条数提示")
    lines.append("- Action item 清单：Action ID / Req ID / Owner 独立输入 · 状态/模块下拉 · 顶部 4 张统计卡 · 筛选条数提示")
    lines.append("- 模块命名归一：GL→General Ledger、Credit→Credit &Collateral（字段映射表 MODULE_ALIASES）")
    lines.append("- 卡片点击跳转：模块卡/Owner 卡 → 自动带筛选条件跳转对应清单")
    lines.append("- Excel 同步：`sync_excel.py` 直接解析 Excel zip→xml 写入 Firebase（openpyxl 兜底）")
    lines.append("- 部署：GitHub Pages 自动构建（main 分支 → public URL）")
    lines.append("")

    lines.append("## 八、待办 & 路线图")
    lines.append("")
    lines.append("- □ 方案 B：企业微信智能表格 → Firebase 自动同步（需要自建应用 corpid/corpsecret）")
    lines.append("- □ GitHub Actions 定时自动从企微拉取（替代本地 launchd）")
    lines.append("- □ 导出功能优化（PDF/Excel）")
    lines.append("")

    return "\n".join(lines)


def append_daily_log(now, fb, git):
    """在 PROGRESS.md 末尾追加当日一行的日报摘要"""
    open_by_owner = fb["open_by_owner"]
    snapshot = (
        f"\n### {now.strftime('%Y-%m-%d')} · Daily Snapshot\n\n"
        f"- GAP {fb['gaps_total']} · Action {fb['actions_total']} · Open {fb['actions_open']} (KBank {open_by_owner.get('KBank',0)} / HSG {open_by_owner.get('HSG',0)})\n"
        f"- Action 关闭率 {fb['close_rate']}%\n"
        f"- 最新 commit: `{git['last_commit'][:70]}`\n"
    )
    if REPORT.exists():
        current = REPORT.read_text(encoding="utf-8")
        if snapshot.strip() in current:
            return  # 已经写过同一天了
        # 在最后面追加
        with open(REPORT, "a", encoding="utf-8") as f:
            f.write(snapshot)
    else:
        # 首次生成全量版
        full = render(now, fb, git)
        full += "\n\n## 九、每日快照日志\n"
        full += snapshot
        REPORT.write_text(full, encoding="utf-8")


def main():
    now = datetime.now()
    full_flag = "--full" in sys.argv

    print(f"📡 拉 Firebase 数据...")
    gaps = fetch_fb("kbank-gaps")
    acts = fetch_fb("kbank-actions")
    print(f"   ✅ GAP {len(gaps)}, Action {len(acts)}")

    print(f"🧾 拉 git 状态...")
    git = git_info()

    fb = section_firebase(gaps, acts)

    if full_flag or not REPORT.exists():
        print(f"📝 生成全量报告 → {REPORT}")
        full = render(now, fb, git)
        full += "\n\n## 九、每日快照日志\n"
        full += f"\n### {now.strftime('%Y-%m-%d')} · Daily Snapshot\n\n"
        full += f"- GAP {fb['gaps_total']} · Action {fb['actions_total']} · Open {fb['actions_open']} (KBank {fb['open_by_owner'].get('KBank',0)} / HSG {fb['open_by_owner'].get('HSG',0)})\n"
        full += f"- Action 关闭率 {fb['close_rate']}%\n"
        full += f"- 最新 commit: `{git['last_commit'][:70]}`\n"
        REPORT.write_text(full, encoding="utf-8")
    else:
        print(f"📝 追加当日快照 → {REPORT}")
        append_daily_log(now, fb, git)

    print(f"✅ 完成 → {REPORT}")


if __name__ == "__main__":
    main()
