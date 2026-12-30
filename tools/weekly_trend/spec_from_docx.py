#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
K Bank 看板 · 从 Reviewed 版 Word gap 文档抽取 Functional Spec Coverage 数据
用法：python3 tools/weekly_trend/spec_from_docx.py [文档目录]
输出：写入 Firebase kbank-status.functional（Total / Supported / Customization / Pending Bank Items / Dropped）
"""

import glob
import json
import os
import re
import sys
import urllib.request
import xml.etree.ElementTree as ET
import zipfile

API_BASE = "https://hisun--k-bank-default-rtdb.asia-southeast1.firebasedatabase.app"
DOCX_DIR = sys.argv[1] if len(sys.argv) > 1 else \
    "/Users/danafeng/Desktop/HSG/K Bank/Requirement Analysis/Gap Solution /Reviewed 30 Dec"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 文档里的模块名 → 看板模块名
MODULE_MAP = {"GL": "General Ledger", "CREDIT": "Credit &Collateral", "PY": "Payment"}

# 文档数值与最终确认口径不一致时的人工覆盖（Credit 以业务确认为准）
OVERRIDES = {
    "Credit &Collateral": {"total": 161, "supported": 149, "customization": 9, "pendingBank": 4, "dropped": 1},
}


def fb_get(path):
    with urllib.request.urlopen(f"{API_BASE}/{path}.json", timeout=30) as r:
        return json.loads(r.read().decode() or "null")


def fb_put(path, obj):
    req = urllib.request.Request(f"{API_BASE}/{path}.json", method="PUT",
                                 data=json.dumps(obj).encode(), headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.status


def doc_tables(path):
    root = ET.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    out = []
    for tbl in root.iter(W + "tbl"):
        rows = []
        for tr in tbl.findall(W + "tr"):
            rows.append(["".join(n.text or "" for n in tc.iter(W + "t")).strip()
                         for tc in tr.findall(W + "tc")])
        out.append(rows)
    return out


def parse_summary(path):
    for rows in doc_tables(path):
        if not rows:
            continue
        head = [c.lower() for c in rows[0]]
        if not any("total items" in c for c in head):
            continue
        idx = {}
        for i, c in enumerate(head):
            if "module" in c:
                idx["module"] = i
            elif "total items" in c:
                idx["total"] = i
            elif c.startswith("supported"):
                idx["supported"] = i
            elif c.startswith("customization"):
                idx["customization"] = i
            elif "pending bank" in c:
                idx["pendingBank"] = i
            elif c.startswith("dropped"):
                idx["dropped"] = i
        r = rows[1]
        def pick(k):
            i = idx.get(k)
            return int(re.sub(r"[^\d]", "", r[i]) or 0) if i is not None and i < len(r) else 0
        name = r[idx.get("module", 0)].strip()
        return {
            "module": MODULE_MAP.get(name.upper(), name),
            "total": pick("total"),
            "supported": pick("supported"),
            "customization": pick("customization"),
            "pendingBank": pick("pendingBank"),
            "dropped": pick("dropped"),
        }
    return None


def main():
    files = sorted(glob.glob(os.path.join(DOCX_DIR, "*.docx")))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    rows = []
    for f in files:
        try:
            got = parse_summary(f)
        except Exception as e:  # noqa
            print(f"⚠️ 跳过 {os.path.basename(f)}: {e}")
            continue
        if got:
            got.update(OVERRIDES.get(got["module"], {}))
            rows.append(got)
            print(f"   {got['module']}: 总 {got['total']} · Supported {got['supported']} · "
                  f"客制化 {got['customization']} · 待行方 {got['pendingBank']} · Dropped {got['dropped']}")
        else:
            print(f"⚠️ 未找到汇总表: {os.path.basename(f)}")

    if not rows:
        print("❌ 没有解析到任何模块，未推送")
        return 1

    status = fb_get("kbank-status") or {}
    status["functional"] = {
        "rows": rows,
        "date": "2026-12-30",
        "source": "Reviewed 30 Dec Gap Requirement Word docs",
    }
    st = fb_put("kbank-status", status)
    print(f"\n✅ 已写入 kbank-status.functional（{len(rows)} 个模块，HTTP {st}）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
