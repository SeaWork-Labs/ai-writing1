#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_report.py —— 日报/周报成稿核验（场景2 交付前必跑）

用法:
    python check_report.py <成稿.md> --items items.json [--materials 材料1.md ...]
                           [--md 核验报告.md] [--type weekly|daily]

检查项（ERROR 令退出码为 1，禁止交付）:
    E1 结构完整     —— 五个必备模块齐备（已完成/进行中/下一步/风险/协调）
    E2 无遗漏       —— 高置信事项候选未出现在成稿中
    E3 无编造       —— 成稿条目既无 [S-x] 溯源、又在原材料中找不到依据；或出现原材料没有的人员
    E4 不重复       —— 同一事项被重复统计（相似度过高）
    E5 状态不混淆   —— 已完成段出现计划态事项、计划段出现完成态事项、进行中段出现完成态事项
检查项（WARN）:
    W1 中/低置信候选未覆盖（需人工确认是否应计入）
    W2 日期格式不统一
    W3 条目缺少 [S-x] 溯源标注
"""

import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from extract_items import (  # noqa: E402
    read_material, detect_status, extract_persons, extract_dates,
    PERSON_PATS, QUANTITY_PAT, LIST_RE, CATEGORY_CN,
)

REQUIRED_BUCKETS = ["completed", "ongoing", "planned", "risk", "coord"]

BUCKET_PATTERNS = [
    ("coord", ["协调", "配合", "支持", "待确认", "需协助"]),
    ("risk", ["风险", "隐患", "阻塞", "卡点", "异常", "问题"]),
    ("ongoing", ["进行中", "推进中", "在办", "未完成", "开展中"]),
    ("planned", ["下一步", "后续", "计划安排", "工作计划", "计划"]),
    ("completed", ["已完成", "完成工作", "已交付", "今日完成", "本周完成", "完成"]),
]

HEAD_RE = re.compile(r"^\s{0,3}(?:#{1,6}\s+)?(?:[一二三四五六七八九十]+[、\.]|"
                     r"[（(][一二三四五六七八九十]+[)）]|\d+(?:\.\d+)*[、\.]?\s*)?\s*(.+?)\s*$")

# 计划态 / 完成态词（用于 E5 混淆检测）
PLANNED_WORDS = ["计划", "拟", "预计", "下一步", "下周", "明日", "明天", "待开始",
                 "准备", "安排", "后续", "打算", "排期", "即将", "将"]
DONE_WORDS = ["已完成", "已上线", "已交付", "已提交", "已确认", "已评审", "已通过",
              "已修复", "已关闭", "已验收", "已解决", "已部署", "已发布", "完成"]

TRACE_RE = re.compile(r"\[\s*S-?(\d+)\s*\]", re.I)


def clean(s):
    return re.sub(r"[\s\W_]+", "", str(s))


def bigrams(s):
    s = clean(s)
    return set(s[i:i + 2] for i in range(len(s) - 1))


def sim(a, b):
    A, B = bigrams(a), bigrams(b)
    if not A or not B:
        return 0.0
    return len(A & B) / len(A)


def coverage(cand, text, thr=0.55):
    A = bigrams(cand)
    if len(A) < 4:
        return 0.0
    t = clean(text)
    hit = sum(1 for g in A if g in t)
    return hit / len(A)


def parse_report(path):
    """把成稿解析为 {bucket: [item_text]}"""
    lines = read_material(path)
    buckets = {k: [] for k in REQUIRED_BUCKETS}
    buckets["other"] = []
    cur = "other"
    heads_found = []
    for _, ln in lines:
        s = ln.strip()
        if not s:
            continue
        m = LIST_RE.match(s)
        if m:
            buckets[cur].append(m.group(1).strip())
            continue
        # 判定是否标题行
        is_head = s.startswith("#") or re.match(
            r"^(?:[一二三四五六七八九十]+[、\.]|[（(][一二三四五六七八九十]+[)）]|"
            r"\d+(?:\.\d+)*[、\.]?\s)\S", s)
        if is_head and len(s) < 40:
            hm = HEAD_RE.match(s)
            title = hm.group(1) if hm else s
            title = title.lstrip("#").strip()
            heads_found.append(title)
            matched = None
            for bk, pats in BUCKET_PATTERNS:
                if any(p in title for p in pats):
                    matched = bk
                    break
            cur = matched or "other"
    return buckets, heads_found


def check(report_path, items_path, materials=None, rtype="weekly"):
    with open(items_path, encoding="utf-8") as f:
        data = json.load(f)
    cands = data.get("items") or []
    buckets, heads = parse_report(report_path)
    full_text = "\n".join(ln for _, ln in read_material(report_path))
    all_items = [(bk, t) for bk in REQUIRED_BUCKETS for t in buckets.get(bk, [])]

    mat_text = ""
    for mp in (materials or []):
        if os.path.isfile(mp):
            mat_text += "\n".join(t for _, t in read_material(mp))

    errors, warns, info = [], [], {}
    info["headings"] = heads
    info["item_counts"] = {k: len(buckets.get(k, [])) for k in REQUIRED_BUCKETS}

    # ---------- E1 结构完整 ----------
    missing_b = [b for b in REQUIRED_BUCKETS if not buckets.get(b)]
    if missing_b:
        errors.append({
            "code": "E1", "item": "结构完整",
            "detail": "缺少模块：%s" % "、".join(CATEGORY_CN[b] for b in missing_b),
        })

    # ---------- E2 无遗漏（高置信候选） ----------
    high = [c for c in cands if c.get("confidence") == "high"]
    uncovered = []
    for c in high:
        if coverage(c["body"], full_text) < 0.55:
            uncovered.append("%s %s（出处 %s:%d）"
                             % (c["id"], c["body"][:26], c["source"], c["line"]))
    info["high_total"] = len(high)
    info["high_covered"] = len(high) - len(uncovered)
    if uncovered:
        errors.append({
            "code": "E2", "item": "有效事项无遗漏",
            "detail": "高置信 %d 条中 %d 条未在成稿出现：%s"
                      % (len(high), len(uncovered), "；".join(uncovered[:6])),
        })

    # ---------- E3 无编造 ----------
    valid_ids = {re.sub(r"\D", "", c["id"]).lstrip("0") for c in cands}
    untraceable = []
    no_trace_mark = 0
    for bk, t in all_items:
        ids = TRACE_RE.findall(t)
        if ids:
            if not any(i.lstrip("0") in valid_ids for i in ids):
                untraceable.append("%s（[S-%s] 编号不存在）" % (t[:26], ids[0]))
            continue
        no_trace_mark += 1
        best = max((coverage(c["body"], t) for c in cands), default=0.0)
        if best < 0.30:
            untraceable.append("%s（无溯源标注，且与原材料最大相似度 %.2f）" % (t[:26], best))
    if untraceable:
        errors.append({
            "code": "E3", "item": "无原材料依据的编造",
            "detail": "%d 条：%s" % (len(untraceable), "；".join(untraceable[:5])),
        })

    # 人员编造
    known_persons = set()
    for c in cands:
        known_persons.update(c.get("persons") or [])
    if mat_text:
        for _, ln in read_material(report_path):
            pass
        for pat in PERSON_PATS:
            for m in pat.finditer(mat_text):
                known_persons.add(m.group(1))
    report_persons = set()
    for _, ln in read_material(report_path):
        for pat in PERSON_PATS:
            for m in pat.finditer(ln):
                report_persons.add(m.group(1))
    unknown_persons = sorted(p for p in report_persons if p not in known_persons)
    if unknown_persons:
        errors.append({
            "code": "E3", "item": "人员无依据",
            "detail": "成稿中出现原材料没有的人员：%s" % "、".join(unknown_persons[:8]),
        })

    # ---------- E4 不重复 ----------
    dups = []
    for i in range(len(all_items)):
        for j in range(i + 1, len(all_items)):
            a, b = all_items[i][1], all_items[j][1]
            s = max(sim(a, b), sim(b, a))
            # 注意：不能排除 a == b。逐字重复是最典型的重复统计，必须计入
            if s >= 0.80:
                dups.append("「%s」≈「%s」（相似度 %.2f）" % (a[:20], b[:20], s))
    if dups:
        errors.append({
            "code": "E4", "item": "同一事项重复统计",
            "detail": "%d 对：%s" % (len(dups), "；".join(dups[:4])),
        })

    # ---------- E5 状态不混淆 ----------
    confuse = []
    for bk, t in all_items:
        st, mk = detect_status(t)
        if bk == "completed" and st == "planned":
            confuse.append("已完成段出现计划态：「%s」（%s）" % (t[:24], mk))
        elif bk == "next" and st == "completed":
            confuse.append("下一步段出现完成态：「%s」（%s）" % (t[:24], mk))
        elif bk == "ongoing" and st == "completed":
            confuse.append("进行中段出现完成态：「%s」（%s）" % (t[:24], mk))
    if confuse:
        errors.append({
            "code": "E5", "item": "已完成与计划混淆",
            "detail": "%d 处：%s" % (len(confuse), "；".join(confuse[:4])),
        })

    # ---------- W1 中低置信未覆盖 ----------
    mid = [c for c in cands if c.get("confidence") == "mid"]
    mid_un = [c for c in mid if coverage(c["body"], full_text) < 0.55]
    if mid_un:
        warns.append({
            "code": "W1", "item": "待确认事项未覆盖",
            "detail": "中置信 %d 条中 %d 条未出现，需人工确认是否应计入：%s"
                      % (len(mid), len(mid_un),
                         "；".join("%s %s" % (c["id"], c["body"][:18]) for c in mid_un[:5])),
        })

    # ---------- W2 日期格式 ----------
    ds = []
    for _, ln in read_material(report_path):
        ds.extend(extract_dates(ln))
    # 只比对绝对日期写法；"下周""本周内"等相对时间是正常表述，计入会误报
    fmt_kinds = set()
    for d in ds:
        d = re.sub(r"\s+", "", d)      # "9 月 10 日" 与 "9月10日" 应算同一种写法
        if re.match(r"^20\d{2}-\d{1,2}-\d{1,2}$", d):
            fmt_kinds.add("2026-09-09 式")
        elif re.match(r"^20\d{2}[/年]", d):
            fmt_kinds.add("2026年9月9日 式")
        elif re.match(r"^\d{1,2}月\d{1,2}", d):
            fmt_kinds.add("9月9日 式")
    if len(fmt_kinds) > 1:
        warns.append({
            "code": "W2", "item": "日期格式不统一",
            "detail": "检出 %d 种绝对日期写法：%s" % (len(fmt_kinds), "、".join(sorted(fmt_kinds))),
        })

    # ---------- W3 缺溯源标注 ----------
    if no_trace_mark:
        warns.append({
            "code": "W3", "item": "缺 [S-x] 溯源标注",
            "detail": "%d 条条目未标注来源编号，复核时无法快速回溯原材料" % no_trace_mark,
        })

    return errors, warns, info


def render(report_path, errors, warns, info):
    L = ["# 日报/周报核验报告\n",
         "- 成稿：`%s`" % os.path.basename(report_path),
         "- 覆盖情况：高置信事项 %d 条，已覆盖 %d 条" % (
             info.get("high_total", 0), info.get("high_covered", 0)),
         "- 各模块条目数：%s" % "、".join(
             "%s %d" % (CATEGORY_CN[k], v) for k, v in info.get("item_counts", {}).items()),
         ""]
    if errors:
        L.append("## 结论：**不通过** —— %d 项 ERROR，须修复后重新核验。\n" % len(errors))
    else:
        L.append("## 结论：**通过**%s。\n" % (
            "（%d 项 WARN 需人工确认）" % len(warns) if warns else "，无 ERROR 与 WARN"))
    if errors:
        L.append("## ERROR\n| 代码 | 检查项 | 详情 |")
        L.append("|---|---|---|")
        for e in errors:
            L.append("| %s | %s | %s |" % (e["code"], e["item"], e["detail"].replace("|", "/")))
        L.append("")
    if warns:
        L.append("## WARN\n| 代码 | 检查项 | 详情 |")
        L.append("|---|---|---|")
        for w in warns:
            L.append("| %s | %s | %s |" % (w["code"], w["item"], w["detail"].replace("|", "/")))
        L.append("")
    return "\n".join(L)


def main():
    ap = argparse.ArgumentParser(description="日报/周报成稿核验")
    ap.add_argument("report", help="成稿 md/txt/docx")
    ap.add_argument("--items", required=True, help="extract_items.py 产出的 items.json")
    ap.add_argument("--materials", nargs="*", help="原始材料，用于核对人员与数据")
    ap.add_argument("--md", help="输出核验报告 markdown")
    ap.add_argument("--type", default="weekly", choices=["weekly", "daily"])
    args = ap.parse_args()

    for p in [args.report, args.items]:
        if not os.path.isfile(p):
            sys.exit("文件不存在：%s" % p)

    errors, warns, info = check(args.report, args.items, args.materials, args.type)

    print("=== 成稿核验：%s ===" % os.path.basename(args.report))
    print("模块条目数：%s" % "、".join("%s %d" % (CATEGORY_CN[k], v)
                                  for k, v in info["item_counts"].items()))
    print("高置信事项覆盖：%d/%d" % (info["high_covered"], info["high_total"]))
    print()
    if errors:
        print("ERROR（%d 项，阻断交付）：" % len(errors))
        for e in errors:
            print("  [%s] %s —— %s" % (e["code"], e["item"], e["detail"]))
    else:
        print("ERROR：无")
    print()
    if warns:
        print("WARN（%d 项）：" % len(warns))
        for w in warns:
            print("  [%s] %s —— %s" % (w["code"], w["item"], w["detail"]))
    else:
        print("WARN：无")

    if args.md:
        with open(args.md, "w", encoding="utf-8") as f:
            f.write(render(args.report, errors, warns, info))
        print("\n核验报告已写入：%s" % args.md)

    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
