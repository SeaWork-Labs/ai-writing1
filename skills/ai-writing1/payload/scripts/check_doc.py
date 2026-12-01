#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_doc.py —— 成稿对照模板契约核验（场景1 交付前必跑）

用法:
    python check_doc.py <成稿.docx> --contract <contract.json> [--materials 资料1.md 资料2.txt]
                        [--md 核验报告.md] [--min-chars 30]

检查项（ERROR 会令退出码为 1，禁止交付）:
    E1 章节完整率 100%     —— 模板契约中每个标题在成稿中都必须存在
    E2 章节顺序一致        —— 成稿标题出现顺序须与模板一致
    E3 标题层级一致        —— 同一标题的大纲层级须与模板相同（防"打开无层级/导航乱"）
    E4 页眉页脚一致        —— 客户页眉页脚不得丢失或被改
    E5 页面设置一致        —— 页边距/纸张/方向不得变（防"打开乱版"）
    E6 无残留占位符        —— {{}} 【】 待填写 等必须全部替换
    E7 章节内容不为空      —— 叶子章节（无子章节）必须有正文，防内容丢失
检查项（WARN，需人工确认但不阻断）:
    W1 编号体系不一致      —— 如模板用"一、"成稿用"1."
    W2 表格数量/表头差异
    W3 资料中的关键数据未在成稿出现（疑似内容丢失）
"""

import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from extract_template import analyze, normalize, find_placeholders  # noqa: E402


def n(s):
    return normalize(s)


def check(gen_path, contract_path, materials=None, min_chars=30):
    with open(contract_path, encoding="utf-8") as f:
        contract = json.load(f)
    gen = analyze(gen_path)

    errors, warns, info = [], [], {}

    c_heads = contract.get("headings") or []
    g_heads = gen.get("headings") or []

    # ---------- E1 章节完整率 ----------
    g_norm = [h["norm"] for h in g_heads]
    g_set = set(g_norm)
    missing = [h for h in c_heads if h["norm"] not in g_set]
    total = len(c_heads) or 1
    rate = (total - len(missing)) / total * 100
    info["chapter_total"] = len(c_heads)
    info["chapter_found"] = len(c_heads) - len(missing)
    info["chapter_rate"] = round(rate, 1)
    if missing:
        errors.append({
            "code": "E1", "item": "章节完整率",
            "detail": "完整率 %.1f%%（%d/%d），缺失 %d 个：%s" % (
                rate, info["chapter_found"], len(c_heads), len(missing),
                "、".join(h["text"][:20] for h in missing[:8])),
        })

    # ---------- E2 章节顺序 ----------
    common = [h for h in c_heads if h["norm"] in g_set]
    seq_c = [g_norm.index(h["norm"]) for h in common]
    if seq_c != sorted(seq_c):
        bad = []
        for a, b in zip(common, common[1:]):
            if g_norm.index(a["norm"]) > g_norm.index(b["norm"]):
                bad.append("%s 应早于 %s" % (a["text"][:14], b["text"][:14]))
        errors.append({
            "code": "E2", "item": "章节顺序",
            "detail": "成稿章节顺序与模板不一致：%s" % "；".join(bad[:5]),
        })

    # ---------- E3 标题层级 ----------
    gmap = {h["norm"]: h for h in g_heads}
    lvl_bad = []
    for h in common:
        g = gmap.get(h["norm"])
        if g and g["level"] != h["level"]:
            lvl_bad.append("「%s」模板 H%d → 成稿 H%d"
                           % (h["text"][:18], h["level"], g["level"]))
    if lvl_bad:
        errors.append({
            "code": "E3", "item": "标题层级",
            "detail": "%d 处层级不一致：%s" % (len(lvl_bad), "；".join(lvl_bad[:5])),
        })

    # ---------- E4 页眉页脚 ----------
    for i, cs in enumerate(contract.get("page_sections") or []):
        gs = gen["page_sections"][i] if i < len(gen["page_sections"]) else None
        if not gs:
            break
        if n(cs.get("header", "")) != n(gs.get("header", "")):
            errors.append({
                "code": "E4", "item": "页眉",
                "detail": "第 %d 节不一致：模板「%s」→ 成稿「%s」" % (
                    i + 1, cs.get("header", "")[:30], gs.get("header", "")[:30]),
            })
        if n(cs.get("footer", "")) != n(gs.get("footer", "")):
            errors.append({
                "code": "E4", "item": "页脚",
                "detail": "第 %d 节不一致：模板「%s」→ 成稿「%s」" % (
                    i + 1, cs.get("footer", "")[:30], gs.get("footer", "")[:30]),
            })

    # ---------- E5 页面设置 ----------
    for i, cs in enumerate(contract.get("page_sections") or []):
        gs = gen["page_sections"][i] if i < len(gen["page_sections"]) else None
        if not gs:
            break
        cp, gp = cs["page"], gs["page"]
        diffs = []
        for k in ("width_cm", "height_cm", "orientation"):
            if cp.get(k) != gp.get(k):
                diffs.append("%s %s→%s" % (k, cp.get(k), gp.get(k)))
        for k in ("top", "bottom", "left", "right"):
            if cp["margin_cm"].get(k) != gp["margin_cm"].get(k):
                diffs.append("margin.%s %s→%s" % (k, cp["margin_cm"].get(k), gp["margin_cm"].get(k)))
        if diffs:
            errors.append({
                "code": "E5", "item": "页面设置",
                "detail": "第 %d 节：%s" % (i + 1, "；".join(diffs)),
            })

    # ---------- E6 残留占位符 ----------
    leftovers = []
    for h in gen.get("headings") or []:
        pass
    from docx import Document
    doc = Document(gen_path)
    for p in doc.paragraphs:
        if p.text.strip() and find_placeholders(p.text):
            leftovers.append(p.text.strip()[:50])
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                if c.text.strip() and find_placeholders(c.text):
                    leftovers.append(c.text.strip()[:50])
    if leftovers:
        errors.append({
            "code": "E6", "item": "残留占位符",
            "detail": "%d 处未替换：%s" % (len(leftovers), "；".join(leftovers[:5])),
        })

    # ---------- E7 叶子章节内容不为空 ----------
    from docx import Document as _D
    d2 = _D(gen_path)
    all_paras = d2.paragraphs
    g_levels = {}
    for p in all_paras:
        pass
    # 重新定位成稿中的标题索引
    from extract_template import heading_level
    gh_idx = []
    for i, p in enumerate(all_paras):
        lvl, _ = heading_level(p)
        if lvl is not None:
            gh_idx.append({"i": i, "level": lvl, "norm": n(p.text)})

    # 表格文本按落位归属到章节（章节正文可能整段以表格承载，只算段落会误判为空）
    tbl_pos = []
    for ti, t in enumerate(d2.tables):
        pos = None
        for i, p in enumerate(all_paras):
            if p._p is t._tbl.getprevious():
                pos = i
                break
        tbl_pos.append((pos if pos is not None else -1,
                        "".join(c.text for r in t.rows for c in r.cells)))

    empties = []
    for h in c_heads:
        if h.get("child_count", 0) > 0:      # 有子章节，自身可无正文
            continue
        gi = None
        for k, g in enumerate(gh_idx):
            if g["norm"] == h["norm"]:
                gi = k
                break
        if gi is None:
            continue                          # 已在 E1 报缺失
        start = gh_idx[gi]["i"]
        end = len(all_paras)
        for g2 in gh_idx[gi + 1:]:
            if g2["level"] <= gh_idx[gi]["level"]:
                end = g2["i"]
                break
        body = "".join(p.text for p in all_paras[start + 1:end])
        body += "".join(txt for pos, txt in tbl_pos if start < pos < end)
        if len(body.strip()) < min_chars:
            empties.append("%s（%d 字）" % (h["text"][:18], len(body.strip())))
    if empties:
        errors.append({
            "code": "E7", "item": "章节内容为空",
            "detail": "%d 个叶子章节无正文：%s" % (len(empties), "；".join(empties[:6])),
        })

    # ---------- W1 编号体系 ----------
    c_num = set(h.get("number", "") for h in c_heads if h.get("number"))
    g_num = set(h.get("number", "") for h in g_heads if h.get("number"))
    if c_num and g_num:
        def kind(s):
            return ("chapter" if s.startswith("第") else
                    "cn" if re.match(r"^[一二三四五六七八九十]", s) else "arabic")
        ck = {kind(x) for x in c_num}
        gk = {kind(x) for x in g_num}
        if ck and gk and not (ck & gk):
            warns.append({
                "code": "W1", "item": "编号体系",
                "detail": "模板用 %s，成稿用 %s" % ("/".join(ck), "/".join(gk)),
            })

    # ---------- W2 表格 ----------
    ct = contract.get("tables") or []
    gt = gen.get("tables") or []
    if len(ct) != len(gt):
        warns.append({
            "code": "W2", "item": "表格数量",
            "detail": "模板 %d 个 → 成稿 %d 个" % (len(ct), len(gt)),
        })
    else:
        for a, b in zip(ct, gt):
            if a["cols"] != b["cols"]:
                warns.append({
                    "code": "W2", "item": "表格列数",
                    "detail": "模板表 %d 列 → 成稿 %d 列（表头：%s）"
                              % (a["cols"], b["cols"], "/".join(a["header_row"][:4])),
                })

    # ---------- W3 资料关键数据是否落入成稿 ----------
    if materials:
        full_text = "\n".join(p.text for p in all_paras)
        for t in d2.tables:
            for row in t.rows:
                for c in row.cells:
                    full_text += "\n" + c.text
        full_norm = n(full_text)
        missing_facts, checked = [], 0
        for mp in materials:
            if not os.path.isfile(mp):
                continue
            with open(mp, encoding="utf-8", errors="ignore") as f:
                mt = f.read()
            # 抽取「数字+单位」与书名号/引号内专名作为关键事实
            facts = re.findall(r"\d+(?:\.\d+)?\s*(?:%|万元|亿元|元|天|周|个月|人|台|套|项|次|页|条|小时|分钟)", mt)
            facts += re.findall(r"《[^》]{2,20}》", mt)
            for fct in set(facts):
                checked += 1
                if n(fct) and n(fct) not in full_norm:
                    missing_facts.append(fct)
        info["fact_checked"] = checked
        if missing_facts:
            warns.append({
                "code": "W3", "item": "资料数据疑似丢失",
                "detail": "检查 %d 项，%d 项未在成稿出现：%s"
                          % (checked, len(missing_facts), "、".join(sorted(missing_facts)[:10])),
            })

    return errors, warns, info


def render(gen_path, contract_path, errors, warns, info):
    L = ["# 成稿核验报告\n",
         "- 成稿：`%s`" % os.path.basename(gen_path),
         "- 基准契约：`%s`" % os.path.basename(contract_path),
         "- 章节完整率：**%.1f%%**（%d/%d）" % (
             info.get("chapter_rate", 0), info.get("chapter_found", 0), info.get("chapter_total", 0)),
         ""]
    L.append("## 结论\n")
    if errors:
        L.append("**不通过** —— %d 项 ERROR，须修复后重新核验方可交付。\n" % len(errors))
    else:
        L.append("**通过** —— 无 ERROR%s。\n" % (
            "（%d 项 WARN 需人工确认）" % len(warns) if warns else ""))
    if errors:
        L.append("## ERROR（阻断交付）\n")
        L.append("| 代码 | 检查项 | 详情 |")
        L.append("|---|---|---|")
        for e in errors:
            L.append("| %s | %s | %s |" % (e["code"], e["item"], e["detail"].replace("|", "/")))
        L.append("")
    if warns:
        L.append("## WARN（需人工确认）\n")
        L.append("| 代码 | 检查项 | 详情 |")
        L.append("|---|---|---|")
        for w in warns:
            L.append("| %s | %s | %s |" % (w["code"], w["item"], w["detail"].replace("|", "/")))
        L.append("")
    return "\n".join(L)


def main():
    ap = argparse.ArgumentParser(description="成稿对照模板契约核验")
    ap.add_argument("doc", help="待核验成稿 docx")
    ap.add_argument("--contract", required=True, help="模板契约 JSON")
    ap.add_argument("--materials", nargs="*", help="原始资料文件，用于检查内容是否丢失")
    ap.add_argument("--md", help="输出核验报告 markdown")
    ap.add_argument("--min-chars", type=int, default=30, help="叶子章节最小正文字数")
    args = ap.parse_args()

    for p in [args.doc, args.contract]:
        if not os.path.isfile(p):
            sys.exit("文件不存在：%s" % p)

    errors, warns, info = check(args.doc, args.contract, args.materials, args.min_chars)

    print("=== 成稿核验：%s ===" % os.path.basename(args.doc))
    print("章节完整率：%.1f%%（%d/%d）" % (
        info.get("chapter_rate", 0), info.get("chapter_found", 0), info.get("chapter_total", 0)))
    if info.get("fact_checked"):
        print("资料关键数据检查：%d 项" % info["fact_checked"])
    print()
    if errors:
        print("ERROR（%d 项，阻断交付）：" % len(errors))
        for e in errors:
            print("  [%s] %s —— %s" % (e["code"], e["item"], e["detail"]))
    else:
        print("ERROR：无")
    print()
    if warns:
        print("WARN（%d 项，需人工确认）：" % len(warns))
        for w in warns:
            print("  [%s] %s —— %s" % (w["code"], w["item"], w["detail"]))
    else:
        print("WARN：无")

    if args.md:
        with open(args.md, "w", encoding="utf-8") as f:
            f.write(render(args.doc, args.contract, errors, warns, info))
        print("\n核验报告已写入：%s" % args.md)

    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
