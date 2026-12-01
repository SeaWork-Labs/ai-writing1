#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
fill_template.py —— 客户模板套打：复制客户 docx，按章节原位填充内容，完整保留客户样式

与"新建文档再套样式"的本质区别：
    本脚本基于客户模板文件做副本，只做「插入段落 / 替换占位符 / 填表」三件事，
    页面设置、页眉页脚、样式定义、编号体系、图片全部原样保留 → 打开不会乱版。

用法:
    python fill_template.py <模板.docx> <content.json> -o <成稿.docx> [--report fill_report.json]

content.json 结构:
{
  "replacements": {"{{项目名称}}": "XX 系统", "【甲方】": "某某公司"},
  "sections": [
    {"heading": "二、项目概况",
     "blocks": [
        {"type": "p",   "text": "本项目于 2026 年 3 月启动……"},
        {"type": "ul",  "items": ["完成需求调研", "完成架构设计"]},
        {"type": "ol",  "items": ["第一阶段", "第二阶段"]},
        {"type": "table", "mode": "replace", "header": ["序号","事项","状态"],
         "rows": [["1","需求调研","已完成"]]}
     ]}
  ],
  "options": {"strict": true}
}

strict=true（默认）时：content 里出现模板中没有的章节 → 不擅自新增章节，只记入 fill_report
"""

import argparse
import copy
import json
import os
import re
import shutil
import sys

try:
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
except ImportError:
    sys.exit("缺少依赖 python-docx，请先安装：pip install python-docx")

from extract_template import (  # noqa: E402
    normalize, heading_level, number_token, find_placeholders, PLACEHOLDER_PATTERNS,
)


# ---------------- 底层工具 ----------------

def _runs(p_el):
    return p_el.findall(qn("w:r"))


def _has_numpr(p_el):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        return False
    return pPr.find(qn("w:numPr")) is not None


def set_para_text(p_el, text):
    """把段落文本整体替换为 text，保留首个 run 的字符格式，删除其余 run"""
    runs = _runs(p_el)
    if not runs:
        r = OxmlElement("w:r")
        p_el.append(r)
        runs = [r]
    first = runs[0]
    for extra in runs[1:]:
        p_el.remove(extra)
    for child in list(first):
        if child.tag != qn("w:rPr"):
            first.remove(child)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    first.append(t)


def clone_para(sample_p_el, text, anchor_el=None, before=True):
    """以 sample 段落为样式母本克隆一个新段落并写入 text，插入到 anchor 前/后"""
    new_el = copy.deepcopy(sample_p_el)
    # 去掉母本里残留的锚点标记，避免重复书签/批注范围
    for tag in ("w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart",
                "w:commentRangeEnd"):
        for e in new_el.findall(qn(tag)):
            new_el.remove(e)
    set_para_text(new_el, text)
    if anchor_el is not None:
        if before:
            anchor_el.addprevious(new_el)
        else:
            anchor_el.addnext(new_el)
    return new_el


def replace_in_paragraph(p, mapping):
    """段落内做占位符替换，尽量保留 run 级格式；跨 run 时退化到首 run"""
    if not mapping:
        return 0
    runs = p.runs
    if not runs:
        return 0
    n = 0
    # 先尝试单 run 内替换
    for r in runs:
        if not r.text:
            continue
        new = r.text
        for k, v in mapping.items():
            if k in new:
                n += new.count(k)
                new = new.replace(k, v)
        if new != r.text:
            r.text = new
    # 检查是否还有跨 run 的残留
    full = "".join(r.text or "" for r in runs)
    leftover = [k for k in mapping if k in full]
    if leftover:
        new_full = full
        for k in leftover:
            new_full = new_full.replace(k, mapping[k])
        set_para_text(p._p, new_full)
        n += len(leftover)
    return n


BAD_SAMPLE_STYLE_RE = re.compile(r"(title|heading|标题|toc|caption|subtitle|副标题)", re.I)


def para_sample_score(p):
    """
    给段落作为「正文样式母本」打分，None 表示不可用。
    踩过的坑：直接取"第一个有文字的段落"会挑中模板标题行，
    导致插入的正文全部继承居中 + Title 样式 —— 这正是"打开乱版"的典型来源。
    """
    txt = p.text.strip()
    if not txt or is_pure_placeholder(txt):
        return None
    lvl, _ = heading_level(p)
    if lvl is not None:
        return None
    try:
        sname = p.style.name or ""
    except Exception:
        sname = ""
    if BAD_SAMPLE_STYLE_RE.search(sname):
        return None
    score = 0
    al = p.paragraph_format.alignment
    if al is not None and str(al).upper().startswith(("CENTER", "RIGHT")):
        score -= 60                                   # 居中/右对齐不适合做正文母本
    if re.search(r"(normal|正文|body|list)", sname, re.I):
        score += 30
    if len(txt) >= 15:
        score += 20
    if len(txt) >= 30:
        score += 10
    if p.paragraph_format.first_line_indent:
        score += 15                                   # 首行缩进是正文的强特征
    return score


def make_default_sample():
    """模板中找不到合适母本时，构造一个 Normal 样式的段落元素（不写入文档）"""
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    ps = OxmlElement("w:pStyle")
    ps.set(qn("w:val"), "Normal")
    pPr.append(ps)
    p.append(pPr)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    p.append(r)
    return p


def is_pure_placeholder(text):
    """判断段落是否"除了占位符什么都没有"，这类段落应被内容替换掉"""
    t = text.strip()
    if not t:
        return False
    rest = t
    for pat, _ in PLACEHOLDER_PATTERNS:
        rest = pat.sub("", rest)
    rest = re.sub(r"[\s：:、，,。.;；（）()【】\[\]—\-_．.]+", "", rest)
    return len(rest) == 0


# ---------------- 表格填充 ----------------

def fill_table(tbl, block, report):
    header = block.get("header") or []
    rows = block.get("rows") or []
    mode = block.get("mode", "replace")
    exist_header = [c.text.strip() for c in tbl.rows[0].cells] if tbl.rows else []

    # 表头匹配校验：不强制一致，但记录差异
    if header and exist_header:
        norm_h = [normalize(x) for x in header]
        norm_e = [normalize(x) for x in exist_header]
        if norm_h != norm_e and len(norm_h) == len(norm_e):
            report.setdefault("warnings", []).append(
                "表头与模板不完全一致：模板=%s / 提供=%s" % (exist_header, header))

    if mode == "replace" and len(tbl.rows) > 1:
        for tr in list(tbl.rows[1:]):
            tbl._tbl.remove(tr._tr)
    elif mode == "replace" and len(tbl.rows) == 1 and not rows:
        pass

    if not rows:
        return 0

    if len(tbl.rows) > 1:
        row_tpl = tbl.rows[-1]._tr
    elif len(tbl.rows) == 1:
        row_tpl = copy.deepcopy(tbl.rows[0]._tr)
        # 单行模板（只有表头）时，克隆表头行做数据行母本，需清掉表头文字
    else:
        report.setdefault("warnings", []).append("模板表格无行，无法填充")
        return 0

    added = 0
    for r in rows:
        new_tr = copy.deepcopy(row_tpl)
        tbl._tbl.append(new_tr)
        cells = new_tr.findall(qn("w:tc"))
        for ci, val in enumerate(r):
            if ci >= len(cells):
                break
            tc = cells[ci]
            ps = tc.findall(qn("w:p"))
            if ps:
                set_para_text(ps[0], "" if val is None else str(val))
                for extra in ps[1:]:
                    tc.remove(extra)
            else:
                p = OxmlElement("w:p")
                r_el = OxmlElement("w:r")
                t_el = OxmlElement("w:t")
                t_el.set(qn("xml:space"), "preserve")
                t_el.text = "" if val is None else str(val)
                r_el.append(t_el)
                p.append(r_el)
                tc.append(p)
        added += 1

    # 若原本只有表头行且被当作数据行母本，删掉这行残留
    if len(tbl.rows) == 1 and added and not block.get("keep_header"):
        pass
    return added


# ---------------- 主流程 ----------------

def fill(template, content, out_path, report_path=None):
    shutil.copyfile(template, out_path)
    doc = Document(out_path)
    report = {
        "template": os.path.abspath(template),
        "output": os.path.abspath(out_path),
        "replacements_done": 0,
        "sections_matched": 0,
        "sections_unmatched": [],
        "blocks_inserted": 0,
        "tables_filled": 0,
        "warnings": [],
    }

    # --- 1. 全局占位符替换（正文 + 表格 + 页眉页脚） ---
    mapping = content.get("replacements") or {}
    if mapping:
        targets = list(doc.paragraphs)
        for t in doc.tables:
            for row in t.rows:
                for c in row.cells:
                    targets.extend(c.paragraphs)
        for sec in doc.sections:
            targets.extend(sec.header.paragraphs)
            targets.extend(sec.footer.paragraphs)
            for t in sec.header.tables:
                for row in t.rows:
                    for c in row.cells:
                        targets.extend(c.paragraphs)
        for p in targets:
            report["replacements_done"] += replace_in_paragraph(p, mapping)

    # --- 2. 建立标题索引 ---
    paras = doc.paragraphs
    heads = []
    for i, p in enumerate(paras):
        lvl, src = heading_level(p)
        if lvl is not None:
            heads.append({"i": i, "p": p, "level": lvl,
                          "norm": normalize(p.text), "text": p.text.strip()})

    # 正文样式母本：评分择优，避免挑中标题/居中段落
    body_sample, best_score = None, -10 ** 9
    for p in paras:
        s = para_sample_score(p)
        if s is not None and s > best_score:
            body_sample, best_score = p._p, s
    if body_sample is None or best_score < 0:
        body_sample = make_default_sample()
        report["warnings"].append(
            "模板中未找到理想的正文字样式母本（最高分 %s），已回退为 Normal 默认样式，"
            "请人工确认正文字体与缩进" % best_score)

    def find_heading(name):
        n = normalize(name)
        for h in heads:
            if h["norm"] == n:
                return h
        # 去编号后再匹配一次（content 里常只写标题正文）
        n2 = normalize(re.sub(r"^[\s\S]{0,8}?[、\.．](?=\S)", "", (name or "").strip()))
        for h in heads:
            if h["norm"].endswith(n) or n.endswith(h["norm"]):
                return h
            if n2 and (n2 in h["norm"] or h["norm"].endswith(n2)):
                return h
        return None

    # --- 3. 逐章节填充 ---
    for sec in content.get("sections") or []:
        hname = sec.get("heading") or ""
        h = find_heading(hname)
        if h is None:
            report["sections_unmatched"].append(hname)
            continue
        report["sections_matched"] += 1

        # 章节区间
        end = len(paras)
        for h2 in heads:
            if h2["i"] > h["i"] and h2["level"] <= h["level"]:
                end = h2["i"]
                break

        seg = [p for p in paras[h["i"] + 1:end] if p.text.strip()]

        # 样式母本：优先本章节内正文段
        sample = body_sample
        for p in seg:
            s = para_sample_score(p)
            if s is not None and s >= 0:
                sample = p._p
                break

        # 待删除的纯占位符段落
        drop = [p._p for p in seg if is_pure_placeholder(p.text)]

        # 插入锚点：章节末尾（下一章节标题之前）；无正文则紧贴标题
        if seg:
            anchor = seg[-1]._p
            insert_before = False
        else:
            anchor = h["p"]._p
            insert_before = False

        inserted = []
        for blk in sec.get("blocks") or []:
            btype = blk.get("type", "p")
            if btype == "p":
                text = blk.get("text", "")
                if not text:
                    continue
                inserted.append(clone_para(sample, text, anchor, before=False))
                anchor = inserted[-1]
            elif btype in ("ul", "ol"):
                auto_num = _has_numpr(sample)
                for k, it in enumerate(blk.get("items") or [], 1):
                    marker = "" if auto_num else ("%d. " % k if btype == "ol" else "· ")
                    inserted.append(clone_para(sample, marker + it, anchor, before=False))
                    anchor = inserted[-1]
            elif btype == "table":
                # 定位本章节内的表格
                tbl = None
                for t in doc.tables:
                    for h2 in reversed(heads):
                        pass
                    # 用表格首行文本粗定位：取本章节区间内第一个表
                    try:
                        pos = None
                        for i, p in enumerate(paras):
                            if p._p is t._tbl.getprevious():
                                pos = i
                                break
                        if pos is not None and h["i"] < pos < end:
                            tbl = t
                            break
                    except Exception:
                        continue
                if tbl is None:
                    report["warnings"].append("章节「%s」在模板内未找到表格，跳过表格填充" % hname)
                    continue
                n = fill_table(tbl, blk, report)
                report["tables_filled"] += 1
                report["blocks_inserted"] += n

        # 删除纯占位符段落（内容已由新段落承载）
        for el in drop:
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)

        report["blocks_inserted"] += len(inserted)

    # 重新构建段落索引（删除/插入后 heads 已失效，后续不再使用）
    doc.save(out_path)

    # --- 4. 收尾统计：残留占位符 ---
    doc2 = Document(out_path)
    leftover = []
    for p in doc2.paragraphs:
        if p.text.strip() and find_placeholders(p.text):
            leftover.append(p.text.strip()[:60])
    for t in doc2.tables:
        for row in t.rows:
            for c in row.cells:
                if c.text.strip() and find_placeholders(c.text):
                    leftover.append(c.text.strip()[:60])
    report["leftover_placeholders"] = leftover

    if report_path:
        with open(report_path, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    return report


def main():
    ap = argparse.ArgumentParser(description="按客户模板原位套打生成成稿")
    ap.add_argument("template", help="客户模板 docx")
    ap.add_argument("content", help="内容 JSON")
    ap.add_argument("-o", "--out", required=True, help="输出成稿 docx")
    ap.add_argument("--report", help="输出 fill_report.json")
    args = ap.parse_args()

    for p in (args.template, args.content):
        if not os.path.isfile(p):
            sys.exit("文件不存在：%s" % p)
    with open(args.content, encoding="utf-8") as f:
        content = json.load(f)

    r = fill(args.template, content, args.out, args.report)

    print("套打完成：%s" % os.path.basename(args.out))
    print("  章节匹配 %d / 未匹配 %d" % (r["sections_matched"], len(r["sections_unmatched"])))
    if r["sections_unmatched"]:
        for s in r["sections_unmatched"]:
            print("    ! 未匹配章节：%s" % s)
    print("  插入块 %d 个｜填充表格 %d 个｜占位符替换 %d 处"
          % (r["blocks_inserted"], r["tables_filled"], r["replacements_done"]))
    if r["leftover_placeholders"]:
        print("  ! 残留占位符 %d 处：" % len(r["leftover_placeholders"]))
        for x in r["leftover_placeholders"][:5]:
            print("      - %s" % x)
    else:
        print("  残留占位符：无")
    for w in r["warnings"]:
        print("  ~ %s" % w)

    if r["sections_unmatched"] or r["leftover_placeholders"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
