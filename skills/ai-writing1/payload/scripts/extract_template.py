#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extract_template.py —— 客户模板解析：把一份真实客户 docx 模板解析为「模板契约」JSON

用法:
    python extract_template.py <模板.docx> [-o contract.json] [--md 契约摘要.md]

模板契约是场景1的唯一基准，后续两步都只认它:
    fill_template.py  按契约原位套打（复制客户模板，保留样式/页眉页脚/页面设置）
    check_doc.py      按契约逐章核验（章节完整率 / 标题层级 / 表格 / 页眉页脚 / 残留占位符）

设计要点:
    - 标题层级优先取 Word 内置大纲级别（outlineLvl），其次取样式名，最后才猜编号
    - 全文匹配一律用 normalize() 归一（去空白/全半角/常见标点），避免肉眼相同的标题对不上
    - 只描述不改写：本脚本不修改任何内容，输出只读契约
"""

import argparse
import json
import os
import re
import sys

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt
except ImportError:
    sys.exit("缺少依赖 python-docx，请先安装：pip install python-docx")

SCHEMA = "template-contract/v1"

# ---------------- 归一化 ----------------

_PUNCT = "（）()【】[]《》〈〉\"'“”‘’·、,，。.；;：:！!？?—-_~～"


def normalize(s):
    """标题/文本归一：去空白、去常见标点、全角转半角，用于跨文档稳定匹配"""
    if s is None:
        return ""
    s = str(s).replace("\u3000", " ").strip()
    out = []
    for ch in s:
        if ch.isspace():
            continue
        code = ord(ch)
        if 0xFF01 <= code <= 0xFF5E:          # 全角 → 半角
            ch = chr(code - 0xFEE0)
        if ch in _PUNCT:
            continue
        out.append(ch.lower())
    return "".join(out)


# ---------------- 编号与层级识别 ----------------

NUM_PATTERNS = [
    # (正则, 取到的编号, 由编号推断的层级)
    (re.compile(r"^第\s*([一二三四五六七八九十百零0-9]+)\s*[章节篇部分]"), 1),
    (re.compile(r"^([一二三四五六七八九十]+)\s*[、\.]"), 1),
    (re.compile(r"^[（(]\s*([一二三四五六七八九十]+)\s*[)）]"), 2),
    (re.compile(r"^(\d+)\s*\.\s*(\d+)\s*\.\s*(\d+)"), 3),
    (re.compile(r"^(\d+)\s*\.\s*(\d+)"), 2),
    (re.compile(r"^(\d+)\s*[、\.．]"), 1),
]

STYLE_HEADING_RE = re.compile(r"(?:heading|标题|title)\s*(\d+)", re.I)


def guess_level_by_number(text):
    """由编号形态推断层级，识别不了返回 None"""
    t = text.strip()
    for pat, lv in NUM_PATTERNS:
        if pat.match(t):
            return lv
    return None


def heading_level(p):
    """
    判定段落的标题层级，返回 (level, source)
    level 为 None 表示不是标题
    source: outline | style | number
    """
    # 1) Word 大纲级别（最可靠）
    try:
        pPr = p._p.pPr
        if pPr is not None and pPr.outlineLvl is not None:
            val = pPr.outlineLvl.val
            if val is not None and 0 <= int(val) <= 8:
                return int(val) + 1, "outline"
    except Exception:
        pass

    txt = p.text.strip()
    if not txt:
        return None, None

    # 2) 样式名
    try:
        sname = p.style.name or ""
    except Exception:
        sname = ""
    m = STYLE_HEADING_RE.search(sname)
    if m:
        return int(m.group(1)), "style"

    # 3) 编号形态（兜底：模板常有人手敲的"一、""1.1"）
    lv = guess_level_by_number(txt)
    if lv is not None:
        # 加粗/大字号可增强置信，这里不做强判定，交给调用方
        return lv, "number"

    return None, None


def number_token(text):
    """抽取标题的编号部分，如 '一、' / '（二）' / '3.2'；无编号返回 ''"""
    t = text.strip()
    for pat, _ in NUM_PATTERNS:
        m = pat.match(t)
        if m:
            return t[:m.end()].strip()
    return ""


# ---------------- 字体信息 ----------------

def font_info(p):
    """取段落首个非空 run 的字体信息"""
    for r in p.runs:
        if r.text.strip():
            rf = r._element.rPr.rFonts if (r._element.rPr is not None) else None
            ea = rf.get(qn("w:eastAsia")) if rf is not None else None
            return {
                "name": r.font.name,
                "east_asia": ea,
                "size_pt": round(r.font.size.pt, 1) if r.font.size else None,
                "bold": bool(r.font.bold),
            }
    return {"name": None, "east_asia": None, "size_pt": None, "bold": None}


def para_format_info(p):
    pf = p.paragraph_format
    return {
        "alignment": str(pf.alignment) if pf.alignment is not None else None,
        "first_line_indent_pt": round(pf.first_line_indent.pt, 1) if pf.first_line_indent else None,
        "line_spacing": round(pf.line_spacing, 2) if isinstance(pf.line_spacing, float) else (
            str(pf.line_spacing) if pf.line_spacing else None),
        "space_before_pt": round(pf.space_before.pt, 1) if pf.space_before else None,
        "space_after_pt": round(pf.space_after.pt, 1) if pf.space_after else None,
    }


# ---------------- 占位符 ----------------

PLACEHOLDER_PATTERNS = [
    (re.compile(r"\{\{[^}]{1,60}\}\}"), "mustache"),
    (re.compile(r"【[^】]{1,40}】"), "bracket"),
    (re.compile(r"\[\[[^\]]{1,60}\]\]"), "dbl_bracket"),
    (re.compile(r"(?:xxx+|×××+|XXX+|＿{2,}|_{3,})"), "underline"),
    (re.compile(r"(?:待填写|待补充|待补全|请填写|此处填写|自行填写|TBD|TODO)"), "hint"),
]


def find_placeholders(text):
    found = []
    for pat, kind in PLACEHOLDER_PATTERNS:
        for m in pat.finditer(text):
            found.append({"text": m.group(0), "kind": kind, "pos": m.start()})
    return found


# ---------------- 主解析 ----------------

def analyze(path):
    doc = Document(path)
    body = doc.element.body
    paras = doc.paragraphs

    # --- 页面设置 / 页眉页脚 ---
    sections = []
    for si, sec in enumerate(doc.sections):
        hdr_text = "\n".join(p.text.strip() for p in sec.header.paragraphs if p.text.strip())
        ftr_text = "\n".join(p.text.strip() for p in sec.footer.paragraphs if p.text.strip())
        sections.append({
            "index": si,
            "page": {
                "width_cm": round(sec.page_width.cm, 2) if sec.page_width else None,
                "height_cm": round(sec.page_height.cm, 2) if sec.page_height else None,
                "orientation": str(sec.orientation) if sec.orientation else None,
                "margin_cm": {
                    "top": round(sec.top_margin.cm, 2) if sec.top_margin else None,
                    "bottom": round(sec.bottom_margin.cm, 2) if sec.bottom_margin else None,
                    "left": round(sec.left_margin.cm, 2) if sec.left_margin else None,
                    "right": round(sec.right_margin.cm, 2) if sec.right_margin else None,
                },
            },
            "header": hdr_text,
            "footer": ftr_text,
        })

    # --- 逐段落扫描 ---
    headings = []
    body_samples = []
    placeholders = []
    ordered = []          # (kind, idx, obj) 保序：段落与表格交错

    for i, p in enumerate(paras):
        txt = p.text.strip()
        lvl, src = heading_level(p)
        if txt:
            for ph in find_placeholders(txt):
                ph["para_index"] = i
                ph["context"] = txt[:60]
                placeholders.append(ph)
        if lvl is not None:
            headings.append({
                "index": i,
                "level": lvl,
                "level_source": src,
                "text": txt,
                "norm": normalize(txt),
                "number": number_token(txt),
                "style": (p.style.name if p.style is not None else None),
                "font": font_info(p),
                "format": para_format_info(p),
            })
            ordered.append(("heading", i, len(headings) - 1))
        elif txt:
            if len(body_samples) < 3 and len(txt) > 8:
                body_samples.append({
                    "index": i, "text": txt[:80], "style": p.style.name if p.style else None,
                    "font": font_info(p), "format": para_format_info(p),
                })
            ordered.append(("para", i, None))

    # --- 表格：归属到最近的前置标题 ---
    tables = []
    for ti, tb in enumerate(doc.tables):
        head = None
        # 定位表格在段落序列中的位置
        pos = None
        for i, p in enumerate(paras):
            if p._p is tb._tbl.getprevious():
                pos = i
                break
        for h in reversed(headings):
            if pos is None or h["index"] < pos:
                head = h
                break
        rows = []
        for r in tb.rows:
            rows.append([c.text.strip() for c in r.cells])
        tables.append({
            "index": ti,
            "after_para": pos,
            "section": head["text"] if head else None,
            "rows": len(tb.rows),
            "cols": len(tb.columns) if tb.columns else 0,
            "style": tb.style.name if tb.style is not None else None,
            "header_row": rows[0] if rows else [],
            "sample_row": rows[1] if len(rows) > 1 else [],
        })

    # --- 章节区间：每个标题管辖到下一个 level<=自身 的标题 ---
    for k, h in enumerate(headings):
        end = len(paras)
        for h2 in headings[k + 1:]:
            if h2["level"] <= h["level"]:
                end = h2["index"]
                break
        seg = [p for p in paras[h["index"] + 1:end] if p.text.strip()]
        h["body_para_count"] = len(seg)
        h["has_content"] = len(seg) > 0
        h["child_count"] = sum(
            1 for h2 in headings[k + 1:]
            if h2["level"] > h["level"] and h2["index"] < end
        )

    # 编号体系
    levels_seen = sorted(set(h["level"] for h in headings))
    num_kinds = sorted(set(
        ("chapter" if h["number"].startswith("第") else
         "cn" if re.match(r"^[一二三四五六七八九十]", h["number"]) else
         "arabic" if re.match(r"^\d", h["number"]) else "none")
        for h in headings if h["number"]
    ))

    return {
        "schema": SCHEMA,
        "source_file": os.path.abspath(path),
        "source_name": os.path.basename(path),
        "properties": {
            "title": doc.core_properties.title or "",
            "author": doc.core_properties.author or "",
        },
        "counts": {
            "paragraphs": len(paras),
            "headings": len(headings),
            "tables": len(doc.tables),
            "sections": len(doc.sections),
        },
        "page_sections": sections,
        "heading_levels": levels_seen,
        "numbering_style": num_kinds,
        "headings": headings,
        "tables": tables,
        "body_style_samples": body_samples,
        "placeholders": placeholders,
    }


# ---------------- 摘要输出 ----------------

def to_markdown(c):
    L = []
    L.append("# 模板契约摘要：%s\n" % c["source_name"])
    L.append("> 由 extract_template.py 自动生成 · schema %s\n" % c["schema"])
    st = c["counts"]
    L.append("- 段落 %d / 标题 %d / 表格 %d / 节 %d"
             % (st["paragraphs"], st["headings"], st["tables"], st["sections"]))
    L.append("- 标题层级：%s" % (c["heading_levels"] or "无"))
    L.append("- 编号体系：%s" % (c["numbering_style"] or "无显式编号"))
    ps = c["page_sections"][0] if c["page_sections"] else {}
    if ps:
        L.append("- 页面：%s cm × %s cm，页边距 上%s/下%s/左%s/右%s cm" % (
            ps["page"]["width_cm"], ps["page"]["height_cm"],
            ps["page"]["margin_cm"]["top"], ps["page"]["margin_cm"]["bottom"],
            ps["page"]["margin_cm"]["left"], ps["page"]["margin_cm"]["right"]))
        L.append("- 页眉：%s｜页脚：%s" % (ps["header"] or "（空）", ps["footer"] or "（空）"))
    L.append("")

    L.append("## 章节结构（套打与核验的唯一基准）\n")
    L.append("| 序 | 层级 | 编号 | 标题 | 层级来源 | 模板内正文段数 |")
    L.append("|---:|---:|---|---|---|---:|")
    for i, h in enumerate(c["headings"], 1):
        L.append("| %d | H%d | %s | %s | %s | %d |" % (
            i, h["level"], h["number"] or "—", h["text"],
            {"outline": "大纲级", "style": "样式", "number": "编号推断"}.get(h["level_source"], h["level_source"]),
            h["body_para_count"]))
    L.append("")

    if c["tables"]:
        L.append("## 表格清单\n")
        L.append("| 序 | 所属章节 | 行数 | 列数 | 表头 | 样式 |")
        L.append("|---:|---|---:|---:|---|---|")
        for i, t in enumerate(c["tables"], 1):
            L.append("| %d | %s | %d | %d | %s | %s |" % (
                i, t["section"] or "—", t["rows"], t["cols"],
                " / ".join(x or "—" for x in t["header_row"][:6]), t["style"] or "—"))
        L.append("")

    if c["placeholders"]:
        L.append("## 占位符清单（需全部替换）\n")
        seen = set()
        for ph in c["placeholders"]:
            key = (ph["text"], ph["kind"])
            if key in seen:
                continue
            seen.add(key)
            L.append("- `%s`（%s）— 出现于：%s" % (ph["text"], ph["kind"], ph["context"][:50]))
        L.append("")

    return "\n".join(L)


def main():
    ap = argparse.ArgumentParser(description="解析客户 docx 模板为模板契约 JSON")
    ap.add_argument("template", help="客户模板 docx 路径")
    ap.add_argument("-o", "--out", help="输出 contract.json 路径（默认与模板同目录）")
    ap.add_argument("--md", help="额外输出人类可读的契约摘要 markdown")
    args = ap.parse_args()

    if not os.path.isfile(args.template):
        sys.exit("模板文件不存在：%s" % args.template)

    c = analyze(args.template)
    out = args.out or os.path.splitext(args.template)[0] + ".contract.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(c, f, ensure_ascii=False, indent=2)

    print("已解析模板：%s" % c["source_name"])
    print("  标题 %d 个（层级 %s）｜表格 %d 个｜占位符 %d 处"
          % (c["counts"]["headings"], c["heading_levels"] or "无",
             c["counts"]["tables"], len({(p["text"], p["kind"]) for p in c["placeholders"]})))
    print("  契约已写入：%s" % out)

    if args.md:
        with open(args.md, "w", encoding="utf-8") as f:
            f.write(to_markdown(c))
        print("  摘要已写入：%s" % args.md)


if __name__ == "__main__":
    main()
