#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extract_items.py —— 从会议纪要 / 成员工作记录中抽取「事项候选」并逐条溯源

用法:
    python extract_items.py <材料1.md> [材料2.txt ...] [-o items.json] [--md 待核对清单.md]

为场景2（日报/周报）提供两样东西:
    1. 事项候选池 —— 每条带 S-xx 编号、来源文件行号、原文摘录，确保"有效事项无遗漏"可核对
    2. 状态证据   —— 命中的状态标记词与人员/日期/数量，供归档到五分类

注意：本脚本只做「候选抽取 + 证据标注」，不做最终语义归类。
      归类与成文由模型完成，最后由 check_report.py 反向核验。
"""

import argparse
import json
import os
import re
import sys

CATEGORY_CN = {
    "completed": "已完成工作",
    "ongoing": "进行中事项",
    "planned": "下一步计划",
    "risk": "风险与问题",
    "coord": "需协调事项",
}

# ---------------- 状态词库（分强弱，用于位置竞争） ----------------
# 强完成态：明确的结果性表述
# 说明：词条支持正则，用于覆盖"已全部修复""已全部完成"这类插入副词的写法
STRONG_DONE = ["已完成", "已上线", "已交付", "已提交", "已确认", "已评审", "已通过",
               r"已(?:全部|经)?修复", r"已(?:全部|经)?解决", r"已(?:全部|经)?完成",
               "已关闭", "已验收", "已部署", "已发布", "已归档",
               "已同步", "已回复", "已合并", "已签署"]
# 弱完成态：光秃秃的"完成"，可能是进度量化（"完成 3 个报表"），需让位给进行中
WEAK_DONE = ["完成", "搞定", "结束"]
ONGOING = ["进行中", "开发中", "测试中", "联调中", "推进中", "整改中", "优化中",
           "开展中", "跟进中", "持续", "已启动"]   # 已启动 ≠ 已完成，属进行中
# 强计划态：明确未来意向
STRONG_PLANNED = ["计划", "拟", "预计", "下一步", "下周", "明日", "明天", "待开始", "即将"]
# 弱计划态：可被"进行中"压过（"开始准备…进行中"算进行中，不算计划）
WEAK_PLANNED = ["准备", "安排", "后续", "打算", "排期"]
RISK = ["风险", "阻塞", "卡在", "卡住", "延期", "滞后", "预警", "隐患",
        "故障", "缺陷", "不足", "困难", "无法", "未能", "未通过", "失败", "问题"]
# 协调态用正则，避免把"对接"这类普通工作动作误判为协调
COORD_PATS = [
    re.compile(r"协调"),
    re.compile(r"配合"),
    re.compile(r"待确认"),
    re.compile(r"需[^，。；]{0,12}提供"),   # 跨距须够长："需甲方于 9 月 8 日前提供"
    re.compile(r"请[^，。；]{0,10}协助"),
    re.compile(r"需[^，。；]{0,8}支持"),
]

# 会议元信息行不是事项，且会污染人员识别（"时间："会被当成人名）
METADATA_RE = re.compile(
    r"^\s*(?:[-*•·]|\d+[.、．])?\s*"
    r"(?:会议)?(?:时间|地点|参会|参会人员|参加人员|出席|记录人|主持人|会议主题|会议地点)"
    r"\s*[:：]")
# 否定前缀：出现在完成态词之前即否定（"未完成"不是完成）
NEGATIONS = ("未", "没有", "尚未", "未能", "还没", "未能够")

PERSON_PATS = [
    re.compile(r"负责人[:：]\s*([\u4e00-\u9fa5]{2,4})"),
    re.compile(r"(?:负责|跟进|牵头|完成|提交)[人]?[:：]\s*([\u4e00-\u9fa5]{2,4})"),
    re.compile(r"@([\u4e00-\u9fa5]{2,4})"),
    # 列表项开头的"张三：…"——必须处理 "- " "1. " 等前缀，否则 ^ 锚点失效
    re.compile(r"^\s*(?:[-*•·]|\d+[.、．])\s*([\u4e00-\u9fa5]{2,4})\s*[:：]"),
    re.compile(r"^([\u4e00-\u9fa5]{2,4})\s*[:：]"),
    re.compile(r"[(（]([\u4e00-\u9fa5]{2,4})[)）]"),
]

DATE_PATS = [
    re.compile(r"20\d{2}\s*[-/年]\s*\d{1,2}\s*[-/月]\s*\d{1,2}\s*日?"),
    re.compile(r"\d{1,2}\s*月\s*\d{1,2}\s*[日号]"),
    re.compile(r"(?:本周|下周|上周|今日|今天|明天|明日|昨天|昨日)"),
    re.compile(r"(?:周|星期)[一二三四五六日天]"),
    re.compile(r"20\d{2}\s*年?\s*Q[1-4]"),
]

QUANTITY_PAT = re.compile(
    r"\d+(?:\.\d+)?\s*(?:%|万元|亿元|元|天|周|个月|月|人|台|套|项|个|次|页|条|小时|分钟|版本)")

LIST_RE = re.compile(r"^\s*(?:[-*•·]|\d+[.、．]|[（(]\d+[)）])\s+(.*)$")
MD_HEAD_RE = re.compile(r"^\s{0,3}#{1,6}\s+(.*)$")


# ---------------- 角色词过滤 ----------------
PERSON_STOPWORDS = {"甲方代表", "乙方代表", "项目经理", "产品经理", "开发人员",
                    "测试人员", "运维人员", "相关人员", "各组", "全体", "负责人"}
PERSON_SUFFIX_RE = re.compile(r"(代表|经理|总监|组长|组员|部门|组|部|中心|系统|平台|公司|项目|团队)$")


def _valid_person(v):
    if not v or len(v) < 2 or len(v) > 4:
        return False
    if v in PERSON_STOPWORDS:
        return False
    if PERSON_SUFFIX_RE.search(v):
        return False
    return True


def extract_persons(text):
    out = []
    for pat in PERSON_PATS:
        for m in pat.finditer(text):
            v = m.group(1)
            if v not in out and _valid_person(v):
                out.append(v)
    return out


def extract_dates(text):
    out = []
    for pat in DATE_PATS:
        for m in pat.finditer(text):
            v = m.group(0).strip()
            if v not in out:
                out.append(v)
    return out


# ---------------- 状态判定 ----------------

def _earliest(text, words, negations=()):
    """返回 (命中词, 最早位置)；被否定前缀修饰的匹配跳过。词条按正则编译"""
    best = None
    for w in words:
        for m in re.finditer(w, text):
            if negations and any(
                    text[max(0, m.start() - len(n)):m.start()] == n for n in negations):
                continue
            if best is None or m.start() < best[1]:
                best = (w, m.start())
    return best


def _earliest_pat(text, pats):
    best = None
    for pat in pats:
        m = pat.search(text)
        if m and (best is None or m.start() < best[1]):
            best = (m.group(0), m.start())
    return best


def detect_status(text):
    """
    判定事项状态，返回 (类别, 命中词)。
    判定顺序：协调 → 风险 → 状态竞争（计划/进行中/已完成）
    """
    t = text or ""
    coord = _earliest_pat(t, COORD_PATS)
    risk = _earliest(t, RISK)
    done_s = _earliest(t, STRONG_DONE, NEGATIONS)
    done_w = _earliest(t, WEAK_DONE, NEGATIONS)
    ong = _earliest(t, ONGOING)
    plan_s = _earliest(t, STRONG_PLANNED)
    plan_w = _earliest(t, WEAK_PLANNED)

    def before(a, b):
        """a 是否早于 b（b 为空则 a 胜出）"""
        if a is None:
            return False
        return b is None or a[1] < b[1]

    # 协调 / 风险描述的是事项性质，优先于状态词（但要让位于已明确的完成事实）
    if coord and before(coord, done_s):
        return "coord", coord[0]
    if risk and before(risk, done_s):
        return "risk", risk[0]

    # 计划态：强计划词早于完成事实 → 计划；如"计划于 9/10 完成"不可判为已完成
    if plan_s and before(plan_s, done_s):
        return "planned", plan_s[0]
    # 进行中优先于弱完成词（"开发中，完成 3 个报表"是进行中，不是已完成）
    if ong and (done_s is None or ong[1] < done_s[1]):
        return "ongoing", ong[0]
    if done_s:
        return "completed", done_s[0]
    if plan_s:
        return "planned", plan_s[0]
    if done_w:
        return "completed", done_w[0]
    if ong:
        return "ongoing", ong[0]
    if plan_w:
        return "planned", plan_w[0]
    return None, None


# ---------------- 材料读取 ----------------

def read_material(path):
    """读取材料，返回 [(行号, 文本)]"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        try:
            from docx import Document
        except ImportError:
            sys.exit("读取 docx 需要 python-docx")
        d = Document(path)
        return [(i + 1, p.text.strip()) for i, p in enumerate(d.paragraphs)]
    with open(path, encoding="utf-8", errors="ignore") as f:
        return [(i + 1, ln.rstrip("\n")) for i, ln in enumerate(f.readlines())]


def is_noise(line):
    s = line.strip()
    if not s:
        return True
    if re.fullmatch(r"[-=*_—\s]{3,}", s):
        return True
    if len(s) < 4:
        return True
    if re.fullmatch(r"\|[\s\-:|]+\|", s):
        return True
    return False


def analyze_files(paths):
    items = []
    sid = 0
    for path in paths:
        if not os.path.isfile(path):
            print("  ! 跳过不存在的文件：%s" % path, file=sys.stderr)
            continue
        context_person = None          # 由 "## 张三" 这类小标题提供的人员归属
        for lineno, text in read_material(path):
            if is_noise(text) or METADATA_RE.match(text):
                continue
            head = MD_HEAD_RE.match(text)
            if head:
                # 章节标题本身不是事项，但可为其下条目提供人员上下文
                ht = head.group(1).strip()
                if re.fullmatch(r"[\u4e00-\u9fa5]{2,4}(?:（[^）]*）)?", ht):
                    context_person = re.sub(r"（[^）]*）", "", ht)
                continue
            m = LIST_RE.match(text)
            is_item = bool(m)
            body = m.group(1).strip() if m else text.strip()
            cat, marker = detect_status(body)
            persons = extract_persons(text)
            if context_person and context_person not in persons:
                persons.insert(0, context_person)
            dates = extract_dates(text)
            quantities = QUANTITY_PAT.findall(text)

            if cat and len(body) >= 6:
                conf = "high"
            elif is_item and len(body) >= 6:
                conf = "mid"
            elif cat:
                conf = "mid"
            else:
                conf = "low"
            if conf == "low" and len(body) < 10:
                continue

            sid += 1
            items.append({
                "id": "S-%02d" % sid,
                "source": os.path.basename(path),
                "line": lineno,
                "raw": text.strip(),
                "body": body,
                "is_list_item": is_item,
                "status": cat,
                "status_marker": marker,
                "suggested_category": CATEGORY_CN.get(cat),
                "persons": persons,
                "dates": dates,
                "quantities": quantities,
                "confidence": conf,
            })
    return items


def to_markdown(items, files):
    L = ["# 事项候选清单（待核对）\n",
         "> 由 extract_items.py 从 %d 份材料抽取，共 %d 条候选。" % (len(files), len(items)),
         "> **本清单是「无遗漏」的核对基准**：成文后须逐条确认已覆盖，或说明为何不计入。\n"]
    for cat in ["completed", "ongoing", "planned", "risk", "coord", None]:
        sub = [x for x in items if x["status"] == cat]
        if not sub:
            continue
        L.append("## %s（%d 条）\n" % (CATEGORY_CN.get(cat, "未分类/待判断"), len(sub)))
        L.append("| 编号 | 事项摘录 | 负责人 | 日期 | 状态依据 | 置信 | 出处 |")
        L.append("|---|---|---|---|---|---|---|")
        for x in sub:
            L.append("| %s | %s | %s | %s | %s | %s | %s:%d |" % (
                x["id"],
                x["body"][:46].replace("|", "/"),
                "、".join(x["persons"]) or "—",
                "、".join(x["dates"][:2]) or "—",
                x["status_marker"] or "—",
                {"high": "高", "mid": "中", "low": "低"}[x["confidence"]],
                x["source"], x["line"]))
        L.append("")
    return "\n".join(L)


def main():
    ap = argparse.ArgumentParser(description="从会议纪要/工作记录抽取事项候选")
    ap.add_argument("files", nargs="+", help="材料文件（md/txt/docx）")
    ap.add_argument("-o", "--out", help="输出 items.json")
    ap.add_argument("--md", help="输出待核对清单 markdown")
    args = ap.parse_args()

    items = analyze_files(args.files)
    out = args.out or "items.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump({"schema": "report-items/v1", "sources": args.files,
                   "count": len(items), "items": items}, f, ensure_ascii=False, indent=2)

    from collections import Counter
    c = Counter(x["status"] for x in items)
    print("抽取完成：%d 条候选" % len(items))
    for k in ["completed", "ongoing", "planned", "risk", "coord", None]:
        if c.get(k):
            print("  %-14s %d 条" % (CATEGORY_CN.get(k, "未分类/待判断"), c[k]))
    hi = sum(1 for x in items if x["confidence"] == "high")
    print("  高置信 %d 条（成文时必须逐条覆盖或说明）" % hi)
    print("  已写入：%s" % out)

    if args.md:
        with open(args.md, "w", encoding="utf-8") as f:
            f.write(to_markdown(items, args.files))
        print("  待核对清单：%s" % args.md)


if __name__ == "__main__":
    main()
