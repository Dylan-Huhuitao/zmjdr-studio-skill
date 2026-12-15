#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""《逐梦交大人》口播双稿生成器。

子命令：
  parse  --raw <原始口播.txt> [--out parsed.json]
  build  --plan <plan.json>
  verify --plan <plan.json> [--formal <docx>] [--compare <docx>]
"""
import argparse
import bisect
import difflib
import json
import os
import re
import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

from docx import Document
from docx.shared import Pt, RGBColor, Cm, Cm as _Cm  # noqa
from docx.oxml.ns import qn

FONT = "微软雅黑"
C_KEEP = RGBColor(0x1A, 0x1A, 0x1A)
C_DEL = RGBColor(0x9A, 0x9A, 0x9A)
C_BLUE = RGBColor(0x1F, 0x4E, 0x79)
C_RED = RGBColor(0xC0, 0x39, 0x2B)
C_GREEN = RGBColor(0x1F, 0x6B, 0x5A)
C_QUOTE = RGBColor(0x8C, 0x2F, 0x2F)

DEFAULT_RATE = 380
CN_NUM = "一二三四五六七八九十"


# --------------------------------------------------------------------------
# 基础工具
# --------------------------------------------------------------------------
def iskey(c):
    return c.isalnum() or "一" <= c <= "鿿"


def norm(s):
    return "".join(c.lower() for c in s if iskey(c))


def is_punct(c):
    return c in "，。、；：！？·“”‘’（）()《》〈〉—…,.!?;:\"'"


def clean_raw(raw0):
    raw = raw0.replace("﻿", "")
    # 剪映导出的时间码，常见为 [...0.3s]，也兼容 [00:12] 等形式
    raw = re.sub(r"\[\.\.\.[^\]]*\]", "", raw)
    raw = re.sub(r"\[[^\]]*\d+(?:\.\d+)?s[^\]]*\]", "", raw)
    raw = re.sub(r"\[\d{1,2}:\d{2}(?::\d{2})?(?:\.\d+)?\]", "", raw)
    # 单独成行的数字时间码
    raw = re.sub(r"(?m)^\s*\d{1,2}:\d{2}(?::\d{2})?(?:\.\d+)?\s*$", "", raw)
    raw = re.sub(r"\s+", "", raw)
    return raw


class RawIndex:
    def __init__(self, raw):
        self.raw = raw
        self.RK = norm(raw)
        self.key_to_raw = [i for i, c in enumerate(raw) if iskey(c)]
        self.raw_to_key = {}
        k = 0
        for i, c in enumerate(raw):
            if iskey(c):
                self.raw_to_key[i] = k
                k += 1

    def raw_pos(self, key_idx):
        if key_idx < 0:
            return 0
        if key_idx >= len(self.key_to_raw):
            return len(self.raw)
        return self.key_to_raw[key_idx]


def split_sentences(text):
    parts = re.findall(r"[^。！？]*[。！？]+[”’」』）]*|[^。！？]+$", text)
    return [x for x in parts if x.strip()]


def split_chunks(text):
    """按句末标点切块用于对齐；不改动文字。"""
    return split_sentences(text)


def fmt_secs(sec):
    sec = int(round(sec))
    if sec < 60:
        return f"{sec} 秒"
    return f"{sec // 60} 分 {sec % 60:02d} 秒"


def fmt_duration(chars, rate=DEFAULT_RATE):
    sec = chars / float(rate) * 60 if rate else 0
    return fmt_secs(sec)


def resolve_path(p, base):
    if not p:
        return p
    if os.path.isabs(p):
        return p
    return os.path.normpath(os.path.join(base, p))


def load_plan(path):
    with open(path, encoding="utf-8-sig") as f:
        plan = json.load(f)
    base = os.path.dirname(os.path.abspath(path))
    plan["_plan_dir"] = base
    for k in ("raw_txt", "outdir", "baseline"):
        if plan.get(k):
            plan[k] = resolve_path(plan[k], base)
    return plan


def load_raw(plan):
    with open(plan["raw_txt"], encoding="utf-8-sig") as f:
        return clean_raw(f.read())


# --------------------------------------------------------------------------
# 文本对齐工具
# --------------------------------------------------------------------------
def forward(pk, s, limit, RK):
    p = s
    for c in pk:
        while p < limit and RK[p] != c:
            p += 1
        if p >= limit:
            return -1
        p += 1
    return p


def find_span(RK, pk, pos):
    if not pk:
        return None
    window = min(len(RK), pos + 1500)
    first = pk[0]
    best = None
    i = RK.find(first, pos, window)
    while i >= 0:
        e = forward(pk, i, window, RK)
        if e >= 0:
            span = e - i
            if best is None or span < best[1] - best[0]:
                best = (i, e)
        i = RK.find(first, i + 1, window)
    if best is None:
        window = len(RK)
        i = RK.find(first, pos, window)
        while i >= 0:
            e = forward(pk, i, window, RK)
            if e >= 0:
                span = e - i
                if best is None or span < best[1] - best[0]:
                    best = (i, e)
            i = RK.find(first, i + 1, window)
    return best


def make_praw_of(corrections):
    entries = []
    for c in corrections or []:
        if not isinstance(c, dict):
            continue
        f = norm(c.get("final", ""))
        r = norm(c.get("raw", ""))
        if not f or not r:
            continue
        entries.append((f, r, c.get("context", "")))
    entries.sort(key=lambda x: len(x[0]), reverse=True)

    def praw_of(par):
        p = norm(par)
        for f, r, ctx in entries:
            if ctx and ctx not in par:
                continue
            p = p.replace(f, r)
        return p

    return praw_of


def lead_span(idx, lead, hint=None):
    """在原始口播中定位导语所在的一段，返回 normalized key 下标范围。"""
    pk = norm(lead)
    if not pk:
        return None
    RK = idx.RK
    ks = None
    ke = None
    hint = hint or {}
    h = norm(hint.get("start", ""))
    if h:
        k = RK.find(h)
        if k >= 0:
            ks = k
    h = norm(hint.get("end", ""))
    if h:
        k = RK.find(h, ks or 0)
        if k >= 0:
            ke = k + len(h)
    if ks is None:
        for L in range(min(12, len(pk)), 2, -1):
            k = RK.find(pk[:L])
            if k >= 0:
                ks = k
                break
    if ks is None:
        ks = RK.find(pk[0])
    if ke is None and ks is not None:
        for L in range(min(12, len(pk)), 2, -1):
            k = RK.find(pk[-L:], ks)
            if k >= 0:
                ke = k + L
                break
    if ke is None:
        k = RK.rfind(pk[-1], ks or 0)
        if k >= 0:
            ke = k + 1
    if ks is None or ke is None or ke <= ks:
        return None
    return ks, ke


def title_parts(title):
    parts = re.split(r"[，,]", title)
    parts = [re.sub(r"\s+", "", p) for p in parts]
    return parts


def validate_plan(plan):
    errs = []
    name = plan.get("name", "").strip()
    if not name:
        errs.append("plan.name 不能为空")
    if not plan.get("raw_txt"):
        errs.append("plan.raw_txt 不能为空")
    themes = plan.get("themes") or []
    if len(themes) not in (3, 4):
        errs.append(f"主题数量应为 3–4 个，当前 {len(themes)} 个")
    for i, th in enumerate(themes, 1):
        title = (th.get("title") or "").strip()
        parts = title_parts(title)
        clean = ["".join(c for c in p if not c.isspace() and not is_punct(c)) for p in parts]
        if len(clean) != 2 or len(clean[0]) != len(clean[1]) or len(clean[0]) + len(clean[1]) not in (14, 16):
            errs.append(f"主题{i}标题须为 7+7 或 8+8（共 14/16 字，英文按单字符计）：{title!r}")
        if not th.get("paragraphs"):
            errs.append(f"主题{i}没有正文段落")
    lead = plan.get("lead") or {}
    if not lead.get("text"):
        errs.append("plan.lead.text 不能为空")
    else:
        n_sent = len(re.findall(r"[。！？]", lead["text"]))
        if n_sent > 2:
            errs.append(f"导语建议为 1–2 句，当前约 {n_sent} 句；如确需可调整规则后使用")
        if len(lead["text"]) < 20:
            errs.append(f"导语偏短（{len(lead['text'])} 字），应选较长的一句或两句")
    intro = plan.get("intro") or {}
    if not intro.get("paragraphs"):
        errs.append("plan.intro.paragraphs 不能为空")
    return errs


# --------------------------------------------------------------------------
# compare 数据构建
# --------------------------------------------------------------------------
def build_compare_markup(plan, idx):
    raw = idx.raw
    RK = idx.RK
    key_to_raw = idx.key_to_raw
    corr = plan.get("corrections") or []
    praw_of = make_praw_of(corr)

    chunks = []  # (section_label, chunk_text)
    intro = [("自我介绍", x) for x in (plan.get("intro") or {}).get("paragraphs", [])]
    themes = []
    for i, th in enumerate(plan.get("themes") or [], 1):
        themes.extend([(i, x) for x in (th.get("paragraphs") or [])])
    sections = [("自我介绍", [x for _, x in intro])]
    for i, th in enumerate(plan.get("themes") or [], 1):
        sections.append((f"主题{CN_NUM[i - 1]}", th.get("paragraphs") or []))
    heading_text = {"自我介绍": "【自我介绍】"}
    for i, th in enumerate(plan.get("themes") or [], 1):
        heading_text[f"主题{CN_NUM[i - 1]}"] = f"【主题{CN_NUM[i - 1]} · {th.get('title','').strip()}】"

    status = ["del"] * len(raw)
    insertions = {}
    headings = {}
    notes = {}
    pos = 0
    cur_sec = None

    for label, paras in sections:
        for par in paras:
            for chunk in split_chunks(par):
                pk = praw_of(chunk)
                span = find_span(RK, pk, pos)
                if span is None:
                    raise ValueError(f"无法在原始口播中定位：{chunk[:40]}...")
                st, end = span
                if label != cur_sec:
                    headings[key_to_raw[st]] = heading_text[label]
                    cur_sec = label
                rawk = RK[st:end]
                pkept = norm(chunk)
                pkey_to_char = [i for i, c in enumerate(chunk) if iskey(c)]
                sm = difflib.SequenceMatcher(None, rawk, pkept, autojunk=False)
                for tag, i1, i2, j1, j2 in sm.get_opcodes():
                    if tag == "equal":
                        for k in range(i1, i2):
                            status[key_to_raw[st + k]] = "keep"
                    elif tag in ("replace", "insert"):
                        pos_key = st + (i2 if tag == "replace" else i1)
                        pos_char = key_to_raw[pos_key] if pos_key < len(key_to_raw) else len(raw)
                        text = chunk[pkey_to_char[j1]:pkey_to_char[j2 - 1] + 1] if j1 < j2 else ""
                        if text:
                            insertions.setdefault(pos_char, []).append(text)
                pos = end

    # 导语：在原文对应位置标蓝 + 提示；正文内不再重复
    lead = (plan.get("lead") or {}).get("text", "")
    span = lead_span(idx, lead, (plan.get("lead") or {}).get("source_hint"))
    if span is None:
        raise ValueError("无法在原始口播中定位片头导语，请检查 lead.text 或 source_hint")
    ks, ke = span
    rawk = RK[ks:ke]
    pkept = norm(lead)
    pkey_to_char = [i for i, c in enumerate(lead) if iskey(c)]
    sm = difflib.SequenceMatcher(None, rawk, pkept, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i1, i2):
                status[key_to_raw[ks + k]] = "moved"
        elif tag in ("replace", "insert"):
            pos_key = ks + (i2 if tag == "replace" else i1)
            pos_char = key_to_raw[pos_key] if pos_key < len(key_to_raw) else len(raw)
            text = lead[pkey_to_char[j1]:pkey_to_char[j2 - 1] + 1] if j1 < j2 else ""
            if text:
                insertions.setdefault(pos_char, []).append(text)
    n_sent = len(re.findall(r"[。！？]", lead.strip()))
    label = "此句" if n_sent <= 1 else ("此两句" if n_sent == 2 else "此段")
    notes[key_to_raw[ks]] = f"【{label}为片头导语，移至片头】"

    last = "del"
    for i, c in enumerate(raw):
        if iskey(c):
            last = status[i]
        else:
            status[i] = last
    return {
        "status": status,
        "insertions": insertions,
        "headings": headings,
        "notes": notes,
        "sections": sections,
    }


# --------------------------------------------------------------------------
# Word 生成
# --------------------------------------------------------------------------
def setup_document():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.3)
    sec.bottom_margin = Cm(2.3)
    sec.left_margin = Cm(2.6)
    sec.right_margin = Cm(2.6)
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return doc


def set_font(run, size, color, bold=False, strike=False, underline=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.bold = bold
    run.font.strike = strike
    run.font.underline = underline
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)


def add_p(doc, text, size=10.5, color=C_KEEP, bold=False, before=0, after=6, line=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = line
    r = p.add_run(text)
    set_font(r, size, color, bold)
    return p


def safe_save(doc, path):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    try:
        doc.save(path)
        return path, None
    except PermissionError:
        base, ext = os.path.splitext(path)
        for i in range(1, 30):
            alt = f"{base}_新{'' if i == 1 else i}{ext}"
            try:
                doc.save(alt)
                return alt, f"{os.path.basename(path)} 被 Word 占用，未强行覆盖，已改存为 {os.path.basename(alt)}"
            except PermissionError:
                continue
        raise


def title_format_summary(themes):
    totals = []
    for th in themes:
        parts = title_parts(th.get("title", ""))
        n = sum(len([c for c in p if not c.isspace() and not is_punct(c)]) for p in parts)
        totals.append(n)
    if totals and all(n == totals[0] for n in totals):
        half = totals[0] // 2
        return f"均为 {half}＋{half}，共 {totals[0]} 字"
    return "分别为 " + "/".join(str(n) for n in totals) + " 字"


def build_formal_doc(plan, outpath=None):
    name = plan["name"]
    rate = int(plan.get("chars_per_minute", DEFAULT_RATE))
    themes = plan.get("themes") or []
    lead_text = (plan.get("lead") or {}).get("text", "")
    body_total = sum(len(x) for x in (plan.get("intro") or {}).get("paragraphs", []))
    body_total += sum(len(x) for th in themes for x in (th.get("paragraphs") or []))
    total_spoken = body_total + len(lead_text)
    doc = setup_document()

    add_p(doc, plan.get("formal_title") or f"{name} · 口播文本（正式稿）", 20, C_KEEP, True, 0, 2, 1.0)
    add_p(doc, plan.get("subtitle", "《逐梦交大人》系列 ｜ 西南交通大学 130 周年"), 10, C_DEL, False, 0, 10)
    theme_names = " / ".join(f"主题{CN_NUM[i - 1]}" for i in range(1, len(themes) + 1))
    structure = plan.get("structure_note") or (
        f"结构：片头导语 → 自我介绍 → {theme_names}。正文按原讲述顺序，主题未调换；"
        "只将末尾寄语移至片头（本系列不设片尾祝福段）。"
    )
    add_p(doc, structure, 9.5, C_DEL, False, 0, 6)
    add_p(doc, "黑色字＝保留。语气词（呃、嗯、啊、那个）未单独标，剪的时候顺手去掉。", 9.5, C_DEL, False, 0, 6)
    add_p(doc, f"全文只对原始口播做删减与整段移动；除文末所列转写疑误外，未添加、改写原话。"
               f"{len(themes)}个主题标题均为对仗句式，{title_format_summary(themes)}（英文字母按单字符计，不计标点）。",
          9.5, C_DEL, False, 0, 6)
    add_p(doc, f"保留正文约 {body_total} 字（另有片头导语 {len(lead_text)} 字），成片约 {fmt_duration(total_spoken, rate)}"
               f"（按每分钟约 {rate} 字估算；傅新国稿为 1975 字 / 5 分 10 秒）。", 9.5, C_DEL, False, 0, 6)

    # 片头导语
    add_p(doc, "片头 · 导语", 15, C_BLUE, True, 22, 3)
    add_p(doc, f"“{lead_text}”", 14, C_QUOTE, True, 2, 8, 1.7)
    lead = plan.get("lead") or {}
    if lead.get("basis_note"):
        add_p(doc, lead["basis_note"], 9.5, C_DEL, False, 0, 6)
    for n in lead.get("notes") or []:
        color = C_GREEN if n.strip().startswith("○") else C_DEL
        add_p(doc, n, 9.5, color, False, 0, 6)

    # 自我介绍
    add_p(doc, "自我介绍", 15, C_BLUE, True, 22, 3)
    intro = plan.get("intro") or {}
    for par in intro.get("paragraphs") or []:
        add_p(doc, par, 11, C_KEEP, False, 0, 7, 1.4)
    if intro.get("subtitle_note"):
        add_p(doc, intro["subtitle_note"], 9.5, C_DEL, False, 0, 6)

    # 主题
    for i, th in enumerate(themes, 1):
        add_p(doc, f"主题{CN_NUM[i - 1]} · {th['title'].strip()}", 15, C_BLUE, True, 22, 3)
        chars = sum(len(x) for x in th.get("paragraphs") or [])
        add_p(doc, f"约 {chars} 字 / {fmt_secs(chars / float(rate) * 60)}", 9, C_GREEN, False, 0, 8)
        for par in th.get("paragraphs") or []:
            add_p(doc, par, 11, C_KEEP, False, 0, 7, 1.4)
        for n in th.get("notes") or []:
            color = C_GREEN if n.strip().startswith("○") else C_DEL
            add_p(doc, n, 9.5, color, False, 0, 6)

    # 附录
    corrections = plan.get("correction_notes") or []
    if corrections:
        add_p(doc, "附 · 文字修正清单", 15, C_BLUE, True, 22, 3)
        for x in corrections:
            add_p(doc, x, 9.5, C_DEL, False, 0, 4)
    omitted = plan.get("omitted") or []
    if omitted:
        add_p(doc, "没进稿的内容（要加随时说）", 15, C_BLUE, True, 22, 3)
        for x in omitted:
            add_p(doc, x, 9.5, C_DEL, False, 0, 4)
    if plan.get("compress_tip"):
        add_p(doc, "附 · 再压缩建议（若需）", 15, C_BLUE, True, 22, 3)
        add_p(doc, plan["compress_tip"], 9.5, C_GREEN, False, 0, 4)

    outdir = plan.get("outdir") or os.path.dirname(plan["raw_txt"])
    path = outpath or os.path.join(outdir, f"{name}口播文本(正式稿).docx")
    saved, warning = safe_save(doc, path)
    stats = {"body_total": body_total, "lead_len": len(lead_text), "total_spoken": total_spoken,
             "duration": fmt_duration(total_spoken, rate), "themes": [
                 {"title": th["title"], "chars": sum(len(x) for x in th.get("paragraphs") or [])}
                 for th in themes]}
    return saved, warning, stats


RUN_STYLE = {
    "keep": dict(size=11, color=C_KEEP, strike=False, underline=False),
    "del": dict(size=10.5, color=C_DEL, strike=True, underline=False),
    "moved": dict(size=10.5, color=C_BLUE, strike=False, underline=True),
    "ins": dict(size=10.5, color=C_RED, strike=False, underline=True),
}


def build_compare_doc(plan, idx, outpath=None):
    name = plan["name"]
    rate = int(plan.get("chars_per_minute", DEFAULT_RATE))
    themes = plan.get("themes") or []
    lead_text = (plan.get("lead") or {}).get("text", "")
    body_total = sum(len(x) for x in (plan.get("intro") or {}).get("paragraphs", []))
    body_total += sum(len(x) for th in themes for x in (th.get("paragraphs") or []))
    total_spoken = body_total + len(lead_text)
    markup = build_compare_markup(plan, idx)
    status = markup["status"]
    insertions = markup["insertions"]
    headings = markup["headings"]
    notes = markup["notes"]
    raw = idx.raw

    doc = setup_document()
    add_p(doc, plan.get("compare_title") or f"{name} · 原始口播对照稿（剪辑稿）", 20, C_KEEP, True, 0, 2, 1.0)
    add_p(doc, plan.get("compare_subtitle") or f"与《{name}口播文本（正式稿）》逐段对照 ｜ 《逐梦交大人》系列",
          10, C_DEL, False, 0, 10)
    add_p(doc, "从原始口播出发，按原讲述顺序排列；时间码已去除，标点按原转写保留。", 9.5, C_DEL, False, 0, 5)
    add_p(doc, "黑色＝保留；灰色删除线＝剪掉；红色下划线＝转写疑误径改；蓝色下划线＝移到片头的导语。", 9.5, C_DEL, False, 0, 5)
    add_p(doc, "【】内为结构与移动提示；采访者提问整段划去。", 9.5, C_DEL, False, 0, 5)
    add_p(doc, f"对应正式稿正文约 {body_total} 字（另有片头导语 {len(lead_text)} 字，成片约 {fmt_duration(total_spoken, rate)}）；"
               f"本稿保留原文全部可辨内容，便于逐句核对。", 9.5, C_DEL, False, 0, 10)

    def add_run_runs(p, text, kind):
        stl = RUN_STYLE[kind]
        r = p.add_run(text)
        set_font(r, stl["size"], stl["color"], False, strike=stl["strike"], underline=stl["underline"])

    def flush(par_parts):
        if not par_parts:
            return
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(4)
        pf.line_spacing = 1.3
        for text, kind in par_parts:
            add_run_runs(p, text, kind)
        par_parts.clear()

    par_parts = []
    i = 0
    while i < len(raw):
        if i in headings:
            flush(par_parts)
            add_p(doc, headings[i], 13, C_BLUE, True, 16, 4, 1.15)
        if i in notes:
            flush(par_parts)
            add_p(doc, notes[i], 9.5, C_GREEN, False, 0, 4)
        if i in insertions:
            for txt in insertions[i]:
                par_parts.append((txt, "ins"))
        c = raw[i]
        kind = status[i]
        if par_parts and par_parts[-1][1] == kind:
            par_parts[-1] = (par_parts[-1][0] + c, kind)
        else:
            par_parts.append((c, kind))
        if c in "。！？":
            j = i + 1
            while j < len(raw) and raw[j] in "”’」』）":
                if par_parts and par_parts[-1][1] == status[j]:
                    par_parts[-1] = (par_parts[-1][0] + raw[j], status[j])
                else:
                    par_parts.append((raw[j], status[j]))
                j += 1
            if not (j < len(raw) and raw[j] in "”’」』）"):
                flush(par_parts)
                i = j
                continue
        i += 1
    flush(par_parts)
    if len(raw) in insertions:
        p = doc.add_paragraph()
        for txt in insertions[len(raw)]:
            add_run_runs(p, txt, "ins")

    outdir = plan.get("outdir") or os.path.dirname(plan["raw_txt"])
    path = outpath or os.path.join(outdir, f"{name}原始口播对照稿(剪辑稿).docx")
    saved, warning = safe_save(doc, path)
    return saved, warning, markup


# --------------------------------------------------------------------------
# 校验
# --------------------------------------------------------------------------
def body_paragraphs(plan):
    out = list((plan.get("intro") or {}).get("paragraphs") or [])
    for th in plan.get("themes") or []:
        out.extend(th.get("paragraphs") or [])
    return out


def do_verify(plan, formal_path=None, compare_path=None):
    lines = []
    fails = 0
    warns = 0

    def ok(msg):
        lines.append("PASS  " + msg)

    def fail(msg):
        nonlocal fails
        fails += 1
        lines.append("FAIL  " + msg)

    def warn(msg):
        nonlocal warns
        warns += 1
        lines.append("WARN  " + msg)

    for e in validate_plan(plan):
        fail("计划检查：" + e)

    raw = load_raw(plan)
    idx = RawIndex(raw)
    rate = int(plan.get("chars_per_minute", DEFAULT_RATE))
    themes = plan.get("themes") or []
    lead = (plan.get("lead") or {}).get("text", "")
    corr = plan.get("corrections") or []
    praw_of = make_praw_of(corr)
    body = body_paragraphs(plan)
    body_total = sum(len(x) for x in body)
    total_spoken = body_total + len(lead)
    ok(f"计数：正文 {body_total} 字 + 导语 {len(lead)} 字 = {total_spoken} 字；预计 {fmt_duration(total_spoken, rate)}")
    for i, th in enumerate(themes, 1):
        n = sum(len(x) for x in th.get("paragraphs") or [])
        lines.append(f"      主题{CN_NUM[i-1]} {th.get('title')}：{n} 字，约 {fmt_secs(n / float(rate) * 60)}")

    # 标题检查
    for i, th in enumerate(themes, 1):
        parts = title_parts(th.get("title", ""))
        clean = ["".join(c for c in p if not c.isspace() and not is_punct(c)) for p in parts]
        if len(clean) == 2 and len(clean[0]) == len(clean[1]) and sum(len(x) for x in clean) in (14, 16):
            ok(f"主题{i}标题：{clean[0]}（{len(clean[0])}字）＋{clean[1]}（{len(clean[1])}字）＝{sum(len(x) for x in clean)}字")
        else:
            fail(f"主题{i}标题字数/对仗不符合：{th.get('title')}")

    # 正文是否只删减、顺序是否一致（greedy subsequence）
    pos = 0
    order_ok = True
    for par in body:
        pk = praw_of(par)
        if not pk:
            continue
        for c in pk:
            j = idx.RK.find(c, pos)
            if j < 0:
                order_ok = False
                fail(f"正文顺序/原文检查失败，停在：{par[:30]}...")
                break
            pos = j + 1
        if not order_ok:
            break
    if order_ok:
        ok(f"正文均为原始口播的删减，且保持原始顺序（末尾位置 {pos}/{len(idx.RK)}）")

    # 导语检查
    if norm(lead) and norm(lead) in norm("".join(body)):
        fail("片头导语仍在正文中重复出现")
    else:
        ok("片头导语未在正文中重复")
    sp = lead_span(idx, lead, (plan.get("lead") or {}).get("source_hint"))
    if sp:
        ok(f"片头导语可在原始口播中定位（位置 {sp[0]}–{sp[1]}），共 {len(lead)} 字")
        n_sent = len(re.findall(r"[。！？]", lead.strip()))
        if n_sent > 2:
            warn(f"导语为 {n_sent} 句（建议 1–2 句）")
    else:
        fail("未能定位片头导语来源")
    if lead_span(idx, lead, None) is None:
        fail("导语不是出自原始口播的连续片段")

    # 正式稿检查
    outdir = plan.get("outdir") or os.path.dirname(plan["raw_txt"])
    expected_formal = os.path.join(outdir, f"{plan['name']}口播文本(正式稿).docx")
    expected_compare = os.path.join(outdir, f"{plan['name']}原始口播对照稿(剪辑稿).docx")

    def newest_docx(expected):
        d = os.path.dirname(os.path.abspath(expected))
        if not os.path.isdir(d):
            return None
        stem, ext = os.path.splitext(expected)
        cands = []
        for fn in os.listdir(d):
            if fn == os.path.basename(expected) or re.fullmatch(
                    re.escape(os.path.basename(stem)) + r"_新\d*" + re.escape(ext), fn):
                p = os.path.join(d, fn)
                cands.append((os.path.getmtime(p), p))
        return max(cands)[1] if cands else None

    if not formal_path:
        formal_path = newest_docx(expected_formal)
    if not compare_path:
        compare_path = newest_docx(expected_compare)

    formal_ps = []
    if formal_path and os.path.exists(formal_path):
        fd = Document(formal_path)
        formal_ps = [p.text.strip() for p in fd.paragraphs if p.text.strip()]
        joined = "\n".join(formal_ps)
        if "片尾 · 130 周年祝福" in joined or any(t.startswith("片尾") for t in formal_ps):
            fail("正式稿仍包含“片尾 · 130 周年祝福”，本系列默认不需要")
        else:
            ok("正式稿未包含片尾祝福段")
        expected_heads = ["片头 · 导语", "自我介绍"] + [f"主题{CN_NUM[i-1]} · {th['title'].strip()}" for i, th in enumerate(themes, 1)]
        missing = [h for h in expected_heads if h not in formal_ps]
        if missing:
            fail("正式稿缺少结构标题：" + "；".join(missing))
        else:
            ok("正式稿结构标题完整")
        count_line = f"保留正文约 {body_total} 字（另有片头导语 {len(lead)} 字），成片约 {fmt_duration(total_spoken, rate)}"
        if count_line not in joined:
            fail("正式稿字数/时长说明与计划不一致，应为：" + count_line)
        else:
            ok("正式稿字数/时长说明与计划一致")
        # 正文段落是否出现
        missing_par = [par for par in body if par not in formal_ps]
        if missing_par:
            fail(f"正式稿缺少正文段落：{missing_par[0][:30]}...")
        else:
            ok("正式稿正文段落完整")
    else:
        fail("未找到正式稿文件（检查 outdir 或 --formal）")

    # 对照稿检查
    if compare_path and os.path.exists(compare_path):
        cd = Document(compare_path)
        cps = [p for p in cd.paragraphs if p.text.strip()]
        texts = [p.text.strip() for p in cps]
        if any("片尾祝福" in t or "整段移至片尾" in t for t in texts):
            fail("对照稿仍包含片尾祝福移动标注")
        else:
            ok("对照稿未包含片尾祝福移动标注")
        note_found = any("片头导语" in t for t in texts if t.startswith("【"))
        if note_found:
            ok("对照稿已在原文对应位置标注导语")
        else:
            fail("对照稿缺少导语位置标注")
        # 提取对照稿非删除线且非蓝色移动的正文，与前文正文 key 比对
        started = False
        kept = []
        moved = []
        for p in cps:
            t = p.text.strip()
            if t.startswith("【自我介绍】"):
                started = True
                continue
            if not started:
                continue
            if t.startswith("【"):
                continue
            for r in p.runs:
                if r.font.strike:
                    continue
                col = str(r.font.color.rgb) if r.font.color and r.font.color.rgb else ""
                if r.font.underline and col == "1F4E79":
                    moved.append(r.text)
                    continue
                kept.append(r.text)
        if norm("".join(kept)) == norm("".join(body)):
            ok("对照稿非删除线部分与正式稿正文逐字一致")
        else:
            fail("对照稿非删除线部分与正式稿正文不一致（可能存在对齐错位）")
        if norm("".join(moved)) == norm(lead):
            ok("对照稿蓝色移动部分与片头导语一致")
        else:
            fail("对照稿蓝色移动部分与片头导语不一致")
    else:
        fail("未找到对照稿文件（检查 outdir 或 --compare）")

    lines.append(f"结果：{'全部通过' if fails == 0 else str(fails) + ' 项失败'}" + (f"，{warns} 项提示" if warns else ""))
    return fails, lines, {"formal_path": formal_path, "compare_path": compare_path}


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def cmd_parse(args):
    with open(args.raw, encoding="utf-8-sig") as f:
        raw0 = f.read()
    raw = clean_raw(raw0)
    idx = RawIndex(raw)
    sents = []
    pos = 0
    for i, s in enumerate(split_sentences(raw)):
        st = raw.find(s, pos)
        end = st + len(s)
        pos = end
        sents.append({"index": i, "start": st, "end": end, "length": len(s),
                      "key_length": len(norm(s)), "text": s})
    print(f"原始口播：清洗后 {len(raw)} 字，关键字符 {len(idx.RK)}，句子 {len(sents)} 句")
    cands = [s for s in sents if 25 <= s["length"] <= 80]
    print(f"导语候选池（25–80 字）：{len(cands)} 句；较长句示例：")
    for s in sorted(cands, key=lambda x: -x["length"])[:8]:
        print(f"  [{s['index']:3d}] {s['length']:2d}字  {s['text'][:90]}")
    if args.out:
        data = {"raw_txt": args.raw, "raw_clean": raw, "raw_length": len(raw),
                "key_length": len(idx.RK), "sentences": sents}
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print("已写入：" + args.out)


def cmd_build(args):
    plan = load_plan(args.plan)
    errs = validate_plan(plan)
    if errs:
        print("计划有误，未生成：")
        for e in errs:
            print("  - " + e)
        sys.exit(1)
    raw = load_raw(plan)
    idx = RawIndex(raw)
    formal_path, fwarn, stats = build_formal_doc(plan, args.formal)
    compare_path, cwarn, markup = build_compare_doc(plan, idx, args.compare)
    print(f"正文 {stats['body_total']} 字 + 导语 {stats['lead_len']} 字 = {stats['total_spoken']} 字，约 {stats['duration']}")
    for th in stats["themes"]:
        print(f"  {th['title']}：{th['chars']} 字")
    print("正式稿：" + formal_path)
    if fwarn:
        print("提示：" + fwarn)
    print("对照稿：" + compare_path)
    if cwarn:
        print("提示：" + cwarn)


def cmd_verify(args):
    plan = load_plan(args.plan)
    fails, lines, _ = do_verify(plan, args.formal, args.compare)
    for ln in lines:
        print(ln)
    sys.exit(0 if fails == 0 else 1)


def main():
    ap = argparse.ArgumentParser(description="《逐梦交大人》口播双稿生成器")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("parse", help="清洗原始口播并输出句子/字数报告")
    p.add_argument("--raw", required=True)
    p.add_argument("--out")
    p.set_defaults(func=cmd_parse)
    b = sub.add_parser("build", help="按 plan.json 生成正式稿和对照稿")
    b.add_argument("--plan", required=True)
    b.add_argument("--formal")
    b.add_argument("--compare")
    b.set_defaults(func=cmd_build)
    v = sub.add_parser("verify", help="校验 plan 与两个 docx")
    v.add_argument("--plan", required=True)
    v.add_argument("--formal")
    v.add_argument("--compare")
    v.set_defaults(func=cmd_verify)
    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
