#!/usr/bin/env python
"""按《厦门大学本科毕业论文（设计）规范(2016)》把中文调研报告/论文 docx 重排。

设计原则
--------
* **文本模式优先、样式名兜底**：源文件的样式词汇千差万别（有的用 Heading 1 表示“一、”，
  有的用 Heading 1 表示“第一部分”），因此先按标题文字模式判层级，再用源样式名“投票”
  学出 样式名 → 层级 的映射，最后用该映射处理没有编号的标题（如“方式一：…”）。
* **不动源文件**：只读源、另存目标。
* **不编造内容**：缺英文标题、缺致谢等一律不补，只在报告里列为缺口。

用法
----
    py -3 build_paper.py 源.docx 目标.docx [选项]

选项
----
    --numbering {auto,keep,strip}   标题内手打序号如何处理，默认 auto
                                    auto = 同组连续则保留，不连续则移除
    --refs-order {spec,source}      参考文献位置，默认 spec（正文→参考文献→附录）
    --keep-ods                      保留源文件里手打的目录段落（默认丢弃并重建 TOC 域）
"""
import argparse
import os
import re
import sys
import zipfile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Pt, Twips

SONG = "宋体"
HEI = "黑体"
TNR = "Times New Roman"
ARIAL = "Arial"

# 规范字号（磅）
ERHAO, SANHAO, XIAOSAN = 22.0, 16.0, 15.0
SIHAO, XIAOSI, WUHAO, XIAOWU = 14.0, 12.0, 10.5, 9.0

TEXT_WIDTH_TWIPS = 8504          # 21cm - 3cm - 3cm

# ---------------------------------------------------------------- 正则
RE_PART = re.compile(r"^第[一二三四五六七八九十百]+部分")
RE_L2 = re.compile(r"^[一二三四五六七八九十]+[、.．]\s*")
RE_L3 = re.compile(r"^[（(][一二三四五六七八九十]+[）)]\s*")
RE_L4 = re.compile(r"^(\d+)\s*[.．、]\s*")
RE_L5 = re.compile(r"^[（(]\d+[）)]\s*")
RE_SUB = re.compile(r"^(子课题|附录|专题)[一二三四五六七八九十]")
RE_CAPTION = re.compile(r"^(表|图)\s*\d+([-.．]\d+)?[\s　]")
RE_REFITEM = re.compile(r"^\[\d+\]")
RE_CITE = re.compile(r"(?:\[\d+(?:\s*[,，\-–]\s*\d+)*\])+")
RE_NUM = re.compile(r"\d+")
RE_TOCLINE = re.compile(r"(?:[\s.·⋯]{2,}|	)\s*\d{1,3}\s*$")
RE_ABSTRACT = re.compile(r"^摘\s*要$")
RE_TOC_TITLE = re.compile(r"^目\s*录$")
RE_REFHEAD = re.compile(r"^(参考文献|资料来源|引用文献)$")
RE_DATE = re.compile(r"^[二〇一二三四五六七八九十]{2,}[〇一二三四五六七八九十]{2,}年")
RE_ORG = re.compile(r"大学|学院|学校")

# ---------------------------------------------------------------- XML 工具
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
    "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
    "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
    "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
]
_PORD = {qn("w:" + n): i for i, n in enumerate(PPR_ORDER)}
_RORD = {qn("w:" + n): i for i, n in enumerate(RPR_ORDER)}


def _sort(el, order):
    kids = list(el)
    kids.sort(key=lambda e: order.get(e.tag, 99))
    for k in kids:
        el.remove(k)
    for k in kids:
        el.append(k)


def cfg_style(style, cn=SONG, en=TNR, size=XIAOSI, bold=False, align=None,
              line=1.5, before=0, after=0, outline=None, first_chars=None,
              keep_next=False, left_twips=None, hanging_twips=None,
              tab_pos=None, tab_val="right", tab_leader: str | None = "dot",
              center=False):
    """把样式写成规范要求的样子（含清默认模板的蓝色主题色/斜体）。"""
    style.font.size = Pt(size)
    style.font.bold = bold
    rPr = style.element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    rf.set(qn("w:ascii"), en)
    rf.set(qn("w:hAnsi"), en)
    rf.set(qn("w:eastAsia"), cn)
    rf.set(qn("w:cs"), en)
    rf.set(qn("w:hint"), "eastAsia")

    for tag in ("w:color", "w:i", "w:iCs", "w:caps", "w:smallCaps"):
        for e in rPr.findall(qn(tag)):
            rPr.remove(e)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "auto")
    rPr.append(color)

    sz = rPr.find(qn("w:sz"))
    if sz is None:
        sz = OxmlElement("w:sz")
        rPr.append(sz)
    sz.set(qn("w:val"), str(int(round(size * 2))))
    szcs = rPr.find(qn("w:szCs"))
    if szcs is None:
        szcs = OxmlElement("w:szCs")
        rPr.append(szcs)
    szcs.set(qn("w:val"), str(int(round(size * 2))))

    for tag in ("w:b", "w:bCs", "w:i", "w:iCs"):
        for e in rPr.findall(qn(tag)):
            rPr.remove(e)
    for tag, on in (("w:b", bold), ("w:bCs", bold), ("w:i", False), ("w:iCs", False)):
        e = OxmlElement(tag)
        if not on:
            e.set(qn("w:val"), "0")
        rPr.append(e)
    _sort(rPr, _RORD)

    pPr = style.element.get_or_add_pPr()
    for n in ("keepNext", "spacing", "ind", "jc", "outlineLvl", "tabs", "numPr"):
        for e in pPr.findall(qn("w:" + n)):
            pPr.remove(e)

    if keep_next:
        pPr.append(OxmlElement("w:keepNext"))
    if tab_pos is not None:
        tabs = OxmlElement("w:tabs")
        tb = OxmlElement("w:tab")
        tb.set(qn("w:val"), tab_val)
        if tab_leader:
            tb.set(qn("w:leader"), tab_leader)
        tb.set(qn("w:pos"), str(tab_pos))
        tabs.append(tb)
        pPr.append(tabs)

    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), str(before))
    sp.set(qn("w:after"), str(after))
    if line:
        sp.set(qn("w:line"), str(int(round(line * 240))))
        sp.set(qn("w:lineRule"), "auto")
    pPr.append(sp)

    ind = OxmlElement("w:ind")
    ind.set(qn("w:leftChars"), "0")
    ind.set(qn("w:rightChars"), "0")
    if first_chars is not None:
        ind.set(qn("w:firstLineChars"), str(first_chars))
        ind.set(qn("w:firstLine"), str(int(round(first_chars * size * 20 / 100))))
    else:
        ind.set(qn("w:firstLineChars"), "0")
        ind.set(qn("w:firstLine"), "0")
    if left_twips is not None:
        ind.set(qn("w:left"), str(left_twips))
    if hanging_twips is not None:
        for a in ("w:firstLine", "w:firstLineChars"):
            if ind.get(qn(a)) is not None:
                del ind.attrib[qn(a)]
        ind.set(qn("w:hanging"), str(hanging_twips))
    pPr.append(ind)

    if align is not None:
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), align)
        pPr.append(jc)
    if outline is not None:
        ol = OxmlElement("w:outlineLvl")
        ol.set(qn("w:val"), str(outline))
        pPr.append(ol)
    _sort(pPr, _PORD)


def new_style(doc, name):
    try:
        return doc.styles[name]
    except KeyError:
        return doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)


def ensure_toc_style(doc, level):
    sid = f"TOC{level}"
    el = doc.styles.element
    if not [e for e in el.findall(qn("w:style")) if e.get(qn("w:styleId")) == sid]:
        st = OxmlElement("w:style")
        st.set(qn("w:type"), "paragraph")
        st.set(qn("w:styleId"), sid)
        nm = OxmlElement("w:name")
        nm.set(qn("w:val"), f"toc {level}")
        st.append(nm)
        bo = OxmlElement("w:basedOn")
        bo.set(qn("w:val"), "Normal")
        st.append(bo)
        uip = OxmlElement("w:uiPriority")
        uip.set(qn("w:val"), "39")
        st.append(uip)
        st.append(OxmlElement("w:unhideWhenUsed"))
        el.append(st)
    return doc.styles.get_by_id(sid, WD_STYLE_TYPE.PARAGRAPH)


# ---------------------------------------------------------------- 读源
def read_source(path):
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(path)
    items, grids = [], []
    for ch in doc.element.body.iterchildren():
        tag = ch.tag.split("}")[1]
        if tag == "p":
            p = Paragraph(ch, doc)
            items.append(("p", p.style.name if p.style is not None else "", p.text))
        elif tag == "tbl":
            t = Table(ch, doc)
            rows = [[c.text.strip() for c in r.cells] for r in t.rows]
            g = ch.find(qn("w:tblGrid"))
            grids.append([int(c.get(qn("w:w")) or 0) for c in g.findall(qn("w:gridCol"))] if g is not None else [])
            items.append(("tbl", "TABLE", rows))
    return doc, items, grids


def is_heading_style(name):
    return bool(re.match(r"^(Heading\s*\d|标题\s*\d|Part Heading|Chap Heading|Sub Heading|"
                         r"Fourth Heading|Fifth Heading|Section|Title)$", name.strip()))


RE_OPTIONS = re.compile(r"[A-F][.．]")
RE_TAIL_BAD = re.compile(r"[。？！；，、]$")


def _looks_like_short_title(t):
    """“1.  xxx”到底是不是标题：短、无冒号、无选项、不以标点结尾。"""
    if len(t) > 30:
        return False
    if "：" in t or ":" in t:
        return False
    return not (RE_OPTIONS.search(t) or RE_TAIL_BAD.search(t))


def pattern_level(text):
    """按文字模式判断标题层级；返回 (level, 序号或 None)。"""
    t = text.strip()
    if not t:
        return 0, None
    if RE_PART.match(t) and len(t) <= 40:
        return 1, None
    if RE_SUB.match(t) and len(t) <= 40:
        return 2, None
    if RE_L2.match(t) and len(t) <= 40:
        return 2, None
    if RE_L3.match(t) and len(t) <= 60:
        return 3, None
    if RE_L5.match(t) and _looks_like_short_title(t):
        return 5, None
    m = RE_L4.match(t)
    if m and _looks_like_short_title(t):
        return 4, int(m.group(1))
    return 0, None


def learn_style_levels(items):
    """用“有编号的标题”给样式名投票，学出 样式名 → 层级。"""
    votes = {}
    for kind, style, payload in items:
        if kind != "p" or not is_heading_style(style):
            continue
        lvl, _ = pattern_level(payload)
        if lvl:
            votes.setdefault(style, {}).setdefault(lvl, 0)
            votes[style][lvl] += 1
    return {s: max(d, key=lambda k: d[k]) for s, d in votes.items()}


def classify(items, style_levels):
    """给每个段落打标签：h1..h5 / caption / refitem / body。"""
    out = []
    for kind, style, payload in items:
        if kind != "p":
            out.append(("tbl", style, payload))
            continue
        text = payload.strip()
        if not text:
            out.append(("empty", style, payload))
            continue
        lvl, ordv = pattern_level(text)
        if is_heading_style(style) and not lvl:
            lvl = style_levels.get(style, 0)
        if lvl:
            out.append((f"h{lvl}", style, (text, ordv)))
        elif RE_CAPTION.match(text) and len(text) <= 60:
            out.append(("caption", style, text))
        elif RE_REFITEM.match(text):
            out.append(("refitem", style, text))
        else:
            out.append(("body", style, text))
    return out


# ---------------------------------------------------------------- 序号处理
def resolve_numbering(headings, mode):
    """按同组连续性决定是否保留标题内手打序号。返回要移除序号的集合(set of text)。"""
    if mode == "keep":
        return set()
    if mode == "strip":
        return {t for t, o in headings if o is not None}
    # auto：同组（相邻同级、同一父标题下）连续则保留
    drop, i = set(), 0
    seq = [(t, o) for t, o in headings if o is not None]
    while i < len(seq):
        j = i
        while j + 1 < len(seq) and seq[j + 1][1] == seq[j][1] + 1:
            j += 1
        if seq[i][1] != 1 or j == i:          # 不是从 1 开始，或只有一个
            for k in range(i, j + 1):
                drop.add(seq[k][0])
        i = j + 1
    return drop


def strip_ordinal(text):
    t = text.rstrip("。").strip()
    return RE_L4.sub("", t).strip() or t


# ---------------------------------------------------------------- 生成
class Builder:
    def __init__(self, src, out, opt):
        self.src, self.out, self.opt = src, out, opt

    # ---------- 主流程
    def run(self):
        _doc, items, grids = read_source(self.src)
        self.grids = list(grids)
        styles = learn_style_levels(items)

        # 锚点
        def find(pred, start=0, label=""):
            for i in range(start, len(items)):
                if items[i][0] == "p" and pred(items[i][2].strip()):
                    return i
            raise SystemExit(f"源文档缺少锚点：{label}")

        i_abs = find(lambda t: RE_ABSTRACT.match(t), 0, "摘  要")
        try:
            i_toc = find(lambda t: RE_TOC_TITLE.match(t), i_abs, "目  录")
        except SystemExit:
            i_toc = None

        if i_toc is None:
            # 没有目录标题：正文从第一个“第X部分”开头，摘要到那里为止
            i_body = find(lambda t: RE_PART.match(t), i_abs, "第X部分")
        else:
            # 手打目录块：目录标题之后、第一个真正的“第X部分”之前，跳过“行尾页码”段落
            scan = i_toc + 1
            while scan < len(items):
                kind, _st, payload = items[scan]
                t = payload.strip() if kind == "p" else ""
                if kind == "p" and (not t or RE_TOCLINE.search(t)):
                    scan += 1
                    continue
                break
            i_body = scan
        if i_body >= len(items):
            raise SystemExit("源文档缺少锚点：第X部分")

        try:
            i_ref = find(lambda t: RE_REFHEAD.match(t), i_body, "参考文献/资料来源")
        except SystemExit:
            i_ref = len(items)

        cover = [x for x in items[:i_abs] if x[0] == "p" and x[2].strip()]
        abstract = items[i_abs:(i_toc if i_toc is not None else i_body)]
        body = items[i_body:i_ref]
        refs = items[i_ref:]

        # 参考文献 vs 来源说明 vs 条目
        ref_head, ref_note, ref_items = None, None, []
        for kind, _style2, payload in refs:
            if kind != "p":
                continue
            t = payload.strip()
            if not t:
                continue
            if RE_REFHEAD.match(t):
                ref_head = t
            elif RE_REFITEM.match(t):
                m = re.match(r"^\[(\d+)\]\s*(.*)$", t, re.S)
                if not m:
                    continue
                ref_items.append([int(m.group(1)), m.group(2).strip()])
            else:
                ref_note = t

        all_items = classify(body, styles)
        self.body_items = all_items
        self.appendix_split = self._find_appendix(all_items)

        # ---- 引用重编号（按全文首次出现顺序：正文段落 + 表题 + 表格单元格）
        first, seen = [], set()
        # 摘要排在正文之前，其引用同样参与“首次出现顺序”
        scan_items = [("p", st, tx) for (_k, st, tx) in abstract] + all_items
        for kind, _s, payload in scan_items:
            if kind in ("p", "body", "caption"):
                texts = [payload]
            elif kind == "tbl":
                texts = [cell for row in payload for cell in row]
            else:
                continue
            for txt in texts:
                for m in RE_CITE.finditer(txt):
                    for n in RE_NUM.findall(m.group(0)):
                        n = int(n)
                        if n not in seen:
                            seen.add(n)
                            first.append(n)
        self.remap = {old: i + 1 for i, old in enumerate(first)}
        self.uncited = [n for n, _ in ref_items if n not in self.remap]
        for n, _ in ref_items:
            self.remap.setdefault(n, len(self.remap) + 1)

        # 参考文献重排
        new_refs = [""] * (max(self.remap.values()) if self.remap else 0)
        for n, text in ref_items:
            new_refs[self.remap[n] - 1] = text
        self.new_refs = [x for x in new_refs if x]

        # ---- 序号策略
        heads = [p for k, _s, p in all_items if k.startswith("h")]
        self.drop_ord = resolve_numbering(heads, self.opt.numbering)

        self.ref_note = ref_note
        self._build(cover, abstract, all_items, ref_head)
        return self

    def _find_appendix(self, items):
        for i, (kind, _s, payload) in enumerate(items):
            if kind == "h1" and "附录" in payload[0]:
                return i
        return None

    # ---------- 样式表
    def _init_styles(self, doc):
        st = doc.styles
        cfg_style(st["Normal"], cn=SONG, en=TNR, size=XIAOSI, align="both",
                  line=1.5, first_chars=200)
        for lvl, (size, outline) in {1: (XIAOSAN, 0), 2: (SIHAO, 1),
                                     3: (XIAOSI, 2), 4: (XIAOSI, 3)}.items():
            cfg_style(st[f"Heading {lvl}"], cn=HEI, en=ARIAL, size=size, bold=True,
                      align="left", line=2.0 if lvl == 1 else 1.5,
                      before=120, after=120 if lvl == 1 else 60, outline=outline,
                      keep_next=True)
        cfg_style(new_style(doc, "五级小标题"), cn=HEI, en=ARIAL, size=XIAOSI, bold=True,
                  align="left", line=1.5, before=80, after=40, keep_next=True)
        cfg_style(new_style(doc, "前置部分标题"), cn=HEI, en=ARIAL, size=XIAOSAN,
                  align="center", line=2.0, before=0, after=120, keep_next=True)
        cfg_style(new_style(doc, "表图题注"), cn=SONG, en=TNR, size=WUHAO, bold=True,
                  align="center", line=1.15, before=100, after=50, keep_next=True)
        cfg_style(new_style(doc, "表格内容"), cn=SONG, en=TNR, size=WUHAO,
                  align="left", line=1.0, before=20, after=20)
        cfg_style(new_style(doc, "资料来源小五"), cn=SONG, en=TNR, size=XIAOWU,
                  align="left", line=1.0, before=30, after=80)
        cfg_style(new_style(doc, "参考文献条目"), cn=SONG, en=TNR, size=WUHAO,
                  align="left", line=1.15, after=40, left_twips=480,
                  hanging_twips=480, tab_pos=480, tab_val="left", tab_leader=None)
        cfg_style(ensure_toc_style(doc, 1), cn=HEI, en=ARIAL, size=SIHAO, align="left",
                  line=1.5, tab_pos=TEXT_WIDTH_TWIPS)
        cfg_style(ensure_toc_style(doc, 2), cn=HEI, en=ARIAL, size=XIAOSI, align="left",
                  line=1.5, left_twips=320, tab_pos=TEXT_WIDTH_TWIPS)
        cfg_style(ensure_toc_style(doc, 3), cn=SONG, en=TNR, size=XIAOSI, align="left",
                  line=1.5, left_twips=640, tab_pos=TEXT_WIDTH_TWIPS)
        cfg_style(ensure_toc_style(doc, 4), cn=SONG, en=TNR, size=XIAOSI, align="left",
                  line=1.5, left_twips=960, tab_pos=TEXT_WIDTH_TWIPS)
        cfg_style(st["Header"], cn=SONG, en=TNR, size=XIAOWU, align="center", line=1.0)
        cfg_style(st["Footer"], cn=SONG, en=TNR, size=XIAOWU, align="center", line=1.0)

    # ---------- 组装
    def _build(self, cover, abstract, body, ref_head):
        doc = Document()
        rpr = doc.styles.element.find(qn("w:docDefaults")).find(
            qn("w:rPrDefault")).find(qn("w:rPr"))
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rf.get(qn(a)) is not None:
                del rf.attrib[qn(a)]
        rf.set(qn("w:ascii"), TNR)
        rf.set(qn("w:hAnsi"), TNR)
        rf.set(qn("w:eastAsia"), SONG)
        rf.set(qn("w:cs"), TNR)

        self._init_styles(doc)
        doc.settings.odd_and_even_pages_header_footer = True
        self.title_cn = self._pick_title(cover)

        self._cover(doc, cover)
        doc.add_section(WD_SECTION.NEW_PAGE)
        self._abstract(doc, abstract)
        self._toc(doc)
        self._body(doc, body)
        self._sections(doc)
        doc.save(self.out)

    def _pick_title(self, cover):
        """挑封面主标题：优先 Title 样式（最可靠），否则取最长的、不像元信息的那一行。"""
        titled = []
        cands = []
        for _k, style, payload in cover:
            lines = [x.strip() for x in payload.replace("\r", "\n").split("\n") if x.strip()]
            if style == "Title" and lines:
                titled.append("".join(lines))
                continue
            for line in lines:
                if "：" in line or RE_DATE.match(line) or line.startswith("——"):
                    continue
                cands.append((len(line), line))
        if titled:
            return max(titled, key=len)
        if not cands:
            return "（论文题目）"
        return max(cands, key=lambda x: x[0])[1]

    def _p(self, doc, style, text="", align=None, bold=None, size=None,
           before=None, after=None, cn=None, en=None):
        p = doc.add_paragraph(style=style)
        p.paragraph_format.first_line_indent = Pt(0)
        if align:
            p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER,
                           "left": WD_ALIGN_PARAGRAPH.LEFT,
                           "both": WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
        if before is not None:
            p.paragraph_format.space_before = Pt(before)
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        if text:
            r = p.add_run(text)
            if size:
                r.font.size = Pt(size)
            if bold is not None:
                r.font.bold = bold
            if en:
                r.font.name = en
            if cn:
                r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), cn)
        return p

    def _cover(self, doc, cover):
        logo = None
        try:
            with zipfile.ZipFile(self.src) as z:
                media = [n for n in z.namelist() if n.startswith("word/media/")
                         and n.lower().endswith((".jpeg", ".jpg", ".png"))]
                if media:
                    logo = z.read(media[0])
        except (OSError, zipfile.BadZipFile):
            logo = None
        if logo:
            import io as _io
            p = self._p(doc, "Normal", align="center", before=6, after=6)
            p.add_run().add_picture(_io.BytesIO(logo), width=Emu(2951480))

        title = self.title_cn
        emitted = 0
        for _k, style, payload in cover:
            for line in [x.strip() for x in payload.replace("\r", "\n").split("\n") if x.strip()]:
                if line in title or (style == "Title" and len(line) > 6):
                    self._p(doc, "Normal", line, align="center", size=ERHAO,
                            cn=HEI, en=ARIAL, before=18, after=6)
                    emitted += 1
                elif RE_ORG.search(line) and "：" not in line and len(line) <= 20:
                    self._p(doc, "Normal", line, align="center", size=SIHAO, bold=True,
                            cn=HEI, en=ARIAL, after=18)
                elif RE_DATE.match(line):
                    self._p(doc, "Normal", line, align="center", size=SIHAO, before=12)
                else:
                    self._p(doc, "Normal", line, align="center", size=XIAOSI, after=6)
        if not emitted:
            self._p(doc, "Normal", title, align="center", size=ERHAO, cn=HEI, en=ARIAL,
                    before=18, after=6)

    def _abstract(self, doc, items):
        for kind, _style, payload in items:
            if kind != "p":
                continue
            t = payload.strip()
            if not t or RE_TOCLINE.search(t):
                continue
            if RE_ABSTRACT.match(t):
                self._p(doc, "前置部分标题", t)
            elif re.match(r"^关\s*键\s*词", t):
                p = doc.add_paragraph(style="Normal")
                r1 = p.add_run(t.split("：", 1)[0] + "：")
                r1.font.bold = True
                r1.font.name = ARIAL
                r1._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), HEI)
                p.add_run(t.split("：", 1)[1] if "：" in t else "")
            else:
                p = doc.add_paragraph(style="Normal")
                add_cite_runs(p, t, self.remap)

    def _toc(self, doc):
        p = self._p(doc, "Normal", align="left")
        p.paragraph_format.page_break_before = True
        self._p(doc, "前置部分标题", "目  录")
        p = doc.add_paragraph(style="Normal")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run()
        b = OxmlElement("w:fldChar")
        b.set(qn("w:fldCharType"), "begin")
        b.set(qn("w:dirty"), "true")
        r._r.append(b)
        r2 = p.add_run()
        it = OxmlElement("w:instrText")
        it.set(qn("xml:space"), "preserve")
        it.text = ' TOC \\o "1-4" \\h \\z \\u '
        r2._r.append(it)
        r3 = p.add_run()
        sep = OxmlElement("w:fldChar")
        sep.set(qn("w:fldCharType"), "separate")
        r3._r.append(sep)
        p.add_run("（目录域，Word 中 Ctrl+A 后按 F9 更新）")
        r4 = p.add_run()
        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")
        r4._r.append(end)

    def _emit(self, doc, items):
        for kind, _style, payload in items:
            if kind == "tbl":
                add_table(doc, payload, next(self.grid_iter, []), self.remap)
                sp = self._p(doc, "Normal", align="left")
                sp.paragraph_format.line_spacing = 0.6
                continue
            if kind == "empty":
                continue
            if kind == "h1":
                doc.add_section(WD_SECTION.ODD_PAGE)
                doc.add_heading(level=1).add_run(payload[0])
                continue
            if kind.startswith("h"):
                lvl = int(kind[1])
                text, ordv = payload
                if text in self.drop_ord:
                    text = strip_ordinal(text)
                text = text.rstrip("。")
                if lvl >= 5:
                    doc.add_paragraph(style="五级小标题").add_run(text)
                else:
                    doc.add_heading(level=lvl).add_run(text)
                continue
            if kind == "caption":
                doc.add_paragraph(style="表图题注").add_run(payload)
                continue
            if kind == "refitem":
                p = doc.add_paragraph(style="参考文献条目")
                m = re.match(r"^\[(\d+)\]\s*(.*)$", payload, re.S)
                if not m:
                    p.add_run(payload)
                    continue
                n = int(m.group(1))
                p.add_run(f"[{self.remap.get(n, n)}]\t{self.remap_note(m.group(2))}")
                continue
            p = doc.add_paragraph(style="Normal")
            add_cite_runs(p, payload, self.remap)

    def remap_note(self, text):
        """普通正文里的 [n] 只改号、不上标（如“来源说明”里对参考文献的指称）。"""
        def repl(m):
            nums = sorted({self.remap.get(int(n), int(n)) for n in RE_NUM.findall(m.group(0))})
            return "[" + " ".join(str(n) for n in nums) + "]"
        return RE_CITE.sub(repl, text)

    def _body(self, doc, items):
        self.grid_iter = iter(self.grids)
        split = self.appendix_split if self.opt.refs_order == "spec" else None
        if split is None:
            self._emit(doc, items)
            self._refs(doc)
        else:
            self._emit(doc, items[:split])
            self._refs(doc)
            self._emit(doc, items[split:])

    def _refs(self, doc):
        """参考文献另起奇数页；记下所在节号，供页眉判断。"""
        doc.add_section(WD_SECTION.ODD_PAGE)
        self.ref_sec = len(doc.sections) - 1
        self._p(doc, "前置部分标题", "参考文献")
        if self.ref_note:
            p = doc.add_paragraph(style="资料来源小五")
            p.add_run(self.remap_note(self.ref_note))
        for i, text in enumerate(self.new_refs, 1):
            p = doc.add_paragraph(style="参考文献条目")
            p.add_run(f"[{i}]\t{text}")

    def _sections(self, doc):
        secs = doc.sections
        for s in secs:
            s.page_width, s.page_height = Twips(11906), Twips(16838)
            s.top_margin = s.bottom_margin = Twips(1440)
            s.left_margin = s.right_margin = Twips(1701)
            s.header_distance = s.footer_distance = Twips(850)

        set_pgnum(secs[0], ("upperRoman", 0))
        set_pgnum(secs[1], ("upperRoman", None))
        set_pgnum(secs[2], ("decimal", 1))
        for s in secs[3:]:
            set_pgnum(s, None)

        ref_idx = getattr(self, "ref_sec", len(secs) - 1)

        # 先摘掉所有继承来的页眉/页脚引用（add_section 会克隆上一节的 r:id，
        # 若保留，Word 会取第一个同类型引用，导致页眉整体错位一节）
        for s in secs:
            for tag in ("w:headerReference", "w:footerReference"):
                for e in s._sectPr.findall(qn(tag)):
                    s._sectPr.remove(e)

        for idx, s in enumerate(secs):
            for part in (s.header, s.even_page_header, s.footer, s.even_page_footer):
                part.is_linked_to_previous = False
                clear_part(part)
            if idx == 0:
                continue
            if idx == 1:
                set_header_text(s.header, self.title_cn)
                set_header_text(s.even_page_header, self.title_cn)
            elif idx == ref_idx:
                set_header_text(s.header, "参考文献")
                set_header_text(s.even_page_header, self.title_cn)
            else:
                add_styleref(s.header)
                set_header_text(s.even_page_header, self.title_cn)
            add_page_field(s.footer)
            add_page_field(s.even_page_footer)


# ---------------------------------------------------------------- 段落/表格/域
def add_cite_runs(p, text, remap):
    pos = 0
    for m in RE_CITE.finditer(text):
        if m.start() > pos:
            p.add_run(text[pos:m.start()])
        nums = sorted({remap.get(int(n), int(n)) for n in RE_NUM.findall(m.group(0))})
        r = p.add_run("[" + " ".join(str(n) for n in nums) + "]")
        r.font.superscript = True
        pos = m.end()
    if pos < len(text):
        p.add_run(text[pos:])


def set_cell_border(cell, edge, sz, val="single"):
    tcPr = cell._tc.get_or_add_tcPr()
    b = tcPr.find(qn("w:tcBorders"))
    if b is None:
        b = OxmlElement("w:tcBorders")
        tcPr.append(b)
    e = b.find(qn("w:" + edge))
    if e is None:
        e = OxmlElement("w:" + edge)
        b.append(e)
    e.set(qn("w:val"), val)
    e.set(qn("w:sz"), str(sz))
    e.set(qn("w:space"), "0")
    e.set(qn("w:color"), "000000")


def add_table(doc, rows, grid, remap=None):
    nrow, ncol = len(rows), max(len(r) for r in rows)
    t = doc.add_table(rows=nrow, cols=ncol)
    t.style = doc.styles["Table Grid"]
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = True

    tblPr = t._tbl.tblPr
    for e in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(e)
    borders = OxmlElement("w:tblBorders")
    for edge, sz, val in (("top", 8, "single"), ("bottom", 8, "single"),
                          ("left", 0, "none"), ("right", 0, "none"),
                          ("insideH", 0, "none"), ("insideV", 0, "none")):
        e = OxmlElement("w:" + edge)
        e.set(qn("w:val"), val)
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
        borders.append(e)
    tblPr.append(borders)
    w = tblPr.find(qn("w:tblW"))
    if w is None:
        w = OxmlElement("w:tblW")
        tblPr.append(w)
    w.set(qn("w:type"), "pct")
    w.set(qn("w:w"), "5000")

    if grid and len(grid) == ncol and sum(grid) > 0:
        scaled = [max(1, int(round(g * TEXT_WIDTH_TWIPS / sum(grid)))) for g in grid]
        tblGrid = t._tbl.find(qn("w:tblGrid"))
        if tblGrid is not None:
            for c, wd in zip(tblGrid.findall(qn("w:gridCol")), scaled, strict=False):
                c.set(qn("w:w"), str(wd))

    for ri, row in enumerate(rows):
        header = ri == 0
        if header:
            t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for ci in range(ncol):
            cell = t.cell(ri, ci)
            txt = row[ci] if ci < len(row) else ""
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.style = doc.styles["表格内容"]
            p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if header or len(txt) <= 8
                           else WD_ALIGN_PARAGRAPH.LEFT)
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            if remap and RE_CITE.search(txt):
                add_cite_runs(p, txt, remap)
                if header:
                    for r in p.runs:
                        r.font.bold = True
            else:
                run = p.add_run(txt)
                if header:
                    run.font.bold = True
            if header:
                set_cell_border(cell, "bottom", 6)
            set_cell_border(cell, "left", 0, "none")
            set_cell_border(cell, "right", 0, "none")
    return t


def set_pgnum(section, spec):
    sectPr = section._sectPr
    for e in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(e)
    if spec is None:
        return
    fmt, start = spec
    e = OxmlElement("w:pgNumType")
    e.set(qn("w:fmt"), fmt)
    if start is not None:
        e.set(qn("w:start"), str(start))
    ref = sectPr.find(qn("w:cols"))
    (ref.addprevious(e) if ref is not None else sectPr.append(e))


def clear_part(part):
    paras = list(part.paragraphs)
    if not paras:
        part.add_paragraph()
        return
    for extra in paras[1:]:
        extra._p.getparent().remove(extra._p)
    for r in list(paras[0].runs):
        r._r.getparent().remove(r._r)


def set_header_text(part, text):
    p = part.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    if text:
        p.add_run(text)


def _field(p, instr, placeholder):
    r = p.add_run()
    b = OxmlElement("w:fldChar")
    b.set(qn("w:fldCharType"), "begin")
    r._r.append(b)
    r2 = p.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    r2._r.append(it)
    r3 = p.add_run()
    s = OxmlElement("w:fldChar")
    s.set(qn("w:fldCharType"), "separate")
    r3._r.append(s)
    p.add_run(placeholder)
    r4 = p.add_run()
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), "end")
    r4._r.append(e)


def add_styleref(part):
    p = part.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    _field(p, r" STYLEREF 1 \* MERGEFORMAT ", "第一部分")


def add_page_field(part):
    p = part.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    _field(p, " PAGE ", "1")


# ---------------------------------------------------------------- CLI
def main(argv=None):
    ap = argparse.ArgumentParser(description="按厦大本科论文规范重排中文报告/论文")
    ap.add_argument("src")
    ap.add_argument("out")
    ap.add_argument("--numbering", choices=["auto", "keep", "strip"], default="auto")
    ap.add_argument("--refs-order", choices=["spec", "source"], default="spec")
    ap.add_argument("--keep-toc", action="store_true")
    a = ap.parse_args(argv)

    if not os.path.exists(a.src):
        raise SystemExit("源文件不存在：" + a.src)
    b = Builder(a.src, os.path.abspath(a.out), a).run()
    _write_manifest(b.out, a.src)
    print("saved:", b.out)
    print("引用重编号:", dict(sorted(b.remap.items())))
    print("未被正文引用:", b.uncited)
    print("移除手打序号的标题:", sorted(b.drop_ord))
    return 0


def _write_manifest(out_path, src_path):
    """写一份构建底账，供 verify_layout.py 验证“源文件没被改过”。"""
    import datetime
    import hashlib
    import json
    try:
        with open(src_path, "rb") as f:
            sha = hashlib.sha256(f.read()).hexdigest()
    except OSError as exc:
        raise SystemExit(f"读源文件失败：{exc}") from exc
    man = {"src": os.path.abspath(src_path), "src_sha256": sha,
           "out": os.path.abspath(out_path),
           "built_at": datetime.datetime.now().isoformat(timespec="seconds")}
    try:
        with open(out_path + ".manifest.json", "w", encoding="utf-8") as f:
            json.dump(man, f, ensure_ascii=False, indent=1)
    except OSError as exc:
        raise SystemExit(f"写 manifest 失败：{exc}") from exc


if __name__ == "__main__":
    sys.exit(main())
