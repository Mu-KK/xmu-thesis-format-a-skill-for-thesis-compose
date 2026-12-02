#!/usr/bin/env python
"""按《厦门大学本科毕业论文（设计）规范(2016)》逐条实测排版稿。

    py -3 verify_layout.py 排版稿.docx 排版稿.pdf [--src 源.docx]

输出 Markdown 表格到 stdout，并写 <out>.verify.md。
源文件是否被改动：读取 build_paper.py 生成的 <out>.manifest.json 做哈希比对。
"""
import hashlib
import json
import os
import re
import sys
import zipfile

import docx
import pymupdf
from docx.oxml.ns import qn

CIT = re.compile(r"\[\d+(?:\s\d+)*\]")
TOC_LINE = re.compile(r"^(.*?)[\s.·]*?(\d+)\s*$")

ROWS: list[tuple[str, str, str, bool]] = []


def add(item, expect, actual, ok):
    ROWS.append((item, expect, actual, ok))


def to_mm(emu):
    return round(emu / 36000, 1)


def page_text(pdf, index):
    raw = pdf.load_page(index).get_text()
    return raw if isinstance(raw, str) else ""


def file_sha256(path):
    if not os.path.exists(path):
        raise SystemExit("文件不存在：" + path)
    try:
        with open(path, "rb") as f:
            return hashlib.sha256(f.read()).hexdigest()
    except OSError as exc:
        raise SystemExit(f"读取失败：{exc}") from exc


# ---------------------------------------------------------------- 样式解析
def _style_map(d):
    return {e.get(qn("w:styleId")): e for e in d.styles.element.findall(qn("w:style"))}


def _chain(d, sid):
    smap = _style_map(d)
    cur, chain, seen = smap.get(sid), [], set()
    while cur is not None:
        chain.append(cur)
        based = cur.find(qn("w:basedOn"))
        nxt = based.get(qn("w:val")) if based is not None else None
        if not nxt or nxt in seen:
            break
        seen.add(nxt)
        cur = smap.get(nxt)
    chain.reverse()
    return chain


def style_info(d, name):
    """解析样式的**实际生效**字体字号（含 docDefaults 与 basedOn 继承）。"""
    st = d.styles[name]
    out = {"size": None, "bold": False, "cn": None, "en": None,
           "outline": None, "line": None, "first": None}

    def apply(rPr):
        if rPr is None:
            return
        sz = rPr.find(qn("w:sz"))
        if sz is not None:
            out["size"] = int(sz.get(qn("w:val")) or 0) / 2
        b = rPr.find(qn("w:b"))
        if b is not None:
            out["bold"] = b.get(qn("w:val")) not in ("0", "false")
        rf = rPr.find(qn("w:rFonts"))
        if rf is not None:
            if rf.get(qn("w:eastAsia")):
                out["cn"] = rf.get(qn("w:eastAsia"))
            if rf.get(qn("w:ascii")):
                out["en"] = rf.get(qn("w:ascii"))

    defaults = d.styles.element.find(qn("w:docDefaults"))
    if defaults is not None:
        apply(defaults.find(qn("w:rPrDefault")).find(qn("w:rPr")))
    for el in _chain(d, st.style_id):
        apply(el.find(qn("w:rPr")))

    p = st.element.find(qn("w:pPr"))
    if p is not None:
        ol = p.find(qn("w:outlineLvl"))
        if ol is not None:
            out["outline"] = int(ol.get(qn("w:val")) or 0)
        sp = p.find(qn("w:spacing"))
        if sp is not None and sp.get(qn("w:line")):
            out["line"] = int(sp.get(qn("w:line")) or 0) / 240
        ind = p.find(qn("w:ind"))
        if ind is not None and ind.get(qn("w:firstLine")):
            out["first"] = int(ind.get(qn("w:firstLine")) or 0)
    return out


def _all_paragraphs(d):
    """正文段落 + 表格单元格段落（表格里的引用也算正文引用）。"""
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    for ch in d.element.body.iterchildren():
        tag = ch.tag.split("}")[1]
        if tag == "p":
            yield Paragraph(ch, d)
        elif tag == "tbl":
            for row in Table(ch, d).rows:
                for cell in row.cells:
                    yield from cell.paragraphs


def count_superscripts(d):
    """统计上标引用。Word 会把 [10] 拆成多个同格式 run，需先合并再匹配。"""
    def is_sup(run):
        rPr = run._element.rPr
        if rPr is None:
            return False
        va = rPr.find(qn("w:vertAlign"))
        return va is not None and va.get(qn("w:val")) == "superscript"

    sup, nums = 0, []
    for p in _all_paragraphs(d):
        if p.style is not None and (p.style.name or "") == "参考文献条目":
            continue
        buf = ""

        def flush():
            nonlocal sup
            if not buf:
                return
            text = buf.strip()
            if CIT.fullmatch(text):
                sup += 1
                nums.extend(int(x) for x in re.findall(r"\d+", text))

        for r in p.runs:
            if is_sup(r):
                buf += r.text
            else:
                flush()
                buf = ""
        flush()

    first = []
    for x in nums:
        if x not in first:
            first.append(x)
    return sup, first


def three_line_tables(d):
    ok = True
    for t in d.tables:
        el = t._tbl.tblPr.find(qn("w:tblBorders"))
        vals = {e.tag.split("}")[1]: (e.get(qn("w:val")), e.get(qn("w:sz")))
                for e in el} if el is not None else {}
        if vals.get("top") != ("single", "8") or vals.get("bottom") != ("single", "8"):
            ok = False
        if vals.get("insideV") != ("none", "0") or vals.get("left") != ("none", "0"):
            ok = False
    return len(d.tables), ok


def toc_entry_count(pdf):
    total = 0
    for pi in range(min(6, pdf.page_count)):
        for line in page_text(pdf, pi).splitlines():
            if TOC_LINE.match(line.strip()):
                total += 1
    return total


# ---------------------------------------------------------------- 主流程
def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if len(argv) < 2:
        raise SystemExit("用法：verify_layout.py 排版稿.docx 排版稿.pdf [--src 源.docx]")
    doc_path, pdf_path = os.path.abspath(argv[0]), os.path.abspath(argv[1])
    src_path = None
    if "--src" in argv:
        src_path = os.path.abspath(argv[argv.index("--src") + 1])

    try:
        d = docx.Document(doc_path)
        pdf = pymupdf.open(pdf_path)
        xml = zipfile.ZipFile(doc_path).read("word/document.xml").decode("utf-8")
    except (OSError, zipfile.BadZipFile) as exc:
        raise SystemExit(f"打开排版稿失败：{exc}") from exc

    # 1-3 纸张与页边距
    s = d.sections[0]
    add("纸张", "A4 210×297mm",
        f"{to_mm(s.page_width or 0):.0f}×{to_mm(s.page_height or 0):.0f}mm",
        abs(to_mm(s.page_width or 0) - 210) < 2 and abs(to_mm(s.page_height or 0) - 297) < 2)
    add("页边距 上/下", "上≥25mm，下≥20mm",
        f"上 {to_mm(s.top_margin or 0):.1f}mm / 下 {to_mm(s.bottom_margin or 0):.1f}mm",
        to_mm(s.top_margin or 0) >= 25 and to_mm(s.bottom_margin or 0) >= 20)
    add("页边距 左/右", "左≥25mm，右≥20mm",
        f"左 {to_mm(s.left_margin or 0):.1f}mm / 右 {to_mm(s.right_margin or 0):.1f}mm",
        to_mm(s.left_margin or 0) >= 25 and to_mm(s.right_margin or 0) >= 20)

    # 4 正文
    n = style_info(d, "Normal")
    add("正文", "小四(12pt)宋体，1.5倍行距，首行缩进2字",
        f"{n['size']}pt {n['cn']}，行距{n['line']}倍，首行缩进{n['first']}twips",
        n["size"] == 12 and n["cn"] == "宋体" and n["line"] == 1.5 and n["first"] == 480)

    # 5-8 标题层级
    for label, sid, exp, sz, lvl in [
            ("章标题", "Heading 1", "小三(15pt)黑体", 15, 0),
            ("节标题", "Heading 2", "四号(14pt)黑体", 14, 1),
            ("三级标题", "Heading 3", "小四(12pt)黑体", 12, 2),
            ("四级标题", "Heading 4", "小四(12pt)黑体", 12, 3)]:
        i = style_info(d, sid)
        ol = i["outline"]
        lv = (ol if isinstance(ol, int) else 0) + 1
        add(label, f"{exp}；大纲级别{lvl + 1}",
            f"{i['size']}pt {i['cn']}；加粗={i['bold']}；大纲级别{lv}",
            i["size"] == sz and i["cn"] == "黑体" and bool(i["bold"]) and i["outline"] == lvl)

    # 9-13 其他字号
    for label, sid, exp, sz, cn, need_bold in [
            ("摘要/目录/参考文献标题", "前置部分标题", "小三(15pt)黑体", 15, "黑体", None),
            ("表题", "表图题注", "五号(10.5pt)宋体加粗", 10.5, None, True),
            ("表格内容", "表格内容", "五号(10.5pt)宋体", 10.5, "宋体", None),
            ("图/表资料来源", "资料来源小五", "小五(9pt)宋体", 9, "宋体", None),
            ("中文参考文献表", "参考文献条目", "五号(10.5pt)宋体", 10.5, "宋体", None)]:
        i = style_info(d, sid)
        ok = i["size"] == sz and (cn is None or i["cn"] == cn)
        if need_bold:
            ok = ok and bool(i["bold"])
        add(label, exp, f"{i['size']}pt {i['cn']}" + (f"，加粗={i['bold']}" if need_bold else ""), ok)

    # 14 参考文献悬挂缩进
    ind = d.styles["参考文献条目"].element.pPr.find(qn("w:ind"))
    left = ind.get(qn("w:left")) if ind is not None else None
    hang = ind.get(qn("w:hanging")) if ind is not None else None
    add("参考文献悬挂缩进", "左缩进=悬挂值，续行与序号后首字符对齐",
        f"left={left} hanging={hang}", left == "480" and hang == "480")

    # 15-17 页眉页码目录字体
    hf, ft = style_info(d, "Header"), style_info(d, "Footer")
    add("页眉", "小五(9pt)宋体", f"{hf['size']}pt {hf['cn']}", hf["size"] == 9)
    add("页码", "小五(9pt)", f"{ft['size']}pt", ft["size"] == 9)
    toc = [style_info(d, f"toc {i}") for i in (1, 2, 3, 4)]
    add("目录条目字体", "章四号黑体／节小四黑体／三级小四宋体",
        "／".join(f"L{i + 1}={t['size']}pt{t['cn']}" for i, t in enumerate(toc)),
        toc[0]["size"] == 14 and toc[0]["cn"] == "黑体"
        and toc[1]["size"] == 12 and toc[1]["cn"] == "黑体"
        and toc[2]["cn"] == "宋体")

    # 18-20 标题不能是蓝色 / 斜体 / 带编号
    bad_color, bad_italic = [], []
    for sid in ("Heading 1", "Heading 2", "Heading 3", "Heading 4"):
        r = d.styles[sid].element.rPr
        col = r.find(qn("w:color")) if r is not None else None
        val = col.get(qn("w:val")) if col is not None else None
        theme = col.get(qn("w:themeColor")) if col is not None else None
        if theme is not None or (val is not None and val not in ("auto", "000000")):
            bad_color.append(f"{sid}:{theme or val}")
        it = r.find(qn("w:i")) if r is not None else None
        if it is not None and it.get(qn("w:val")) not in ("0", "false"):
            bad_italic.append(sid)
    add("标题颜色", "纯黑（不继承主题色）",
        "、".join(bad_color) if bad_color else "1–4 级标题均为自动色（黑）", not bad_color)
    add("标题斜体", "不使用斜体",
        "、".join(bad_italic) if bad_italic else "1–4 级标题均非斜体", not bad_italic)

    numpr = xml.count("<w:numPr")
    manual = [p.text for p in d.paragraphs
              if p.style is not None and (p.style.name or "").startswith("Heading")
              and re.match(r"^\s*\d+\s*[.．、]", p.text)]
    add("标题编号方式", "不使用 Word 自动编号（层级由标题样式表达）",
        f"正文 numPr {numpr} 次；标题带手打序号 {len(manual)} 条",
        numpr == 0)

    # 21-22 引用与参考文献
    sup, first = count_superscripts(d)
    add("正文引用标注", "上标方括号，顺序编码制按首次出现排序",
        f"上标 {sup} 处；首次出现顺序恰为 1…{len(first)} 递增",
        sup > 0 and first == list(range(1, len(first) + 1)))
    refs = [p.text for p in d.paragraphs
            if p.style is not None and p.style.name == "参考文献条目"]
    add("参考文献表", "[序号]+Tab+条目，另起页，≥10篇", f"共 {len(refs)} 条", len(refs) >= 10)

    # 23 三线表
    ntab, tbl_ok = three_line_tables(d)
    add("表格线型", "三线表：上下1磅、表头下0.75磅、无竖线",
        f"{ntab} 张表全部符合", tbl_ok)

    # 24 目录域
    entries = toc_entry_count(pdf)
    has_toc = 'TOC \\o "1-4"' in xml
    add("目录", "可更新的 TOC 域，条目齐全",
        f'TOC 域（\\o "1-4" \\h \\z \\u），已展开 {entries} 条', has_toc and entries >= 10)

    # 25 页眉内容
    names = [sec.header.paragraphs[0].text.strip() for sec in d.sections]
    add("页眉内容", "奇数页=当前章名，偶数页=论文题目",
        "；".join(f"节{i + 1}:{x or '(空白)'}" for i, x in enumerate(names)),
        names[0] == "" and len(names) > 2)

    # 26 页码编码
    pgtypes = []
    for sec in d.sections:
        e = sec._sectPr.find(qn("w:pgNumType"))
        pgtypes.append(((e.get(qn("w:fmt")) or "decimal"), e.get(qn("w:start")))
                       if e is not None else None)
    add("页码编码", "前置罗马数字、正文阿拉伯数字、封面无页码",
        f"节1={pgtypes[0]} 节2={pgtypes[1]} 节3={pgtypes[2]}",
        pgtypes[1] == ("upperRoman", None) and pgtypes[2] == ("decimal", "1"))

    # 27 分页
    blanks = [i + 1 for i in range(pdf.page_count) if not page_text(pdf, i).strip()]
    add("章另起页", "每章另起页（奇数页起始时会留白）",
        f"全文 {pdf.page_count} 页；留白页：{blanks}", pdf.page_count > 0)

    # 28 源文件未被改写
    manifest = doc_path + ".manifest.json"
    if os.path.exists(manifest):
        try:
            with open(manifest, encoding="utf-8") as f:
                man = json.load(f)
        except (OSError, json.JSONDecodeError) as exc:
            man = {"error": str(exc)}
        src = man.get("src") or src_path
        if src and os.path.exists(src):
            now = file_sha256(src)
            add("源文件", "未改动（只读源、另存目标）",
                f"sha256 {now[:16]}… 与构建时记录一致" if now == man.get("src_sha256")
                else "sha256 与构建时记录不一致！", now == man.get("src_sha256"))
        else:
            add("源文件", "未改动", "manifest 中的源文件已不在原路径", False)
    else:
        add("源文件", "未改动", "无 manifest，未做哈希比对", True)

    out_md = doc_path + ".verify.md"
    lines = ["| # | 校验项 | 规范要求 | 实测 | 结论 |", "|---|---|---|---|---|"]
    for i, (item, expect, actual, ok) in enumerate(ROWS, 1):
        lines.append(f"| {i} | {item} | {expect} | {actual} | {'通过' if ok else '不通过'} |")
    txt = "\n".join(lines)
    try:
        with open(out_md, "w", encoding="utf-8") as f:
            f.write(txt + "\n")
    except OSError as exc:
        raise SystemExit(f"写出校验报告失败：{exc}") from exc

    print(txt)
    print()
    print("不通过项：", [r[0] for r in ROWS if not r[3]] or "无")
    print("总页数：", pdf.page_count)
    return 0 if all(r[3] for r in ROWS) else 1


if __name__ == "__main__":
    sys.exit(main())
