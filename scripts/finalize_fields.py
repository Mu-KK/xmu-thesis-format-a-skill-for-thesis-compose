#!/usr/bin/env python
"""用 Word 更新目录/页眉/页码域，并导出 PDF（校验用）。

    py -3 finalize_fields.py 排版稿.docx [输出.pdf]
"""
import contextlib
import os
import sys

import win32com.client as w

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv:
        raise SystemExit("用法：finalize_fields.py 排版稿.docx [输出.pdf]")
    doc_path = os.path.abspath(argv[0])
    pdf_path = (os.path.abspath(argv[1]) if len(argv) > 1
                else os.path.join(HERE, "data", "outputs", "paper.pdf"))
    if not os.path.exists(doc_path):
        raise SystemExit("找不到排版稿：" + doc_path)
    try:
        os.makedirs(os.path.dirname(pdf_path), exist_ok=True)
    except OSError as exc:
        raise SystemExit(f"无法创建输出目录：{exc}") from exc

    app = w.DispatchEx("Word.Application")
    app.Visible = False
    app.DisplayAlerts = 0
    doc = None
    try:
        doc = app.Documents.Open(doc_path, ReadOnly=False, AddToRecentFiles=False)
        doc.Fields.Update()
        for toc in doc.TablesOfContents:
            toc.Update()
        for sec in doc.Sections:
            for i in (1, 2):
                sec.Headers(i).Range.Fields.Update()
                sec.Footers(i).Range.Fields.Update()
        doc.Repaginate()
        print("总页数：", doc.ComputeStatistics(2))
        for sec in doc.Sections:
            head = sec.Headers(1).Range.Text.strip().replace("\r", "")
            print(f"  节{sec.Index} 起始={sec.PageSetup.SectionStart} "
                  f"奇数页眉={head!r} 首段={sec.Range.Paragraphs(1).Range.Text[:24].strip()!r}")
        doc.Save()
        doc.ExportAsFixedFormat(pdf_path, 17)
        print("PDF:", pdf_path)
    finally:
        if doc is not None:
            with contextlib.suppress(Exception):
                doc.Close(False)
        app.Quit()
    return 0


if __name__ == "__main__":
    sys.exit(main())
