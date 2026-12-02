"""收尾：去掉 settings 中的 updateFields，避免打开文档时弹“是否更新域”。"""
import os
import sys

import docx
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOC = (os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.path.join(HERE, "排版稿.docx"))


def main():
    d = docx.Document(DOC)
    settings = d.settings.element
    removed = 0
    for e in settings.findall(qn("w:updateFields")):
        settings.remove(e)
        removed += 1
    d.save(DOC)
    print("已移除 updateFields 节点数：", removed)


if __name__ == "__main__":
    main()
