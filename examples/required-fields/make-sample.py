# -*- coding: utf-8 -*-
"""生成第四单验收样例 examples/required-fields/采购申请.docx。

正文四段：标题、申请人（已填）、审批日期（冒号后为空）、预估费用。
运行：python make-sample.py  （需要 python-docx，本机 1.2.0 已验证）
"""
import os

from docx import Document

HERE = os.path.dirname(os.path.abspath(__file__))
TARGET = os.path.join(HERE, "采购申请.docx")

PARAGRAPHS = [
    "采购申请单",
    "申请人：陈晨",
    "审批日期：",
    "预估费用：1200 元",
]


def main():
    document = Document()
    for text in PARAGRAPHS:
        document.add_paragraph(text)
    document.save(TARGET)
    print("written", TARGET)


if __name__ == "__main__":
    main()
