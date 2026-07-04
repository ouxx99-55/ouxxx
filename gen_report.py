# -*- coding: utf-8 -*-
"""Generate course design report from JSON content."""

import json
from docx import Document
from docx.shared import Pt

TEMPLATE = r"C:\Users\LZQ\Downloads\[3931]JavaEE编程课程设计模板[智慧商品信息管理系统].docx"
OUTPUT = r"C:\Users\LZQ\Downloads\[3931]JavaEE编程课程设计[智慧商品信息管理系统]_已完成.docx"
CONTENT_JSON = r"C:\Users\LZQ\smart-shop\report_content.json"

# Load content
with open(CONTENT_JSON, 'r', encoding='utf-8') as f:
    content = json.load(f)

# Load template
doc = Document(TEMPLATE)

# Map of search keywords -> JSON key
MAPPING = {
    "引言：背景介绍": "intro",
    "课程设计目的": "purpose",
    "课程设计预备知识": "prereq",
    "课程设计软硬件要求": "hardware",
    "课程设计流程": "flow",
    "即时设计": "ui_design",
    "前端代码": "fe_code",
    "数据库设计": "db_design",
    "登录等模块开发": "login_module",
    "功能测试": "func_test",
    "界面测试": "ui_test",
    "小结": "summary",
}

def find_and_replace(doc, search_text, new_text):
    """Replace text in first paragraph containing search_text."""
    for p in doc.paragraphs:
        if search_text in p.text:
            # Clear existing runs
            for run in p.runs:
                run.text = ''
            if p.runs:
                p.runs[0].text = new_text
            return True
    return False

# Apply replacements
for search_key, json_key in MAPPING.items():
    if json_key in content:
        ok = find_and_replace(doc, search_key, content[json_key])
        status = "OK" if ok else "NOT FOUND"
        print(f"{status}: {search_key}")
    else:
        print(f"MISSING JSON: {json_key}")

# Save
doc.save(OUTPUT)
print(f"\nReport saved to: {OUTPUT}")
