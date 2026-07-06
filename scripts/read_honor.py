#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import sys
import json
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

# 直接用 glob 找到目标文件
base = Path(r"D:\WORK\客户信息\熊志远\熊志远 EB1A证据链\CN版\Exhibit 1 在享有盛誉的组织中担任领导或关键职务")

target = list(base.glob("**/荣誉奖项及相关单位感谢信.docx"))
if target:
    from docx import Document
    doc = Document(target[0])
    for i, para in enumerate(doc.paragraphs[:50]):
        if para.text.strip():
            print(f"[{i}] {para.text[:150]}")
else:
    print("文件未找到")