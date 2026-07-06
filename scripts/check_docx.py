# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8')
from docx import Document

path = r"D:\WORK\客户信息\熊志远\熊志远 EB1A证据链\CN版\Exhibit 1 在享有盛誉的组织中担任领导或关键职务\Exhibit 1.1.3 上海同济城市规划设计研究院有限公司影响力介绍\Exhibit 1.1.3.2 荣誉奖项及相关单位感谢信.docx"

doc = Document(path)
for i, para in enumerate(doc.paragraphs[:30]):
    if para.text.strip():
        print(f"[{i}] {para.text[:120]}")