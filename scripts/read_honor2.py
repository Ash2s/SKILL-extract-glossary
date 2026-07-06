#!/usr/bin/env python3
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

path = "D:/WORK/客户信息/熊志远/熊志远 EB1A证据链/CN版/Exhibit 1 在享有盛誉的组织中担任领导或关键职务/Exhibit 1.1 2019年至今在上海同济城市规划设计研究院有限公司担任主任规划师/Exhibit 1.1.3 上海同济城市规划设计研究院有限公司影响力介绍/Exhibit 1.1.3.2 荣誉奖项及相关单位感谢信.docx"

doc = Document(path)
for i, para in enumerate(doc.paragraphs[:60]):
    if para.text.strip():
        print(f"[{i}] {para.text[:150]}")