#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import sys
import os
from pathlib import Path

# 设置 stdout 编码
sys.stdout.reconfigure(encoding='utf-8')

folder = Path(r"D:\WORK\客户信息\熊志远\熊志远 EB1A证据链\CN版\Exhibit 1 在享有盛誉的组织中担任领导或关键职务\Exhibit 1.1.3 上海同济城市规划设计研究院有限公司影响力介绍")

print(f"Folder exists: {folder.exists()}")
for f in folder.glob("*"):
    print(f"  {f.name}")