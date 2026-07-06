#!/usr/bin/env python3
"""将术语 JSON 转换为格式化 Excel"""

import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

CATEGORIES = [
    '专利名称',
    '公司/组织名称',
    '媒体报道',
    '机构/协会/联盟名称',
    '活动大赛与奖项',
    '著作/文件/课题名称',
    '媒体杂志',
    '地址',
    '其他',
    '不常见术语'
]

def create_glossary(terms_json_path, output_xlsx_path):
    with open(terms_json_path, 'r', encoding='utf-8') as f:
        terms = json.load(f)

    wb = Workbook()
    ws = wb.active
    ws.title = '术语表'

    ws.column_dimensions['A'].width = 50
    ws.column_dimensions['B'].width = 50

    # 表头
    for col in [1, 2]:
        cell = ws.cell(row=1, column=col)
        cell.value = 'zh-CN' if col == 1 else 'en-US'
        cell.font = Font(bold=True, size=12, name='Arial')
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.fill = PatternFill(patternType='solid', fgColor='D9E1F2')
    ws.row_dimensions[1].height = 25

    current_row = 2
    category_fill = PatternFill(patternType='solid', fgColor='DCE6F1')
    category_font = Font(bold=True, size=11, name='Arial', color='003366')
    term_font = Font(size=10, name='Arial')

    for cat in CATEGORIES:
        items = terms.get(cat, [])
        if not items:
            continue

        # 类别标题行
        ws.cell(row=current_row, column=1, value=cat)
        ws.cell(row=current_row, column=1).font = category_font
        ws.cell(row=current_row, column=1).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.cell(row=current_row, column=1).fill = category_fill
        ws.cell(row=current_row, column=2, value=cat)
        ws.cell(row=current_row, column=2).font = category_font
        ws.cell(row=current_row, column=2).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.cell(row=current_row, column=2).fill = category_fill
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=2)
        ws.row_dimensions[current_row].height = 22
        current_row += 1

        # 术语行
        for item in items:
            ws.cell(row=current_row, column=1, value=item)
            ws.cell(row=current_row, column=1).font = term_font
            ws.cell(row=current_row, column=1).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            ws.cell(row=current_row, column=2).font = term_font
            ws.cell(row=current_row, column=2).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            char_count = len(item)
            row_height = max(20, min(60, char_count // 25 * 15 + 10))
            ws.row_dimensions[current_row].height = row_height
            current_row += 1

    os.makedirs(os.path.dirname(output_xlsx_path), exist_ok=True)
    wb.save(output_xlsx_path)

    total = sum(len(terms.get(c, [])) for c in CATEGORIES)
    print(f"术语表已生成: {output_xlsx_path} (共 {total} 条术语)")

if __name__ == '__main__':
    import sys
    json_path = sys.argv[1] if len(sys.argv) > 1 else r"D:\WORK\客户信息\熊志远\Exhibit1术语_raw.json"
    xlsx_path = sys.argv[2] if len(sys.argv) > 2 else r"D:\WORK\客户信息\熊志远\熊志远 EB1A证据链\CN版\Exhibit1术语表.xlsx"
    create_glossary(json_path, xlsx_path)