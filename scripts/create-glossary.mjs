#!/usr/bin/env node
// 生成格式化术语表 Excel 文件

const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

// ============ 在此处定义术语数据 ============
const terms = {
  '专利名称': [],
  '公司/组织名称': [
    '天太空间（上海天太建筑工程有限公司）',
    '上海天太建筑工程有限公司',
    '上海慧弘建设集团有限公司',
    '上海慧弘建筑装饰设计工程有限公司',
    '城视（建筑）上海有限公司',
    '上海柏涛建筑设计咨询有限公司',
    '同济大学',
    '英才网联',
    '建筑英才网'
  ],
  '媒体报道': [
    '绿色建筑新标杆：上海慧弘建设集团有限公司成功举办室内设计评比大赛'
  ],
  '机构/协会/联盟名称': [],
  '著作/文件/课题等名称': [
    '绿色建筑室内设计评比大赛',
    '创意空间杯室内设计案例大赛',
    '零碳排放绿色公寓设计方案',
    '智能节能家居空间优化方案',
    '基于可再生材料的模块化室内设计'
  ],
  '媒体杂志': ['建材天地'],
  '地址': [
    '上海市长宁区天山路18号901',
    '徐汇区中山南二路999弄19号3C',
    '崇明县富民支路58号D1-1628室（上海横泰经济开发区）'
  ],
  '其他': [
    '建筑工程总承包二级',
    '建筑装修装饰工程专业二级',
    '地基基础工程专业承包二级',
    '安全生产许可证',
    '住建部'
  ]
};
// ==========================================

async function createGlossary(outputPath) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');

  ws.columns = [
    { width: 50 },
    { width: 55 }
  ];

  // Title row
  ws.getRow(1).getCell(1).value = 'zh-CN';
  ws.getRow(1).getCell(2).value = 'en-US';
  ws.getRow(1).getCell(1).font = { bold: true, size: 12, name: 'Arial' };
  ws.getRow(1).getCell(2).font = { bold: true, size: 12, name: 'Arial' };
  ws.getRow(1).getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(1).getCell(2).alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(1).height = 25;

  let currentRow = 2;
  const categoryKeys = Object.keys(terms);

  for (let i = 0; i < categoryKeys.length; i++) {
    const category = categoryKeys[i];
    const items = terms[category];

    // Category header row - merge A&B
    ws.getRow(currentRow).getCell(1).value = category;
    ws.getRow(currentRow).getCell(2).value = category;
    ws.getRow(currentRow).getCell(1).font = { bold: true, size: 11, name: 'Arial', color: '1F4E79' };
    ws.getRow(currentRow).getCell(2).font = { bold: true, size: 11, name: 'Arial', color: '1F4E79' };
    ws.getRow(currentRow).getCell(1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(currentRow).getCell(2).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(currentRow).getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE6F1' } };
    ws.getRow(currentRow).getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE6F1' } };
    ws.mergeCells(currentRow, 1, currentRow, 2);
    ws.getRow(currentRow).height = 25;
    currentRow++;

    // Items
    if (items.length > 0) {
      for (const item of items) {
        ws.getRow(currentRow).getCell(1).value = item;
        ws.getRow(currentRow).getCell(1).font = { size: 10, name: 'Arial' };
        ws.getRow(currentRow).getCell(1).alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
        const textLen = item.length;
        const rowHeight = textLen > 25 ? Math.ceil(textLen / 25) * 15 + 10 : 20;
        ws.getRow(currentRow).height = rowHeight;
        currentRow++;
      }

      // Add separator row ONLY if current category has items AND next category exists
      if (i < categoryKeys.length - 1) {
        ws.getRow(currentRow).height = 8;
        ws.getRow(currentRow).getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
        ws.getRow(currentRow).getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
        currentRow++;
      }
    } else {
      // Empty category - just a row with height
      ws.getRow(currentRow).getCell(1).alignment = { vertical: 'middle' };
      ws.getRow(currentRow).height = 20;
      currentRow++;
    }
  }

  await wb.xlsx.writeFile(outputPath);
  console.log(`术语表已生成: ${outputPath}`);
}

async function main() {
  const outputPath = process.argv[2];

  if (!outputPath) {
    console.error('用法: node create-glossary.mjs <输出Excel路径>');
    process.exit(1);
  }

  const dir = path.dirname(outputPath);
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }

  await createGlossary(outputPath);
}

main().catch(console.error);