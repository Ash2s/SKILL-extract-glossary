#!/usr/bin/env node
/**
 * 生成/合并术语表 Excel 文件
 *
 * 用法:
 *   node create-glossary.js <输出Excel路径> [新术语JSON路径] [--merge <现有Excel路径>]
 *
 * 示例:
 *   node create-glossary.js output.xlsx                                    # 从内置terms生成
 *   node create-glossary.js output.xlsx terms.json                        # 从JSON文件读取terms生成
 *   node create-glossary.js output.xlsx terms.json --merge existing.xlsx  # 合并到现有术语表
 */

const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

// ============ 内置术语数据（默认使用，可被JSON文件覆盖）============
const builtInTerms = {
  '专利名称': [],
  '公司/组织名称': [],
  '媒体报道': [],
  '机构/协会/联盟名称': [],
  '著作/文件/课题名称': [],
  '媒体杂志': [],
  '地址': [],
  '其他': [],
  '不常见术语': []
};
// ==================================================================

const CATEGORIES = [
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
];

// 归一化术语：统一括号、全角转半角、去除空白、转小写
function normalizeTerm(s) {
  return s.trim()
    .replace(/（/g, '(').replace(/）/g, ')')
    .replace(/\s+/g, '')
    .toLowerCase();
}

// 从现有Excel读取术语
async function loadFromExcel(excelPath) {
  const terms = {};
  for (const cat of CATEGORIES) terms[cat] = [];

  if (!fs.existsSync(excelPath)) {
    console.log(`现有术语表不存在，将创建新的: ${excelPath}`);
    return terms;
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(excelPath);
  const ws = wb.getWorksheet(1);

  let currentCategory = null;

  ws.eachRow((row, rowNum) => {
    if (rowNum <= 2) return; // 跳过表头

    const cellA = row.getCell(1).text?.trim() || '';
    if (!cellA) return;

    // 检查是否是类别行
    const isCategory = CATEGORIES.includes(cellA);
    if (isCategory) {
      currentCategory = cellA;
      if (!terms[currentCategory]) terms[currentCategory] = [];
    } else if (currentCategory && cellA) {
      // 去除 en-US 列的占位内容
      const cellB = row.getCell(2).text?.trim() || '';
      if (cellB && cellB !== cellA) {
        // B列有不同内容，说明是真正的术语行
        terms[currentCategory].push(cellA);
      } else {
        terms[currentCategory].push(cellA);
      }
    }
  });

  console.log(`已加载现有术语表: ${excelPath}`);
  return terms;
}

// 合并术语
function mergeTerms(existing, newTerms) {
  const result = {};
  for (const cat of CATEGORIES) {
    const existingList = existing[cat] || [];
    const newList = newTerms[cat] || [];

    const seen = new Set();
    const merged = [];
    for (const item of [...existingList, ...newList]) {
      const key = normalizeTerm(item);
      if (key && !seen.has(key)) {
        seen.add(key);
        merged.push(item.trim());
      }
    }
    result[cat] = merged;
  }
  return result;
}

// 生成Excel
async function createGlossary(terms, outputPath) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');

  ws.columns = [
    { width: 45 },
    { width: 45 }
  ];

  // 表头
  const headerRow = ws.getRow(1);
  headerRow.getCell(1).value = 'zh-CN';
  headerRow.getCell(2).value = 'en-US';
  headerRow.getCell(1).font = { bold: true, size: 12, name: 'Arial' };
  headerRow.getCell(2).font = { bold: true, size: 12, name: 'Arial' };
  headerRow.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
  headerRow.getCell(2).alignment = { horizontal: 'center', vertical: 'middle' };
  headerRow.height = 25;

  let currentRow = 2;

  for (const category of CATEGORIES) {
    const items = terms[category] || [];
    if (items.length === 0) continue;

    // 类别标题行
    ws.getRow(currentRow).getCell(1).value = category;
    ws.getRow(currentRow).getCell(2).value = category;
    ws.getRow(currentRow).getCell(1).font = { bold: true, size: 11, name: 'Arial', color: '003366' };
    ws.getRow(currentRow).getCell(2).font = { bold: true, size: 11, name: 'Arial', color: '003366' };
    ws.getRow(currentRow).getCell(1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(currentRow).getCell(2).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(currentRow).getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE6F1' } };
    ws.getRow(currentRow).getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE6F1' } };
    ws.mergeCells(currentRow, 1, currentRow, 2);
    ws.getRow(currentRow).height = 22;
    currentRow++;

    // 术语行
    for (const item of items) {
      ws.getRow(currentRow).getCell(1).value = item;
      ws.getRow(currentRow).getCell(1).font = { size: 10, name: 'Arial' };
      ws.getRow(currentRow).getCell(1).alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      const rowHeight = item.length > 25 ? Math.ceil(item.length / 25) * 15 + 10 : 20;
      ws.getRow(currentRow).height = rowHeight;
      currentRow++;
    }
  }

  const dir = path.dirname(outputPath);
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }

  await wb.xlsx.writeFile(outputPath);

  // 统计
  let total = 0;
  for (const cat of CATEGORIES) {
    total += (terms[cat] || []).length;
  }
  console.log(`术语表已生成: ${outputPath} (共 ${total} 条术语)`);
}

// 解析命令行参数
function parseArgs() {
  const args = process.argv.slice(2);
  const result = {
    outputPath: null,
    termsJsonPath: null,
    mergePath: null
  };

  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--merge' && args[i + 1]) {
      result.mergePath = args[i + 1];
      i++;
    } else if (!result.outputPath) {
      result.outputPath = args[i];
    } else if (!result.termsJsonPath && !args[i].startsWith('--')) {
      result.termsJsonPath = args[i];
    }
  }

  return result;
}

async function main() {
  const { outputPath, termsJsonPath, mergePath } = parseArgs();

  if (!outputPath) {
    console.error('用法:');
    console.error('  node create-glossary.js <输出Excel路径> [新术语JSON路径] [--merge <现有Excel路径>]');
    console.error('');
    console.error('示例:');
    console.error('  node create-glossary.js output.xlsx                                    # 使用内置terms');
    console.error('  node create-glossary.js output.xlsx terms.json                        # 从JSON读取terms');
    console.error('  node create-glossary.js output.xlsx terms.json --merge existing.xlsx  # 合并到现有');
    process.exit(1);
  }

  // 获取新术语
  let newTerms = { ...builtInTerms };
  if (termsJsonPath) {
    if (!fs.existsSync(termsJsonPath)) {
      console.error(`术语JSON文件不存在: ${termsJsonPath}`);
      process.exit(1);
    }
    const content = fs.readFileSync(termsJsonPath, 'utf-8');
    const loaded = JSON.parse(content);
    // 合并到默认结构
    for (const cat of CATEGORIES) {
      newTerms[cat] = loaded[cat] || [];
    }
    console.log(`已加载新术语: ${termsJsonPath}`);
  }

  // 加载现有术语表
  let existingTerms = { ...builtInTerms };
  if (mergePath) {
    existingTerms = await loadFromExcel(mergePath);
    console.log(`已加载现有术语表: ${mergePath}`);
  }

  // 合并
  const merged = mergeTerms(existingTerms, newTerms);

  // 生成
  await createGlossary(merged, outputPath);
}

main().catch(console.error);
