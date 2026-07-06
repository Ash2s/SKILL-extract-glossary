#!/usr/bin/env node
// 从指定文件夹递归提取所有 PDF 的文本内容

import { PDFParse } from 'pdf-parse';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

function getVal(v) {
  if (!v) return '';
  if (typeof v === 'object' && v.richText) return v.richText.map(x => x.text).join('');
  return String(v);
}

async function extractText(filePath) {
  try {
    const buf = fs.readFileSync(filePath);
    const uint8 = new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
    const parser = new PDFParse(uint8);
    await parser.load();
    const result = await parser.getText();
    return result.text || '';
  } catch (e) {
    return `ERROR: ${e.message}`;
  }
}

async function walkDir(dir) {
  const results = [];
  const entries = fs.readdirSync(dir, { withFileTypes: true });
  for (const entry of entries) {
    const fullPath = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      results.push(...(await walkDir(fullPath)));
    } else if (entry.name.toLowerCase().endsWith('.pdf')) {
      results.push(fullPath);
    }
  }
  return results;
}

async function main() {
  const pdfDir = process.argv[2];
  const outputFile = process.argv[3] || path.join(__dirname, '..', '..', '..', 'AppData', 'Local', 'Temp', 'extracted_text.txt');

  if (!pdfDir) {
    console.error('用法: node extract-pdf-text.mjs <PDF文件夹路径> [输出文本文件路径]');
    process.exit(1);
  }

  if (!fs.existsSync(pdfDir)) {
    console.error(`错误: 文件夹不存在: ${pdfDir}`);
    process.exit(1);
  }

  const files = await walkDir(pdfDir);
  console.log(`找到 ${files.length} 个 PDF 文件`);

  const allTexts = [];
  for (const file of files) {
    const relativePath = path.relative(pdfDir, file);
    console.log(`读取: ${relativePath}`);
    const text = await extractText(file);
    allTexts.push(`=== ${relativePath} ===\n${text}`);
  }

  fs.writeFileSync(outputFile, allTexts.join('\n\n'), 'utf8');
  console.log(`\n完成! 输出: ${outputFile}`);
  console.log(`总字符数: ${allTexts.reduce((sum, t) => sum + t.length, 0)}`);
}

main().catch(console.error);
