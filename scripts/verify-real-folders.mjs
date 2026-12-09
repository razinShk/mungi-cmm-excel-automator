import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import { parseCmmPdf } from '../src/pdfParser.js';
import { groupPdfsIntoBundles } from '../src/bundler.js';
import { parseExcelTemplate, selectBestTemplateSheet } from '../src/templateParser.js';
import {
  generateSingleBundleExcel,
  generateUniversalExcel,
  generateSeparateExcelsZip
} from '../src/excelBuilder.js';

const testCases = [
  { dir: '../1, L003896306NCP, 08.10.26', tpl: 'U171- Layout Report -L003896306NCP.xlsx' },
  { dir: '../06. L003787830NCP-01.11.26', tpl: 'U171-L003787830NCP.xlsx' },
  { dir: '../26, L003789318NCP-08.11.26', tpl: 'L003789318NCP.xlsx' },
  { dir: '../25, L003823469NCP-10.10.26/dec', scramble: true },
  { dir: '../35. L003874223NCP-09.10.26', filter: '8.12.2026' },
  { dir: '../09. L003787891NCP-01.11.26/cmm report 05.12 ,26' },
  { dir: '../L003787850NCP-07-12-26' },
  { dir: '../20, L003787814NCP- 19.10.2026' },
  { dir: '../15, L003841861NCP-10.10.26', filter: '08.10.2026' },
  { dir: '../36. L004206130NCP-10.10.26', filter: 'L004206130NCP' }
];

const allDocs = [];
const allTemplates = [];

for (const tc of testCases) {
  let files = fs.readdirSync(tc.dir).filter((f) => f.toLowerCase().endsWith('.pdf'));
  if (tc.filter) files = files.filter((f) => f.includes(tc.filter));
  if (tc.scramble && files.length === 5) {
    files = [files[1], files[2], files[3], files[4], files[0]];
  }
  for (const f of files) {
    const bytes = new Uint8Array(fs.readFileSync(path.join(tc.dir, f)));
    allDocs.push(await parseCmmPdf(bytes, f, pdfjsLib));
  }
  if (tc.tpl) {
    const tPath = path.join(tc.dir, tc.tpl);
    if (fs.existsSync(tPath)) {
      const parsedTpl = await parseExcelTemplate(fs.readFileSync(tPath), tc.tpl);
      allTemplates.push(...parsedTpl.sheets);
    }
  }
}

const bundles = groupPdfsIntoBundles(allDocs);
if (bundles.length !== testCases.length) {
  throw new Error(`Expected ${ testCases.length } bundles, got ${ bundles.length }`);
}

let grandCells = 0;
for (const b of bundles) {
  if (b.alignedRows.length === 0) {
    throw new Error(`Bundle ${ b.partNumber } had 0 extracted rows!`);
  }
  const candidates = allTemplates.filter((s) => s.partKey === b.partKey);
  if (candidates.length) b.matchedTemplate = selectBestTemplateSheet(b, candidates);

  const singleBytes = await generateSingleBundleExcel(b);
  const parsedOut = await parseExcelTemplate(singleBytes, `${ b.partNumber }.xlsx`);
  const activeSheet = b.matchedTemplate
    ? parsedOut.sheets.find((s) => s.sheetName === b.matchedTemplate.sheetName) || parsedOut.sheets[0]
    : parsedOut.sheets[0];
  const minExpectedRows = b.matchedTemplate ? 10 : Math.max(1, b.alignedRows.length);
  if (!activeSheet || activeSheet.rows.length < minExpectedRows) {
    throw new Error(`Generated sheet for ${ b.partNumber } too short: ${ activeSheet?.rows?.length || 0 } rows (expected >= ${ minExpectedRows })`);
  }
  grandCells += b.alignedRows.length * b.pieceCount;
  console.log(
    `PASS: ${ b.partNumber.padEnd(15) } | PDFs: ${ b.pieceCount } | CMM Rows: ${ String(b.alignedRows.length).padStart(2) } | Sheet Rows: ${ String(activeSheet.rows.length).padStart(3) } | Size: ${ (singleBytes.length / 1024).toFixed(1).padStart(8) } KB | Mode: ${ b.matchedTemplate ? `Template(${ b.matchedTemplate.sheetName })` : 'From-Scratch' }`
  );
}

const univBytes = await generateUniversalExcel(bundles);
const zipBytes = await generateSeparateExcelsZip(bundles);
console.log(
  `\nALL 10 REAL BUNDLES VERIFIED (${ allDocs.length } PDFs, ${ grandCells } measurements)! Universal .xlsx: ${ univBytes.length } bytes | Separate .zip: ${ zipBytes.length } bytes`
);
