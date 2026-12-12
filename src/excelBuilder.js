import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  cleanNumber,
  parseTolerance,
  buildMinMaxFormulas,
  isObservationPass,
  round4
} from './tolerance.js';
import {
  mergeBundleIntoTemplate,
  isDeviationParam,
  isSurfaceParam,
  isTrimParam
} from './templateParser.js';
import { patchOriginalTemplateWorkbook } from './templatePatcher.js';

const FONT_NAME = 'Arial';

const BORDER_THIN = {
  top: { style: 'thin', color: { argb: 'FF1F1F1F' } },
  left: { style: 'thin', color: { argb: 'FF1F1F1F' } },
  bottom: { style: 'thin', color: { argb: 'FF1F1F1F' } },
  right: { style: 'thin', color: { argb: 'FF1F1F1F' } }
};

const BORDER_MEDIUM_BOX = {
  top: { style: 'medium', color: { argb: 'FF1F1F1F' } },
  left: { style: 'thin', color: { argb: 'FF1F1F1F' } },
  bottom: { style: 'medium', color: { argb: 'FF1F1F1F' } },
  right: { style: 'thin', color: { argb: 'FF1F1F1F' } }
};

const FILL_COMPANY = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFD9E1F2' }
};

const FILL_TABLE_HEAD = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFE9EDF4' }
};

const FILL_SUMMARY = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFDF2E9' }
};

const FILL_FAIL = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFFC7CE' }
};

const FILL_PASS = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFC6EFCE' }
};

function colIndexToLetter(colIdx) {
  let temp = colIdx;
  let letter = '';
  while (temp > 0) {
    const mod = (temp - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    temp = Math.floor((temp - mod) / 26);
  }
  return letter;
}

function sanitizeSheetName(name, usedNames = new Set()) {
  let clean = String(name || 'Sheet1')
    .replace(/[\\/*?:[\]]/g, '-')
    .trim()
    .slice(0, 31);
  if (!clean) clean = 'Report';
  let candidate = clean;
  let counter = 2;
  while (usedNames.has(candidate.toUpperCase())) {
    const suffix = `-${ counter++ }`;
    candidate = `${ clean.slice(0, 31 - suffix.length) }${ suffix }`;
  }
  usedNames.add(candidate.toUpperCase());
  return candidate;
}

/**
 * Converts a Part Bundle (with or without a matched templateSheet) into normalized unified rows
 * ready to write into a Mungi Engineers Layout Inspection Report worksheet.
 */
export function buildReportRowsForBundle(bundle) {
  const obsColCount = Math.max(5, bundle.pieceCount);
  const templateSheet = bundle.matchedTemplate;

  if (templateSheet) {
    const merged = mergeBundleIntoTemplate(bundle, templateSheet);
    const unified = [];
    const mergeGroups = [];

    for (let i = 0; i < merged.length; i++) {
      const tr = merged[i];
      const pr = tr.matchedPdfRow;
      const effParam = tr.effectiveParameter || tr.parameter;
      const isSurfOrTrim = isDeviationParam(effParam);
      const rawSpec = tr.overrideSpec !== undefined ? tr.overrideSpec : tr.spec;
      const specVal = isSurfOrTrim
        ? rawSpec !== '' ? cleanNumber(rawSpec) ?? rawSpec : ''
        : cleanNumber(rawSpec) ?? rawSpec;

      const tolStr = tr.effectiveTol || tr.tol || (pr ? pr.toleranceDisplay : '');
      const tolParsed =
        tr.overrideTolParsed ||
        parseTolerance(
          tolStr,
          isSurfOrTrim,
          isSurfOrTrim ? rawSpec : cleanNumber(rawSpec),
          Boolean(pr?.isGdntZone)
        );

      const values = new Array(obsColCount).fill('');
      for (let k = 0; k < obsColCount; k++) {
        if (pr && k < pr.values.length && pr.values[k] !== null) {
          values[k] = round4(pr.values[k]);
        } else if (k < tr.existingObs.length && tr.existingObs[k] !== null && tr.existingObs[k] !== '') {
          const num = cleanNumber(tr.existingObs[k]);
          values[k] = num !== null ? round4(num) : String(tr.existingObs[k]).trim();
        }
      }

      const hasTextOkValues = values.some(
        (v) => typeof v === 'string' && /^(OK|N\.?OK|NOT\s*OK|PASS|FAIL)$/i.test(v.trim())
      );
      const isAttributeRow =
        hasTextOkValues ||
        !tolParsed.valid ||
        (!isSurfOrTrim && !tolParsed.isZoneZeroToMax && cleanNumber(specVal) === null);

      unified.push({
        srNo: i + 1,
        balloonNo: tr.balloonNo,
        parameter: tr.parameter || effParam,
        spec: specVal,
        tolDisplay: tolParsed.isZoneZeroToMax
          ? tolParsed.display
          : tolStr || (isSurfOrTrim && tolParsed.valid ? tolParsed.display : 'NA'),
        tolParsed,
        isDeviationRow: isSurfOrTrim,
        isAttributeRow,
        specialChar: tr.specialChar || 'NA',
        instrument: tr.instrument || (pr ? 'CMM' : ''),
        values
      });
    }

    // Detect consecutive merge groups for Balooning No (X->Y->Z, SURFACES block, TRIM block)
    let idx = 0;
    while (idx < unified.length) {
      const r = unified[idx];
      if (
        r.parameter.trim().toUpperCase() === 'X' &&
        unified[idx + 1]?.parameter.trim().toUpperCase() === 'Y' &&
        unified[idx + 2]?.parameter.trim().toUpperCase() === 'Z' &&
        !unified[idx + 1].balloonNo &&
        !unified[idx + 2].balloonNo
      ) {
        mergeGroups.push({ startOffset: idx, endOffset: idx + 2 });
        idx += 3;
        continue;
      }
      if (isSurfaceParam(r.parameter)) {
        let end = idx;
        while (end + 1 < unified.length && isSurfaceParam(unified[end + 1].parameter) && !unified[end + 1].balloonNo) {
          end++;
        }
        if (end > idx) mergeGroups.push({ startOffset: idx, endOffset: end });
        idx = end + 1;
        continue;
      }
      if (isTrimParam(r.parameter)) {
        let end = idx;
        while (end + 1 < unified.length && isTrimParam(unified[end + 1].parameter) && !unified[end + 1].balloonNo) {
          end++;
        }
        if (end > idx) mergeGroups.push({ startOffset: idx, endOffset: end });
        idx = end + 1;
        continue;
      }
      idx++;
    }

      const finalRows = applyRowCustomizations(unified, bundle);
      return {
        obsColCount,
        header: {
          company: templateSheet.header.company || 'Mungi Engineers Pvt. Ltd.\nB-12, Chakan.',
          title: templateSheet.header.title || 'Layout Inspection Report',
          model: templateSheet.header.model || 'U171',
          partNumber: bundle.partNumber || templateSheet.header.partNumber,
          partName: bundle.aiHeader?.partName || templateSheet.header.partName || bundle.partName,
          drawingNo: bundle.aiHeader?.drawingNo || templateSheet.header.drawingNo || '',
          inspDate: bundle.date || templateSheet.header.inspDate || '',
          revLevel: bundle.aiHeader?.changeLevel || templateSheet.header.revLevel || '',
          supplier: templateSheet.header.supplier || 'Mungi Engineers Pvt. Ltd.',
          revDate: bundle.aiHeader?.clDate || templateSheet.header.revDate || '',
          preparedBy: templateSheet.header.preparedBy || '',
          verifiedBy: templateSheet.header.verifiedBy || ''
        },
        rows: finalRows,
        mergeGroups: computeMergeGroups(finalRows)
      };
  }

  // Mode 1: From-Scratch generation directly from CMM PDFs
  const unified = [];
  const mergeGroups = [];
  let autoBalloonCounter = 1;

  let i = 0;
  const pdfRows = bundle.alignedRows;
  while (i < pdfRows.length) {
    const r = pdfRows[i];

    // Group 1: Feature [X, Y, Z] triplet
    if (
      r.category === 'FEATURE_XYZ' &&
      r.parameterLabel === 'X' &&
      pdfRows[i + 1]?.category === 'FEATURE_XYZ' &&
      pdfRows[i + 1]?.parameterLabel === 'Y' &&
      pdfRows[i + 2]?.category === 'FEATURE_XYZ' &&
      pdfRows[i + 2]?.parameterLabel === 'Z' &&
      pdfRows[i + 1]?.featureName === r.featureName
    ) {
      const bal = r.balloonHint || String(autoBalloonCounter++);
      const startOffset = unified.length;
      for (let k = 0; k < 3; k++) {
        const sub = pdfRows[i + k];
        const vals = new Array(obsColCount).fill('');
        for (let p = 0; p < sub.values.length; p++) {
          if (sub.values[p] !== null) vals[p] = round4(sub.values[p]);
        }
        unified.push({
          srNo: unified.length + 1,
          balloonNo: k === 0 ? `${ bal } (${ sub.featureName })` : '',
          parameter: sub.parameterLabel,
          spec: sub.nominal !== null ? round4(sub.nominal) : '',
          tolDisplay: sub.toleranceDisplay,
          tolParsed: sub.tolParsed,
          isDeviationRow: false,
          isAttributeRow: false,
          specialChar: 'NA',
          instrument: 'CMM',
          values: vals
        });
      }
      mergeGroups.push({ startOffset, endOffset: startOffset + 2 });
      i += 3;
      continue;
    }

    // Group 2: Contiguous SURFACES or TRIM block with same tolerance
    if (r.category === 'SURFACES' || r.category === 'TRIM') {
      const cat = r.category;
      const bal = r.balloonHint || String(autoBalloonCounter++);
      const startOffset = unified.length;
      let end = i;
      while (end < pdfRows.length && pdfRows[end].category === cat) {
        const sub = pdfRows[end];
        const vals = new Array(obsColCount).fill('');
        for (let p = 0; p < sub.values.length; p++) {
          if (sub.values[p] !== null) vals[p] = round4(sub.values[p]);
        }
        unified.push({
          srNo: unified.length + 1,
          balloonNo: end === i ? bal : '',
          parameter: cat,
          spec: '',
          tolDisplay: sub.toleranceDisplay,
          tolParsed: sub.tolParsed,
          isDeviationRow: true,
          isAttributeRow: false,
          specialChar: 'NA',
          instrument: 'CMM',
          values: vals
        });
        end++;
      }
      if (end - i > 1) {
        mergeGroups.push({ startOffset, endOffset: unified.length - 1 });
      }
      i = end;
      continue;
    }

    // Group 3: 2D Distance / Diameter / individual feature row
    const bal = r.balloonHint || String(autoBalloonCounter++);
    const vals = new Array(obsColCount).fill('');
    for (let p = 0; p < r.values.length; p++) {
      if (r.values[p] !== null) vals[p] = round4(r.values[p]);
    }
    const paramText =
      r.featureName && !/^\d+$/.test(r.featureName) && !/^distance\s+\d+$/i.test(r.featureName)
        ? `${ r.parameterLabel } (${ r.featureName })`
        : r.parameterLabel;

    unified.push({
      srNo: unified.length + 1,
      balloonNo: bal,
      parameter: paramText,
      spec: r.nominal !== null ? round4(r.nominal) : '',
      tolDisplay: r.toleranceDisplay,
      tolParsed: r.tolParsed,
      isDeviationRow: r.useDeviation,
      isAttributeRow: false,
      specialChar: 'NA',
      instrument: 'CMM',
      values: vals
    });
    i++;
  }

  const finalRows = applyRowCustomizations(unified, bundle);
  return {
    obsColCount,
    header: {
      company: 'Mungi Engineers Pvt. Ltd.\nB-12, Chakan.',
      title: 'Layout Inspection Report',
      model: 'U171',
      partNumber: bundle.partNumber,
      partName: bundle.aiHeader?.partName || bundle.partName,
      drawingNo: bundle.aiHeader?.drawingNo || '',
      inspDate: bundle.date,
      revLevel: bundle.aiHeader?.changeLevel || '',
      supplier: 'Mungi Engineers Pvt. Ltd.',
      revDate: bundle.aiHeader?.clDate || '',
      preparedBy: bundle.inspector || '',
      verifiedBy: ''
    },
    rows: finalRows,
    mergeGroups: computeMergeGroups(finalRows)
  };
}

function computeMergeGroups(rows) {
  const groups = [];
  let i = 0;
  while (i < rows.length) {
    const hasBal = rows[i].balloonNo !== '' && rows[i].balloonNo !== null && rows[i].balloonNo !== undefined;
    if (hasBal) {
      let end = i;
      while (
        end + 1 < rows.length &&
        (rows[end + 1].balloonNo === '' || rows[end + 1].balloonNo === null || rows[end + 1].balloonNo === undefined)
      ) {
        end++;
      }
      if (end > i) {
        groups.push({ startOffset: i, endOffset: end });
      }
      i = end + 1;
    } else {
      i++;
    }
  }
  return groups;
}

function applyRowCustomizations(rows, bundle) {
  const extraRows = Array.isArray(bundle?.aiExtraRows) ? bundle.aiExtraRows : [];
  const combined = [...rows, ...extraRows];
  const rowEdits = bundle?.rowEdits || {};
  const editedRows = combined.map((row, idx) => {
    const edit = rowEdits[idx];
    if (!edit) return { ...row, _origIdx: idx };
    const next = { ...row, _origIdx: idx };
    if (edit.balloonNo !== undefined) next.balloonNo = edit.balloonNo;
    if (edit.parameter !== undefined) next.parameter = edit.parameter;
    if (edit.spec !== undefined) next.spec = edit.spec;
    if (edit.tolerance !== undefined) {
      next.tolerance = edit.tolerance;
      next.tolDisplay = edit.tolerance;
      next.tolParsed = parseTolerance(edit.tolerance);
    }
    if (edit.specialChar !== undefined) next.specialChar = edit.specialChar;
    if (edit.instrument !== undefined) next.instrument = edit.instrument;
    if (Array.isArray(edit.values)) {
      next.values = edit.values;
    }
    return next;
  });

  const rowOrder = bundle?.rowOrder;
  if (!Array.isArray(rowOrder) || rowOrder.length === 0) {
    return editedRows;
  }
  return rowOrder
    .filter((origIdx) => origIdx >= 0 && origIdx < editedRows.length)
    .map((origIdx, newIdx) => ({
      ...editedRows[origIdx],
      srNo: newIdx + 1
    }));
}

/**
 * Populates an ExcelJS worksheet with the complete Mungi Engineers Layout Inspection Report,
 * live formulas (Max, Min, Remark, CTQ PIST %, Average CTQ PIST %, PIST %, Average PIST %),
 * merged cells, borders, and conditional formatting!
 * Returns layout coordinates (summary cell refs) so a Master Universal Summary sheet can link directly to them!
 */
export function writeBundleWorksheet(workbook, sheetName, bundle) {
  const ws = workbook.addWorksheet(sheetName, {
    views: [{ state: 'frozen', xSplit: 3, ySplit: 7 }]
  });

  const report = buildReportRowsForBundle(bundle);
  const { obsColCount, header, rows, mergeGroups } = report;

  // Column indices (1-based):
  // A=1(Sr), B=2(Balloon), C=3(Param), D=4(Spec), E=5(Tol), F=6(SpecialChar), G=7(Inst)
  // H=8 .. (7+obsColCount) = Observations 1..N
  // remarkCol = 8 + obsColCount (M=13 when N=5)
  // maxCol    = 9 + obsColCount (N=14 when N=5)
  // minCol    = 10 + obsColCount (O=15 when N=5)
  const firstObsColIdx = 8;
  const lastObsColIdx = 7 + obsColCount;
  const remarkColIdx = 8 + obsColCount;
  const maxColIdx = 9 + obsColCount;
  const minColIdx = 10 + obsColCount;

  const firstObsL = colIndexToLetter(firstObsColIdx); // H
  const lastObsL = colIndexToLetter(lastObsColIdx);   // L
  const remarkL = colIndexToLetter(remarkColIdx);     // M
  const maxL = colIndexToLetter(maxColIdx);           // N
  const minL = colIndexToLetter(minColIdx);           // O

  // Set column widths
  const columns = [
    { width: 8 },  // A: Sr. No.
    { width: 14 }, // B: Balooning No
    { width: 28 }, // C: Parameters
    { width: 15 }, // D: Specifications
    { width: 14 }, // E: Tolerances
    { width: 18 }, // F: Special Characteristics
    { width: 16 }  // G: Instruments/ Gauges
  ];
  for (let k = 0; k < obsColCount; k++) columns.push({ width: 12 });
  columns.push({ width: 12 }); // Remark
  columns.push({ width: 12 }); // Max
  columns.push({ width: 12 }); // Min
  ws.columns = columns;

  // --- ROWS 1..5: Mungi Engineers Title & Metadata Block ---
  ws.mergeCells(`A1:${ minL }1`);
  const titleCell = ws.getCell('A1');
  titleCell.value = header.company;
  titleCell.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: 'FF111111' } };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  titleCell.fill = FILL_COMPANY;
  ws.getRow(1).height = 34;

  // Row 2
  ws.mergeCells('A2:B2');
  ws.getCell('A2').value = 'Title:-';
  ws.mergeCells('C2:F2');
  ws.getCell('C2').value = header.title;
  ws.mergeCells(`G2:${ remarkL }2`);
  ws.getCell('G2').value = `Model:- ${ header.model }`;
  ws.mergeCells(`${ maxL }2:${ minL }2`);
  ws.getCell(`${ maxL }2`).value = 'Drawing';

  // Row 3
  ws.mergeCells('A3:B3');
  ws.getCell('A3').value = 'Part No:-';
  ws.mergeCells('C3:G3');
  ws.getCell('C3').value = header.partNumber;
  ws.getCell('H3').value = 'Drw. No.';
  ws.mergeCells('I3:J3');
  ws.getCell('I3').value = header.drawingNo;
  ws.mergeCells(`K3:${ remarkL }3`);
  ws.getCell('K3').value = `Insp. Date:- ${ header.inspDate }`;
  ws.mergeCells(`${ maxL }3:${ minL }5`);

  // Row 4
  ws.mergeCells('A4:B4');
  ws.getCell('A4').value = 'Part Name:-';
  ws.mergeCells('C4:J4');
  ws.getCell('C4').value = header.partName;
  ws.mergeCells(`K4:${ remarkL }4`);
  ws.getCell('K4').value = `Change Level:- ${ header.revLevel }`;

  // Row 5
  ws.mergeCells('A5:B5');
  ws.getCell('A5').value = 'Supplier Name:-';
  ws.mergeCells('C5:J5');
  ws.getCell('C5').value = header.supplier;
  ws.mergeCells(`K5:${ remarkL }5`);
  ws.getCell('K5').value = `C.L. Date:- ${ header.revDate }`;

  for (let r = 2; r <= 5; r++) {
    ws.getRow(r).height = 20;
    for (let c = 1; c <= minColIdx; c++) {
      const cell = ws.getCell(r, c);
      cell.border = BORDER_THIN;
      cell.font = {
        name: FONT_NAME,
        size: 10,
        bold: c === 1 || c === 3 || c === 7 || c === 8 || c === 11 || c >= maxColIdx
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: c >= maxColIdx ? 'center' : 'left',
        wrapText: true
      };
    }
  }
  for (let c = 1; c <= minColIdx; c++) {
    ws.getCell(1, c).border = BORDER_THIN;
  }

  // Embed uploaded diagram image into the top-right Drawing box (maxColIdx..minColIdx, rows 3..5)
  if (bundle?.diagramImageBytes && ws.workbook) {
    try {
      const imgId = ws.workbook.addImage({
        buffer: bundle.diagramImageBytes,
        extension: bundle.diagramImageExt || 'png'
      });
      ws.addImage(imgId, {
        tl: { col: maxColIdx - 1 + 0.08, row: 2.08 },
        br: { col: minColIdx - 0.08, row: 4.92 }
      });
    } catch {
      // Non-fatal if image buffer cannot be embedded
    }
  }

  // --- ROWS 6..7: Table Column Headers ---
  const fixedHeaders = [
    [1, 'Sr. No.'],
    [2, 'Balooning No'],
    [3, 'Parameters'],
    [4, 'Specifications'],
    [5, 'Tolerances'],
    [6, 'Special Characteristics'],
    [7, 'Instruments/ Gauges']
  ];
  for (const [colIdx, label] of fixedHeaders) {
    const L = colIndexToLetter(colIdx);
    ws.mergeCells(`${ L }6:${ L }7`);
    ws.getCell(`${ L }6`).value = label;
  }

  ws.mergeCells(`${ firstObsL }6:${ lastObsL }6`);
  ws.getCell(`${ firstObsL }6`).value = 'Observations';
  for (let k = 0; k < obsColCount; k++) {
    ws.getCell(7, firstObsColIdx + k).value = k + 1;
  }

  ws.mergeCells(`${ remarkL }6:${ remarkL }7`);
  ws.getCell(`${ remarkL }6`).value = 'Remark';
  ws.mergeCells(`${ maxL }6:${ maxL }7`);
  ws.getCell(`${ maxL }6`).value = 'Max';
  ws.mergeCells(`${ minL }6:${ minL }7`);
  ws.getCell(`${ minL }6`).value = 'Min';

  ws.getRow(6).height = 22;
  ws.getRow(7).height = 20;
  for (let r = 6; r <= 7; r++) {
    for (let c = 1; c <= minColIdx; c++) {
      const cell = ws.getCell(r, c);
      cell.fill = FILL_TABLE_HEAD;
      cell.border = BORDER_MEDIUM_BOX;
      cell.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF111111' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  }

  // --- ROWS 8..(7 + rows.length): Inspection Rows & Live Formulas ---
  const dataStartRow = 8;
  const pieceTotalCounts = new Array(obsColCount).fill(0);
  const piecePassCounts = new Array(obsColCount).fill(0);
  const pieceCtqTotals = new Array(obsColCount).fill(0);
  const pieceCtqPasses = new Array(obsColCount).fill(0);
  const rowFormulaMeta = [];

  for (let idx = 0; idx < rows.length; idx++) {
    const rData = rows[idx];
    const rNum = dataStartRow + idx;
    const xlRow = ws.getRow(rNum);
    xlRow.height = 19;

    ws.getCell(rNum, 1).value = rData.srNo;
    ws.getCell(rNum, 2).value = cleanNumber(rData.balloonNo) ?? rData.balloonNo;
    ws.getCell(rNum, 3).value = rData.parameter;
    ws.getCell(rNum, 4).value = rData.spec;
    ws.getCell(rNum, 5).value = rData.tolDisplay;
    ws.getCell(rNum, 6).value = rData.specialChar;
    ws.getCell(rNum, 7).value = rData.instrument;

    const isCtq =
      Boolean(rData.specialChar) &&
      !/^(NA|N\/A|-+)$/i.test(String(rData.specialChar).trim());

    // Build Max & Min formulas / values
    const specNum = cleanNumber(rData.spec);
    const { maxFormula, minFormula, maxValue, minValue } = buildMinMaxFormulas(
      rNum,
      specNum,
      rData.tolParsed,
      rData.isDeviationRow
    );

    const hasNumericLimits = maxValue !== null && minValue !== null && !rData.isAttributeRow;

    if (hasNumericLimits) {
      ws.getCell(rNum, maxColIdx).value = maxFormula
        ? { formula: maxFormula, result: maxValue }
        : maxValue;
      ws.getCell(rNum, minColIdx).value = minFormula
        ? { formula: minFormula, result: minValue }
        : minValue;
    } else {
      ws.getCell(rNum, maxColIdx).value = 'OK';
      ws.getCell(rNum, minColIdx).value = 'OK';
    }

    // Write observations & compute cached pass/fail results
    let allRowPass = true;
    let anyPopulated = false;
    const obsClauses = [];

    for (let k = 0; k < obsColCount; k++) {
      const colIdx = firstObsColIdx + k;
      const colL = colIndexToLetter(colIdx);
      const val = rData.values[k];
      const cell = ws.getCell(rNum, colIdx);

      if (val !== '' && val !== null && val !== undefined) {
        anyPopulated = true;
        cell.value = val;
        const ok = hasNumericLimits
          ? isObservationPass(val, minValue, maxValue)
          : String(val).trim().toUpperCase() !== 'NOT OK';

        pieceTotalCounts[k]++;
        if (ok) piecePassCounts[k]++;
        else allRowPass = false;

        if (isCtq) {
          pieceCtqTotals[k]++;
          if (ok) pieceCtqPasses[k]++;
        }

        if (hasNumericLimits && ok) {
          cell.fill = FILL_PASS;
          cell.font = { name: FONT_NAME, size: 10, color: { argb: 'FF000000' } };
        }
      }

      if (hasNumericLimits) {
        obsClauses.push(
          `OR(${ colL }${ rNum }="",AND(${ colL }${ rNum }>=${ minL }${ rNum },${ colL }${ rNum }<=${ maxL }${ rNum }))`
        );
      }
    }

    rowFormulaMeta.push({ rNum, hasNumericLimits, isCtq });

    // Remark Formula (Col M): 100% standard Excel IF/AND/OR/COUNTIF (zero CSE required!)
    const remarkResult = !anyPopulated ? '' : allRowPass ? 'OK' : 'NOT OK';
    const remarkFormula = hasNumericLimits
      ? `IF(COUNT(${ firstObsL }${ rNum }:${ lastObsL }${ rNum })=0,"",IF(AND(${ obsClauses.join(',') }),"OK","NOT OK"))`
      : `IF(COUNTA(${ firstObsL }${ rNum }:${ lastObsL }${ rNum })=0,"",IF(COUNTIF(${ firstObsL }${ rNum }:${ lastObsL }${ rNum },"NOT OK")>0,"NOT OK","OK"))`;

    const remarkCell = ws.getCell(rNum, remarkColIdx);
    remarkCell.value = { formula: remarkFormula, result: remarkResult };

    // Format every cell in row
    for (let c = 1; c <= minColIdx; c++) {
      const cell = ws.getCell(rNum, c);
      cell.border = BORDER_THIN;
      if (!cell.font) {
        cell.font = { name: FONT_NAME, size: 10 };
      }
      cell.alignment = {
        vertical: 'middle',
        horizontal: c === 3 ? 'left' : 'center'
      };
      if (c === 4 || (c >= firstObsColIdx && c <= lastObsColIdx) || c >= maxColIdx) {
        if (typeof cell.value === 'number' || (cell.value && typeof cell.value === 'object' && typeof cell.value.result === 'number')) {
          cell.numFmt = '0.000';
        }
      }
    }
  }

  const dataEndRow = Math.max(dataStartRow, dataStartRow + rows.length - 1);

  // Merge grouped Balooning No cells (X/Y/Z triplets, SURFACES block, TRIM block)
  for (const mg of mergeGroups) {
    const r1 = dataStartRow + mg.startOffset;
    const r2 = dataStartRow + mg.endOffset;
    if (r2 > r1) {
      ws.mergeCells(`B${ r1 }:B${ r2 }`);
      ws.getCell(`B${ r1 }`).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  }

  // --- SUMMARY BLOCK AT BOTTOM: CTQ PIST %, Average CTQ PIST %, PIST %, Average PIST % ---
  const ctqRow = dataEndRow + 2;
  const avgCtqRow = dataEndRow + 3;
  const pistRow = dataEndRow + 4;
  const avgPistRow = dataEndRow + 5;
  const noteRow = dataEndRow + 6;
  const signRow = dataEndRow + 7;

  ws.mergeCells(`F${ ctqRow }:G${ ctqRow }`);
  ws.getCell(`F${ ctqRow }`).value = 'CTQ PIST %';

  ws.mergeCells(`F${ avgCtqRow }:G${ avgCtqRow }`);
  ws.getCell(`F${ avgCtqRow }`).value = 'Average CTQ PIST %';

  ws.mergeCells(`F${ pistRow }:G${ pistRow }`);
  ws.getCell(`F${ pistRow }`).value = 'PIST %';

  ws.mergeCells(`F${ avgPistRow }:G${ avgPistRow }`);
  ws.getCell(`F${ avgPistRow }`).value = 'Average PIST %';

  const ctqResults = [];
  const pistResults = [];

  for (let k = 0; k < obsColCount; k++) {
    const colIdx = firstObsColIdx + k;
    const colL = colIndexToLetter(colIdx);
    const obsRange = `${ colL }${ dataStartRow }:${ colL }${ dataEndRow }`;

    // Build 100% universal scalar IF terms (works in Excel, Apple Numbers, Google Sheets, LibreOffice with zero array errors!)
    const allPassTerms = [];
    const ctqPassTerms = [];
    const ctqValidTerms = [];

    for (const m of rowFormulaMeta) {
      const ref = `${ colL }${ m.rNum }`;
      const passTerm = m.hasNumericLimits
        ? `IF(AND(ISNUMBER(${ ref }),${ ref }>=${ minL }${ m.rNum },${ ref }<=${ maxL }${ m.rNum }),1,0)`
        : `IF(AND(${ ref }<>"",UPPER(${ ref })<>"NOT OK"),1,0)`;
      allPassTerms.push(passTerm);
      if (m.isCtq) {
        ctqPassTerms.push(passTerm);
        ctqValidTerms.push(`IF(${ ref }<>"",1,0)`);
      }
    }

    const pistPctVal =
      pieceTotalCounts[k] > 0
        ? round4((piecePassCounts[k] / pieceTotalCounts[k]) * 100)
        : 100;
    pistResults.push(pistPctVal);

    const pistFormula =
      allPassTerms.length > 0
        ? `IF(COUNTA(${ obsRange })=0,0,(${ allPassTerms.join('+') })/COUNTA(${ obsRange })*100)`
        : '100';
    const pistCell = ws.getCell(pistRow, colIdx);
    pistCell.value = { formula: pistFormula, result: pistPctVal };
    pistCell.numFmt = '0.00';

    const hasAnyCtq = pieceCtqTotals[k] > 0;
    const ctqPctVal = hasAnyCtq
      ? round4((pieceCtqPasses[k] / pieceCtqTotals[k]) * 100)
      : 100;
    if (hasAnyCtq) ctqResults.push(ctqPctVal);

    const ctqFormula =
      ctqPassTerms.length > 0
        ? `IF((${ ctqValidTerms.join('+') })=0,100,(${ ctqPassTerms.join('+') })/(${ ctqValidTerms.join('+') })*100)`
        : '100';
    const ctqCell = ws.getCell(ctqRow, colIdx);
    ctqCell.value = { formula: ctqFormula, result: ctqPctVal };
    ctqCell.numFmt = '0.00';
  }

  const avgCtqVal =
    ctqResults.length > 0
      ? round4(ctqResults.reduce((s, v) => s + v, 0) / ctqResults.length)
      : 100;
  ws.mergeCells(`${ firstObsL }${ avgCtqRow }:${ lastObsL }${ avgCtqRow }`);
  const avgCtqCell = ws.getCell(`${ firstObsL }${ avgCtqRow }`);
  avgCtqCell.value = {
    formula: `AVERAGE(${ firstObsL }${ ctqRow }:${ lastObsL }${ ctqRow })`,
    result: avgCtqVal
  };
  avgCtqCell.numFmt = '0.00';

  const avgPistVal =
    pistResults.length > 0
      ? round4(pistResults.reduce((s, v) => s + v, 0) / pistResults.length)
      : 100;
  ws.mergeCells(`${ firstObsL }${ avgPistRow }:${ lastObsL }${ avgPistRow }`);
  const avgPistCell = ws.getCell(`${ firstObsL }${ avgPistRow }`);
  avgPistCell.value = {
    formula: `AVERAGE(${ firstObsL }${ pistRow }:${ lastObsL }${ pistRow })`,
    result: avgPistVal
  };
  avgPistCell.numFmt = '0.00';

  for (const r of [ctqRow, avgCtqRow, pistRow, avgPistRow]) {
    ws.getRow(r).height = 21;
    for (let c = 6; c <= lastObsColIdx; c++) {
      const cell = ws.getCell(r, c);
      if ((r === avgCtqRow || r === avgPistRow) && c >= firstObsColIdx) {
        cell.fill = FILL_PASS;
      }
      cell.border = BORDER_THIN;
      cell.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF111111' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    }
  }

  // Footer Notes & Signatures
  ws.mergeCells(`B${ noteRow }:${ remarkL }${ noteRow }`);
  ws.getCell(`B${ noteRow }`).value = 'All Dimensions Are In MM unless Specified.';
  ws.getCell(`B${ noteRow }`).font = { name: FONT_NAME, size: 9, italic: true };

  ws.mergeCells(`B${ signRow }:F${ signRow }`);
  ws.getCell(`B${ signRow }`).value = `Prepared By :- ${ header.preparedBy }`;
  ws.getCell(`B${ signRow }`).font = { name: FONT_NAME, size: 10, bold: true };

  ws.mergeCells(`G${ signRow }:${ remarkL }${ signRow }`);
  ws.getCell(`G${ signRow }`).value = `Verified By :- ${ header.verifiedBy }`;
  ws.getCell(`G${ signRow }`).font = { name: FONT_NAME, size: 10, bold: true };

  return {
    sheetName,
    partNumber: header.partNumber,
    partName: header.partName,
    inspDate: header.inspDate,
    pieceCount: bundle.pieceCount,
    totalRows: rows.length,
    dataStartRow,
    dataEndRow,
    remarkColL: remarkL,
    firstObsL,
    lastObsL,
    ctqRow,
    avgCtqRow,
    pistRow,
    avgPistRow,
    pistResults,
    avgPistVal,
    avgCtqVal
  };
}

/**
 * Generates a single-bundle .xlsx buffer (`Uint8Array`).
 * When an existing Mungi .xlsx template is matched (<= 5 pieces, standard H..L layout),
 * patches the original OpenXML workbook in-place so 100% of embedded CAD drawings,
 * balloon diagrams, OLE objects, and Mungi logos are preserved!
 */
export async function generateSingleBundleExcel(bundle) {
  if (bundle.matchedTemplate && bundle.pieceCount <= 5) {
    const patched = await patchOriginalTemplateWorkbook(bundle);
    if (patched) return patched;
  }
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Mungi CMM Automation';
  wb.created = new Date();
  const usedNames = new Set();
  const sheetName = sanitizeSheetName(bundle.partNumber, usedNames);
  writeBundleWorksheet(wb, sheetName, bundle);
  const buf = await wb.xlsx.writeBuffer();
  return new Uint8Array(buf);
}

/**
 * Generates an All-in-One Universal Excel workbook (`Uint8Array`) containing:
 *  - Tab 1: "PIST Summary" (Master overview table with live cross-sheet Excel formulas!)
 *  - Tabs 2..N: Complete Layout Inspection Report worksheet for each Part Bundle!
 */
export async function generateUniversalExcel(bundles) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Mungi CMM Automation';
  wb.created = new Date();

  const usedNames = new Set();
  const summaryName = sanitizeSheetName('PIST Summary', usedNames);
  const summaryWs = wb.addWorksheet(summaryName, {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 4 }]
  });

  const sheetMetaList = [];
  for (const bundle of bundles) {
    const sName = sanitizeSheetName(bundle.partNumber, usedNames);
    const meta = writeBundleWorksheet(wb, sName, bundle);
    sheetMetaList.push(meta);
  }

  // Build Master Summary Sheet (Tab 1)
  summaryWs.columns = [
    { width: 8 },  // A: Sr. No.
    { width: 20 }, // B: Part Number
    { width: 32 }, // C: Part Name
    { width: 15 }, // D: Insp. Date
    { width: 10 }, // E: Pieces
    { width: 14 }, // F: Total Params
    { width: 13 }, // G: OK Params
    { width: 13 }, // H: NOT OK
    { width: 12 }, // I: Piece 1 %
    { width: 12 }, // J: Piece 2 %
    { width: 12 }, // K: Piece 3 %
    { width: 12 }, // L: Piece 4 %
    { width: 12 }, // M: Piece 5 %
    { width: 16 }, // N: Avg PIST %
    { width: 16 }  // O: Avg CTQ PIST %
  ];

  summaryWs.mergeCells('A1:O1');
  const h1 = summaryWs.getCell('A1');
  h1.value = 'Mungi Engineers Pvt. Ltd. (B-12, Chakan) — Universal U171 Layout & PIST Summary';
  h1.font = { name: FONT_NAME, size: 13, bold: true };
  h1.fill = FILL_COMPANY;
  h1.alignment = { horizontal: 'center', vertical: 'middle' };
  summaryWs.getRow(1).height = 30;

  summaryWs.mergeCells('A2:O2');
  const h2 = summaryWs.getCell('A2');
  h2.value = `Total Part Bundles: ${ sheetMetaList.length } | Live Cross-Sheet Formulas Linked to Part Tabs`;
  h2.font = { name: FONT_NAME, size: 10, italic: true };
  h2.alignment = { horizontal: 'center', vertical: 'middle' };
  summaryWs.getRow(2).height = 20;

  const headers = [
    'Sr. No.',
    'Part Number',
    'Part Name',
    'Insp. Date',
    'Pieces',
    'Total Params',
    'OK Params',
    'NOT OK',
    'Obs 1 %',
    'Obs 2 %',
    'Obs 3 %',
    'Obs 4 %',
    'Obs 5 %',
    'Average PIST %',
    'Average CTQ %'
  ];

  const headRow = summaryWs.getRow(4);
  headRow.height = 24;
  headers.forEach((txt, idx) => {
    const cell = summaryWs.getCell(4, idx + 1);
    cell.value = txt;
    cell.fill = FILL_TABLE_HEAD;
    cell.border = BORDER_MEDIUM_BOX;
    cell.font = { name: FONT_NAME, size: 10, bold: true };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  sheetMetaList.forEach((meta, idx) => {
    const r = 5 + idx;
    const row = summaryWs.getRow(r);
    row.height = 21;
    const esc = `'${ meta.sheetName.replace(/'/g, "''") }'`;
    const remRange = `${ esc }!${ meta.remarkColL }${ meta.dataStartRow }:${ meta.remarkColL }${ meta.dataEndRow }`;

    summaryWs.getCell(r, 1).value = idx + 1;
    summaryWs.getCell(r, 2).value = {
      text: meta.partNumber,
      hyperlink: `#${ esc }!A1`
    };
    summaryWs.getCell(r, 3).value = meta.partName;
    summaryWs.getCell(r, 4).value = meta.inspDate;
    summaryWs.getCell(r, 5).value = meta.pieceCount;
    summaryWs.getCell(r, 6).value = meta.totalRows;

    summaryWs.getCell(r, 7).value = {
      formula: `COUNTIF(${ remRange },"OK")`,
      result: undefined
    };
    summaryWs.getCell(r, 8).value = {
      formula: `COUNTIF(${ remRange },"NOT OK")`,
      result: undefined
    };

    for (let k = 0; k < 5; k++) {
      const obsColL = colIndexToLetter(8 + k);
      const cell = summaryWs.getCell(r, 9 + k);
      if (k < meta.pistResults.length) {
        cell.value = {
          formula: `${ esc }!${ obsColL }${ meta.pistRow }`,
          result: meta.pistResults[k]
        };
        cell.numFmt = '0.00';
      } else {
        cell.value = '-';
      }
    }

    const avgCell = summaryWs.getCell(r, 14);
    avgCell.value = {
      formula: `${ esc }!${ meta.firstObsL }${ meta.avgPistRow }`,
      result: meta.avgPistVal
    };
    avgCell.numFmt = '0.00';
    avgCell.fill = FILL_SUMMARY;

    const ctqCell = summaryWs.getCell(r, 15);
    ctqCell.value = {
      formula: `${ esc }!${ meta.firstObsL }${ meta.avgCtqRow }`,
      result: meta.avgCtqVal
    };
    ctqCell.numFmt = '0.00';
    ctqCell.fill = FILL_SUMMARY;

    for (let c = 1; c <= 15; c++) {
      const cell = summaryWs.getCell(r, c);
      cell.border = BORDER_THIN;
      cell.font = {
        name: FONT_NAME,
        size: 10,
        bold: c === 2 || c >= 14,
        color: c === 2 ? { argb: 'FF1B4F72' } : { argb: 'FF111111' }
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: c === 3 ? 'left' : 'center'
      };
    }
  });

  // Grand Average footer row on Summary sheet
  if (sheetMetaList.length > 0) {
    const totalRow = 5 + sheetMetaList.length;
    summaryWs.getRow(totalRow).height = 23;
    summaryWs.mergeCells(`A${ totalRow }:E${ totalRow }`);
    summaryWs.getCell(`A${ totalRow }`).value = 'Overall Fleet Summary';
    summaryWs.getCell(totalRow, 6).value = {
      formula: `SUM(F5:F${ totalRow - 1 })`,
      result: sheetMetaList.reduce((s, m) => s + m.totalRows, 0)
    };
    summaryWs.getCell(totalRow, 7).value = { formula: `SUM(G5:G${ totalRow - 1 })` };
    summaryWs.getCell(totalRow, 8).value = { formula: `SUM(H5:H${ totalRow - 1 })` };

    const fleetAvgPist = round4(
      sheetMetaList.reduce((s, m) => s + m.avgPistVal, 0) / sheetMetaList.length
    );
    const fleetAvgCtq = round4(
      sheetMetaList.reduce((s, m) => s + m.avgCtqVal, 0) / sheetMetaList.length
    );
    summaryWs.getCell(totalRow, 14).value = {
      formula: `AVERAGE(N5:N${ totalRow - 1 })`,
      result: fleetAvgPist
    };
    summaryWs.getCell(totalRow, 14).numFmt = '0.00';

    summaryWs.getCell(totalRow, 15).value = {
      formula: `AVERAGE(O5:O${ totalRow - 1 })`,
      result: fleetAvgCtq
    };
    summaryWs.getCell(totalRow, 15).numFmt = '0.00';

    for (let c = 1; c <= 15; c++) {
      const cell = summaryWs.getCell(totalRow, c);
      cell.fill = FILL_SUMMARY;
      cell.border = BORDER_MEDIUM_BOX;
      cell.font = { name: FONT_NAME, size: 10, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    }
  }

  const buf = await wb.xlsx.writeBuffer();
  return new Uint8Array(buf);
}

/**
 * Generates a single .zip buffer (`Uint8Array`) containing separate .xlsx files for each Part Bundle!
 */
export async function generateSeparateExcelsZip(bundles) {
  const zip = new JSZip();
  for (const bundle of bundles) {
    const xlsxBytes = await generateSingleBundleExcel(bundle);
    const fileName = `U171- Layout Report - ${ bundle.partNumber }.xlsx`;
    zip.file(fileName, xlsxBytes);
  }
  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
