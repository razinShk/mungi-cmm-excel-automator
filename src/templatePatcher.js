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
  isDeviationParam
} from './templateParser.js';

function escapeXml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function decodeXml(str) {
  return String(str ?? '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)));
}

function colToNum(col) {
  let n = 0;
  for (let i = 0; i < col.length; i++) {
    n = n * 26 + (col.charCodeAt(i) - 64);
  }
  return n;
}

/**
 * Parses a single `<row ...>...</row>` XML block into a mutable map of cells by column letter,
 * preserving every untouched cell's exact raw XML, styles (`s="..."`), and formulas!
 */
function parseRowCells(rowOpenTag, rowInnerXml) {
  const cellsByCol = new Map();
  const cRe = /<((?:\w+:)?c)\b([^>/]*)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
  let m;
  while ((m = cRe.exec(rowInnerXml)) !== null) {
    const tagName = m[1];
    const attrStr = m[2];
    const inner = m[3] || '';
    const rMatch = attrStr.match(/\br="([A-Z]+)\d+"/);
    if (!rMatch) continue;
    const col = rMatch[1];
    const sMatch = attrStr.match(/\bs="(\d+)"/);
    const tMatch = attrStr.match(/\bt="([^"]*)"/);
    const vMatch = inner.match(/<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v>/);
    const fMatch = inner.match(/<(?:\w+:)?f\b[^>]*>([\s\S]*?)<\/(?:\w+:)?f>/);

    cellsByCol.set(col, {
      col,
      tagName,
      styleId: sMatch ? sMatch[1] : null,
      type: tMatch ? tMatch[1] : '',
      vRaw: vMatch ? vMatch[1] : null,
      fRaw: fMatch ? fMatch[1] : null,
      rawXml: m[0],
      dirty: false
    });
  }
  return { rowOpenTag, cellsByCol };
}

function serializeRow(rNum, rowOpenTag, cellsByCol) {
  const sortedCols = Array.from(cellsByCol.keys()).sort((a, b) => colToNum(a) - colToNum(b));
  let inner = '';
  for (const col of sortedCols) {
    const c = cellsByCol.get(col);
    if (!c) continue;
    if (!c.dirty && c.rawXml) {
      inner += c.rawXml;
      continue;
    }
    const tag = c.tagName || 'c';
    let attrs = ` r="${ col }${ rNum }"`;
    if (c.styleId !== null && c.styleId !== undefined && c.styleId !== '') {
      attrs += ` s="${ c.styleId }"`;
    }
    if (c.type) {
      attrs += ` t="${ c.type }"`;
    }
    if (c.fRaw === null && (c.vRaw === null || c.vRaw === undefined || c.vRaw === '')) {
      inner += `<${ tag }${ attrs }/>`;
    } else {
      let body = '';
      if (c.fRaw !== null && c.fRaw !== undefined) {
        body += `<f>${ escapeXml(c.fRaw) }</f>`;
      }
      if (c.vRaw !== null && c.vRaw !== undefined && c.vRaw !== '') {
        body += `<v>${ escapeXml(c.vRaw) }</v>`;
      }
      inner += `<${ tag }${ attrs }>${ body }</${ tag }>`;
    }
  }
  return `${ rowOpenTag }${ inner }</row>`;
}

/**
 * Patches the original Mungi Engineers .xlsx template in-place via JSZip OpenXML manipulation,
 * preserving 100% of embedded CAD drawings, balloon diagrams, OLE objects, logos, and formatting!
 */
export async function patchOriginalTemplateWorkbook(bundle) {
  const tpl = bundle.matchedTemplate;
  if (!tpl || !tpl.rawZipBytes || !tpl.isStandard5Col) {
    return null;
  }

  const zip = await JSZip.loadAsync(tpl.rawZipBytes);
  const sheetFile = zip.file(tpl.sheetXmlPath);
  if (!sheetFile) return null;

  let sheetXml = await sheetFile.async('string');
  let sstXml = (await zip.file('xl/sharedStrings.xml')?.async('string')) || '';

  // Parse sharedStrings list so we can read & append strings cleanly
  const sharedStrings = [];
  const sstIndexMap = new Map();
  if (sstXml) {
    const siRe = /<(?:\w+:)?si\b[^>]*>([\s\S]*?)<\/(?:\w+:)?si>/gi;
    let sm;
    while ((sm = siRe.exec(sstXml)) !== null) {
      const tRe = /<(?:\w+:)?t\b[^>]*>([\s\S]*?)<\/(?:\w+:)?t>/gi;
      let tm;
      let acc = '';
      while ((tm = tRe.exec(sm[1])) !== null) {
        acc += decodeXml(tm[1]);
      }
      if (!sstIndexMap.has(acc)) sstIndexMap.set(acc, sharedStrings.length);
      sharedStrings.push(acc);
    }
  } else {
    sstXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>';
  }

  const addedSiBlocks = [];
  const getOrAddSst = (str) => {
    const s = String(str);
    if (sstIndexMap.has(s)) return sstIndexMap.get(s);
    const idx = sharedStrings.length;
    sharedStrings.push(s);
    sstIndexMap.set(s, idx);
    const preserve = /^\s|\s$/.test(s) ? ' xml:space="preserve"' : '';
    addedSiBlocks.push(`<si><t${ preserve }>${ escapeXml(s) }</t></si>`);
    return idx;
  };

  const mergedRows = mergeBundleIntoTemplate(bundle, tpl);
  const mergedByRowNum = new Map();
  for (const mr of mergedRows) {
    mergedByRowNum.set(mr.templateRowNum, mr);
  }

  const sampleCols = ['H', 'I', 'J', 'K', 'L'];
  const passCounts = { H: 0, I: 0, J: 0, K: 0, L: 0 };
  const evalCounts = { H: 0, I: 0, J: 0, K: 0, L: 0 };

  const readCellVal = (cObj) => {
    if (!cObj || cObj.vRaw === null || cObj.vRaw === undefined || cObj.vRaw === '') return null;
    if (cObj.type === 's') {
      const s = sharedStrings[Number(cObj.vRaw)];
      return s !== undefined ? s.trim() : null;
    }
    const num = cleanNumber(decodeXml(cObj.vRaw));
    return num !== null ? num : decodeXml(cObj.vRaw).trim();
  };

  const setNum = (cellsByCol, col, numVal, formula = null, fallbackStyle = null) => {
    const existing = cellsByCol.get(col);
    const styleId = existing ? existing.styleId : fallbackStyle;
    cellsByCol.set(col, {
      col,
      tagName: existing?.tagName || 'c',
      styleId,
      type: '',
      fRaw: formula,
      vRaw: numVal === null || numVal === undefined || numVal === '' ? null : String(numVal),
      rawXml: null,
      dirty: true
    });
  };

  const setStr = (cellsByCol, col, strVal, fallbackStyle = null) => {
    const existing = cellsByCol.get(col);
    const styleId = existing ? existing.styleId : fallbackStyle;
    const sstIdx = getOrAddSst(strVal);
    cellsByCol.set(col, {
      col,
      tagName: existing?.tagName || 'c',
      styleId,
      type: 's',
      fRaw: null,
      vRaw: String(sstIdx),
      rawXml: null,
      dirty: true
    });
  };

  // First pass over inspection rows: update CMM cells, overrides, Remarks, and accumulate PIST counts
  const rowRegex = /(<(?:\w+:)?row\b[^>]*\br="(\d+)"[^>]*>)([\s\S]*?)<\/(?:\w+:)?row>/g;

  // Map parsed rows we need to touch
  const parsedXmlRows = new Map();
  let rm;
  while ((rm = rowRegex.exec(sheetXml)) !== null) {
    const rNum = Number(rm[2]);
    if (
      rNum === 3 ||
      mergedByRowNum.has(rNum) ||
      rNum === tpl.pistRowNum ||
      rNum === tpl.avgPistRowNum
    ) {
      parsedXmlRows.set(rNum, parseRowCells(rm[1], rm[3]));
    }
  }

  // 1. Update Insp. Date in Row 3 if bundle.date is available
  if (bundle.date && parsedXmlRows.has(3)) {
    const r3 = parsedXmlRows.get(3);
    const colD = (tpl.header.inspDateCellRef || 'K3').replace(/\d+/g, '') || 'K';
    if (r3.cellsByCol.has(colD)) {
      setStr(r3.cellsByCol, colD, `Insp. Date:- ${ bundle.date }`);
    }
  }

  // 2. Process all inspection rows
  for (const mr of mergedRows) {
    const rNum = mr.templateRowNum;
    const xmlRow = parsedXmlRows.get(rNum);
    if (!xmlRow) continue;
    const { cellsByCol } = xmlRow;
    const fallbackStyle =
      cellsByCol.get('H')?.styleId ||
      cellsByCol.get('I')?.styleId ||
      cellsByCol.get('D')?.styleId ||
      null;

    // Remove stray manual scratch notes in cols R..W if present in inspection rows
    for (const scratchCol of ['R', 'S', 'T', 'U', 'V', 'W']) {
      if (cellsByCol.has(scratchCol)) {
        cellsByCol.delete(scratchCol);
      }
    }

    const isDev = isDeviationParam(mr.effectiveParameter);

    // Apply Spec override if world-coordinate upgrade occurred (e.g. 3469 Bal 7, 11, 15)
    if (mr.overrideSpec !== undefined && mr.overrideSpec !== null) {
      setNum(cellsByCol, 'D', round4(mr.overrideSpec), null, fallbackStyle);
      const tParsed = mr.overrideTolParsed || parseTolerance(mr.effectiveTol, false, mr.overrideSpec);
      const { maxFormula, minFormula, maxValue, minValue } = buildMinMaxFormulas(
        rNum,
        mr.overrideSpec,
        tParsed,
        false
      );
      if (maxValue !== null && minValue !== null) {
        setNum(cellsByCol, 'N', maxValue, maxFormula, fallbackStyle);
        setNum(cellsByCol, 'O', minValue, minFormula, fallbackStyle);
      }
    } else if (mr.overrideTolParsed && mr.overrideTolParsed.valid) {
      // Fix broken Max/Min limits on GD&T True Position (0..0.5) or uncentered TRIM profile bands (±0.4 / ±0.5)
      const spNum = cleanNumber(mr.spec);
      const { maxFormula, minFormula, maxValue, minValue } = buildMinMaxFormulas(
        rNum,
        spNum,
        mr.overrideTolParsed,
        isDev
      );
      if (maxValue !== null && minValue !== null) {
        setNum(cellsByCol, 'N', maxValue, maxFormula, fallbackStyle);
        setNum(cellsByCol, 'O', minValue, minFormula, fallbackStyle);
      }
    }

    // Write CMM observations (or clear stale CMM observations if unmatched strict CMM)
    const instUpper = String(mr.instrument || '').trim().toUpperCase();
    const isStrictCmm = instUpper.includes('CMM') && !/^Dimension$/i.test(mr.effectiveParameter.trim());

    if (mr.matchedPdfRow) {
      for (let k = 0; k < Math.min(5, sampleCols.length); k++) {
        const col = sampleCols[k];
        const v = k < mr.matchedPdfRow.values.length ? mr.matchedPdfRow.values[k] : null;
        if (v !== null && v !== undefined && v !== '') {
          setNum(cellsByCol, col, round4(v), null, fallbackStyle);
        } else {
          setNum(cellsByCol, col, null, null, fallbackStyle);
        }
      }
    } else if (isStrictCmm) {
      for (const col of sampleCols) {
        setNum(cellsByCol, col, null, null, fallbackStyle);
      }
    }

    // Evaluate pass/fail across H..L
    const maxV = cleanNumber(readCellVal(cellsByCol.get('N')));
    const minV = cleanNumber(readCellVal(cellsByCol.get('O')));
    let rowAllOk = true;
    let rowAnyEval = false;

    for (const col of sampleCols) {
      const v = readCellVal(cellsByCol.get(col));
      if (v === null || v === '') {
        if (mr.matchedPdfRow || isStrictCmm) {
          evalCounts[col]++;
          rowAllOk = false;
        }
        continue;
      }
      rowAnyEval = true;
      evalCounts[col]++;
      let ok = false;
      if (typeof v === 'string') {
        ok = v.toUpperCase() === 'OK' || v.toUpperCase() === 'PASS';
      } else if (typeof v === 'number') {
        if (maxV !== null && minV !== null) {
          ok = isObservationPass(v, minV, maxV);
        } else {
          ok = true;
        }
      }
      if (ok) passCounts[col]++;
      else rowAllOk = false;
    }

    // Update Remark (Col M) on matched/strict CMM rows
    if (mr.matchedPdfRow || isStrictCmm) {
      const mStyle = cellsByCol.get('M')?.styleId || fallbackStyle;
      if (rowAnyEval) {
        setStr(cellsByCol, 'M', rowAllOk ? 'OK' : (tpl.nokLabel || 'NOT OK'), mStyle);
      } else {
        setNum(cellsByCol, 'M', null, null, mStyle);
      }
    }
  }

  // 3. Update PIST % and AVG PIST % rows
  if (tpl.pistRowNum && parsedXmlRows.has(tpl.pistRowNum)) {
    const pistRow = parsedXmlRows.get(tpl.pistRowNum);
    const pstStyle = pistRow.cellsByCol.get('H')?.styleId || null;
    const pctList = [];
    for (const col of sampleCols) {
      const denom = evalCounts[col] > 0 ? evalCounts[col] : mergedRows.length;
      const pct = denom > 0 ? round4((passCounts[col] / denom) * 100) : 100;
      pctList.push(pct);
      setNum(
        pistRow.cellsByCol,
        col,
        pct,
        `${ passCounts[col] }/${ denom }*100`,
        pstStyle
      );
    }

    if (tpl.avgPistRowNum && parsedXmlRows.has(tpl.avgPistRowNum)) {
      const avgRow = parsedXmlRows.get(tpl.avgPistRowNum);
      const avgStyle = avgRow.cellsByCol.get('H')?.styleId || pstStyle;
      const avgPct = round4(pctList.reduce((s, v) => s + v, 0) / pctList.length);
      setNum(
        avgRow.cellsByCol,
        'H',
        avgPct,
        `AVERAGE(H${ tpl.pistRowNum },I${ tpl.pistRowNum },J${ tpl.pistRowNum },K${ tpl.pistRowNum },L${ tpl.pistRowNum })`,
        avgStyle
      );
    }
  }

  // Replace modified rows back into sheetXml
  sheetXml = sheetXml.replace(rowRegex, (fullMatch, _openTag, rNumStr) => {
    const rNum = Number(rNumStr);
    const modified = parsedXmlRows.get(rNum);
    if (!modified) return fullMatch;
    return serializeRow(rNum, modified.rowOpenTag, modified.cellsByCol);
  });

  // Ensure tabSelected="1" on target sheetView
  if (/tabSelected="/.test(sheetXml)) {
    sheetXml = sheetXml.replace(/tabSelected="\d+"/, 'tabSelected="1"');
  } else {
    sheetXml = sheetXml.replace(/<sheetView\b/, '<sheetView tabSelected="1"');
  }
  zip.file(tpl.sheetXmlPath, sheetXml);

  // Deselect tabSelected on sibling sheets
  for (const zPath of Object.keys(zip.files)) {
    if (
      zPath.startsWith('xl/worksheets/sheet') &&
      zPath.endsWith('.xml') &&
      zPath !== tpl.sheetXmlPath
    ) {
      const otherXml = await zip.file(zPath).async('string');
      if (otherXml.includes('tabSelected="1"')) {
        zip.file(zPath, otherXml.replace(/tabSelected="1"/g, 'tabSelected="0"'));
      }
    }
  }

  // Update sharedStrings.xml if new strings were added
  if (addedSiBlocks.length > 0) {
    sstXml = sstXml
      .replace(/\bcount="\d+"/, `count="${ sharedStrings.length }"`)
      .replace(/\buniqueCount="\d+"/, `uniqueCount="${ sharedStrings.length }"`)
      .replace(/<\/(?:\w+:)?sst>\s*$/, `${ addedSiBlocks.join('') }</sst>`);
    zip.file('xl/sharedStrings.xml', sstXml);
  }

  // Update workbook.xml (set activeTab to target tabIndex & fullCalcOnLoad="1")
  let wbXml = await zip.file('xl/workbook.xml').async('string');
  if (/activeTab="\d+"/.test(wbXml)) {
    wbXml = wbXml.replace(/activeTab="\d+"/, `activeTab="${ tpl.tabIndex }"`);
  } else {
    wbXml = wbXml.replace(/<workbookView\b/, `<workbookView activeTab="${ tpl.tabIndex }"`);
  }
  if (!/fullCalcOnLoad=/.test(wbXml)) {
    if (/<calcPr\b/.test(wbXml)) {
      wbXml = wbXml.replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"');
    }
  }
  zip.file('xl/workbook.xml', wbXml);

  // Remove stale calcChain.xml so Excel recalculates formulas cleanly with zero repair warnings
  if (zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
  }
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (relsFile) {
    const relsTxt = (await relsFile.async('string')).replace(
      /<Relationship\b[^>]*Target="calcChain\.xml"[^>]*\/>/g,
      ''
    );
    zip.file('xl/_rels/workbook.xml.rels', relsTxt);
  }
  const ctFile = zip.file('[Content_Types].xml');
  if (ctFile) {
    const ctTxt = (await ctFile.async('string')).replace(
      /<Override\b[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/g,
      ''
    );
    zip.file('[Content_Types].xml', ctTxt);
  }

  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
