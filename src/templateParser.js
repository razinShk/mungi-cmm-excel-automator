import JSZip from 'jszip';
import { cleanNumber, parseTolerance } from './tolerance.js';
import { normalizePartKey } from './pdfParser.js';

/**
 * Lightweight, zero-dependency OOXML (.xlsx) template reader using JSZip.
 * Works identically in any Mobile/Desktop Browser AND Node.js, and never crashes
 * on legacy VML drawings, .emf images, or embedded OLE objects!
 */
export async function parseExcelTemplate(arrayBuffer, fileName) {
  const zip = await JSZip.loadAsync(arrayBuffer);

  const wbXml = await readZipText(zip, 'xl/workbook.xml');
  if (!wbXml) throw new Error(`Invalid .xlsx file: ${ fileName }`);

  const relsXml = (await readZipText(zip, 'xl/_rels/workbook.xml.rels')) || '';
  const sharedStringsXml = await readZipText(zip, 'xl/sharedStrings.xml');
  const sharedStrings = sharedStringsXml ? parseSharedStrings(sharedStringsXml) : [];

  // Map rId -> target worksheet path
  const relMap = new Map();
  const relTagRe = /<Relationship\b([^>]*)\/?>/gi;
  let rm;
  while ((rm = relTagRe.exec(relsXml)) !== null) {
    const attrs = parseXmlAttrs(rm[1]);
    if (attrs.Id && attrs.Target) {
      const target = attrs.Target.startsWith('/')
        ? attrs.Target.slice(1)
        : attrs.Target.startsWith('xl/')
          ? attrs.Target
          : `xl/${ attrs.Target.replace(/^\.\//, '') }`;
      relMap.set(attrs.Id, target);
    }
  }

  // Parse sheets from workbook.xml
  const sheets = [];
  const sheetTagRe = /<(?:\w+:)?sheet\b([^>]*)\/?>/gi;
  let sm;
  while ((sm = sheetTagRe.exec(wbXml)) !== null) {
    const attrs = parseXmlAttrs(sm[1]);
    const name = decodeXmlEntities(attrs.name || 'Sheet1');
    const rId = attrs['r:id'] || attrs.id || '';
    const path = relMap.get(rId) || `xl/worksheets/sheet${ sheets.length + 1 }.xml`;
    const sheetXml = await readZipText(zip, path);
    if (!sheetXml) continue;

    const parsedSheet = extractTemplateSheetData(sheetXml, sharedStrings, name, fileName);
    if (parsedSheet && parsedSheet.rows.length > 0) {
      sheets.push(parsedSheet);
    }
  }

  return {
    fileName,
    sheets
  };
}

async function readZipText(zip, path) {
  const entry = zip.file(path);
  if (!entry) return null;
  return await entry.async('string');
}

function parseXmlAttrs(attrStr) {
  const attrs = {};
  const re = /([\w:-]+)\s*=\s*"([^"]*)"/g;
  let m;
  while ((m = re.exec(attrStr)) !== null) {
    attrs[m[1]] = m[2];
  }
  return attrs;
}

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)));
}

function parseSharedStrings(xml) {
  const list = [];
  const siRe = /<(?:\w+:)?si\b[^>]*>([\s\S]*?)<\/(?:\w+:)?si>/gi;
  let m;
  while ((m = siRe.exec(xml)) !== null) {
    const inner = m[1];
    const tRe = /<(?:\w+:)?t\b[^>]*>([\s\S]*?)<\/(?:\w+:)?t>/gi;
    let tm;
    let acc = '';
    while ((tm = tRe.exec(inner)) !== null) {
      acc += decodeXmlEntities(tm[1]);
    }
    list.push(acc);
  }
  return list;
}

function colLettersToIndex(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return n; // 1-based (A=1, B=2, ...)
}

function extractTemplateSheetData(sheetXml, sharedStrings, sheetName, fileName) {
  const rowMap = new Map();
  const rowRe = /<(?:\w+:)?row\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?row>/gi;
  let rm;
  while ((rm = rowRe.exec(sheetXml)) !== null) {
    const rAttrs = parseXmlAttrs(rm[1]);
    const rNum = Number(rAttrs.r || 0);
    if (!rNum) continue;
    const cellsXml = rm[2];
    const cells = {};
    const cRe = /<(?:\w+:)?c\b([^>/]*)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/gi;
    let cm;
    while ((cm = cRe.exec(cellsXml)) !== null) {
      const cAttrs = parseXmlAttrs(cm[1]);
      const inner = cm[2] || '';
      const ref = cAttrs.r || '';
      const colMatch = ref.match(/^([A-Z]+)\d+$/);
      if (!colMatch) continue;
      const col = colMatch[1];
      const t = cAttrs.t || '';
      const vMatch = inner.match(/<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v>/i);
      const isMatch = inner.match(/<(?:\w+:)?is\b[^>]*>([\s\S]*?)<\/(?:\w+:)?is>/i);
      let val = '';
      if (t === 's' && vMatch) {
        val = sharedStrings[Number(vMatch[1])] ?? '';
      } else if (t === 'inlineStr' && isMatch) {
        const tMatch = isMatch[1].match(/<(?:\w+:)?t\b[^>]*>([\s\S]*?)<\/(?:\w+:)?t>/i);
        val = tMatch ? decodeXmlEntities(tMatch[1]) : '';
      } else if (vMatch) {
        val = decodeXmlEntities(vMatch[1]);
        if (t !== 'str' && t !== 'b') {
          const num = cleanNumber(val);
          if (num !== null) val = num;
        }
      }
      if (val !== '') {
        cells[col] = val;
      }
    }
    rowMap.set(rNum, cells);
  }

  // Extract header metadata from rows 1..6
  const header = {
    company: String(rowMap.get(1)?.B || 'Mungi Engineers Pvt. Ltd.\nB-12, Chakan.').trim(),
    title: String(rowMap.get(2)?.D || 'Layout Inspection Report').trim(),
    model: String(rowMap.get(2)?.G || 'Model:- U171').replace(/^Model\s*:-?\s*/i, '').trim() || 'U171',
    partNumber: String(rowMap.get(3)?.D || '').trim(),
    drawingNo: String(rowMap.get(3)?.I || rowMap.get(3)?.H || '').replace(/^Drw\.?\s*No\.?\s*:?-?\s*/i, '').trim(),
    inspDate: extractAfterColon(rowMap.get(3)?.K || rowMap.get(3)?.L || ''),
    partName: String(rowMap.get(4)?.D || '').trim(),
    revLevel: extractAfterColon(rowMap.get(4)?.K || rowMap.get(4)?.L || ''),
    supplier: String(rowMap.get(5)?.D || 'Mungi Engineers Pvt. Ltd.').trim(),
    revDate: extractAfterColon(rowMap.get(5)?.K || rowMap.get(5)?.L || ''),
    preparedBy: '',
    verifiedBy: ''
  };

  // Fallback partKey from sheetName or fileName if D3 was blank
  const partMatch =
    String(header.partNumber).match(/(?<![A-Z0-9])(L0\d{6,9}B?(?:NCP|NPC|NC)?)(?![A-Z0-9])/i) ||
    String(sheetName).match(/(?<![A-Z0-9])(L0\d{6,9}B?(?:NCP|NPC|NC)?)(?![A-Z0-9])/i) ||
    String(fileName).match(/(?<![A-Z0-9])(L0\d{6,9}B?(?:NCP|NPC|NC)?)(?![A-Z0-9])/i);

  const partKey = partMatch ? normalizePartKey(partMatch[1]) : normalizePartKey(header.partNumber || sheetName);

  // Locate data start row (usually row 8, right after Sr. No. header on row 6 and 1..5 on row 7)
  let dataStartRow = 8;
  for (let r = 5; r <= 12; r++) {
    const c = rowMap.get(r);
    if (!c) continue;
    if (/Sr\.?\s*No/i.test(String(c.A || '')) || /Parameters/i.test(String(c.C || ''))) {
      dataStartRow = r + 2;
      break;
    }
  }

  const rows = [];
  const sortedRowNums = Array.from(rowMap.keys()).sort((a, b) => a - b);

  for (const rNum of sortedRowNums) {
    if (rNum < dataStartRow) continue;
    const c = rowMap.get(rNum);
    if (!c) continue;

    // Check footer rows (PIST %, Prepared By, All Dimensions...)
    const joinedRow = Object.values(c).join(' ');
    if (/\b(?:CTQ\s*pist|PIST\s*%|Avarage|Average\s*PIST|All\s*Dimensions)\b/i.test(joinedRow)) {
      continue;
    }
    if (/Prepared\s*By/i.test(joinedRow)) {
      for (const v of Object.values(c)) {
        const s = String(v);
        if (/Prepared\s*By/i.test(s)) header.preparedBy = extractAfterColon(s);
        if (/Verified\s*By/i.test(s)) header.verifiedBy = extractAfterColon(s);
      }
      continue;
    }

    const srNo = c.A ?? '';
    const balloonNo = c.B ?? '';
    const parameter = String(c.C ?? '').trim();
    const spec = c.D ?? '';
    const tol = String(c.E ?? '').trim();
    const specialChar = String(c.F ?? 'NA').trim() || 'NA';
    const instrument = String(c.G ?? '').trim();
    const existingObs = [c.H ?? null, c.I ?? null, c.J ?? null, c.K ?? null, c.L ?? null];

    if (!parameter && srNo === '' && instrument === '') continue;

    rows.push({
      templateRowNum: rNum,
      srNo: cleanNumber(srNo) ?? rows.length + 1,
      balloonNo: balloonNo !== '' ? String(balloonNo).replace(/\.0$/, '') : '',
      parameter,
      spec,
      tol,
      specialChar,
      instrument,
      existingObs
    });
  }

  return {
    sheetName,
    partKey,
    header,
    rows
  };
}

function extractAfterColon(s) {
  const str = String(s || '').trim();
  const idx = str.indexOf(':');
  if (idx === -1) return str;
  return str.slice(idx + 1).replace(/^-+\s*/, '').trim();
}

/**
 * Deterministically injects a Part Bundle's CMM observations into a matched template sheet!
 * Preserves all manual rows (Material, Micrometer, Weight, DVC, Gauge, Visual) and balloon sequence.
 */
export function mergeBundleIntoTemplate(bundle, templateSheet) {
  const tRows = templateSheet.rows.map((r) => ({ ...r, existingObs: [...r.existingObs], matchedPdfRow: null }));
  const pdfRows = bundle.alignedRows;
  const usedPdfIdx = new Set();

  const isSurfaceParam = (p) => /^surf/i.test(String(p || '').trim());
  const isTrimParam = (p) => /^trim/i.test(String(p || '').trim());
  const isCmmEligible = (r) => {
    const inst = r.instrument.toUpperCase();
    if (inst === 'CMM' || inst === '') return true;
    // Catch cases like Row 27 of L003896306NCP where col G said "VC" on "Y Distance" 15 ±0.4 measured on CMM
    if ((inst === 'VC' || inst === 'DVC') && /\bDistance\b/i.test(r.parameter)) return true;
    return false;
  };

  // Pass 1: Match SURFACES rows sequentially 1-to-1
  const pdfSurfaces = pdfRows
    .map((r, idx) => ({ r, idx }))
    .filter(({ r }) => r.category === 'SURFACES');
  let surfCursor = 0;
  for (const tr of tRows) {
    if (isCmmEligible(tr) && isSurfaceParam(tr.parameter) && surfCursor < pdfSurfaces.length) {
      const hit = pdfSurfaces[surfCursor++];
      tr.matchedPdfRow = hit.r;
      usedPdfIdx.add(hit.idx);
    }
  }

  // Pass 2: Match TRIM rows sequentially 1-to-1
  const pdfTrims = pdfRows
    .map((r, idx) => ({ r, idx }))
    .filter(({ r }) => r.category === 'TRIM');
  let trimCursor = 0;
  for (const tr of tRows) {
    if (isCmmEligible(tr) && isTrimParam(tr.parameter) && trimCursor < pdfTrims.length) {
      const hit = pdfTrims[trimCursor++];
      tr.matchedPdfRow = hit.r;
      usedPdfIdx.add(hit.idx);
    }
  }

  // Pass 3: Match [X, Y, Z] feature triplets by Nominal (X, Y, Z) coordinates or Balloon number!
  const pdfTriplets = [];
  for (let i = 0; i < pdfRows.length; i++) {
    if (
      pdfRows[i].category === 'FEATURE_XYZ' &&
      pdfRows[i].parameterLabel === 'X' &&
      pdfRows[i + 1]?.parameterLabel === 'Y' &&
      pdfRows[i + 2]?.parameterLabel === 'Z'
    ) {
      pdfTriplets.push({ indices: [i, i + 1, i + 2], rows: [pdfRows[i], pdfRows[i + 1], pdfRows[i + 2]], used: false });
    }
  }

  for (let i = 0; i < tRows.length - 2; i++) {
    const rX = tRows[i];
    const rY = tRows[i + 1];
    const rZ = tRows[i + 2];
    if (
      rX.parameter.trim().toUpperCase() === 'X' &&
      rY.parameter.trim().toUpperCase() === 'Y' &&
      rZ.parameter.trim().toUpperCase() === 'Z' &&
      isCmmEligible(rX)
    ) {
      const sx = cleanNumber(rX.spec);
      const sy = cleanNumber(rY.spec);
      const sz = cleanNumber(rZ.spec);
      const tBal = String(rX.balloonNo || '').trim();

      let bestTrip = null;
      let bestScore = Infinity;

      for (const trip of pdfTriplets) {
        if (trip.used) continue;
        const [px, py, pz] = trip.rows;
        if (sx !== null && sy !== null && sz !== null && px.nominal !== null && py.nominal !== null && pz.nominal !== null) {
          const dist = Math.abs(sx - px.nominal) + Math.abs(sy - py.nominal) + Math.abs(sz - pz.nominal);
          const balBonus = tBal && px.balloonHint === tBal ? -0.5 : 0;
          if (dist < 1.5 && dist + balBonus < bestScore) {
            bestScore = dist + balBonus;
            bestTrip = trip;
          }
        } else if (tBal && px.balloonHint === tBal) {
          bestTrip = trip;
          break;
        }
      }

      if (bestTrip) {
        bestTrip.used = true;
        rX.matchedPdfRow = bestTrip.rows[0];
        rY.matchedPdfRow = bestTrip.rows[1];
        rZ.matchedPdfRow = bestTrip.rows[2];
        bestTrip.indices.forEach((idx) => usedPdfIdx.add(idx));
        i += 2;
      }
    }
  }

  // Pass 4: Match remaining 2D Distances / Diameters / single-axis CMM rows
  for (const tr of tRows) {
    if (tr.matchedPdfRow || !isCmmEligible(tr)) continue;
    if (isSurfaceParam(tr.parameter) || isTrimParam(tr.parameter)) continue;

    const tSpec = cleanNumber(tr.spec);
    if (tSpec === null) continue;
    const tTol = parseTolerance(tr.tol, false, tSpec);
    const tBal = String(tr.balloonNo || '').trim();
    const tAxisMatch = tr.parameter.match(/\b([XYZ])\s*Distance\b/i);
    const tAxis = tAxisMatch ? tAxisMatch[1].toUpperCase() : '';

    let bestIdx = -1;
    let bestScore = Infinity;

    for (let idx = 0; idx < pdfRows.length; idx++) {
      if (usedPdfIdx.has(idx)) continue;
      const pr = pdfRows[idx];
      if (pr.category !== 'DISTANCE_2D' && pr.category !== 'FEATURE_XYZ') continue;
      if (pr.nominal === null) continue;

      const nomDiff = Math.abs(tSpec - pr.nominal);
      if (nomDiff > 0.6) continue;

      let score = nomDiff * 10;
      if (tBal && pr.balloonHint === tBal) score -= 5;
      if (tTol.valid && pr.tolParsed.valid) {
        const tolDiff =
          Math.abs(tTol.upperDelta - pr.tolParsed.upperDelta) +
          Math.abs(tTol.lowerDelta - pr.tolParsed.lowerDelta);
        score += tolDiff * 8;
      }
      if (tAxis) {
        const pAxisMatch = pr.parameterLabel.match(/\b([XYZ])\s*Distance\b/i);
        const pAxis = pAxisMatch ? pAxisMatch[1].toUpperCase() : '';
        if (pAxis && pAxis === tAxis) score -= 2;
        else if (pAxis && pAxis !== tAxis) score += 3;
      }

      if (score < bestScore) {
        bestScore = score;
        bestIdx = idx;
      }
    }

    if (bestIdx !== -1) {
      tr.matchedPdfRow = pdfRows[bestIdx];
      usedPdfIdx.add(bestIdx);
    }
  }

  return tRows;
}
