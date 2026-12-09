import JSZip from 'jszip';
import { cleanNumber, parseTolerance, round4, trimZeros } from './tolerance.js';
import { normalizePartKey } from './pdfParser.js';

/**
 * Lightweight, zero-dependency OOXML (.xlsx) template reader using JSZip.
 * Works identically in any Mobile/Desktop Browser AND Node.js, preserves raw zip bytes
 * for lossless OpenXML patching (keeping 14-25 MB embedded CAD drawings & logos intact),
 * resolves merged cells, and scores multi-tab templates to pick the best worksheet automatically!
 */
export async function parseExcelTemplate(arrayBuffer, fileName) {
  const rawZipBytes =
    arrayBuffer instanceof Uint8Array
      ? arrayBuffer
      : new Uint8Array(arrayBuffer);

  const zip = await JSZip.loadAsync(rawZipBytes);

  const wbXml = await readZipText(zip, 'xl/workbook.xml');
  if (!wbXml) throw new Error(`Invalid .xlsx file: ${ fileName }`);

  const relsXml = (await readZipText(zip, 'xl/_rels/workbook.xml.rels')) || '';
  const sharedStringsXml = await readZipText(zip, 'xl/sharedStrings.xml');
  const sharedStrings = sharedStringsXml ? parseSharedStrings(sharedStringsXml) : [];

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

  const sheets = [];
  const sheetTagRe = /<(?:\w+:)?sheet\b([^>]*)\/?>/gi;
  let sm;
  let rawTabIdx = 0;
  while ((sm = sheetTagRe.exec(wbXml)) !== null) {
    const tabIndex = rawTabIdx++;
    const attrs = parseXmlAttrs(sm[1]);
    const name = decodeXmlEntities(attrs.name || `Sheet${ tabIndex + 1 }`);
    const rId = attrs['r:id'] || attrs.id || '';
    const sheetXmlPath = relMap.get(rId) || `xl/worksheets/sheet${ tabIndex + 1 }.xml`;
    const sheetXml = await readZipText(zip, sheetXmlPath);
    if (!sheetXml) continue;

    const parsedSheet = extractTemplateSheetData(sheetXml, sharedStrings, name, fileName, {
      rawZipBytes,
      sheetXmlPath,
      tabIndex
    });
    if (parsedSheet && parsedSheet.rows.length > 0) {
      sheets.push(parsedSheet);
    }
  }

  const images = await extractExcelImages(zip);

  return {
    fileName,
    sheets,
    images
  };
}

const IMAGE_MIME_TYPES = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  bmp: 'image/bmp',
  svg: 'image/svg+xml'
};

async function extractExcelImages(zip) {
  const images = [];
  const entries = Object.values(zip.files).filter(
    (entry) => !entry.dir && /^xl\/media\//i.test(entry.name)
  );
  for (const entry of entries) {
    const extMatch = /\.([a-z0-9]+)$/i.exec(entry.name);
    const ext = extMatch ? extMatch[1].toLowerCase() : '';
    const mimeType = IMAGE_MIME_TYPES[ext];
    if (!mimeType) continue;
    const bytes = await entry.async('uint8array');
    const name = entry.name.split('/').pop() || entry.name;
    images.push({ name, path: entry.name, mimeType, bytes });
  }
  return images;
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

export function isSurfaceParam(p) {
  return /^(?:surf|sarfe|surfe)/i.test(String(p || '').trim());
}

export function isTrimParam(p) {
  return /^(?:trim|pt[a-z0-9]?\b|edge\s*dist|profile)/i.test(String(p || '').trim());
}

export function isDeviationParam(p) {
  return isSurfaceParam(p) || isTrimParam(p);
}

export function isGdntParam(p) {
  return /^(?:datum\s*[a-z]|position|true\s*pos|flatness|concentricity|perpendicularity|parallelism)$/i.test(
    String(p || '').trim()
  );
}

function extractTemplateSheetData(sheetXml, sharedStrings, sheetName, fileName, meta) {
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

  // Propagate vertical merged cells for columns C (Parameter), E (Tolerance), G (Instrument)
  const mergeRe = /<(?:\w+:)?mergeCell\b[^>]*ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"[^>]*\/?>/gi;
  let mm;
  const verticalMerges = [];
  while ((mm = mergeRe.exec(sheetXml)) !== null) {
    const c1 = mm[1];
    const r1 = Number(mm[2]);
    const c2 = mm[3];
    const r2 = Number(mm[4]);
    verticalMerges.push({ c1, r1, c2, r2 });
    if (c1 === c2 && r2 > r1 && ['C', 'E', 'G'].includes(c1)) {
      const topVal = rowMap.get(r1)?.[c1];
      if (topVal !== undefined && topVal !== '') {
        for (let r = r1 + 1; r <= r2; r++) {
          const rowCells = rowMap.get(r);
          if (rowCells && (rowCells[c1] === undefined || rowCells[c1] === '')) {
            rowCells[c1] = topVal;
          }
        }
      }
    }
  }

  // Detect observation column layout from Row 7 (standard H..L vs shifted H,J,L,N,P vs 3-col H..J)
  const r7 = rowMap.get(7) || {};
  const isStandard5Col =
    String(r7.H ?? '') === '1' &&
    String(r7.I ?? '') === '2' &&
    String(r7.J ?? '') === '3' &&
    String(r7.K ?? '') === '4' &&
    String(r7.L ?? '') === '5';

  // Find Insp. Date cell coordinate (usually K3 or M3)
  let inspDateCellRef = 'K3';
  const r3 = rowMap.get(3) || {};
  for (const [col, v] of Object.entries(r3)) {
    if (/Insp\.?\s*Date/i.test(String(v))) {
      inspDateCellRef = `${ col }3`;
      break;
    }
  }

  const header = {
    company: String(rowMap.get(1)?.B || 'Mungi Engineers Pvt. Ltd.\nB-12, Chakan.').trim(),
    title: String(rowMap.get(2)?.D || 'Layout Inspection Report').trim(),
    model: String(rowMap.get(2)?.G || 'Model:- U171').replace(/^Model\s*:-?\s*/i, '').trim() || 'U171',
    partNumber: String(rowMap.get(3)?.D || '').trim(),
    drawingNo: String(rowMap.get(3)?.I || rowMap.get(3)?.H || '').replace(/^Drw\.?\s*No\.?\s*:?-?\s*/i, '').trim(),
    inspDate: extractAfterColon(r3.K || r3.L || r3.M || ''),
    inspDateCellRef,
    partName: String(rowMap.get(4)?.D || '').trim(),
    revLevel: extractAfterColon(rowMap.get(4)?.K || rowMap.get(4)?.L || rowMap.get(4)?.M || ''),
    supplier: String(rowMap.get(5)?.D || 'Mungi Engineers Pvt. Ltd.').trim(),
    revDate: extractAfterColon(rowMap.get(5)?.K || rowMap.get(5)?.L || rowMap.get(5)?.M || ''),
    preparedBy: '',
    verifiedBy: ''
  };

  // Prioritize Part Number in cell D3 or fileName over sheetName (handles typo tab names like L003792384NCP inside L003787824NCP.xlsx)
  const partMatch =
    String(header.partNumber).match(/(?<![A-Z0-9])(L0\d{6,9}B?(?:NCP|NPC|NC)?)(?![A-Z0-9])/i) ||
    String(fileName).match(/(?<![A-Z0-9])(L0\d{6,9}B?(?:NCP|NPC|NC)?)(?![A-Z0-9])/i) ||
    String(sheetName).match(/(?<![A-Z0-9])(L0\d{6,9}B?(?:NCP|NPC|NC)?)(?![A-Z0-9])/i);

  const partKey = partMatch
    ? normalizePartKey(partMatch[1])
    : normalizePartKey(header.partNumber || fileName || sheetName);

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
  let pistRowNum = null;
  let avgPistRowNum = null;
  let ctqPistRowNum = null;
  let avgCtqPistRowNum = null;
  let nokLabel = 'NOT OK';

  const sortedRowNums = Array.from(rowMap.keys()).sort((a, b) => a - b);

  for (const rNum of sortedRowNums) {
    if (rNum < dataStartRow) continue;
    const c = rowMap.get(rNum);
    if (!c) continue;

    const joinedRow = Object.values(c).join(' ');
    if (/\bCTQ\s*PIST\b/i.test(joinedRow) && !/\b(?:AVG|AVARAGE|AVERAGE)\b/i.test(joinedRow)) {
      ctqPistRowNum = rNum;
      continue;
    }
    if (/\b(?:AVG|AVARAGE|AVERAGE)\s*CTQ\b/i.test(joinedRow)) {
      avgCtqPistRowNum = rNum;
      continue;
    }
    if (/\bPIST\s*%?/i.test(joinedRow) && !/\b(?:AVG|AVARAGE|AVERAGE|CTQ|MANUAL)\b/i.test(joinedRow)) {
      if (pistRowNum === null) pistRowNum = rNum;
      continue;
    }
    if (/\b(?:AVG|AVARAGE|AVERAGE)\s*PIST/i.test(joinedRow)) {
      if (avgPistRowNum === null) avgPistRowNum = rNum;
      continue;
    }
    if (/\bAll\s*Dimensions\b/i.test(joinedRow)) {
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

    if (pistRowNum !== null && rNum > pistRowNum) continue;

    const srNo = c.A ?? '';
    const balloonNo = c.B ?? '';
    const rawParameter = String(c.C ?? '').trim();
    const spec = c.D ?? '';
    const rawTol = String(c.E ?? '').trim();
    const specialChar = String(c.F ?? 'NA').trim() || 'NA';
    const instrument = String(c.G ?? '').trim();
    const existingRemark = String(c.M ?? '').trim();
    if (/^N\.OK$/i.test(existingRemark)) nokLabel = 'N.OK';

    const existingObs = [c.H ?? null, c.I ?? null, c.J ?? null, c.K ?? null, c.L ?? null];
    const templateMax = cleanNumber(c.N);
    const templateMin = cleanNumber(c.O);

    if (!rawParameter && srNo === '' && instrument === '') continue;

    // Inherit continuation parameter/tolerance for blank-C CMM deviation rows (e.g. Rows 13..15 under Row 12 "sarfe" in 3469)
    let effectiveParameter = rawParameter;
    let effectiveTol = rawTol;
    const prevRow = rows.length > 0 ? rows[rows.length - 1] : null;
    if (
      !effectiveParameter &&
      spec === '' &&
      prevRow &&
      isDeviationParam(prevRow.effectiveParameter) &&
      (instrument.toUpperCase() === 'CMM' || instrument === '')
    ) {
      effectiveParameter = prevRow.effectiveParameter;
      if (!effectiveTol) effectiveTol = prevRow.effectiveTol;
    }
    if (!effectiveTol && isDeviationParam(effectiveParameter) && prevRow && isDeviationParam(prevRow.effectiveParameter)) {
      // Continuation rows with blank Spec & blank Tol inside a TRIM/SURFACES block always inherit the block header's tolerance!
      if (spec === '' || (templateMax === null && templateMin === null)) {
        effectiveTol = prevRow.effectiveTol;
      } else if (
        prevRow.templateMax !== null &&
        Math.abs((templateMax - templateMin) - (prevRow.templateMax - prevRow.templateMin)) < 0.01
      ) {
        effectiveTol = prevRow.effectiveTol;
      }
    }

    // Recover missing tolerance from template Max/Min columns (N & O) when E was blank
    if (!effectiveTol && templateMax !== null && templateMin !== null) {
      if (isDeviationParam(effectiveParameter)) {
        const half = round4(Math.abs(templateMax - templateMin) / 2);
        if (half > 0) effectiveTol = `±${ trimZeros(half) }`;
      } else {
        const spNum = cleanNumber(spec);
        if (spNum !== null) {
          const up = round4(templateMax - spNum);
          const lo = round4(templateMin - spNum);
          if (Math.abs(up + lo) < 1e-4 && up > 0) {
            effectiveTol = `±${ trimZeros(up) }`;
          } else {
            effectiveTol = `${ up >= 0 ? '+' : '' }${ trimZeros(up) }/${ lo >= 0 ? '+' : '' }${ trimZeros(lo) }`;
          }
        }
      }
    }

    rows.push({
      templateRowNum: rNum,
      srNo: cleanNumber(srNo) ?? rows.length + 1,
      balloonNo: balloonNo !== '' ? String(balloonNo).replace(/\.0$/, '') : '',
      parameter: rawParameter,
      effectiveParameter,
      spec,
      tol: rawTol,
      effectiveTol,
      specialChar,
      instrument,
      existingObs,
      existingRemark,
      templateMax,
      templateMin
    });
  }

  return {
    sheetName,
    sourceFile: fileName,
    partKey,
    header,
    rows,
    isStandard5Col,
    pistRowNum,
    avgPistRowNum,
    ctqPistRowNum,
    avgCtqPistRowNum,
    nokLabel,
    verticalMerges,
    rawZipBytes: meta.rawZipBytes,
    sheetXmlPath: meta.sheetXmlPath,
    tabIndex: meta.tabIndex
  };
}

function extractAfterColon(s) {
  const str = String(s || '').trim();
  const idx = str.indexOf(':');
  if (idx === -1) return str;
  return str.slice(idx + 1).replace(/^-+\s*/, '').trim();
}

export function isCmmEligibleRow(r) {
  const inst = String(r.instrument || '').trim().toUpperCase();
  if (inst.includes('CMM')) return true;
  if (inst === '' && (isDeviationParam(r.effectiveParameter) || /^[XYZ]$/i.test(r.effectiveParameter))) return true;
  if ((inst === 'VC' || inst === 'DVC' || inst === 'GAUGE') && /\bDistance\b/i.test(r.effectiveParameter)) {
    // Allow matching if a CMM distance exists
    return true;
  }
  return false;
}

/**
 * Selects the best-matching worksheet tab when an .xlsx template workbook contains multiple trial tabs
 * (e.g. Sheet1 vs 2413 vs 2413 (2), 3469 vs 3469-2, HLTO Trail 1 vs Trial 2 vs Trial 3).
 */
export function selectBestTemplateSheet(bundle, candidateSheets) {
  if (!candidateSheets || candidateSheets.length === 0) return null;
  if (candidateSheets.length === 1) return candidateSheets[0];

  let bestSheet = candidateSheets[0];
  let bestScore = -Infinity;

  for (let sIdx = 0; sIdx < candidateSheets.length; sIdx++) {
    const sh = candidateSheets[sIdx];
    const merged = mergeBundleIntoTemplate(bundle, sh);

    const cmmRows = merged.filter((r) => String(r.instrument || '').toUpperCase().includes('CMM'));
    const matchedCmm = merged.filter((r) => r.matchedPdfRow !== null);
    const unmatchedStrictCmm = cmmRows.filter(
      (r) => r.matchedPdfRow === null && !/^Dimension$/i.test(r.effectiveParameter)
    );

    const tplDevCount = merged.filter((r) => isCmmEligibleRow(r) && isDeviationParam(r.effectiveParameter)).length;
    const pdfDevCount = bundle.alignedRows.filter((r) => r.category === 'SURFACES' || r.category === 'TRIM').length;
    const devDiff = Math.abs(tplDevCount - pdfDevCount);

    // Check how many [X, Y, Z] triplets matched directly by coordinate without needing spec override
    const directXyzMatches = merged.filter(
      (r) => r.matchedPdfRow && r.matchedPdfRow.category === 'FEATURE_XYZ' && r.overrideSpec === undefined
    ).length;

    // Check if template Max/Min agrees with E column tolerance (penalize old Sheet1 where E=±0.25 but Max/Min used ±0.4)
    let consistentLimitRows = 0;
    for (const r of cmmRows) {
      const sp = cleanNumber(r.spec);
      const tp = parseTolerance(r.effectiveTol, isDeviationParam(r.effectiveParameter), sp);
      if (sp !== null && tp.valid && r.templateMax !== null && !isDeviationParam(r.effectiveParameter)) {
        if (Math.abs(r.templateMax - (sp + tp.upperDelta)) < 0.02) consistentLimitRows++;
      }
    }

    const score =
      matchedCmm.length * 12 -
      unmatchedStrictCmm.length * 25 -
      devDiff * 15 +
      directXyzMatches * 8 +
      consistentLimitRows * 3 +
      (sh.isStandard5Col ? 30 : 0) +
      sIdx * 0.5; // slight tie-breaker toward newer trial tab

    if (score > bestScore) {
      bestScore = score;
      bestSheet = sh;
    }
  }

  return bestSheet;
}

/**
 * Deterministically injects a Part Bundle's CMM observations into a matched template sheet!
 * Handles:
 *  - GD&T True Position 0..Max zones (e.g. Datum C 0.500 A B)
 *  - World & repeated [X, Y, Z] triplets + balloon-linked world coordinate spec upgrades
 *  - Direct 2D Distances, Diameters, Slot Lengths/Widths
 *  - Neighbor-anchored 3D CAD Derived Distances (|FeatureA - FeatureB| across X, Y, Z, 3D & planar surf clusters)
 *  - Multi-strategy Surface & Trim point matching (separate blocks OR tolerance/page-grouped profile blocks)
 *  - Zero stale CMM data leak (clears unmatched strict CMM cells rather than leaking old trial values)
 */
export function mergeBundleIntoTemplate(bundle, templateSheet) {
  const tRows = templateSheet.rows.map((r) => ({
    ...r,
    existingObs: [...r.existingObs],
    matchedPdfRow: null,
    overrideSpec: undefined,
    overrideTolParsed: undefined
  }));
  const pdfRows = bundle.alignedRows;
  const usedPdfIdx = new Set();

  // Pass 0: GD&T True Position / Zone rows (e.g. "Datum C", Spec 0.5 -> "0.500 A B")
  for (const tr of tRows) {
    if (!isCmmEligibleRow(tr) || !isGdntParam(tr.effectiveParameter)) continue;
    const tSpec = cleanNumber(tr.spec);
    const datumLetterMatch = tr.effectiveParameter.match(/\bDatum\s+([A-Z])\b/i);
    const datumLetter = datumLetterMatch ? datumLetterMatch[1].toUpperCase() : '';

    let bestIdx = -1;
    for (let idx = 0; idx < pdfRows.length; idx++) {
      if (usedPdfIdx.has(idx)) continue;
      const pr = pdfRows[idx];
      if (pr.category !== 'GDNT_POS') continue;
      if (datumLetter && new RegExp(`\\b${ datumLetter }\\b`, 'i').test(pr.featureName)) {
        bestIdx = idx;
        break;
      }
      if (tSpec !== null && pr.nominal !== null && Math.abs(tSpec - pr.nominal) < 0.15) {
        bestIdx = idx;
      }
    }
    if (bestIdx !== -1) {
      tr.matchedPdfRow = pdfRows[bestIdx];
      tr.overrideTolParsed = pdfRows[bestIdx].tolParsed;
      usedPdfIdx.add(bestIdx);
    }
  }

  // Pass 1: Match [X, Y, Z] feature triplets (before distances, so neighbor triplets anchor CAD distance solving!)
  const pdfTriplets = [];
  for (let i = 0; i < pdfRows.length - 2; i++) {
    if (
      pdfRows[i].category === 'FEATURE_XYZ' &&
      pdfRows[i].parameterLabel === 'X' &&
      pdfRows[i + 1]?.parameterLabel === 'Y' &&
      pdfRows[i + 2]?.parameterLabel === 'Z' &&
      pdfRows[i].featureName === pdfRows[i + 1].featureName
    ) {
      pdfTriplets.push({
        indices: [i, i + 1, i + 2],
        rows: [pdfRows[i], pdfRows[i + 1], pdfRows[i + 2]],
        featureName: pdfRows[i].featureName,
        balloonHints: pdfRows[i].balloonHints || [],
        usedCount: 0
      });
    }
  }

  // Pass 1A: Match [X, Y, Z] triplets by exact nominal coordinates (allows repeated triplets like slot 1 in Bal 5 & Bal 13!)
  for (let i = 0; i < tRows.length - 2; i++) {
    const rX = tRows[i];
    const rY = tRows[i + 1];
    const rZ = tRows[i + 2];
    if (
      rX.effectiveParameter.trim().toUpperCase() === 'X' &&
      rY.effectiveParameter.trim().toUpperCase() === 'Y' &&
      rZ.effectiveParameter.trim().toUpperCase() === 'Z' &&
      isCmmEligibleRow(rX)
    ) {
      const sx = cleanNumber(rX.spec);
      const sy = cleanNumber(rY.spec);
      const sz = cleanNumber(rZ.spec);
      const tBal = String(rX.balloonNo || '').trim();

      let bestTrip = null;
      let bestScore = Infinity;

      for (const trip of pdfTriplets) {
        const [px, py, pz] = trip.rows;
        if (sx !== null && sy !== null && sz !== null && px.nominal !== null && py.nominal !== null && pz.nominal !== null) {
          const dist = Math.abs(sx - px.nominal) + Math.abs(sy - py.nominal) + Math.abs(sz - pz.nominal);
          if (dist < 1.8) {
            const balBonus = tBal && trip.balloonHints.includes(tBal) ? -0.5 : 0;
            const reusePenalty = trip.usedCount * 0.1;
            const score = dist + balBonus + reusePenalty;
            if (score < bestScore) {
              bestScore = score;
              bestTrip = trip;
            }
          }
        }
      }

      if (bestTrip) {
        bestTrip.usedCount++;
        rX.matchedPdfRow = bestTrip.rows[0];
        rY.matchedPdfRow = bestTrip.rows[1];
        rZ.matchedPdfRow = bestTrip.rows[2];
        rX.matchedFeatureName = bestTrip.featureName;
        rY.matchedFeatureName = bestTrip.featureName;
        rZ.matchedFeatureName = bestTrip.featureName;
        bestTrip.indices.forEach((idx) => usedPdfIdx.add(idx));
        i += 2;
      }
    }
  }

  // Pass 1B: Match remaining [X, Y, Z] triplets by Balloon Hint (or preceding Diameter row's Balloon Hint, e.g. Bal 6 Ø16.5 -> Bal 7 C_6 XYZ)
  for (let i = 0; i < tRows.length - 2; i++) {
    const rX = tRows[i];
    const rY = tRows[i + 1];
    const rZ = tRows[i + 2];
    if (
      !rX.matchedPdfRow &&
      rX.effectiveParameter.trim().toUpperCase() === 'X' &&
      rY.effectiveParameter.trim().toUpperCase() === 'Y' &&
      rZ.effectiveParameter.trim().toUpperCase() === 'Z' &&
      isCmmEligibleRow(rX)
    ) {
      const tBal = String(rX.balloonNo || '').trim();
      const prevBal = i > 0 ? String(tRows[i - 1].balloonNo || '').trim() : '';

      const hit = pdfTriplets.find(
        (trip) =>
          trip.usedCount === 0 &&
          ((tBal && trip.balloonHints.includes(tBal)) ||
            (prevBal && trip.balloonHints.includes(prevBal)) ||
            (tBal && trip.balloonHints.includes(String(Number(tBal) - 1))))
      );

      if (hit) {
        hit.usedCount++;
        const [px, py, pz] = hit.rows;
        rX.matchedPdfRow = px;
        rY.matchedPdfRow = py;
        rZ.matchedPdfRow = pz;
        rX.matchedFeatureName = hit.featureName;
        rY.matchedFeatureName = hit.featureName;
        rZ.matchedFeatureName = hit.featureName;
        // Upgrade outdated local/diameter placeholder specs (like 16.5/0/16.5 or 6/0/6) to PDF's world nominal coordinates!
        rX.overrideSpec = px.nominal;
        rY.overrideSpec = py.nominal;
        rZ.overrideSpec = pz.nominal;
        hit.indices.forEach((idx) => usedPdfIdx.add(idx));
        i += 2;
      }
    }
  }

  // Pass 2: Match explicit 2D Distances, Diameters, Slot Lengths/Widths printed in PDF
  for (const tr of tRows) {
    if (tr.matchedPdfRow || !isCmmEligibleRow(tr)) continue;
    if (isDeviationParam(tr.effectiveParameter) || isGdntParam(tr.effectiveParameter)) continue;
    if (/^[XYZ]$/i.test(tr.effectiveParameter.trim())) continue;

    // Do not overwrite manual DVC/VC rows unless instrument explicitly says CMM or PDF has an exact unused distance match
    const instUpper = String(tr.instrument || '').trim().toUpperCase();
    const isStrictCmm = instUpper.includes('CMM');

    const tSpec = cleanNumber(tr.spec);
    if (tSpec === null) continue;
    const tTol = parseTolerance(tr.effectiveTol, false, tSpec);
    const tBal = String(tr.balloonNo || '').trim();
    const tAxisMatch = tr.effectiveParameter.match(/\b([XYZ]|3D)\s*Distance\b/i);
    const tAxis = tAxisMatch ? tAxisMatch[1].toUpperCase() : '';
    const tIsDia = /Diam|Ø|Length|Width/i.test(tr.effectiveParameter);

    let bestIdx = -1;
    let bestScore = Infinity;

    for (let idx = 0; idx < pdfRows.length; idx++) {
      if (usedPdfIdx.has(idx)) continue;
      const pr = pdfRows[idx];
      if (pr.category !== 'DISTANCE_2D' && pr.category !== 'FEATURE_XYZ') continue;
      if (pr.nominal === null) continue;
      if (!isStrictCmm && !/\bDistance\b/i.test(pr.parameterLabel)) continue;

      const nomDiff = Math.abs(tSpec - pr.nominal);
      if (nomDiff > 0.65) continue;

      const pIsDia = /Diameter|Length|Width|Radius/i.test(pr.parameterLabel);
      if (tIsDia !== pIsDia && !(tBal && pr.balloonHints?.includes(tBal))) continue;

      let score = nomDiff * 10;
      if (tBal && pr.balloonHints?.includes(tBal)) score -= 6;
      if (tTol.valid && pr.tolParsed.valid) {
        const tolDiff =
          Math.abs(tTol.upperDelta - pr.tolParsed.upperDelta) +
          Math.abs(tTol.lowerDelta - pr.tolParsed.lowerDelta);
        score += tolDiff * 6;
      }
      if (tAxis) {
        const pAxisMatch = pr.parameterLabel.match(/\b([XYZ]|3D)\s*Distance\b/i);
        const pAxis = pAxisMatch ? pAxisMatch[1].toUpperCase() : '';
        if (pAxis && pAxis === tAxis) score -= 3;
        else if (pAxis && pAxis !== tAxis) score += 4;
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

  // Pass 3: Solve remaining CMM Distance rows from 3D CAD feature coordinates (for short Type-A PDFs like 3469 & 4223!)
  solveDerivedCadDistances(bundle, tRows);

  // Pass 4: Match Surface & Trim deviation points (supports both split SURFACES+TRIM templates and unified/page-grouped templates!)
  matchDeviationBlocks(bundle, tRows, usedPdfIdx);

  // Final Safety Policy: Never leak stale CMM numbers from old trials on unmatched strict CMM rows!
  for (const tr of tRows) {
    const instUpper = String(tr.instrument || '').trim().toUpperCase();
    if (
      instUpper.includes('CMM') &&
      !tr.matchedPdfRow &&
      !/^Dimension$/i.test(tr.effectiveParameter.trim())
    ) {
      tr.existingObs = tr.existingObs.map(() => null);
    }
  }

  return tRows;
}

/**
 * Solves inter-feature X / Y / Z / 3D CAD distances from bundle.features3D
 * anchored to adjacent matched [X, Y, Z] triplets in the template.
 */
function solveDerivedCadDistances(bundle, tRows) {
  const feats = bundle.features3D || [];
  if (feats.length < 2) return;

  const usedPairKeys = new Set();

  const findAdjacentMatchedFeatures = (rowIdx) => {
    const prevFeats = [];
    const nextFeats = [];
    for (let d = 1; d <= 5; d++) {
      if (rowIdx - d >= 0 && tRows[rowIdx - d].matchedFeatureName) {
        prevFeats.push({ name: tRows[rowIdx - d].matchedFeatureName, dist: d });
        break;
      }
    }
    for (let d = 1; d <= 5; d++) {
      if (rowIdx + d < tRows.length && tRows[rowIdx + d].matchedFeatureName) {
        nextFeats.push({ name: tRows[rowIdx + d].matchedFeatureName, dist: d });
        break;
      }
    }
    return { prevFeat: prevFeats[0] || null, nextFeat: nextFeats[0] || null };
  };

  for (let rIdx = 0; rIdx < tRows.length; rIdx++) {
    const tr = tRows[rIdx];
    if (tr.matchedPdfRow) continue;
    const instUpper = String(tr.instrument || '').trim().toUpperCase();
    if (!instUpper.includes('CMM')) continue;
    if (isDeviationParam(tr.effectiveParameter) || isGdntParam(tr.effectiveParameter)) continue;
    if (/^[XYZ]$/i.test(tr.effectiveParameter.trim())) continue;
    if (/^Dimension$/i.test(tr.effectiveParameter.trim())) continue;

    const tSpec = cleanNumber(tr.spec);
    if (tSpec === null || tSpec <= 0) continue;

    const axisMatch = tr.effectiveParameter.match(/\b([XYZ]|3D)\s*Distance\b/i);
    const requestedAxis = axisMatch ? axisMatch[1].toUpperCase() : '';
    const candidateAxes = requestedAxis
      ? requestedAxis === '3D'
        ? ['3D', 'X', 'Y', 'Z']
        : [requestedAxis, 'X', 'Y', 'Z'].filter((v, idx, a) => a.indexOf(v) === idx)
      : ['X', 'Y', 'Z', '3D'];

    const { prevFeat, nextFeat } = findAdjacentMatchedFeatures(rIdx);

    let bestCandidate = null;
    let bestScore = Infinity;

    for (let i = 0; i < feats.length; i++) {
      for (let j = i + 1; j < feats.length; j++) {
        const f1 = feats[i];
        const f2 = feats[j];
        // Don't pair two virtual surface planes together; at least one should be a POINT3D datum/circle/slot
        if (f1.kind === 'PLANE1D' && f2.kind === 'PLANE1D') continue;

        for (const ax of candidateAxes) {
          if (ax === '3D') {
            if (f1.kind !== 'POINT3D' || f2.kind !== 'POINT3D') continue;
          } else {
            if (f1.nom[ax] === undefined || f2.nom[ax] === undefined) continue;
          }

          const nomDist =
            ax === '3D'
              ? Math.hypot(f1.nom.X - f2.nom.X, f1.nom.Y - f2.nom.Y, f1.nom.Z - f2.nom.Z)
              : Math.abs(f1.nom[ax] - f2.nom[ax]);

          const diff = Math.abs(nomDist - tSpec);
          const maxAllowedDiff = requestedAxis && ax !== requestedAxis ? 0.55 : 0.80;
          if (diff > maxAllowedDiff) continue;

          const pairKey = `${ [f1.name, f2.name].sort().join('::') }::${ ax }`;
          let score = diff * 10;

          if (requestedAxis && ax !== requestedAxis) {
            score += 4.5; // allow template axis-label typo (e.g. "X Distance" 32.5 on C1_14 Z=32.02) only if anchored!
          }

          const touchesPrev = prevFeat && (f1.name === prevFeat.name || f2.name === prevFeat.name);
          const touchesNext = nextFeat && (f1.name === nextFeat.name || f2.name === nextFeat.name);
          if (touchesPrev && prevFeat.dist <= 2) score -= 3.5;
          else if (touchesPrev) score -= 2.0;
          if (touchesNext && nextFeat.dist <= 2) score -= 3.5;
          else if (touchesNext) score -= 2.0;

          if (f1.kind === 'PLANE1D' || f2.kind === 'PLANE1D') score += 0.8;
          if (usedPairKeys.has(pairKey)) score += 6.0;

          if (score < bestScore) {
            bestScore = score;
            bestCandidate = { f1, f2, ax, nomDist, pairKey };
          }
        }
      }
    }

    if (bestCandidate) {
      const { f1, f2, ax, pairKey } = bestCandidate;
      usedPairKeys.add(pairKey);
      const values = [];
      for (let k = 0; k < bundle.pieceCount; k++) {
        const m1 = f1.meas[k];
        const m2 = f2.meas[k];
        if (!m1 || !m2) {
          values.push(null);
        } else if (ax === '3D') {
          values.push(round4(Math.hypot(m1.X - m2.X, m1.Y - m2.Y, m1.Z - m2.Z)));
        } else {
          values.push(round4(Math.abs(m1[ax] - m2[ax])));
        }
      }

      const tTol = parseTolerance(tr.effectiveTol, false, tSpec);
      tr.matchedPdfRow = {
        matchKey: `DERIVED::${ pairKey }`,
        category: 'DERIVED_DIST',
        featureName: `${ f1.name } to ${ f2.name }`,
        parameterLabel: tr.effectiveParameter || `${ ax } Distance`,
        nominal: tSpec,
        toleranceDisplay: tTol.display,
        tolParsed: tTol,
        useDeviation: false,
        values
      };
    }
  }
}

/**
 * Matches Surface & Trim deviation points to template deviation rows.
 * Strategy A: When both template and PDF separate SURFACES and TRIM, match each category 1-to-1 (by tolerance sub-blocks if needed).
 * Strategy B: When template uses unified TRIM/PT* (or unified sarfe) labels for all profile pages (like L003787824NCP),
 *             match contiguous template blocks to PDF page groups by tolerance (±0.4 -> ±0.4 pages, ±0.5 -> ±0.5 pages)!
 */
function matchDeviationBlocks(bundle, tRows, usedPdfIdx) {
  const pdfRows = bundle.alignedRows;
  const tplSurfRows = tRows.filter((r) => !r.matchedPdfRow && isCmmEligibleRow(r) && isSurfaceParam(r.effectiveParameter));
  const tplTrimRows = tRows.filter((r) => !r.matchedPdfRow && isCmmEligibleRow(r) && isTrimParam(r.effectiveParameter));

  const pdfSurfaces = pdfRows
    .map((r, idx) => ({ r, idx }))
    .filter(({ r, idx }) => !usedPdfIdx.has(idx) && r.category === 'SURFACES');
  const pdfTrims = pdfRows
    .map((r, idx) => ({ r, idx }))
    .filter(({ r, idx }) => !usedPdfIdx.has(idx) && r.category === 'TRIM');

  // Strategy A: Both template and PDF have distinct Surface & Trim sections
  if (tplSurfRows.length > 0 && tplTrimRows.length > 0 && pdfSurfaces.length > 0 && pdfTrims.length > 0) {
    for (let i = 0; i < Math.min(tplSurfRows.length, pdfSurfaces.length); i++) {
      tplSurfRows[i].matchedPdfRow = pdfSurfaces[i].r;
      usedPdfIdx.add(pdfSurfaces[i].idx);
    }
    for (let i = 0; i < Math.min(tplTrimRows.length, pdfTrims.length); i++) {
      tplTrimRows[i].matchedPdfRow = pdfTrims[i].r;
      usedPdfIdx.add(pdfTrims[i].idx);
    }
    return;
  }

  // Strategy B: Unified profile pool (e.g. template labels all points TRIM/PTH..PTE, or labels all points sarfe)
  const allTplDev = tRows.filter((r) => !r.matchedPdfRow && isCmmEligibleRow(r) && isDeviationParam(r.effectiveParameter));
  if (allTplDev.length === 0) return;

  let pool = pdfRows
    .map((r, idx) => ({ r, idx }))
    .filter(({ r, idx }) => !usedPdfIdx.has(idx) && (r.category === 'SURFACES' || r.category === 'TRIM'))
    .sort((a, b) => a.r.pageIndex - b.r.pageIndex || a.r.orderIndex - b.r.orderIndex);

  const getTplTolHalf = (tr) => {
    const tp = parseTolerance(tr.effectiveTol, true, tr.spec);
    return tp.valid ? round4(Math.abs(tp.upperDelta)) : null;
  };

  const getPdfTolHalf = (pr) => {
    return pr.tolParsed?.valid ? round4(Math.abs(pr.tolParsed.upperDelta)) : null;
  };

  // If a specific tolerance group (e.g. ±0.5) has more template rows than active PDF rows, pull matching-tolerance orphans only!
  if (pool.length < allTplDev.length && bundle.orphanDeviationRows?.length) {
    const tolDeficit = new Map();
    for (const tr of allTplDev) {
      const th = getTplTolHalf(tr);
      if (th !== null) tolDeficit.set(th, (tolDeficit.get(th) || 0) + 1);
    }
    for (const item of pool) {
      const ph = getPdfTolHalf(item.r);
      if (ph !== null && tolDeficit.has(ph)) tolDeficit.set(ph, tolDeficit.get(ph) - 1);
    }

    const chosenOrphans = [];
    for (const orph of bundle.orphanDeviationRows) {
      const oh = getPdfTolHalf(orph);
      if (oh !== null && (tolDeficit.get(oh) || 0) > 0) {
        tolDeficit.set(oh, tolDeficit.get(oh) - 1);
        chosenOrphans.push(orph);
      }
    }

    const extras = chosenOrphans.map((orph) => {
      const samePage = pool.filter((p) => p.r.pageIndex === orph.pageIndex && p.r.nomXYZ);
      let nearest = samePage[0]?.r || null;
      let bestD = Infinity;
      if (orph.nomXYZ) {
        for (const sp of samePage) {
          const d = Math.hypot(
            orph.nomXYZ.X - sp.r.nomXYZ.X,
            orph.nomXYZ.Y - sp.r.nomXYZ.Y,
            orph.nomXYZ.Z - sp.r.nomXYZ.Z
          );
          if (d < bestD) {
            bestD = d;
            nearest = sp.r;
          }
        }
      }
      const filledVals = orph.values.map((v, k) =>
        v !== null && v !== undefined ? v : nearest ? nearest.values[k] : null
      );
      return {
        r: { ...orph, values: filledVals },
        idx: -1
      };
    });
    pool = [...pool, ...extras].sort(
      (a, b) => a.r.pageIndex - b.r.pageIndex || a.r.orderIndex - b.r.orderIndex
    );
  }

  // Bucket by tolerance half-band first (so ±0.4 template rows match ±0.4 PDF pages, and ±0.5 match ±0.5 pages!)
  const usedPoolIndices = new Set();
  for (const tr of allTplDev) {
    const tHalf = getTplTolHalf(tr);
    if (tHalf === null) continue;
    const hitPoolIdx = pool.findIndex(
      (item, pIdx) => !usedPoolIndices.has(pIdx) && getPdfTolHalf(item.r) !== null && Math.abs(getPdfTolHalf(item.r) - tHalf) < 0.02
    );
    if (hitPoolIdx !== -1) {
      usedPoolIndices.add(hitPoolIdx);
      tr.matchedPdfRow = pool[hitPoolIdx].r;
      if (pool[hitPoolIdx].idx !== -1) usedPdfIdx.add(pool[hitPoolIdx].idx);
      // Ensure template's tolerance limit is centered around 0 (±tHalf), fixing broken Spec+Tol profile bounds
      tr.overrideTolParsed = parseTolerance(`±${ tHalf }`, true);
    }
  }

  // Fallback sequential match for any remaining deviation rows
  for (const tr of allTplDev) {
    if (tr.matchedPdfRow) continue;
    const hitPoolIdx = pool.findIndex((_, pIdx) => !usedPoolIndices.has(pIdx));
    if (hitPoolIdx !== -1) {
      usedPoolIndices.add(hitPoolIdx);
      tr.matchedPdfRow = pool[hitPoolIdx].r;
      if (pool[hitPoolIdx].idx !== -1) usedPdfIdx.add(pool[hitPoolIdx].idx);
      const tHalf = getTplTolHalf(tr) ?? getPdfTolHalf(pool[hitPoolIdx].r);
      if (tHalf !== null) {
        tr.overrideTolParsed = parseTolerance(`±${ tHalf }`, true);
      }
    }
  }
}
