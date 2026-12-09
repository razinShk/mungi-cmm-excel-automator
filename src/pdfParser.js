import { cleanNumber, parseTolerance } from './tolerance.js';

const NUM_TOKEN_RE = /^[-+±]?\d+(?:\.\d+)?(?:\/[-+]?\d+(?:\.\d+)?)?$/;
const PART_NO_RE = /(?<![A-Z0-9])(L0\d{6,9}B?(?:NCP|NPC|NC)?)(?![A-Z0-9])/i;

/**
 * Normalizes a Part Number to a canonical grouping key (e.g. "L003823469NCP" -> "L003823469")
 * so files with/without "NCP"/"NC"/"NPC" group into the same bundle.
 */
export function normalizePartKey(partNo) {
  if (!partNo) return '';
  const cleaned = String(partNo).toUpperCase().replace(/[^A-Z0-9]/g, '');
  const m = cleaned.match(/^(L0\d{6,9})B?(?:NCP|NPC|NC)?$/);
  if (m) return m[1];
  return cleaned;
}

/**
 * Picks the richest display Part Number (prefers trailing NCP / NC suffix).
 */
export function pickBestPartNumber(candidates) {
  const valid = candidates
    .map((c) => String(c || '').trim().toUpperCase().replace(/\s+/g, ''))
    .filter(Boolean);
  if (!valid.length) return 'UNKNOWN_PART';
  valid.sort((a, b) => {
    const aHasSuffix = /N(?:CP|PC|C)$/.test(a) ? 1 : 0;
    const bHasSuffix = /N(?:CP|PC|C)$/.test(b) ? 1 : 0;
    if (aHasSuffix !== bHasSuffix) return bHasSuffix - aHasSuffix;
    return b.length - a.length;
  });
  return valid[0];
}

/**
 * Extracts piece index (1..99) and candidate part number / date from filename.
 */
export function parseFileNameHints(fileName) {
  const base = String(fileName || '')
    .replace(/^.*[\\/]/, '')
    .replace(/\.+pdf$/i, '')
    .trim();

  let partNoFromFile = null;
  const pm = base.match(PART_NO_RE);
  if (pm) partNoFromFile = pm[1].toUpperCase();

  let filePieceIndex = null;
  const lead = base.match(/^0*([1-9]\d?)\s*[-._\s]/);
  if (lead) {
    filePieceIndex = Number(lead[1]);
  }
  if (filePieceIndex === null) {
    const rep = base.match(/\breport\s*0*([1-9]\d?)\b/i);
    if (rep) filePieceIndex = Number(rep[1]);
  }
  if (filePieceIndex === null) {
    const beforeDate = base.match(/[_\s.-]0*([1-9])(?=[_\s.-]+\d{1,2}[.,-]\d{1,2}[.,-]\d{2,4})/);
    if (beforeDate) {
      filePieceIndex = Number(beforeDate[1]);
    } else {
      const trailing = base.match(/[_\s-]0*([1-9])(?:\s*(?:FULL|update|other))?$/i);
      if (trailing) filePieceIndex = Number(trailing[1]);
    }
  }

  let dateFromFile = null;
  const dm = base.match(/(\d{1,2})[.,-](\d{1,2})[.,-](20\d{2}|\d{2})\b/);
  if (dm) {
    const dd = dm[1].padStart(2, '0');
    const mm = dm[2].padStart(2, '0');
    const yyyy = dm[3].length === 2 ? `20${ dm[3] }` : dm[3];
    dateFromFile = `${ dd }/${ mm }/${ yyyy }`;
  }

  let nameFromFile = base
    .replace(/^0*\d+\s*[-._\s]+/, '')
    .replace(/CMM\s*REPORT/gi, '')
    .replace(/(?<![A-Z0-9])L0\d{6,9}B?(?:NCP|NPC|NC)?(?![A-Z0-9])/gi, '')
    .replace(/\d{1,2}[.,-]\d{1,2}[.,-](?:20\d{2}|\d{2})/g, '')
    .replace(/[_\s-]+0*[1-9]\b/g, '')
    .replace(/\b(?:FULL|update|other)\b/gi, '')
    .replace(/^[-_.,\s]+|[-_.,\s]+$/g, '')
    .replace(/[_-]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
  if (/^(?:report|\d+)$/i.test(nameFromFile) || nameFromFile.length < 3 || !/[A-Za-z]{2,}/.test(nameFromFile)) {
    nameFromFile = '';
  }

  return { partNoFromFile, filePieceIndex, dateFromFile, nameFromFile, cleanStem: base };
}

/**
 * Groups PDF.js text items on a page into horizontal lines and horizontally coalesced cells.
 */
function extractPageRows(textContent, pageHeight) {
  const rawItems = [];
  for (const item of textContent.items) {
    if (!item.str) continue;
    const trimmed = item.str.replace(/\s+/g, ' ').trim();
    if (!trimmed) continue;
    const x = item.transform[4];
    const y = item.transform[5];
    const top = pageHeight - y;
    const h = Math.abs(item.transform[3]) || item.height || 9;
    const w = item.width > 0 ? item.width : trimmed.length * (h * 0.52);
    rawItems.push({ text: trimmed, x, xEnd: x + w, top, h });
  }

  rawItems.sort((a, b) => a.top - b.top || a.x - b.x);

  const lines = [];
  for (const it of rawItems) {
    let bestLine = null;
    for (let i = lines.length - 1; i >= 0; i--) {
      if (Math.abs(it.top - lines[i].top) <= 3.2) {
        bestLine = lines[i];
        break;
      }
      if (it.top - lines[i].top > 6) break;
    }
    if (bestLine) {
      bestLine.items.push(it);
      bestLine.top =
        (bestLine.top * (bestLine.items.length - 1) + it.top) / bestLine.items.length;
    } else {
      lines.push({ top: it.top, items: [it] });
    }
  }

  return lines.map((line) => {
    line.items.sort((a, b) => a.x - b.x);
    const cells = [];
    for (const it of line.items) {
      const prev = cells[cells.length - 1];
      if (!prev) {
        cells.push({ text: it.text, x: it.x, xEnd: it.xEnd, top: line.top });
        continue;
      }
      const gap = it.x - prev.xEnd;
      const bothNumeric = NUM_TOKEN_RE.test(prev.text) && NUM_TOKEN_RE.test(it.text);
      if (bothNumeric && gap > 1.0) {
        cells.push({ text: it.text, x: it.x, xEnd: it.xEnd, top: line.top });
      } else if (gap <= 6.2) {
        const sep = gap > 1.75 ? ' ' : '';
        prev.text = normalizeCellText(`${ prev.text }${ sep }${ it.text }`);
        prev.xEnd = Math.max(prev.xEnd, it.xEnd);
      } else {
        cells.push({ text: normalizeCellText(it.text), x: it.x, xEnd: it.xEnd, top: line.top });
      }
    }
    for (const c of cells) {
      c.xCenter = (c.x + c.xEnd) / 2;
    }
    return {
      top: line.top,
      cells,
      joined: cells.map((c) => c.text).join(' ')
    };
  });
}

function normalizeCellText(s) {
  return s
    .replace(/±\s+(\d)/g, '±$1')
    .replace(/([+-])\s+(\d+\.\d+)/g, '$1$2')
    .replace(/(\d)\s*\/\s*([-+]?\d)/g, '$1/$2')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

/**
 * Extracts metadata (Part No, Part Name, Inspector, Date, Piece) from page rows.
 */
function extractMetadataFromPages(pagesRows, hints) {
  let pdfPartNo = '';
  let pdfPartName = '';
  let inspector = '';
  let date = '';
  let pieceRaw = '';

  const labelPatterns = [
    { key: 'partNo', re: /^(?:Part\s*(?:number|num|no))\s*:?\s*(.*)$/i },
    { key: 'partName', re: /^(?:Part\s*name)\s*:?\s*(.*)$/i },
    { key: 'inspector', re: /^(?:Inspector|Operator|Inspected\s*By)\s*:?\s*(.*)$/i },
    { key: 'piece', re: /^(?:Piece|Serial|Sample\s*No)\s*:?\s*(.*)$/i },
    { key: 'date', re: /^(?:Date)\s*:?\s*(.*)$/i }
  ];

  const isAnyLabel = (txt) =>
    /^(?:Organization|Inspector|Operator|Inspected\s*By|E-mail|Part\s*name|Part\s*number|Part\s*num|Part\s*no|Piece|Serial|Sample\s*No|Customer|Project|Purpose|Device)\s*:?$/i.test(
      txt
    );

  for (let pIdx = 0; pIdx < Math.min(pagesRows.length, 2); pIdx++) {
    const rows = pagesRows[pIdx];
    for (const row of rows) {
      for (let cIdx = 0; cIdx < row.cells.length; cIdx++) {
        const cell = row.cells[cIdx];
        for (const lp of labelPatterns) {
          const m = cell.text.match(lp.re);
          if (!m) continue;
          let val = (m[1] || '').trim();
          if (!val) {
            const rightCell = row.cells
              .slice(cIdx + 1)
              .find((rc) => rc.x >= cell.xEnd - 4 && rc.x - cell.xEnd < 200 && !isAnyLabel(rc.text));
            if (rightCell) val = rightCell.text.trim();
          }
          if (!val) continue;
          if (lp.key === 'partNo' && !pdfPartNo) pdfPartNo = val;
          if (lp.key === 'partName' && !pdfPartName) pdfPartName = val;
          if (lp.key === 'inspector' && !inspector) inspector = val;
          if (lp.key === 'piece' && !pieceRaw) pieceRaw = val;
          if (lp.key === 'date' && !date) date = val;
        }

        if (!pdfPartNo) {
          const pm = cell.text.match(PART_NO_RE);
          if (pm) pdfPartNo = pm[1].toUpperCase();
        }
      }

      if (!date && row.top > 720) {
        for (const cell of row.cells) {
          const dm = cell.text.match(/^(\d{1,2}[\/.-]\d{1,2}[\/.-]20\d{2})$/);
          if (dm) date = dm[1];
        }
      }
    }
  }

  let pdfPieceNum = null;
  if (pieceRaw) {
    const pm = pieceRaw.match(/(\d+)/);
    if (pm) pdfPieceNum = Number(pm[1]);
  }

  const partNumber = pickBestPartNumber([pdfPartNo, hints.partNoFromFile]);
  const partKey = normalizePartKey(partNumber) || normalizePartKey(hints.cleanStem);
  const partName = pdfPartName || hints.nameFromFile || partNumber;
  const finalDate = date || hints.dateFromFile || '';

  return {
    partNumber,
    partKey,
    partName,
    inspector,
    date: finalDate,
    pieceRaw,
    pdfPieceNum,
    filePieceIndex: hints.filePieceIndex
  };
}

/**
 * Extracts embedded balloon hints from feature names like:
 *  "14" -> "14"
 *  "circle 2_10" -> "10"
 *  "datum circle C_6" -> "6"
 *  "distance 7." -> "7"
 *  "distance 9&10" -> "10" (and allHints=["9","10"])
 *  "distance 4&5&13&14" -> "14" (and allHints=["4","5","13","14"])
 */
export function extractBalloonHints(featureName) {
  const s = String(featureName || '').trim().replace(/\.+$/, '');
  if (!s) return [];
  if (/^\d+$/.test(s)) return [String(Number(s))];

  const suffix = s.match(/(?:_|--+)\s*0*([1-9]\d*)(?:\s*(?:&|\/)\s*0*([1-9]\d*))*\s*$/);
  if (suffix) {
    const tail = suffix[0].replace(/^(?:_|--+)/, '');
    return Array.from(tail.matchAll(/0*([1-9]\d*)/g)).map((m) => m[1]);
  }

  const dist = s.match(/^distance\s+([0-9&\s/.]+)$/i);
  if (dist) {
    const nums = Array.from(dist[1].matchAll(/0*([1-9]\d*)/g)).map((m) => m[1]);
    if (nums.length) return nums;
  }

  return [];
}

export function extractBalloonHint(featureName) {
  const all = extractBalloonHints(featureName);
  return all.length ? all[all.length - 1] : '';
}

function detectSectionHeading(row) {
  if (row.cells.length > 2) return null;
  const first = row.cells[0];
  if (!first || first.x > 160) return null;
  const t = row.joined.toUpperCase().trim();
  if (t === 'FEATURE TABLE' || t === 'HOLES') return 'FEATURES';
  if (t === '2D') return '2D';
  if (t === 'SURFACE POINTS') return 'SURFACES';
  if (t === 'TRIM POINTS') return 'TRIM';
  if (t === 'COMPARISON POINT TABLE') return 'COMPARISON';
  if (t === 'CONTROL VIEW') return 'CONTROL_VIEW';
  return null;
}

/**
 * Detects standalone numeric view/balloon callout at top of a page (e.g. "24", "20", "23", "10", "5").
 */
function detectPageGroupLabel(rows, firstHeadingTop) {
  for (const r of rows) {
    if (firstHeadingTop !== null && r.top >= firstHeadingTop) break;
    if (r.cells.length === 1 && /^\d{1,3}$/.test(r.cells[0].text.trim())) {
      return r.cells[0].text.trim();
    }
  }
  return '';
}

/**
 * Detects if a row is a PolyWorks table column header row and builds its column X-map.
 */
function detectColumnSchema(row, prevRowText = '') {
  if (row.cells.length < 4) return null;
  const texts = row.cells.map((c) => c.text.trim());
  const hasTol = texts.some((t) => /^Tol\b/i.test(t));
  if (!hasTol) return null;

  const hasMultiCoord =
    texts.some((t) => /^(?:Nom\s*(?:Edge\s*)?(?:Pt\s*)?X|Pt\s*X|Edge\s*Pt\s*X)$/i.test(t)) ||
    texts.some((t) => /^(?:Surf\s*Dist|Edge\s*Dev|Edge\s*Dist)$/i.test(t));
  const hasControl = texts.some((t) => /^Control$/i.test(t));

  if (hasMultiCoord && !hasControl) {
    const cols = {};
    for (const c of row.cells) {
      const t = c.text.trim();
      if (/^(?:Name|Object\s*Name)$/i.test(t)) cols.name = c;
      else if (/(?:Nom.*X|^Pt\s*X$|^Edge\s*Pt\s*X$)/i.test(t)) cols.nomX = c;
      else if (/Meas.*X/i.test(t)) cols.measX = c;
      else if (/(?:Nom.*Y|^Pt\s*Y$|^Edge\s*Pt\s*Y$)/i.test(t)) cols.nomY = c;
      else if (/Meas.*Y/i.test(t)) cols.measY = c;
      else if (/(?:Nom.*Z|^Pt\s*Z$|^Edge\s*Pt\s*Z$)/i.test(t)) cols.nomZ = c;
      else if (/Meas.*Z/i.test(t)) cols.measZ = c;
      else if (/^Tol\b/i.test(t)) cols.tol = c;
      else if (/^(?:Surf\s*Dist|Edge\s*Dev|Edge\s*Dist|Dev)$/i.test(t)) cols.dev = c;
      else if (/^Out\s*Tol$/i.test(t)) cols.outTol = c;
      else if (/^Test\b/i.test(t)) cols.test = c;
    }
    if (cols.tol && cols.dev) {
      return { type: 'MULTI_COORD', cols };
    }
  }

  if (hasControl) {
    const cols = {};
    for (const c of row.cells) {
      const t = c.text.trim();
      if (/^Char\s*No\.?$/i.test(t)) cols.charNo = c;
      else if (/^(?:Name|Object\s*Name)$/i.test(t)) cols.name = c;
      else if (/^Control$/i.test(t)) cols.control = c;
      else if (/^Nom$/i.test(t)) cols.nom = c;
      else if (/^Meas$/i.test(t)) cols.meas = c;
      else if (/^Tol\b/i.test(t)) cols.tol = c;
      else if (/^Dev$/i.test(t)) cols.dev = c;
      else if (/^Test\b/i.test(t)) cols.test = c;
      else if (/^Out\s*Tol$/i.test(t)) cols.outTol = c;
    }
    if (cols.control && cols.meas && cols.tol) {
      let blockFeatureName = '';
      if (!cols.name && prevRowText) {
        blockFeatureName = cleanBlockFeatureTitle(prevRowText);
      }
      return { type: 'CONTROL_TABLE', cols, blockFeatureName };
    }
  }

  return null;
}

function cleanBlockFeatureTitle(raw) {
  return String(raw || '')
    .replace(/\bFeature\s*:.*$/i, '')
    .replace(/\bRef\s*Feature\s*:.*$/i, '')
    .replace(/^[^\wA-Za-z0-9]+/, '')
    .trim();
}

function findFooterCutoff(rows, pageHeight) {
  let cutoff = pageHeight - 25;
  for (const r of rows) {
    if (r.top < pageHeight * 0.72) continue;
    if (
      /\b(?:Organization|Part\s*name|Part\s*number|Inspector|Operator)\s*:/i.test(r.joined) ||
      /^\d+\s*\/\s*\d+$/.test(r.cells[r.cells.length - 1]?.text || '')
    ) {
      cutoff = Math.min(cutoff, r.top - 4);
    }
  }
  return cutoff;
}

/**
 * Maps each cell in a data row to the closest header column using horizontal overlap / proximity.
 */
function assignCellsToColumns(row, colsObj) {
  const entries = Object.entries(colsObj).sort((a, b) => a[1].xCenter - b[1].xCenter);
  const mapped = {};

  for (const cell of row.cells) {
    if (colsObj.name && colsObj.control && cell.x < colsObj.control.x - 10) {
      if (colsObj.charNo && cell.xCenter < (colsObj.charNo.xEnd + colsObj.name.x) / 2) {
        mapped.charNo = mapped.charNo ? `${ mapped.charNo } ${ cell.text }` : cell.text;
      } else {
        mapped.name = mapped.name ? `${ mapped.name } ${ cell.text }` : cell.text;
      }
      continue;
    }

    let bestKey = null;
    let bestDist = Infinity;
    for (const [key, hCol] of entries) {
      const overlap = Math.min(cell.xEnd, hCol.xEnd + 14) - Math.max(cell.x, hCol.x - 14);
      const dist = Math.abs(cell.xCenter - hCol.xCenter) - (overlap > 0 ? 12 : 0);
      if (dist < bestDist) {
        bestDist = dist;
        bestKey = key;
      }
    }
    if (bestKey && bestDist < 65) {
      mapped[bestKey] = mapped[bestKey] ? `${ mapped[bestKey] } ${ cell.text }` : cell.text;
    }
  }
  return mapped;
}

/**
 * Resolves vertically-centered feature names for contiguous Feature Table rows.
 */
function resolveFeatureTripletNames(pendingRows, floatingLabels) {
  if (!pendingRows.length) return;

  let i = 0;
  while (i < pendingRows.length) {
    const r0 = pendingRows[i];
    const c0 = (r0.control || '').toUpperCase();
    if (c0 === 'X') {
      let end = i;
      if (i + 1 < pendingRows.length && (pendingRows[i + 1].control || '').toUpperCase() === 'Y') {
        end = i + 1;
        if (i + 2 < pendingRows.length && (pendingRows[i + 2].control || '').toUpperCase() === 'Z') {
          end = i + 2;
        }
      }
      const topMin = pendingRows[i].top - 7;
      const topMax = pendingRows[end].top + 7;

      let groupName = '';
      for (let k = i; k <= end; k++) {
        if (pendingRows[k].featureName) {
          groupName = pendingRows[k].featureName;
          break;
        }
      }
      if (!groupName) {
        const fl = floatingLabels.find((l) => !l.used && l.top >= topMin && l.top <= topMax);
        if (fl) {
          groupName = fl.text;
          fl.used = true;
        }
      }
      if (groupName) {
        for (let k = i; k <= end; k++) {
          pendingRows[k].featureName = groupName;
        }
      }
      i = end + 1;
    } else {
      if (!r0.featureName) {
        const fl = floatingLabels.find(
          (l) => !l.used && Math.abs(l.top - r0.top) <= 12
        );
        if (fl) {
          r0.featureName = fl.text;
          fl.used = true;
        } else if (i > 0 && pendingRows[i - 1].featureName && r0.top - pendingRows[i - 1].top <= 24) {
          r0.featureName = pendingRows[i - 1].featureName;
        }
      }
      i++;
    }
  }
}

/**
 * Checks if a control string with blank Nominal is a GD&T True Position / Form zone callout
 * such as "0.500 A B", "0.500 A B C", "Position", "Flatness", etc.
 */
function isGdntZoneControl(ctrl, tol) {
  const c = String(ctrl || '').trim();
  const tolVal = cleanNumber(tol);
  if (tolVal === null || tolVal <= 0) return false;
  if (/^\d+(?:\.\d+)?(?:\s+[A-Z](?:-[A-Z])?)+$/i.test(c)) return true;
  if (/^(?:Position|True\s*Position|Flatness|Parallelism|Perpendicularity|Concentricity)$/i.test(c)) return true;
  return false;
}

/**
 * Normalizes feature category & row key for deterministic cross-piece matching.
 */
function classifyObservation(section, featureName, control, nom, meas, tol, dev, test, extra = {}) {
  const ctrl = String(control || '').trim();
  const fname = cleanFeatureName(featureName);

  // Skip MMC mating bonus rows (e.g. "16.000±1.000 mating")
  if (/mating\b/i.test(ctrl)) return null;

  const gdntZone = nom === null && isGdntZoneControl(ctrl, tol);

  if (
    nom === null &&
    !gdntZone &&
    !/^(?:Surface\s*Distance|Edge\s*Distance|Surf|Trim)$/i.test(ctrl) &&
    section !== 'SURFACES' &&
    section !== 'TRIM' &&
    section !== 'COMPARISON' &&
    section !== 'CONTROL_VIEW'
  ) {
    return null;
  }

  let category = 'DIMENSIONAL';
  let parameterLabel = ctrl || fname;
  let useDeviation = false;

  if (gdntZone) {
    category = 'GDNT_POS';
    parameterLabel = fname || ctrl;
    useDeviation = false;
  } else if (
    section === 'TRIM' ||
    /Edge\s*Distance/i.test(ctrl) ||
    /^(?:trim\s*pt|T\s*pt)\b/i.test(fname)
  ) {
    category = 'TRIM';
    parameterLabel = 'TRIM';
    useDeviation = true;
  } else if (
    section === 'SURFACES' ||
    /Surface\s*Distance/i.test(ctrl) ||
    /^surf\s*pt\b/i.test(fname)
  ) {
    category = 'SURFACES';
    parameterLabel = 'SURFACES';
    useDeviation = true;
  } else if (/^[XYZ]$/i.test(ctrl)) {
    category = 'FEATURE_XYZ';
    parameterLabel = ctrl.toUpperCase();
    useDeviation = false;
  } else {
    category = 'DISTANCE_2D';
    parameterLabel = ctrl || 'Distance';
    useDeviation = false;
  }

  const observationValue = useDeviation ? (dev !== null ? dev : meas) : meas;
  if (observationValue === null) return null;

  const effectiveNom = gdntZone ? cleanNumber(tol) : useDeviation ? null : nom;
  const tolParsed = parseTolerance(tol, useDeviation, effectiveNom, gdntZone);
  const balloonHints = extractBalloonHints(fname);
  const balloonHint = balloonHints.length ? balloonHints[balloonHints.length - 1] : (extra.pageGroupLabel || '');

  const matchKey = `${ category }::${ normalizeKeyStr(fname) }::${ normalizeKeyStr(gdntZone ? ctrl : parameterLabel) }`;

  return {
    matchKey,
    category,
    section,
    featureName: fname,
    balloonHint,
    balloonHints,
    control: ctrl,
    parameterLabel,
    nominal: effectiveNom,
    toleranceRaw: tol || '',
    toleranceDisplay: tolParsed.display,
    tolParsed,
    useDeviation,
    isGdntZone: gdntZone,
    meas,
    dev,
    value: observationValue,
    test: String(test || '').trim(),
    pageIndex: extra.pageIndex || 1,
    pageGroupLabel: extra.pageGroupLabel || '',
    nomXYZ: extra.nomXYZ || null,
    measXYZ: extra.measXYZ || null
  };
}

function cleanFeatureName(name) {
  return String(name || '')
    .replace(/^[^\wA-Za-z0-9]+/, '')
    .replace(/[\s_]+$/, '')
    .replace(/\s+_/g, '_')
    .replace(/_\s+/g, '_')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

export function normalizeKeyStr(s) {
  return String(s || '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Main entry point: parses a single PolyWorks CMM PDF buffer into structured metadata + observations.
 */
export async function parseCmmPdf(uint8Array, fileName, pdfjsLib) {
  const loadingTask = pdfjsLib.getDocument({
    data: uint8Array,
    useSystemFonts: true,
    isEvalSupported: false
  });
  const pdf = await loadingTask.promise;

  const pagesRows = [];
  const pageHeights = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const viewport = page.getViewport({ scale: 1.0 });
    const textContent = await page.getTextContent();
    pageHeights.push(viewport.height);
    pagesRows.push(extractPageRows(textContent, viewport.height));
  }

  const hints = parseFileNameHints(fileName);
  const metadata = extractMetadataFromPages(pagesRows, hints);

  const observations = [];
  const seenKeys = new Set();

  let currentSection = null;
  let currentSchema = null;
  let awaitingHeaderForSection = false;

  for (let pIdx = 0; pIdx < pagesRows.length; pIdx++) {
    const rows = pagesRows[pIdx];
    const footerCutoff = findFooterCutoff(rows, pageHeights[pIdx]);

    const fullPageText = rows.map((r) => r.joined).join('\n');
    const isCoverOnly =
      /\b(?:CAD\s*MODEL|PIST\s*Calculation)\b/i.test(fullPageText) &&
      !/\b(?:Feature\s*Table|Comparison\s*Point\s*Table|Control\s*View|SURFACE\s*POINTS|TRIM\s*POINTS)\b/i.test(
        fullPageText
      );
    if (isCoverOnly) continue;

    let pendingControlRows = [];
    let floatingLabels = [];
    let sawTableOnThisPage = false;
    const firstTableOrHeadingTop = (() => {
      for (let i = 0; i < rows.length; i++) {
        if (rows[i].top >= footerCutoff) break;
        if (detectSectionHeading(rows[i]) !== null) return rows[i].top;
        const prevTxt = i > 0 ? rows[i - 1].joined : '';
        if (detectColumnSchema(rows[i], prevTxt) !== null) return rows[i].top;
      }
      return null;
    })();

    const pageGroupLabel = detectPageGroupLabel(rows, firstTableOrHeadingTop);

    const flushPendingControlRows = () => {
      if (!pendingControlRows.length) return;
      resolveFeatureTripletNames(pendingControlRows, floatingLabels);
      for (const pr of pendingControlRows) {
        const obs = classifyObservation(
          pr.section,
          pr.featureName,
          pr.control,
          pr.nom,
          pr.meas,
          pr.tol,
          pr.dev,
          pr.test,
          { pageIndex: pIdx + 1, pageGroupLabel }
        );
        if (obs && !seenKeys.has(obs.matchKey)) {
          seenKeys.add(obs.matchKey);
          observations.push(obs);
        }
      }
      pendingControlRows = [];
      floatingLabels = [];
    };

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      if (row.top >= footerCutoff) break;
      if (row.top < 36 && /PolyWorks/i.test(row.joined)) continue;

      const sec = detectSectionHeading(row);
      if (sec) {
        flushPendingControlRows();
        currentSection = sec;
        awaitingHeaderForSection = true;
        sawTableOnThisPage = true;
        continue;
      }

      const prevRowText = rIdx > 0 ? rows[rIdx - 1].joined : '';
      const schema = detectColumnSchema(row, prevRowText);
      if (schema) {
        flushPendingControlRows();
        currentSchema = schema;
        if (!currentSection) currentSection = 'FEATURES';
        awaitingHeaderForSection = false;
        sawTableOnThisPage = true;
        continue;
      }

      if (awaitingHeaderForSection || !currentSchema) {
        continue;
      }

      if (!sawTableOnThisPage && firstTableOrHeadingTop !== null && row.top < firstTableOrHeadingTop) {
        continue;
      }

      if (currentSchema.type === 'MULTI_COORD') {
        const mapped = assignCellsToColumns(row, currentSchema.cols);
        const name = cleanFeatureName(mapped.name || '');
        const dev = cleanNumber(mapped.dev);
        const tol = (mapped.tol || '').trim();
        if (!name || dev === null || !tol) continue;

        const nx = cleanNumber(mapped.nomX);
        const ny = cleanNumber(mapped.nomY);
        const nz = cleanNumber(mapped.nomZ);
        const mx = cleanNumber(mapped.measX);
        const my = cleanNumber(mapped.measY);
        const mz = cleanNumber(mapped.measZ);

        const nomXYZ = nx !== null && ny !== null && nz !== null ? { X: nx, Y: ny, Z: nz } : null;
        const measXYZ = mx !== null && my !== null && mz !== null ? { X: mx, Y: my, Z: mz } : null;

        const obs = classifyObservation(
          currentSection || 'SURFACES',
          name,
          currentSection === 'TRIM' ? 'Edge Distance' : 'Surface Distance',
          null,
          dev,
          tol,
          dev,
          mapped.test || '',
          {
            pageIndex: pIdx + 1,
            pageGroupLabel,
            nomXYZ,
            measXYZ
          }
        );
        if (obs && !seenKeys.has(obs.matchKey)) {
          seenKeys.add(obs.matchKey);
          observations.push(obs);
        }
      } else if (currentSchema.type === 'CONTROL_TABLE') {
        if (
          currentSchema.cols.name &&
          row.cells.length === 1 &&
          row.cells[0].x < currentSchema.cols.control.x - 8
        ) {
          const labelTxt = cleanFeatureName(row.cells[0].text);
          if (labelTxt && !/^(?:Units|Length\s*Units|Coordinate|Data\s*Alignments|Linked|All\s*Statistics)/i.test(labelTxt)) {
            floatingLabels.push({ text: labelTxt, top: row.top, used: false });
          }
          continue;
        }

        const mapped = assignCellsToColumns(row, currentSchema.cols);
        const meas = cleanNumber(mapped.meas);
        const dev = cleanNumber(mapped.dev);
        const nom = cleanNumber(mapped.nom);
        const tol = (mapped.tol || '').trim();
        const ctrl = (mapped.control || '').trim();

        if (!ctrl || (meas === null && dev === null) || !tol) continue;

        const inlineName = currentSchema.cols.name
          ? cleanFeatureName(mapped.name || '')
          : currentSchema.blockFeatureName;

        pendingControlRows.push({
          top: row.top,
          section: currentSection || 'FEATURES',
          featureName: inlineName,
          control: ctrl,
          nom,
          meas,
          tol,
          dev,
          test: mapped.test || ''
        });
      }
    }

    flushPendingControlRows();
  }

  return {
    fileName,
    pageCount: pdf.numPages,
    metadata,
    observations
  };
}
