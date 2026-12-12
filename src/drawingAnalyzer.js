import { cleanNumber, parseTolerance } from './tolerance.js';

const SUPABASE_FUNCTION_URL =
  'https://yrhfimsiglbulkuehbti.supabase.co/functions/v1/analyze-drawing';
const SUPABASE_ANON_KEY =
  'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InlyaGZpbXNpZ2xidWxrdWVoYnRpIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NTAyMDc3NTcsImV4cCI6MjA2NTc4Mzc1N30.hbgtdNFZpjdvZnkbFa7cvnqP5oBbwunvtvWRSwDLwFU';

function blobToDataUrl(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}

export async function analyzeDrawingImage(blob) {
  const imageDataUrl = await blobToDataUrl(blob);
  const res = await fetch(SUPABASE_FUNCTION_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${SUPABASE_ANON_KEY}`,
      apikey: SUPABASE_ANON_KEY
    },
    body: JSON.stringify({ imageDataUrl })
  });

  const data = await res.json();
  if (!res.ok) {
    throw new Error(data.error || `Edge Function error (${res.status})`);
  }
  return {
    header: data.header && typeof data.header === 'object' ? data.header : {},
    items: Array.isArray(data.items) ? data.items : []
  };
}

function normalizeNominalKey(val) {
  if (val === null || val === undefined) return '';
  const str = String(val).trim().replace(/[Øø()]/g, '');
  const num = cleanNumber(str);
  if (num !== null) {
    return String(Number(num.toFixed(4)));
  }
  return str.toUpperCase();
}

function normalizeTolKey(tol) {
  if (!tol) return '';
  return String(tol).replace(/\s+/g, '').replace(/\+\/-/g, '±').toLowerCase();
}

function isSurfaceRow(r) {
  return /\bsurface/i.test(String(r?.parameter || ''));
}

function isTrimRow(r) {
  return /\btrim\b/i.test(String(r?.parameter || ''));
}

function inferInstrument(item) {
  const t = String(item.type || '').toLowerCase();
  if (t === 'material') return 'TC';
  if (t === 'thickness') return 'Micrometer';
  if (t === 'weight') return 'Weighing Scale';
  if (t === 'diameter') return 'Gauge';
  if (t === 'tapping') return 'DVC';
  return 'Manual';
}

function inferParameter(item) {
  const t = String(item.type || '').toLowerCase();
  if (t === 'material') return 'MATERIAL';
  if (t === 'thickness') return 'SIZE AND THICKNESS';
  if (t === 'weight') return 'WEIGHT';
  if (item.parameter) return item.parameter;
  if (t === 'diameter') return 'Diameter';
  if (t === 'tapping') return 'Hole Tapping';
  if (t === 'position') return 'Position';
  return 'Distance';
}

function buildExtraDrawingRow(item, obsColCount) {
  const t = String(item.type || '').toLowerCase();
  const tolStr = t === 'weight' ? 'kg' : item.tolerance || 'NA';
  const isAttr = t === 'material' || t === 'tapping' || t === 'weight';
  const specNum = cleanNumber(item.nominal);
  const specialChar =
    item.specialChar && item.specialChar !== 'NA'
      ? item.specialChar
      : t === 'material'
        ? '<LGK-YC01>'
        : t === 'thickness'
          ? '<LGK-YC02>'
          : 'NA';
  return {
    srNo: 0,
    balloonNo: String(item.balloon),
    parameter: inferParameter(item),
    spec: specNum !== null && !isAttr ? specNum : String(item.nominal ?? ''),
    tolDisplay: tolStr,
    tolParsed: parseTolerance(tolStr),
    isDeviationRow: false,
    isAttributeRow: isAttr,
    specialChar,
    instrument: inferInstrument(item),
    values: Array.from({ length: obsColCount }, () => (t === 'material' || t === 'tapping' ? 'OK' : ''))
  };
}

/**
 * Matches AI-extracted [{ balloon, parameter, nominal, tolerance, type }] against base report rows,
 * groups X/Y/Z circle triplets for GD&T position balloons, inserts non-CMM drawing rows
 * (Material, Size & Thickness, Weight, Gauge Diameter, Tapping) when missing,
 * and sorts everything in ascending balloon order with SURFACES & TRIM numbered sequentially at the end.
 */
export function matchAndSortRowsByDrawing(bundle, reportRows, drawingItems, obsColCount = 5) {
  // Strip any previously inserted AI extra rows so re-running AI sort is idempotent
  const prevExtraCount = Array.isArray(bundle.aiExtraRows) ? bundle.aiExtraRows.length : 0;
  const baseCount = Math.max(0, reportRows.length - prevExtraCount);
  const baseRows = [];
  for (let i = 0; i < reportRows.length; i++) {
    const r = reportRows[i];
    const origIdx = r._origIdx !== undefined ? r._origIdx : i;
    if (origIdx < baseCount) {
      baseRows.push({ row: r, origIdx, oldPos: i + 1 });
    }
  }
  baseRows.sort((a, b) => a.origIdx - b.origIdx);

  const sortedItems = [...drawingItems]
    .filter((it) => it && it.balloon !== undefined && it.balloon !== null)
    .sort((a, b) => Number(a.balloon) - Number(b.balloon));

  // Identify X/Y/Z triplets in baseRows
  const triplets = [];
  const tripletIndices = new Set();
  for (let i = 0; i + 2 < baseRows.length; i++) {
    const p0 = String(baseRows[i].row.parameter || '').trim().toUpperCase();
    const p1 = String(baseRows[i + 1].row.parameter || '').trim().toUpperCase();
    const p2 = String(baseRows[i + 2].row.parameter || '').trim().toUpperCase();
    if (p0 === 'X' && p1 === 'Y' && p2 === 'Z') {
      triplets.push({
        entries: [baseRows[i], baseRows[i + 1], baseRows[i + 2]],
        label: String(baseRows[i].row.balloonNo || '').toLowerCase(),
        used: false
      });
      tripletIndices.add(baseRows[i].origIdx);
      tripletIndices.add(baseRows[i + 1].origIdx);
      tripletIndices.add(baseRows[i + 2].origIdx);
      i += 2;
    }
  }

  // Prefer circle 3 first, then datum circle C, then others when matching GD&T position balloons
  const orderedTriplets = [
    ...triplets.filter((t) => /circle\s*3\b/i.test(t.label)),
    ...triplets.filter((t) => /circle\s*c\b/i.test(t.label)),
    ...triplets.filter((t) => !/circle\s*3\b|circle\s*c\b/i.test(t.label))
  ];

  const surfaceEntries = baseRows.filter((e) => isSurfaceRow(e.row));
  const trimEntries = baseRows.filter((e) => isTrimRow(e.row));
  const surfaceOrTrimSet = new Set([...surfaceEntries, ...trimEntries].map((e) => e.origIdx));

  const usedOrig = new Set();
  const nextExtraRows = [];
  const nextRowEdits = {};
  const orderedEntries = []; // { origIdx, oldPos, balloon, parameter, nominal, status }

  const findTemplateMatch = (re) =>
    baseRows.find(
      (e) =>
        !usedOrig.has(e.origIdx) &&
        !tripletIndices.has(e.origIdx) &&
        !surfaceOrTrimSet.has(e.origIdx) &&
        re.test(String(e.row.parameter || ''))
    );

  const find2DMatch = (item) => {
    const targetKey = normalizeNominalKey(item.nominal);
    if (!targetKey) return null;
    const targetNum = cleanNumber(targetKey);
    const targetTol = normalizeTolKey(item.tolerance);

    const candidates = baseRows.filter(
      (e) =>
        !usedOrig.has(e.origIdx) &&
        !tripletIndices.has(e.origIdx) &&
        !surfaceOrTrimSet.has(e.origIdx)
    );

    // 1. Exact nominal match (prefer tolerance match if multiple)
    const exact = candidates.filter((e) => normalizeNominalKey(e.row.spec) === targetKey);
    if (exact.length > 0) {
      if (targetTol) {
        const tolHit = exact.find((e) => normalizeTolKey(e.row.tolDisplay) === targetTol);
        if (tolHit) return tolHit;
      }
      return exact[0];
    }

    // 2. Fuzzy numeric match within ±0.05, then ±0.35 fallback (e.g. 8.001 vs 8, 19.564 vs 19.5, 45.273 vs 45)
    if (targetNum !== null) {
      for (const maxDiff of [0.05, 0.35]) {
        let best = null;
        let bestDiff = Infinity;
        for (const e of candidates) {
          const sNum = cleanNumber(e.row.spec);
          if (sNum === null) continue;
          const diff = Math.abs(sNum - targetNum);
          if (diff <= maxDiff && diff < bestDiff) {
            bestDiff = diff;
            best = e;
          }
        }
        if (best) return best;
      }
    }
    return null;
  };

  let maxBalloon = 0;

  for (const item of sortedItems) {
    const bNum = Number(item.balloon);
    if (Number.isFinite(bNum) && bNum > maxBalloon) maxBalloon = bNum;
    const t = String(item.type || '').toLowerCase();

    // 1. Material / Size & Thickness / Weight
    if (t === 'material' || t === 'thickness' || t === 'weight') {
      const re =
        t === 'material'
          ? /\bmaterial\b/i
          : t === 'thickness'
            ? /\bsize\s*(?:and|&)?\s*thickness\b/i
            : /\bweight\b/i;
      const existing = findTemplateMatch(re);
      if (existing) {
        usedOrig.add(existing.origIdx);
        nextRowEdits[existing.origIdx] = { balloonNo: String(item.balloon) };
        orderedEntries.push({
          origIdx: existing.origIdx,
          oldPos: existing.oldPos,
          balloon: String(item.balloon),
          parameter: existing.row.parameter,
          nominal: existing.row.spec,
          status: 'Matched'
        });
      } else {
        const extra = buildExtraDrawingRow(item, obsColCount);
        const origIdx = baseCount + nextExtraRows.length;
        nextExtraRows.push(extra);
        orderedEntries.push({
          origIdx,
          oldPos: 'New',
          balloon: String(item.balloon),
          parameter: extra.parameter,
          nominal: extra.spec,
          status: 'Added from Drawing'
        });
      }
      continue;
    }

    // 2. GD&T Position Tolerance -> match X/Y/Z circle triplet
    if (t === 'position') {
      const trip = orderedTriplets.find((tr) => !tr.used);
      if (trip) {
        trip.used = true;
        trip.entries.forEach((e, idx) => {
          usedOrig.add(e.origIdx);
          nextRowEdits[e.origIdx] = { balloonNo: idx === 0 ? String(item.balloon) : '' };
          orderedEntries.push({
            origIdx: e.origIdx,
            oldPos: e.oldPos,
            balloon: idx === 0 ? String(item.balloon) : '',
            parameter: e.row.parameter,
            nominal: e.row.spec,
            status: 'Matched (X/Y/Z)'
          });
        });
        continue;
      }
    }

    // 3. Regular 2D dimension / diameter / tapping
    const matched2d = t === 'tapping' ? findTemplateMatch(/\btap/i) : find2DMatch(item);
    if (matched2d) {
      usedOrig.add(matched2d.origIdx);
      nextRowEdits[matched2d.origIdx] = { balloonNo: String(item.balloon) };
      orderedEntries.push({
        origIdx: matched2d.origIdx,
        oldPos: matched2d.oldPos,
        balloon: String(item.balloon),
        parameter: matched2d.row.parameter,
        nominal: matched2d.row.spec,
        status: 'Matched & Moved'
      });
    } else {
      const extra = buildExtraDrawingRow(item, obsColCount);
      const origIdx = baseCount + nextExtraRows.length;
      nextExtraRows.push(extra);
      orderedEntries.push({
        origIdx,
        oldPos: 'New',
        balloon: String(item.balloon),
        parameter: extra.parameter,
        nominal: extra.spec,
        status: 'Added from Drawing'
      });
    }
  }

  // Remaining unmatched 2D dimensions (e.g. a dimension whose balloon AI missed) get sequential balloons right after maxBalloon
  let nextBal = maxBalloon + 1;
  for (const e of baseRows) {
    if (usedOrig.has(e.origIdx) || surfaceOrTrimSet.has(e.origIdx) || tripletIndices.has(e.origIdx)) continue;
    usedOrig.add(e.origIdx);
    const bal = String(nextBal++);
    nextRowEdits[e.origIdx] = { balloonNo: bal };
    orderedEntries.push({
      origIdx: e.origIdx,
      oldPos: e.oldPos,
      balloon: bal,
      parameter: e.row.parameter,
      nominal: e.row.spec,
      status: 'Auto-numbered'
    });
  }

  // Append SURFACES block with next sequential balloon
  if (surfaceEntries.length > 0) {
    surfaceEntries.forEach((e, idx) => {
      usedOrig.add(e.origIdx);
      const bal = idx === 0 ? String(nextBal) : '';
      nextRowEdits[e.origIdx] = { balloonNo: bal };
      orderedEntries.push({
        origIdx: e.origIdx,
        oldPos: e.oldPos,
        balloon: bal,
        parameter: e.row.parameter,
        nominal: e.row.spec,
        status: idx === 0 ? 'Auto-numbered' : 'Grouped'
      });
    });
    nextBal++;
  }

  // Append TRIM block with next sequential balloon
  if (trimEntries.length > 0) {
    trimEntries.forEach((e, idx) => {
      usedOrig.add(e.origIdx);
      const bal = idx === 0 ? String(nextBal) : '';
      nextRowEdits[e.origIdx] = { balloonNo: bal };
      orderedEntries.push({
        origIdx: e.origIdx,
        oldPos: e.oldPos,
        balloon: bal,
        parameter: e.row.parameter,
        nominal: e.row.spec,
        status: idx === 0 ? 'Auto-numbered' : 'Grouped'
      });
    });
    nextBal++;
  }

  // Append standard final Visual check row if not already present
  const hasVisualRow = baseRows.some((e) => /free from burr|visual/i.test(String(e.row.parameter || '')));
  if (!hasVisualRow) {
    const visualExtra = {
      srNo: 0,
      balloonNo: String(nextBal),
      parameter: 'FREE FROM BURR,DENT,DAMAGE,RUST,TOOL MARK ETC',
      spec: 'FREE FROM BURR,DENT,DAMAGE,RUST,TOOL MARK ETC',
      tolDisplay: 'NA',
      tolParsed: parseTolerance('NA'),
      isDeviationRow: false,
      isAttributeRow: true,
      specialChar: 'NA',
      instrument: 'Visual',
      values: Array.from({ length: obsColCount }, () => 'OK')
    };
    const origIdx = baseCount + nextExtraRows.length;
    nextExtraRows.push(visualExtra);
    orderedEntries.push({
      origIdx,
      oldPos: 'New',
      balloon: String(nextBal),
      parameter: visualExtra.parameter,
      nominal: visualExtra.spec,
      status: 'Added (Visual)'
    });
  }

  // Note: Unballooned extra CMM circle triplets (e.g. datum circle B, circle 4, circle 5)
  // are intentionally excluded from rowOrder when AI drawing sorting is active so they don't distort PIST %.

  bundle.aiExtraRows = nextExtraRows;
  bundle.rowEdits = { ...(bundle.rowEdits || {}), ...nextRowEdits };
  bundle.rowOrder = orderedEntries.map((o) => o.origIdx);

  const changes = orderedEntries.map((o, idx) => ({
    oldPos: o.oldPos,
    newPos: idx + 1,
    balloon: o.balloon || '—',
    parameter: o.parameter,
    nominal: o.nominal ?? '',
    status: o.status
  }));

  const matchedCount = orderedEntries.filter((o) => o.status.startsWith('Matched')).length;
  const addedCount = nextExtraRows.length;

  return {
    matchedCount,
    addedCount,
    totalItems: sortedItems.length,
    extractedItems: sortedItems,
    changes
  };
}
