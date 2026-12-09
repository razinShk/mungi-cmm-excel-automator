import { isObservationPass, buildMinMaxFormulas, round4 } from './tolerance.js';

/**
 * Groups parsed CMM PDFs into Part Bundles automatically (Zero AI),
 * sorts each bundle's observations 1 -> N (handling out-of-order uploads like 2,3,4,5,1
 * and piece numbers like piece 6..10), aligns features across pieces, coalesces
 * mid-batch renamed points by 3D nominal coordinates, and builds 3D feature geometry!
 */
export function groupPdfsIntoBundles(parsedPdfs) {
  const groupsMap = new Map();

  for (const doc of parsedPdfs) {
    const key = doc.metadata.partKey || 'UNKNOWN_PART';
    if (!groupsMap.has(key)) {
      groupsMap.set(key, []);
    }
    groupsMap.get(key).push(doc);
  }

  const bundles = [];

  for (const [partKey, docs] of groupsMap.entries()) {
    const sortedDocs = sortBundlePieces(docs);
    const pieceCount = sortedDocs.length;

    const partNumber = pickBestString(
      sortedDocs.map((d) => d.metadata.partNumber),
      (s) => (/N(?:CP|PC|C)$/i.test(s) ? 100 : 0) + s.length
    );
    const partName =
      pickBestString(
        sortedDocs
          .map((d) => d.metadata.partName)
          .filter((n) => n && n.toUpperCase() !== partNumber.toUpperCase()),
        (s) => s.length
      ) || partNumber;
    const inspector = pickBestString(sortedDocs.map((d) => d.metadata.inspector), (s) => s.length);
    const date = pickBestString(sortedDocs.map((d) => d.metadata.date), (s) => s.length);

    const featureMap = new Map();
    let insertionOrder = 0;

    for (let pIdx = 0; pIdx < pieceCount; pIdx++) {
      const doc = sortedDocs[pIdx];
      for (const obs of doc.observations) {
        if (!featureMap.has(obs.matchKey)) {
          featureMap.set(obs.matchKey, {
            orderIndex: insertionOrder++,
            matchKey: obs.matchKey,
            category: obs.category,
            featureName: obs.featureName,
            altFeatureNames: [obs.featureName],
            balloonHint: obs.balloonHint,
            balloonHints: obs.balloonHints || (obs.balloonHint ? [obs.balloonHint] : []),
            control: obs.control,
            parameterLabel: obs.parameterLabel,
            nominal: obs.nominal,
            toleranceDisplay: obs.toleranceDisplay,
            tolParsed: obs.tolParsed,
            useDeviation: obs.useDeviation,
            isGdntZone: Boolean(obs.isGdntZone),
            pageIndex: obs.pageIndex || 1,
            pageGroupLabel: obs.pageGroupLabel || '',
            nomXYZ: obs.nomXYZ || null,
            measXYZPerPiece: new Array(pieceCount).fill(null),
            values: new Array(pieceCount).fill(null),
            rawObs: new Array(pieceCount).fill(null)
          });
        }
        const entry = featureMap.get(obs.matchKey);
        entry.values[pIdx] = obs.value;
        entry.rawObs[pIdx] = obs;
        if (obs.nomXYZ && !entry.nomXYZ) entry.nomXYZ = obs.nomXYZ;
        if (obs.measXYZ) entry.measXYZPerPiece[pIdx] = obs.measXYZ;
        if (obs.pageGroupLabel && !entry.pageGroupLabel) entry.pageGroupLabel = obs.pageGroupLabel;
      }
    }

    // Coalesce complementary mid-batch renamed SURFACES / TRIM points (e.g. trim pt 1..8 in pcs 1-2 -> surf pt 15..20 in pcs 3-5)
    const { activeRows, orphanDeviationRows } = coalesceRenamedDeviationPoints(
      Array.from(featureMap.values()),
      pieceCount
    );

    const categoryRank = {
      GDNT_POS: 1,
      DISTANCE_2D: 2,
      FEATURE_XYZ: 3,
      SURFACES: 4,
      TRIM: 5
    };

    const alignedRows = activeRows.sort((a, b) => {
      const ra = categoryRank[a.category] || 9;
      const rb = categoryRank[b.category] || 9;
      if (ra !== rb) return ra - rb;
      if (a.category === 'SURFACES' || a.category === 'TRIM') {
        if (a.pageIndex !== b.pageIndex) return a.pageIndex - b.pageIndex;
        return naturalCompare(a.featureName, b.featureName);
      }
      return a.orderIndex - b.orderIndex;
    });

    // Extract 3D features & planar surface clusters for CAD Derived Distance solving!
    const features3D = extractBundle3DFeatures(alignedRows, pieceCount);

    // Compute per-row pass/fail & per-piece PIST % preview metrics
    const piecePassCounts = new Array(pieceCount).fill(0);
    const pieceEvalCounts = new Array(pieceCount).fill(0);
    let totalRowsPassAll = 0;

    for (const row of alignedRows) {
      const { maxValue, minValue } = buildMinMaxFormulas(1, row.nominal, row.tolParsed, row.useDeviation);
      row.maxValue = maxValue;
      row.minValue = minValue;
      let allPass = true;
      row.piecePass = row.values.map((v, idx) => {
        if (v === null || v === undefined || v === '') return true;
        pieceEvalCounts[idx]++;
        const ok = isObservationPass(v, minValue, maxValue);
        if (ok) piecePassCounts[idx]++;
        else allPass = false;
        return ok;
      });
      row.remark = allPass ? 'OK' : 'NOT OK';
      if (allPass) totalRowsPassAll++;
    }

    const totalParams = alignedRows.length;
    const piecePistPct = piecePassCounts.map((c, idx) =>
      pieceEvalCounts[idx] > 0 ? Number(((c / pieceEvalCounts[idx]) * 100).toFixed(2)) : 100
    );
    const avgPistPct =
      piecePistPct.length > 0
        ? Number((piecePistPct.reduce((s, v) => s + v, 0) / piecePistPct.length).toFixed(2))
        : 100;

    bundles.push({
      partKey,
      partNumber,
      partName,
      inspector,
      date,
      docs: sortedDocs,
      pieceCount,
      alignedRows,
      orphanDeviationRows,
      features3D,
      stats: {
        totalParams,
        totalRowsPassAll,
        totalRowsFail: totalParams - totalRowsPassAll,
        piecePassCounts,
        piecePistPct,
        avgPistPct
      },
      matchedTemplate: null
    });
  }

  bundles.sort((a, b) => naturalCompare(a.partNumber, b.partNumber));
  return bundles;
}

function dist3D(a, b) {
  if (!a || !b) return Infinity;
  return Math.hypot(a.X - b.X, a.Y - b.Y, a.Z - b.Z);
}

/**
 * Pairs complementary partial SURFACES/TRIM rows across pieces by 3D nominal proximity
 * (e.g. when Pieces 1-2 name a point "trim pt 1" and Pieces 3-5 rename the same point "surf pt 15"),
 * and separates discontinued 1-or-2-piece orphan points when a page already has full 5/5 coverage.
 */
function coalesceRenamedDeviationPoints(rows, pieceCount) {
  if (pieceCount <= 1) return { activeRows: rows, orphanDeviationRows: [] };

  const isDev = (r) => r.category === 'SURFACES' || r.category === 'TRIM';
  const countFilled = (r) => r.values.filter((v) => v !== null && v !== undefined).length;
  const areComplementary = (a, b) => {
    let anyA = false;
    let anyB = false;
    for (let k = 0; k < pieceCount; k++) {
      const hasA = a.values[k] !== null && a.values[k] !== undefined;
      const hasB = b.values[k] !== null && b.values[k] !== undefined;
      if (hasA && hasB) return false;
      if (hasA) anyA = true;
      if (hasB) anyB = true;
    }
    return anyA && anyB;
  };

  const devPartial = rows.filter((r) => isDev(r) && countFilled(r) < pieceCount && r.nomXYZ);
  const candidatePairs = [];

  for (let i = 0; i < devPartial.length; i++) {
    for (let j = i + 1; j < devPartial.length; j++) {
      const a = devPartial[i];
      const b = devPartial[j];
      if (!areComplementary(a, b)) continue;
      // Must share same pageGroupLabel (if both have one) or same pageIndex
      if (a.pageGroupLabel && b.pageGroupLabel && a.pageGroupLabel !== b.pageGroupLabel) continue;
      if (!a.pageGroupLabel && !b.pageGroupLabel && a.pageIndex !== b.pageIndex) continue;

      const d = dist3D(a.nomXYZ, b.nomXYZ);
      if (d <= 12.5) {
        candidatePairs.push({ a, b, d });
      }
    }
  }

  candidatePairs.sort((x, y) => x.d - y.d);
  const removed = new Set();

  for (const { a, b } of candidatePairs) {
    if (removed.has(a) || removed.has(b)) continue;
    if (!areComplementary(a, b)) continue;

    // Merge b into a (preferring whichever has tighter tolerance or keeping primary metadata)
    const filledA = countFilled(a);
    const filledB = countFilled(b);
    const primary = filledB > filledA ? b : a;
    const secondary = primary === b ? a : b;

    for (let k = 0; k < pieceCount; k++) {
      if (primary.values[k] === null && secondary.values[k] !== null) {
        primary.values[k] = secondary.values[k];
        primary.rawObs[k] = secondary.rawObs[k];
        if (secondary.measXYZPerPiece[k]) {
          primary.measXYZPerPiece[k] = secondary.measXYZPerPiece[k];
        }
      }
    }
    primary.altFeatureNames = Array.from(
      new Set([...(primary.altFeatureNames || [primary.featureName]), ...(secondary.altFeatureNames || [secondary.featureName])])
    );
    // Keep tighter tolerance if the two sub-batches had ±0.4 vs ±0.5 on the same view
    if (
      primary.tolParsed?.valid &&
      secondary.tolParsed?.valid &&
      Math.abs(secondary.tolParsed.upperDelta) < Math.abs(primary.tolParsed.upperDelta)
    ) {
      primary.tolParsed = secondary.tolParsed;
      primary.toleranceDisplay = secondary.toleranceDisplay;
    }
    removed.add(secondary);
  }

  const remaining = rows.filter((r) => !removed.has(r));

  // Separate discontinued partial orphan points (e.g. measured in <= 40% of pieces on a page where other points have 100% coverage)
  const fullPages = new Set(
    remaining
      .filter((r) => isDev(r) && countFilled(r) === pieceCount)
      .map((r) => `${ r.pageIndex }::${ r.pageGroupLabel }`)
  );

  const activeRows = [];
  const orphanDeviationRows = [];

  for (const r of remaining) {
    const pageKey = `${ r.pageIndex }::${ r.pageGroupLabel }`;
    if (isDev(r) && countFilled(r) <= Math.floor(pieceCount * 0.45) && fullPages.has(pageKey)) {
      orphanDeviationRows.push(r);
    } else {
      activeRows.push(r);
    }
  }

  return { activeRows, orphanDeviationRows };
}

/**
 * Extracts 3D feature centers (from [X, Y, Z] triplets) and planar surface-point clusters
 * so inter-feature X / Y / Z / 3D distances not explicitly printed in short Type-A PDFs
 * can be computed deterministically to 0.001 mm!
 */
export function extractBundle3DFeatures(alignedRows, pieceCount) {
  const features = [];

  // 1. Collect [X, Y, Z] feature triplets
  const byFeat = new Map();
  for (const r of alignedRows) {
    if (r.category !== 'FEATURE_XYZ') continue;
    if (!byFeat.has(r.featureName)) {
      byFeat.set(r.featureName, {});
    }
    byFeat.get(r.featureName)[r.parameterLabel.toUpperCase()] = r;
  }

  for (const [fname, axes] of byFeat.entries()) {
    if (axes.X && axes.Y && axes.Z) {
      const nom = {
        X: axes.X.nominal,
        Y: axes.Y.nominal,
        Z: axes.Z.nominal
      };
      if (nom.X === null || nom.Y === null || nom.Z === null) continue;
      const meas = [];
      for (let k = 0; k < pieceCount; k++) {
        const mx = axes.X.values[k];
        const my = axes.Y.values[k];
        const mz = axes.Z.values[k];
        meas.push(
          mx !== null && my !== null && mz !== null ? { X: mx, Y: my, Z: mz } : null
        );
      }
      features.push({
        name: fname,
        kind: 'POINT3D',
        balloonHints: axes.X.balloonHints || [],
        nom,
        meas,
        rows: [axes.X, axes.Y, axes.Z]
      });
    }
  }

  // 2. Collect planar surface clusters (>= 2 surface points sharing identical nomX, nomY, or nomZ within 0.003 mm)
  const surfWithXYZ = alignedRows.filter(
    (r) =>
      r.category === 'SURFACES' &&
      r.nomXYZ &&
      r.measXYZPerPiece &&
      r.measXYZPerPiece.every((m) => m !== null)
  );

  for (const axis of ['X', 'Y', 'Z']) {
    const buckets = [];
    for (const r of surfWithXYZ) {
      const nv = r.nomXYZ[axis];
      let bucket = buckets.find((b) => Math.abs(b.nomVal - nv) <= 0.003);
      if (!bucket) {
        bucket = { nomVal: nv, rows: [] };
        buckets.push(bucket);
      }
      bucket.rows.push(r);
    }
    for (const b of buckets) {
      if (b.rows.length >= 2) {
        const measAxis = [];
        for (let k = 0; k < pieceCount; k++) {
          const avg =
            b.rows.reduce((sum, r) => sum + r.measXYZPerPiece[k][axis], 0) / b.rows.length;
          measAxis.push(round4(avg));
        }
        features.push({
          name: `plane_${ axis }_${ b.nomVal.toFixed(3) }`,
          kind: 'PLANE1D',
          axis,
          balloonHints: [],
          nom: { [axis]: b.nomVal },
          meas: measAxis.map((v) => ({ [axis]: v })),
          rows: b.rows
        });
      }
    }
  }

  return features;
}

function sortBundlePieces(docs) {
  const copy = [...docs];
  const allHaveDistinctFileIdx =
    copy.every((d) => d.metadata.filePieceIndex !== null) &&
    new Set(copy.map((d) => d.metadata.filePieceIndex)).size === copy.length;

  const allHaveDistinctPdfPiece =
    copy.every((d) => d.metadata.pdfPieceNum !== null) &&
    new Set(copy.map((d) => d.metadata.pdfPieceNum)).size === copy.length;

  copy.sort((a, b) => {
    if (allHaveDistinctFileIdx) {
      return a.metadata.filePieceIndex - b.metadata.filePieceIndex;
    }
    if (allHaveDistinctPdfPiece) {
      return a.metadata.pdfPieceNum - b.metadata.pdfPieceNum;
    }
    if (
      a.metadata.filePieceIndex !== null &&
      b.metadata.filePieceIndex !== null &&
      a.metadata.filePieceIndex !== b.metadata.filePieceIndex
    ) {
      return a.metadata.filePieceIndex - b.metadata.filePieceIndex;
    }
    if (
      a.metadata.pdfPieceNum !== null &&
      b.metadata.pdfPieceNum !== null &&
      a.metadata.pdfPieceNum !== b.metadata.pdfPieceNum
    ) {
      return a.metadata.pdfPieceNum - b.metadata.pdfPieceNum;
    }
    return naturalCompare(a.fileName, b.fileName);
  });
  return copy;
}

function pickBestString(arr, scoreFn) {
  const clean = arr.map((s) => String(s || '').trim()).filter(Boolean);
  if (!clean.length) return '';
  clean.sort((a, b) => scoreFn(b) - scoreFn(a));
  return clean[0];
}

export function naturalCompare(a, b) {
  return String(a || '').localeCompare(String(b || ''), undefined, {
    numeric: true,
    sensitivity: 'base'
  });
}
