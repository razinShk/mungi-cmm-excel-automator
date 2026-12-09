import { isObservationPass, buildMinMaxFormulas } from './tolerance.js';

/**
 * Groups parsed CMM PDFs into Part Bundles automatically (Zero AI),
 * sorts each bundle's observations 1 -> N (handling out-of-order uploads like 2,3,4,5,1
 * and piece numbers like piece 6..10), and aligns every feature across pieces by matchKey!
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

    // Pick richest metadata across the 5 PDFs
    const partNumber = pickBestString(
      sortedDocs.map((d) => d.metadata.partNumber),
      (s) => (/N(?:CP|PC|C)$/i.test(s) ? 100 : 0) + s.length
    );
    const partName = pickBestString(
      sortedDocs.map((d) => d.metadata.partName).filter((n) => n && n.toUpperCase() !== partNumber.toUpperCase()),
      (s) => s.length
    ) || partNumber;
    const inspector = pickBestString(sortedDocs.map((d) => d.metadata.inspector), (s) => s.length);
    const date = pickBestString(sortedDocs.map((d) => d.metadata.date), (s) => s.length);

    // Align observations across all pieces strictly by matchKey (preserving canonical feature order)
    // Canonical order: 2D Distances/Diameters -> Feature XYZ (Circles/Slots) -> Surface Points -> Trim Points
    const featureMap = new Map();
    for (let pIdx = 0; pIdx < sortedDocs.length; pIdx++) {
      const doc = sortedDocs[pIdx];
      for (const obs of doc.observations) {
        if (!featureMap.has(obs.matchKey)) {
          featureMap.set(obs.matchKey, {
            matchKey: obs.matchKey,
            category: obs.category,
            featureName: obs.featureName,
            balloonHint: obs.balloonHint,
            control: obs.control,
            parameterLabel: obs.parameterLabel,
            nominal: obs.nominal,
            toleranceDisplay: obs.toleranceDisplay,
            tolParsed: obs.tolParsed,
            useDeviation: obs.useDeviation,
            values: new Array(sortedDocs.length).fill(null),
            rawObs: new Array(sortedDocs.length).fill(null)
          });
        }
        const entry = featureMap.get(obs.matchKey);
        entry.values[pIdx] = obs.value;
        entry.rawObs[pIdx] = obs;
      }
    }

    const categoryRank = {
      DISTANCE_2D: 1,
      FEATURE_XYZ: 2,
      SURFACES: 3,
      TRIM: 4
    };

    const alignedRows = Array.from(featureMap.values()).sort((a, b) => {
      const ra = categoryRank[a.category] || 9;
      const rb = categoryRank[b.category] || 9;
      if (ra !== rb) return ra - rb;
      // Within SURFACES or TRIM, natural sort by point number (e.g. surf pt 1 .. surf pt 37)
      if (a.category === 'SURFACES' || a.category === 'TRIM') {
        return naturalCompare(a.featureName, b.featureName);
      }
      return 0;
    });

    // Compute per-row pass/fail & per-piece PIST % preview metrics
    const pieceCount = sortedDocs.length;
    const piecePassCounts = new Array(pieceCount).fill(0);
    let totalRowsPassAll = 0;

    for (const row of alignedRows) {
      const { maxValue, minValue } = buildMinMaxFormulas(1, row.nominal, row.tolParsed, row.useDeviation);
      row.maxValue = maxValue;
      row.minValue = minValue;
      let allPass = true;
      row.piecePass = row.values.map((v, idx) => {
        const ok = isObservationPass(v, minValue, maxValue);
        if (ok) piecePassCounts[idx]++;
        else allPass = false;
        return ok;
      });
      row.remark = allPass ? 'OK' : 'NOT OK';
      if (allPass) totalRowsPassAll++;
    }

    const totalParams = alignedRows.length;
    const piecePistPct = piecePassCounts.map((c) =>
      totalParams > 0 ? Number(((c / totalParams) * 100).toFixed(2)) : 100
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
    if (a.metadata.filePieceIndex !== null && b.metadata.filePieceIndex !== null && a.metadata.filePieceIndex !== b.metadata.filePieceIndex) {
      return a.metadata.filePieceIndex - b.metadata.filePieceIndex;
    }
    if (a.metadata.pdfPieceNum !== null && b.metadata.pdfPieceNum !== null && a.metadata.pdfPieceNum !== b.metadata.pdfPieceNum) {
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
