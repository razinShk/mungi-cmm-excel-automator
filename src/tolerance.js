/**
 * Deterministic tolerance parser & specification limit calculator.
 * Zero AI — handles symmetric (±0.25), bilateral (+0.200/0.000, 0.000/-0.200, +0.3/-0.1),
 * and unilateral (+0.2, 0.2, -0.2) tolerances for both Nominal-based dimensions
 * and Deviation-based points (Surface / Trim).
 */

export function cleanNumber(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  const s = String(val).trim().replace(/,/g, '');
  if (!s || /^(NA|N\/A|OK|NOT\s*OK|-+)$/i.test(s)) return null;
  const m = s.match(/^[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?$/);
  if (!m) return null;
  const num = Number(s);
  return Number.isFinite(num) ? num : null;
}

/**
 * Parses a tolerance string (and optional spec/nominal) into { upperDelta, lowerDelta, display, kind }.
 * Examples:
 *   "±0.250"      -> { upperDelta: +0.25, lowerDelta: -0.25, display: "±0.25" }
 *   "+0.200/0.000"-> { upperDelta: +0.2,  lowerDelta:  0,    display: "+0.2/0" }
 *   "0.000/-0.200"-> { upperDelta:  0,    lowerDelta: -0.2,  display: "0/-0.2" }
 *   "+0.2" / "0.2"-> { upperDelta: +0.2,  lowerDelta:  0,    display: "+0.2" }
 *   "-0.2"        -> { upperDelta:  0,    lowerDelta: -0.2,  display: "-0.2" }
 */
export function parseTolerance(tolRaw, isDeviationRow = false, specRaw = null) {
  const raw = String(tolRaw ?? '').trim();
  if (!raw || /^(NA|N\/A|kg|mm|-)$/i.test(raw)) {
    // Check if deviation row placed tolerance in Specification column (e.g. D12=0.5 or 0.6 in some sheets)
    if (isDeviationRow && specRaw !== null && specRaw !== undefined && specRaw !== '') {
      const sp = cleanNumber(specRaw);
      if (sp !== null && sp > 0) {
        return {
          upperDelta: sp,
          lowerDelta: -sp,
          display: `±${ trimZeros(sp) }`,
          valid: true
        };
      }
    }
    return { upperDelta: null, lowerDelta: null, display: raw || 'NA', valid: false };
  }

  const normalized = raw
    .replace(/\+\/-|\+-/g, '±')
    .replace(/\s+/g, '');

  // 1. Symmetric: ±0.250
  const symMatch = normalized.match(/^±(\d*\.?\d+)$/);
  if (symMatch) {
    const v = Math.abs(Number(symMatch[1]));
    return {
      upperDelta: v,
      lowerDelta: -v,
      display: `±${ trimZeros(v) }`,
      valid: true
    };
  }

  // 2. Asymmetric slash: +0.200/0.000, 0.000/-0.200, +0.5/-0.2
  const slashMatch = normalized.match(/^([-+]?\d*\.?\d+)\/([-+]?\d*\.?\d+)$/);
  if (slashMatch) {
    const a = Number(slashMatch[1]);
    const b = Number(slashMatch[2]);
    const hi = Math.max(a, b);
    const lo = Math.min(a, b);
    const hiStr = hi > 0 ? `+${ trimZeros(hi) }` : `${ trimZeros(hi) }`;
    const loStr = lo > 0 ? `+${ trimZeros(lo) }` : `${ trimZeros(lo) }`;
    return {
      upperDelta: hi,
      lowerDelta: lo,
      display: hi === -lo && hi > 0 ? `±${ trimZeros(hi) }` : `${ hiStr }/${ loStr }`,
      valid: true
    };
  }

  // 3. Single number tolerance: "-0.2", "+0.2", "0.2"
  const singleMatch = normalized.match(/^([-+]?\d*\.?\d+)$/);
  if (singleMatch) {
    const val = Number(singleMatch[1]);
    if (isDeviationRow) {
      const absV = Math.abs(val);
      return {
        upperDelta: absV,
        lowerDelta: -absV,
        display: `±${ trimZeros(absV) }`,
        valid: true
      };
    }
    if (normalized.startsWith('-')) {
      return {
        upperDelta: 0,
        lowerDelta: val, // negative
        display: `${ trimZeros(val) }`,
        valid: true
      };
    }
    // Positive unilateral e.g. "0.2" or "+0.2" -> [Nom, Nom + 0.2] (matches Excel Row 18: D18=6, E18=0.2 -> Max=D18+0.2, Min=D18)
    return {
      upperDelta: Math.abs(val),
      lowerDelta: 0,
      display: `+${ trimZeros(Math.abs(val)) }`,
      valid: true
    };
  }

  return { upperDelta: null, lowerDelta: null, display: raw, valid: false };
}

export function trimZeros(num) {
  if (num === null || num === undefined || !Number.isFinite(num)) return '';
  return Number(num.toFixed(4)).toString();
}

/**
 * Builds Excel formula strings (and fallback numeric values) for Max (Col N) and Min (Col O).
 */
export function buildMinMaxFormulas(rowIndex, nominalVal, tolParsed, isDeviationRow) {
  if (!tolParsed || !tolParsed.valid) {
    return { maxFormula: null, minFormula: null, maxValue: null, minValue: null };
  }

  const { upperDelta, lowerDelta } = tolParsed;

  // For Surface / Trim points (where Observation is Deviation and Nominal cell D is blank or band):
  // Max = +upperDelta, Min = lowerDelta (e.g. +0.5 and -0.5)
  if (isDeviationRow || nominalVal === null || nominalVal === undefined || nominalVal === '') {
    return {
      maxFormula: null,
      minFormula: null,
      maxValue: round4(upperDelta),
      minValue: round4(lowerDelta)
    };
  }

  const nom = Number(nominalVal);
  const maxVal = round4(nom + upperDelta);
  const minVal = round4(nom + lowerDelta);

  const maxFormula =
    upperDelta === 0
      ? `D${ rowIndex }`
      : upperDelta > 0
        ? `D${ rowIndex }+${ trimZeros(upperDelta) }`
        : `D${ rowIndex }-${ trimZeros(Math.abs(upperDelta)) }`;

  const minFormula =
    lowerDelta === 0
      ? `D${ rowIndex }`
      : lowerDelta > 0
        ? `D${ rowIndex }+${ trimZeros(lowerDelta) }`
        : `D${ rowIndex }-${ trimZeros(Math.abs(lowerDelta)) }`;

  return {
    maxFormula,
    minFormula,
    maxValue: maxVal,
    minValue: minVal
  };
}

export function round4(n) {
  return Math.round((Number(n) + Number.EPSILON) * 10000) / 10000;
}

export function isObservationPass(val, minVal, maxVal) {
  if (typeof val === 'string') {
    const s = val.trim().toUpperCase();
    if (s === 'OK' || s === 'PASS') return true;
    if (s === 'NOT OK' || s === 'FAIL' || s === 'NG') return false;
  }
  const num = cleanNumber(val);
  if (num === null) return true; // blank or non-applicable
  if (minVal !== null && maxVal !== null) {
    return num >= minVal - 1e-6 && num <= maxVal + 1e-6;
  }
  return true;
}
