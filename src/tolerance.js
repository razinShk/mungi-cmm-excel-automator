/**
 * Deterministic tolerance parser & specification limit calculator.
 * Zero AI — handles symmetric (±0.25), bilateral (+0.200/0.000, 0.000/-0.200, +0.3/-0.1),
 * unilateral (+0.2, 0.2, -0.2), and GD&T 0..Max zone tolerances (e.g. True Position 0.500 A B)
 * for both Nominal-based dimensions and Deviation-based points (Surface / Trim).
 */

export function cleanNumber(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  const s = String(val).trim().replace(/,/g, '');
  if (!s || /^(NA|N\/A|OK|N\.?OK|NOT\s*OK|-+)$/i.test(s)) return null;
  const m = s.match(/^[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?$/);
  if (!m) return null;
  const num = Number(s);
  return Number.isFinite(num) ? num : null;
}

/**
 * Parses a tolerance string (and optional spec/nominal) into { upperDelta, lowerDelta, display, valid, isZoneZeroToMax }.
 */
export function parseTolerance(tolRaw, isDeviationRow = false, specRaw = null, isGdntZone = false) {
  const raw = String(tolRaw ?? '').trim();

  if (isGdntZone) {
    const zone = cleanNumber(raw) ?? cleanNumber(specRaw);
    if (zone !== null && zone > 0) {
      return {
        upperDelta: 0,
        lowerDelta: -Math.abs(zone),
        zoneMax: Math.abs(zone),
        display: `${ trimZeros(Math.abs(zone)) }`,
        valid: true,
        isZoneZeroToMax: true
      };
    }
  }

  if (!raw || /^(NA|N\/A|kg|mm|-)$/i.test(raw)) {
    if (isDeviationRow && specRaw !== null && specRaw !== undefined && specRaw !== '') {
      const sp = cleanNumber(specRaw);
      if (sp !== null && sp > 0) {
        // Note: In Mungi templates, D=1.0 or D=0.8 on a TRIM/sarfe row with blank Tol is often full profile band (1.0 -> ±0.5, 0.8 -> ±0.4, 0.6 -> ±0.3)
        const half = sp >= 0.6 ? round4(sp / 2) : sp;
        return {
          upperDelta: half,
          lowerDelta: -half,
          display: `±${ trimZeros(half) }`,
          valid: true
        };
      }
    }
    return { upperDelta: null, lowerDelta: null, display: raw || 'NA', valid: false };
  }

  const normalized = raw
    .replace(/\+\/-|\+-/g, '±')
    .replace(/\s+/g, '');

  // 0. Explicit 0..Max range: "0..0.5"
  const zeroZoneMatch = normalized.match(/^0(?:\.0+)?\.\.(\d*\.?\d+)$/);
  if (zeroZoneMatch) {
    const z = Math.abs(Number(zeroZoneMatch[1]));
    return {
      upperDelta: 0,
      lowerDelta: -z,
      zoneMax: z,
      display: `0..${ trimZeros(z) }`,
      valid: true,
      isZoneZeroToMax: true
    };
  }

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
        lowerDelta: val,
        display: `${ trimZeros(val) }`,
        valid: true
      };
    }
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

  if (tolParsed.isZoneZeroToMax) {
    const zMax = round4(tolParsed.zoneMax ?? (nominalVal !== null ? Number(nominalVal) : 0));
    return {
      maxFormula: null,
      minFormula: null,
      maxValue: zMax,
      minValue: 0
    };
  }

  const { upperDelta, lowerDelta } = tolParsed;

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
    if (s === 'NOT OK' || s === 'N.OK' || s === 'NOK' || s === 'FAIL' || s === 'NG') return false;
  }
  const num = cleanNumber(val);
  if (num === null) return true;
  if (minVal !== null && maxVal !== null) {
    const lo = Math.min(minVal, maxVal);
    const hi = Math.max(minVal, maxVal);
    return num >= lo - 1e-6 && num <= hi + 1e-6;
  }
  return true;
}
