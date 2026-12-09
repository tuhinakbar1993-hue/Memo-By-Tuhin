/**
 * Parses a numeric string tolerating Indian/Bangladeshi comma grouping (e.g., 1,00,000.00),
 * currency prefixes/suffixes (Tk., BDT, /-), whitespace, and parentheses for negatives.
 */
export function parseIndianNumber(raw: string | number | null | undefined): number | null {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }

  let s = String(raw).trim();
  if (!s || s.startsWith('=')) return null;

  // Normalize Unicode minus/dash characters to ASCII hyphen-minus
  s = s.replace(/[\u2212\u2013\u2014]/g, '-');

  // Strip currency markers, trailing /-, commas, and whitespace first so "(49,730.27)" with "Tk." still parses
  s = s
    .replace(/BDT|Tk\.?|TAKA/gi, '')
    .replace(/\/-/g, '')
    .replace(/,/g, '')
    .replace(/\s+/g, '')
    .trim();

  if (s === '-' || s === '' || /^n\/?a$/i.test(s) || /^nil$/i.test(s)) {
    return null;
  }

  let isNegative = false;
  if (s.startsWith('-(') && s.endsWith(')')) {
    isNegative = true;
    s = s.slice(2, -1).trim();
  } else if (s.startsWith('(') && s.endsWith(')')) {
    isNegative = true;
    s = s.slice(1, -1).trim();
  } else if (s.endsWith('-') && !s.startsWith('-')) {
    isNegative = true;
    s = s.slice(0, -1).trim();
  }

  if (!s || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(s)) {
    return null;
  }

  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const signed = isNegative ? -Math.abs(num) : num;
  return Object.is(signed, -0) ? 0 : signed;
}

/**
 * Converts a BDT amount to Million BDT rounded strictly to 4 decimal places,
 * preserving negative signs with symmetric half-away-from-zero rounding.
 */
export function bdtToMillionStr(bdtAmount: number | null | undefined): string {
  if (bdtAmount === null || bdtAmount === undefined || !Number.isFinite(bdtAmount)) {
    return '';
  }
  return formatMillionNumber(bdtAmount / 1_000_000);
}

/**
 * Formats a numeric Million BDT value to 4 decimal places with symmetric rounding.
 */
export function formatMillionNumber(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '';
  const sign = val < 0 ? -1 : 1;
  const rounded = sign * (Math.round((Math.abs(val) + Number.EPSILON) * 10000) / 10000);
  const normalized = Object.is(rounded, -0) ? 0 : rounded;
  return normalized.toFixed(4);
}

/**
 * Formats a clean numeric Million BDT string (e.g. "0.50", "-0.05", "(0.05)", "0.50 Million")
 * to 4 decimal places, while preserving non-numeric labels (e.g. "N/A", "Nil", "-") untouched.
 */
export function formatMillionString(raw: string | null | undefined): string {
  const s = (raw ?? '').trim();
  if (!s) return '';

  const numOnly = s.match(
    /^(?:[-+\u2212\u2013]?(?:\d+(?:,\d+)*(?:\.\d+)?|\.\d+)|\((?:\d+(?:,\d+)*(?:\.\d+)?|\.\d+)\))$/
  );
  if (numOnly) {
    const parsed = parseIndianNumber(s);
    if (parsed !== null) return formatMillionNumber(parsed);
  }

  const numWithSuffix = s.match(
    /^([-+\u2212\u2013]?(?:\d+(?:,\d+)*(?:\.\d+)?|\.\d+)|\((?:\d+(?:,\d+)*(?:\.\d+)?|\.\d+)\))(\s*(?:million|mn|m)\.?)$/i
  );
  if (numWithSuffix) {
    const parsed = parseIndianNumber(numWithSuffix[1]);
    if (parsed !== null) return `${formatMillionNumber(parsed)}${numWithSuffix[2]}`;
  }

  return s;
}

/**
 * Normalizes a string extracted from a document that may be blank or whitespace.
 */
export function cleanText(val: string | null | undefined): string {
  return (val ?? '').replace(/\s+/g, ' ').trim();
}
