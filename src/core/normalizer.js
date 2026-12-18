/**
 * Normalization utilities for ISO 6346 container numbers, dates, times,
 * container specs (size, type, shipping line, DMG), and inspector names.
 * Pure JS — works identically in Web, iPhone PWA, Android Capacitor, Electron, and Node.js.
 */

const ZERO_WIDTH_RE = /[\u200B-\u200D\uFEFF\u00A0]/g;

/**
 * Clean and normalize a container number:
 * e.g. "CAIU970569 - 4" -> "CAIU9705694", " mrsu5862283 " -> "MRSU5862283"
 */
export function normalizeContainer(raw) {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).replace(ZERO_WIDTH_RE, '').trim();
  if (!str || /^nan$|^null$|^undefined$|^n\/?a$/i.test(str)) return '';
  return str.toUpperCase().replace(/[\s\-_.]+/g, '');
}

/**
 * Standard ISO 6346 container format: 4 uppercase letters + 7 digits.
 */
export function isValidISOContainer(cleaned) {
  return /^[A-Z]{4}\d{7}$/.test(cleaned);
}

/**
 * Detect whether the original Excel container value had spaces, dashes, or casing quirks.
 */
export function hasContainerFormattingAnomaly(raw, cleaned) {
  if (!cleaned) return false;
  const original = String(raw ?? '').replace(ZERO_WIDTH_RE, '');
  return original !== cleaned;
}

/**
 * Pad number to 2 digits.
 */
function pad2(n) {
  return String(n).padStart(2, '0');
}

const MONTH_MAP = {
  jan: 1, january: 1,
  feb: 2, february: 2,
  mar: 3, march: 3,
  apr: 4, april: 4,
  may: 5,
  jun: 6, june: 6,
  jul: 7, july: 7,
  aug: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  oct: 10, october: 10,
  nov: 11, november: 11,
  dec: 12, december: 12,
};

/**
 * Convert an Excel serial date number (1900 date system) to canonical YYYY-MM-DD
 * without any local timezone drift.
 */
export function excelSerialToIsoDate(serial) {
  if (typeof serial !== 'number' || !Number.isFinite(serial) || serial < 20000 || serial > 90000) {
    return '';
  }
  // Excel epoch: 1899-12-30 UTC (accounts for Excel's 1900 leap-year bug)
  const wholeDays = Math.floor(serial);
  const utcMs = Date.UTC(1899, 11, 30) + wholeDays * 86400000;
  const d = new Date(utcMs);
  if (Number.isNaN(d.getTime())) return '';
  return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`;
}

/**
 * Normalize various date formats into canonical YYYY-MM-DD.
 */
export function normalizeDate(raw) {
  if (raw === null || raw === undefined || raw === '') return '';

  // Excel serial number
  if (typeof raw === 'number') {
    return excelSerialToIsoDate(raw);
  }

  // JS Date instance (use local calendar parts if near midnight, or UTC cleanly)
  if (raw instanceof Date) {
    if (Number.isNaN(raw.getTime())) return '';
    // SheetJS / ExcelJS dates often sit at 00:00:00 UTC or local
    const y = raw.getFullYear();
    const m = raw.getMonth() + 1;
    const d = raw.getDate();
    if (y >= 1990 && y <= 2100) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
    return '';
  }

  const str = String(raw).replace(ZERO_WIDTH_RE, ' ').trim();
  if (!str || /^nan$|^null$|^undefined$|^n\/?a$/i.test(str)) return '';

  // Pure numeric string that looks like YYYYMMDD (e.g. 20261217)
  const ymdCompact = str.match(/\b(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\b/);
  if (ymdCompact) {
    return `${ymdCompact[1]}-${ymdCompact[2]}-${ymdCompact[3]}`;
  }

  // Numeric string representing Excel serial
  if (/^\d{5}(\.\d+)?$/.test(str)) {
    return excelSerialToIsoDate(Number(str));
  }

  // YYYY-MM-DD or YYYY/MM/DD or YYYY.MM.DD (with optional time tail)
  const isoMatch = str.match(/\b(20\d{2})[-/.](\d{1,2})[-/.](\d{1,2})\b/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }

  // DD/MM/YYYY or DD-MM-YYYY or DD.MM.YYYY (Egypt / international convention)
  const dmyMatch = str.match(/\b(\d{1,2})[-/.](\d{1,2})[-/.](20\d{2})\b/);
  if (dmyMatch) {
    let p1 = Number(dmyMatch[1]);
    let p2 = Number(dmyMatch[2]);
    const y = Number(dmyMatch[3]);
    // If second part > 12, it was MM/DD/YYYY
    let d = p1;
    let m = p2;
    if (p2 > 12 && p1 <= 12) {
      m = p1;
      d = p2;
    }
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }

  // DD Mon YYYY (e.g. 17 Dec 2026)
  const dMonY = str.match(/\b(\d{1,2})[\s\-/]+([A-Za-z]{3,9})[\s\-/,]+(20\d{2})\b/);
  if (dMonY) {
    const d = Number(dMonY[1]);
    const m = MONTH_MAP[dMonY[2].toLowerCase()];
    const y = Number(dMonY[3]);
    if (m && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }

  // Mon DD, YYYY (e.g. Dec 17, 2026)
  const monDY = str.match(/\b([A-Za-z]{3,9})[\s\-/]+(\d{1,2}),?[\s\-/]+(20\d{2})\b/);
  if (monDY) {
    const m = MONTH_MAP[monDY[1].toLowerCase()];
    const d = Number(monDY[2]);
    const y = Number(monDY[3]);
    if (m && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }

  return '';
}

/**
 * Extract a YYYY-MM-DD date from a filename such as "Daily_20261217.pdf" or "Report_17-12-2026.pdf".
 */
export function extractDateFromFilename(filename) {
  if (!filename) return '';
  return normalizeDate(String(filename).replace(/[_]+/g, ' '));
}

/**
 * Normalize Excel time fraction or string to clean readable time string.
 */
export function normalizeTime(raw) {
  if (raw === null || raw === undefined || raw === '') return '';
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    const frac = raw >= 1 ? raw % 1 : raw;
    if (frac >= 0 && frac < 1) {
      const totalSeconds = Math.round(frac * 86400);
      const hh = Math.floor(totalSeconds / 3600) % 24;
      const mm = Math.floor((totalSeconds % 3600) / 60);
      const ss = totalSeconds % 60;
      return `${pad2(hh)}:${pad2(mm)}:${pad2(ss)}`;
    }
  }
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return `${pad2(raw.getHours())}:${pad2(raw.getMinutes())}:${pad2(raw.getSeconds())}`;
  }
  const str = String(raw).replace(ZERO_WIDTH_RE, ' ').trim();
  if (!str || /^nan$|^null$|^undefined$|^n\/?a$/i.test(str)) return '';
  // Normalize "06:08PM" -> "06:08 PM"
  return str.replace(/(\d{1,2}:\d{2}(?::\d{2})?)\s*(AM|PM)/i, (_, t, ap) => `${t} ${ap.toUpperCase()}`);
}

/**
 * Check if a raw cell value represents empty / missing / N/A.
 */
export function isEmptyValue(raw) {
  if (raw === null || raw === undefined) return true;
  const s = String(raw).replace(ZERO_WIDTH_RE, '').trim();
  return !s || /^nan$|^null$|^undefined$|^n\/?a$|^-+$|^none$/i.test(s);
}

/**
 * Normalize container size: "40 ft", "40ft", "40'" -> "40".
 */
export function normalizeSize(raw) {
  if (isEmptyValue(raw)) return '';
  const s = String(raw).replace(ZERO_WIDTH_RE, ' ').trim().toUpperCase();
  const m = s.match(/\b(20|40|45|10)\b/);
  if (m) return m[1];
  const compact = s.replace(/\s*FT\.?$/i, '').replace(/['"]/g, '').trim();
  return compact;
}

/**
 * Normalize container type: "H.C", "HC", "H C" -> "HC"; "D.V", "DV" -> "DV".
 */
export function normalizeType(raw) {
  if (isEmptyValue(raw)) return '';
  const s = String(raw).replace(ZERO_WIDTH_RE, '').trim().toUpperCase();
  const cleaned = s.replace(/[.\s\-_/]+/g, '');
  if (cleaned === 'HIGHCUBE') return 'HC';
  if (cleaned === 'DRYVAN') return 'DV';
  if (cleaned === 'OPENTOP') return 'OT';
  if (cleaned === 'FLATRACK') return 'FR';
  if (cleaned === 'REEFER') return 'RF';
  return cleaned;
}

/**
 * Normalize shipping line code: trim + uppercase.
 */
export function normalizeLine(raw) {
  if (isEmptyValue(raw)) return '';
  return String(raw).replace(ZERO_WIDTH_RE, ' ').trim().replace(/\s+/g, ' ').toUpperCase();
}

/**
 * Normalize DMG (Damage) status: YES / NO.
 */
export function normalizeDmg(raw) {
  if (isEmptyValue(raw)) return '';
  const s = String(raw).replace(ZERO_WIDTH_RE, '').trim().toUpperCase();
  if (/^(YES|Y|TRUE|1|DMG|DAMAGED|نعم|مصابة|مصاب)$/.test(s)) return 'YES';
  if (/^(NO|N|FALSE|0|SOUND|OK|CLEAN|لا|سليمة|سليم)$/.test(s)) return 'NO';
  return s;
}

/**
 * Normalize inspector name for display vs comparison.
 */
export function cleanInspectorDisplay(raw) {
  if (isEmptyValue(raw)) return '';
  return String(raw).replace(ZERO_WIDTH_RE, ' ').trim().replace(/\s+/g, ' ');
}

export function compactInspectorKey(raw) {
  if (isEmptyValue(raw)) return '';
  return String(raw)
    .replace(ZERO_WIDTH_RE, '')
    .toLowerCase()
    .replace(/[^a-z0-9\u0600-\u06FF]+/g, '');
}

/**
 * Compute Dice bigram similarity between two strings (0..1).
 */
function bigramDice(a, b) {
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (a.length < 2 || b.length < 2) return a === b ? 1 : 0;
  const bigramsA = new Map();
  for (let i = 0; i < a.length - 1; i++) {
    const bg = a.slice(i, i + 2);
    bigramsA.set(bg, (bigramsA.get(bg) || 0) + 1);
  }
  let matches = 0;
  for (let i = 0; i < b.length - 1; i++) {
    const bg = b.slice(i, i + 2);
    const cnt = bigramsA.get(bg) || 0;
    if (cnt > 0) {
      matches++;
      bigramsA.set(bg, cnt - 1);
    }
  }
  return (2 * matches) / (a.length - 1 + (b.length - 1));
}

/**
 * Similarity score (0..1) between two inspector names (handles spacing, casing, minor spelling differences
 * such as "MOHAMEDAYMAN" vs "mohamedayman", "MOHMED IBRAHIM" vs "Mohmed Ibrahim", "abdelrman hussien" vs "Abdelrahman Hussien").
 */
export function inspectorNameSimilarity(a, b) {
  const ka = compactInspectorKey(a);
  const kb = compactInspectorKey(b);
  if (!ka || !kb) return 0;
  if (ka === kb) return 1;
  // Exact containment boost only when lengths are reasonably close (avoid "abdelrahman" matching "abdelrmanhussien" as 1.0)
  const dice = bigramDice(ka, kb);
  if (ka.includes(kb) || kb.includes(ka)) {
    const ratio = Math.min(ka.length, kb.length) / Math.max(ka.length, kb.length);
    return Math.max(dice, 0.5 + 0.45 * ratio);
  }
  return dice;
}
