import {
  cleanInspectorDisplay,
  extractDateFromFilename,
  isEmptyValue,
  normalizeContainer,
  normalizeDate,
  normalizeDmg,
  normalizeLine,
  normalizeSize,
  normalizeTime,
  normalizeType,
} from './normalizer.js';

const KNOWN_TYPE_RE = /^(H\.?C|D\.?V|O\.?T|F\.?R|R\.?F|H\.?Q|G\.?P|D\.?C|T\.?K|P\.?F|HIGH\s*CUBE|DRY\s*VAN)$/i;
const KNOWN_SIZE_RE = /^(10|20|40|45)(\s*FT\.?|')?$/i;
const KNOWN_DMG_RE = /^(YES|NO|DAMAGED|SOUND|DMG)$/i;
const NA_RE = /^(N\/?A|-+|NONE|NULL)$/i;

/**
 * Reconstruct visual text lines from pdfjs-dist `page.getTextContent().items`.
 * Groups items with close Y coordinates (<= 3.5pt), sorts top-to-bottom and left-to-right.
 */
export function reconstructLinesFromTextItems(items) {
  if (!Array.isArray(items) || items.length === 0) return [];

  const positioned = [];
  for (const item of items) {
    if (!item || typeof item.str !== 'string') continue;
    const text = item.str.replace(/\u00A0/g, ' ');
    if (!text.trim() && !item.hasEOL) continue;
    const tx = Array.isArray(item.transform) ? item.transform : [1, 0, 0, 1, 0, 0];
    const x = tx[4] || 0;
    const y = tx[5] || 0;
    const width = typeof item.width === 'number' ? item.width : 0;
    const fontSize = Math.abs(tx[0]) || Math.abs(tx[3]) || 10;
    positioned.push({ text, x, y, width, fontSize });
  }

  // Sort top-to-bottom (descending Y in PDF coordinate space)
  positioned.sort((a, b) => b.y - a.y || a.x - b.x);

  const lineGroups = [];
  const Y_TOLERANCE = 3.5;

  for (const item of positioned) {
    let targetGroup = null;
    for (let i = lineGroups.length - 1; i >= 0; i--) {
      if (Math.abs(lineGroups[i].y - item.y) <= Y_TOLERANCE) {
        targetGroup = lineGroups[i];
        break;
      }
      if (lineGroups[i].y - item.y > Y_TOLERANCE * 2) break;
    }

    if (!targetGroup) {
      targetGroup = { y: item.y, items: [] };
      lineGroups.push(targetGroup);
    }
    targetGroup.items.push(item);
  }

  const lines = [];
  for (const group of lineGroups) {
    group.items.sort((a, b) => a.x - b.x);
    let lineStr = '';
    let prevEndX = null;

    for (const part of group.items) {
      const piece = part.text;
      if (!piece) continue;

      if (prevEndX !== null) {
        const gap = part.x - prevEndX;
        const spaceThreshold = Math.max(1.5, part.fontSize * 0.18);
        if (gap > spaceThreshold && !lineStr.endsWith(' ') && !piece.startsWith(' ')) {
          lineStr += ' ';
        }
      }
      lineStr += piece;
      prevEndX = part.x + (part.width || piece.length * (part.fontSize * 0.5));
    }

    const cleaned = lineStr.replace(/\s+/g, ' ').trim();
    if (cleaned) lines.push(cleaned);
  }

  return lines;
}

/**
 * Parse trailing fields after the container number on a PDF table row.
 * Examples:
 *   "40 H.C MSK NO 06:08PM"
 *   "40 HC COS NO 05:44 PM"
 *   "20 DV COEU NO 09:06 PM"
 *   "40 ft H.C N/A YES 08:45 PM"
 *   "N/A N/A N/A NO 07:12 PM"
 */
export function parseRowFieldsAfterContainer(afterText) {
  let remaining = String(afterText || '').trim();
  let time = '';
  let dmg = '';
  let rawDmg = '';
  let size = '';
  let rawSize = '';
  let type = '';
  let rawType = '';
  let line = '';
  let rawLine = '';

  // 1. Extract Time (e.g., 06:08PM, 05:44 PM, 18:08:00, 14:22)
  const timeMatch = remaining.match(/(\d{1,2}:\d{2}(?::\d{2})?\s*(?:AM|PM)?)\s*$/i);
  if (timeMatch) {
    time = normalizeTime(timeMatch[1]);
    remaining = remaining.slice(0, timeMatch.index).trim();
  } else {
    const anyTimeMatch = remaining.match(/\b(\d{1,2}:\d{2}(?::\d{2})?\s*(?:AM|PM))\b/i);
    if (anyTimeMatch) {
      time = normalizeTime(anyTimeMatch[1]);
      remaining = (
        remaining.slice(0, anyTimeMatch.index) +
        ' ' +
        remaining.slice(anyTimeMatch.index + anyTimeMatch[0].length)
      ).trim();
    }
  }

  // Merge "40 ft" -> "40ft" and "H . C" -> "H.C" before tokenizing
  remaining = remaining
    .replace(/\b(10|20|40|45)\s+FT\.?\b/gi, '$1ft')
    .replace(/\b([HDFOR])\s*\.\s*([CVTRF])\b/gi, '$1.$2');

  const tokens = remaining.split(/\s+/).filter(Boolean);
  if (tokens.length === 0) {
    return { size, rawSize, type, rawType, line, rawLine, dmg, rawDmg, time };
  }

  // 2. Extract DMG from end (typically right before Time)
  const lastTok = tokens[tokens.length - 1];
  if (KNOWN_DMG_RE.test(lastTok)) {
    rawDmg = lastTok;
    dmg = normalizeDmg(lastTok);
    tokens.pop();
  } else if (tokens.length >= 4 && NA_RE.test(lastTok)) {
    rawDmg = lastTok;
    dmg = '';
    tokens.pop();
  }

  // 3. Extract Size, Type, Shipping Line from remaining tokens
  // Standard PDF layout: [SIZE, TYPE, LINE] (3 tokens)
  if (tokens.length === 3) {
    const [t0, t1, t2] = tokens;
    const t0Size = KNOWN_SIZE_RE.test(t0) || NA_RE.test(t0);
    const t1Type = KNOWN_TYPE_RE.test(t1) || NA_RE.test(t1);
    const t2Type = KNOWN_TYPE_RE.test(t2);

    if (t0Size && t1Type) {
      rawSize = t0;
      size = normalizeSize(t0);
      rawType = t1;
      type = normalizeType(t1);
      rawLine = t2;
      line = normalizeLine(t2);
    } else if (t0Size && t2Type) {
      // Alternate order: [SIZE, LINE, TYPE]
      rawSize = t0;
      size = normalizeSize(t0);
      rawLine = t1;
      line = normalizeLine(t1);
      rawType = t2;
      type = normalizeType(t2);
    } else {
      rawSize = t0;
      size = normalizeSize(t0);
      rawType = t1;
      type = normalizeType(t1);
      rawLine = t2;
      line = normalizeLine(t2);
    }
  } else {
    // Flexible semantic assignment for variable column counts
    const leftovers = [];
    for (const tok of tokens) {
      if (!rawSize && KNOWN_SIZE_RE.test(tok)) {
        rawSize = tok;
        size = normalizeSize(tok);
      } else if (!rawType && KNOWN_TYPE_RE.test(tok)) {
        rawType = tok;
        type = normalizeType(tok);
      } else if (!rawDmg && KNOWN_DMG_RE.test(tok)) {
        rawDmg = tok;
        dmg = normalizeDmg(tok);
      } else {
        leftovers.push(tok);
      }
    }

    // Assign remaining tokens to shipping line (ignore pure N/A if already covered)
    const meaningfulLeftovers = leftovers.filter((t) => !NA_RE.test(t));
    if (meaningfulLeftovers.length > 0) {
      rawLine = meaningfulLeftovers.join(' ');
      line = normalizeLine(rawLine);
    } else if (leftovers.length > 0) {
      rawLine = leftovers[0];
      line = '';
    }
  }

  return {
    size,
    rawSize: isEmptyValue(rawSize) ? (NA_RE.test(rawSize) ? 'N/A' : '') : rawSize,
    type,
    rawType: isEmptyValue(rawType) ? (NA_RE.test(rawType) ? 'N/A' : '') : rawType,
    line,
    rawLine: isEmptyValue(rawLine) ? (NA_RE.test(rawLine) ? 'N/A' : '') : rawLine,
    dmg,
    rawDmg: isEmptyValue(rawDmg) ? (NA_RE.test(rawDmg) ? 'N/A' : '') : rawDmg,
    time,
  };
}

/**
 * Extract inspector name & date hints from PDF header lines (before container rows).
 */
function extractHeaderMetadata(headerLines, fileName) {
  let detectedDate = '';
  let detectedInspector = '';

  const fullHeader = headerLines.join('\n');

  // 1. Detect Date from header lines first, fallback to filename
  for (const line of headerLines) {
    const d = normalizeDate(line);
    if (d) {
      detectedDate = d;
      break;
    }
  }
  if (!detectedDate) {
    detectedDate = extractDateFromFilename(fileName);
  }

  // 2. Explicit Inspector / Surveyor / Name label in header
  const labelPatterns = [
    /(?:inspector|surveyor|checker|user|operator|المفتش|الفاحص)\s*(?:name)?\s*[:\-|]\s*([^\n|]+?)(?:\s+(?:date|total|shift|page|report|التاريخ|العدد)\b.*)?$/i,
    /(?:report\s*(?:by|for))\s*[:\-]?\s*([A-Za-z\u0600-\u06FF][A-Za-z\u0600-\u06FF\s._-]{2,40})$/i,
  ];

  for (const line of headerLines) {
    for (const pat of labelPatterns) {
      const m = line.match(pat);
      if (m && m[1]) {
        const candidate = cleanInspectorDisplay(m[1].replace(/[:\-|]+$/g, ''));
        if (candidate && candidate.length >= 3 && !/^\d+$/.test(candidate)) {
          detectedInspector = candidate;
          break;
        }
      }
    }
    if (detectedInspector) break;
  }

  // 3. Fallback: look for a clean name-like line in header (not generic headers)
  if (!detectedInspector) {
    const IGNORE_RE =
      /^(daily|report|inspection|empty|container|containers|pscchc|sealandx|date|time|total|page|no\.?|#|size|type|line|shipping|status|dmg|damage|summary|shift|terminal|port|yard|sheet)/i;
    for (const line of headerLines) {
      const cleaned = line.replace(/\b20\d{2}[-/.]\d{1,2}[-/.]\d{1,2}\b/g, '').trim();
      if (
        cleaned.length >= 4 &&
        cleaned.length <= 36 &&
        /^[A-Za-z\u0600-\u06FF][A-Za-z\u0600-\u06FF\s._-]+$/.test(cleaned) &&
        !IGNORE_RE.test(cleaned) &&
        !/container|size|type|status|time|shipping/i.test(cleaned)
      ) {
        detectedInspector = cleanInspectorDisplay(cleaned);
        break;
      }
    }
  }

  return {
    detectedDate,
    detectedInspector,
    headerText: fullHeader,
  };
}

/**
 * Pure parser taking extracted page lines -> structured PDF report object.
 */
export function parsePdfTextPages(pages, fileName = 'report.pdf') {
  const records = [];
  const headerLines = [];
  let sawFirstContainer = false;
  let totalTextChars = 0;

  // Matches ISO container numbers including optional spaces/dashes like "MRSU5862283" or "CAIU970569 - 4"
  const CONTAINER_RE = /\b([A-Z]{4})\s*-?\s*(\d{6})\s*-?\s*(\d)\b/gi;

  for (const page of pages) {
    const pageNumber = page.pageNumber;
    const lines = page.lines || [];

    for (const line of lines) {
      totalTextChars += line.length;
      const matches = [...line.matchAll(CONTAINER_RE)];

      if (matches.length === 0) {
        if (!sawFirstContainer && pageNumber === 1) {
          headerLines.push(line);
        }
        continue;
      }

      sawFirstContainer = true;

      for (let mIdx = 0; mIdx < matches.length; mIdx++) {
        const match = matches[mIdx];
        const rawContainer = match[0];
        const container = normalizeContainer(`${match[1]}${match[2]}${match[3]}`);

        const segStart = mIdx === 0 ? 0 : matches[mIdx - 1].index + matches[mIdx - 1][0].length;
        const segEnd = mIdx + 1 < matches.length ? matches[mIdx + 1].index : line.length;

        const beforeText = line.slice(segStart, match.index).trim();
        const afterText = line.slice(match.index + match[0].length, segEnd).trim();

        // Extract serial number (#) immediately before container
        let pdfNo = '';
        const noMatch = beforeText.match(/(\d{1,5})\s*[.):\-]?\s*$/);
        if (noMatch) {
          pdfNo = noMatch[1];
        }

        const parsedFields = parseRowFieldsAfterContainer(afterText);

        records.push({
          rowIndex: records.length,
          page: pageNumber,
          pdfNo,
          rawContainer,
          container,
          size: parsedFields.size,
          rawSize: parsedFields.rawSize,
          type: parsedFields.type,
          rawType: parsedFields.rawType,
          line: parsedFields.line,
          rawLine: parsedFields.rawLine,
          dmg: parsedFields.dmg,
          rawDmg: parsedFields.rawDmg,
          time: parsedFields.time,
          rawTextLine: line,
        });
      }
    }
  }

  const meta = extractHeaderMetadata(headerLines, fileName);
  const uniqueContainers = new Set(records.map((r) => r.container));

  return {
    fileName,
    pageCount: pages.length,
    totalRecords: records.length,
    uniqueCount: uniqueContainers.size,
    records,
    headerLines,
    detectedDate: meta.detectedDate,
    detectedInspector: meta.detectedInspector,
    isScannedWarning: pages.length > 0 && totalTextChars < 20,
  };
}

/**
 * Parse a PDF ArrayBuffer / Uint8Array using a provided pdfjs-dist library instance.
 * Supports an optional reusable `PDFWorker` instance (`options.worker`) so 100+ PDFs
 * in the browser reuse a single warm Web Worker instead of spawning 100 workers.
 */
export async function parsePdfWithLib(arrayBuffer, fileName, pdfjsLib, options = {}) {
  const isNodeBuffer = typeof Buffer !== 'undefined' && Buffer.isBuffer(arrayBuffer);
  const data = isNodeBuffer
    ? new Uint8Array(arrayBuffer.buffer, arrayBuffer.byteOffset, arrayBuffer.byteLength).slice()
    : arrayBuffer instanceof Uint8Array
    ? arrayBuffer
    : new Uint8Array(arrayBuffer);

  const docParams = {
    data,
    useSystemFonts: true,
    disableFontFace: true,
    isEvalSupported: false,
    stopAtErrors: false,
    verbosity: 0,
  };

  if (options.worker) {
    docParams.worker = options.worker;
  }

  const loadingTask = pdfjsLib.getDocument(docParams);
  let pdfDoc = null;

  try {
    pdfDoc = await loadingTask.promise;
    const pages = [];

    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      try {
        const textContent = await page.getTextContent();
        const lines = reconstructLinesFromTextItems(textContent.items);
        pages.push({ pageNumber: p, lines });
      } finally {
        if (typeof page.cleanup === 'function') {
          page.cleanup();
        }
      }
    }

    return parsePdfTextPages(pages, fileName);
  } finally {
    try {
      if (pdfDoc && typeof pdfDoc.cleanup === 'function') {
        await pdfDoc.cleanup();
      }
    } catch {
      // ignore cleanup errors
    }
    try {
      await loadingTask.destroy();
    } catch {
      // ignore destroy errors
    }
  }
}
