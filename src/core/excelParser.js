import * as XLSX from 'xlsx';
import {
  cleanInspectorDisplay,
  compactInspectorKey,
  hasContainerFormattingAnomaly,
  isEmptyValue,
  isValidISOContainer,
  normalizeContainer,
  normalizeDate,
  normalizeDmg,
  normalizeLine,
  normalizeSize,
  normalizeTime,
  normalizeType,
} from './normalizer.js';

/**
 * Column header aliases for automatic column mapping across monthly & Arabic/English sheets.
 */
const COLUMN_ALIASES = {
  serial: ['no.', 'no', '#', 'sr', 'sr.', 's.n', 'sn', 'م', 'مسلسل', 'الرقم'],
  container: [
    'container no',
    'container no.',
    'container number',
    'container',
    'container_no',
    'container n',
    'cntr no',
    'cntr',
    'رقم الحاوية',
    'الحاوية',
    'conv',
  ],
  size: ['size', 'cont_size', 'cont size', 'المقاس', 'مقاس'],
  line: ['shipping line', 'line', 'shipping_line', 'operator', 'carrier', 'الخط الملاحي', 'الخط'],
  type: ['type', 'cont_type', 'cont type', 'النوع', 'نوع'],
  location: ['location', 'yard', 'place', 'مكان التخزين', 'الموقع'],
  date: ['date', 'inspection date', 'insp date', 'التاريخ', 'تاريخ', 'يومية'],
  time: ['time', 'insp time', 'الوقت', 'وقت'],
  inspector: ['inspector', 'surveyor', 'checker', 'inspector name', 'المفتش', 'الفاحص'],
  dmg: ['dmg', 'damage', 'damaged', 'dmg?', 'مصابة ؟', 'مصابة', 'اصابة', 'الإصابة'],
  dmgDesc: ['dmg_description', 'dmg description', 'damage description', 'description', 'وصف الاصابات', 'وصف الإصابة'],
  status: ['status', 'الحالة'],
  grade: ['grade', 'الدرجة'],
  reviewedBy: ['reviewed by', 'reviewer', 'reviewed_by', 'المراجع'],
  picsLoc: ['pics-loc', 'pics', 'photos', 'images', 'link', 'الصور'],
};

function cleanHeader(h) {
  if (h === null || h === undefined) return '';
  return String(h)
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, ' ')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

/**
 * Auto-map headers array -> fieldName -> columnIndex.
 */
export function autoMapColumns(headers) {
  const mapping = {
    serial: -1,
    container: -1,
    size: -1,
    line: -1,
    type: -1,
    location: -1,
    date: -1,
    time: -1,
    inspector: -1,
    dmg: -1,
    dmgDesc: -1,
    status: -1,
    grade: -1,
    reviewedBy: -1,
    picsLoc: -1,
  };

  const normalizedHeaders = headers.map((h) => cleanHeader(h));
  const usedIndices = new Set();

  // Exact match pass first
  for (const [field, aliases] of Object.entries(COLUMN_ALIASES)) {
    for (const alias of aliases) {
      const idx = normalizedHeaders.findIndex((h, i) => !usedIndices.has(i) && h === alias);
      if (idx !== -1) {
        mapping[field] = idx;
        usedIndices.add(idx);
        break;
      }
    }
  }

  // Substring fallback pass for unmapped critical fields
  for (const [field, aliases] of Object.entries(COLUMN_ALIASES)) {
    if (mapping[field] !== -1) continue;
    for (const alias of aliases) {
      if (alias.length < 3) continue;
      const idx = normalizedHeaders.findIndex(
        (h, i) => !usedIndices.has(i) && h.includes(alias)
      );
      if (idx !== -1) {
        mapping[field] = idx;
        usedIndices.add(idx);
        break;
      }
    }
  }

  return mapping;
}

/**
 * Scan first 10 rows of a 2D sheet matrix to find the most likely header row.
 */
function detectHeaderRow(matrix) {
  let bestRowIdx = 0;
  let bestScore = -1;
  let bestMapping = null;
  const maxScan = Math.min(matrix.length, 10);

  for (let r = 0; r < maxScan; r++) {
    const row = matrix[r] || [];
    const mapping = autoMapColumns(row);
    let score = 0;
    if (mapping.container !== -1) score += 40;
    if (mapping.date !== -1) score += 25;
    if (mapping.inspector !== -1) score += 25;
    if (mapping.size !== -1) score += 10;
    if (mapping.line !== -1) score += 10;
    if (mapping.type !== -1) score += 10;
    if (mapping.dmg !== -1) score += 10;
    if (mapping.serial !== -1) score += 5;

    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
      bestMapping = mapping;
    }
  }

  const rawHeaders = (matrix[bestRowIdx] || []).map((cell, i) => {
    const s = cell === null || cell === undefined ? '' : String(cell).trim();
    return s || `Column ${i + 1}`;
  });

  return {
    headerRowIndex: bestRowIdx,
    headers: rawHeaders,
    mapping: bestMapping || autoMapColumns(rawHeaders),
    headerScore: bestScore,
  };
}

/**
 * Read an Excel workbook from an ArrayBuffer or Uint8Array and inspect all sheets.
 */
export function loadExcelWorkbook(arrayBuffer, fileName = 'workbook.xlsx') {
  const data = arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);
  const workbook = XLSX.read(data, {
    type: 'array',
    raw: true,
    cellDates: false, // Keep raw Excel serial numbers so zero timezone shift occurs!
    cellNF: false,
    cellText: false,
  });

  const sheets = [];
  const matrices = {};

  for (const name of workbook.SheetNames) {
    const ws = workbook.Sheets[name];
    const refRange = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { s: { r: 0 } };
    const startRowOffset = refRange.s.r || 0;
    const matrix = XLSX.utils.sheet_to_json(ws, {
      header: 1,
      raw: true,
      defval: null,
      blankrows: true,
    });
    matrices[name] = { matrix, startRowOffset };

    const { headerRowIndex, headers, mapping, headerScore } = detectHeaderRow(matrix);
    const dataRowCount = matrix
      .slice(headerRowIndex + 1)
      .filter((r) => Array.isArray(r) && r.some((c) => c !== null && c !== '')).length;

    let sheetScore = headerScore;
    if (dataRowCount > 0) sheetScore += 10;
    if (dataRowCount > 50) sheetScore += 10;
    // Penalize known auxiliary sheets when a real Data-Entry sheet exists
    if (/lists|qury|query|تحليل|ورقة|مراجعة الكشوفات/i.test(name)) {
      sheetScore -= 25;
    }

    sheets.push({
      name,
      rowCount: dataRowCount,
      headerRowIndex,
      headers,
      autoMapping: mapping,
      score: sheetScore,
      hasContainerCol: mapping.container !== -1,
      hasDateCol: mapping.date !== -1,
      hasInspectorCol: mapping.inspector !== -1,
    });
  }

  const sortedSheets = [...sheets].sort((a, b) => b.score - a.score);
  const defaultSheet = sortedSheets[0]?.name || workbook.SheetNames[0] || '';

  return {
    fileName,
    sheetNames: workbook.SheetNames,
    sheets,
    defaultSheet,
    _matrices: matrices,
  };
}

/**
 * Parse rows from a chosen sheet using auto-detected or custom column mapping.
 */
export function parseExcelSheet(loadedWorkbook, sheetName, customMapping = null) {
  const targetSheet = sheetName || loadedWorkbook.defaultSheet;
  const sheetMeta = loadedWorkbook.sheets.find((s) => s.name === targetSheet);
  const sheetStore = loadedWorkbook._matrices?.[targetSheet];
  const matrix = sheetStore?.matrix || [];
  const startRowOffset = sheetStore?.startRowOffset || 0;

  if (!sheetMeta || matrix.length === 0) {
    return {
      fileName: loadedWorkbook.fileName,
      sheetName: targetSheet,
      headers: [],
      mapping: autoMapColumns([]),
      rows: [],
      availableDates: [],
      availableInspectors: [],
      formattingAnomalies: [],
      totalRawRows: 0,
    };
  }

  const mapping = customMapping ? { ...sheetMeta.autoMapping, ...customMapping } : sheetMeta.autoMapping;
  const startRow = sheetMeta.headerRowIndex + 1;

  const rows = [];
  const datesSet = new Set();
  const inspectorsSet = new Set();
  const formattingAnomalies = [];

  const getCell = (row, colIdx) => (colIdx >= 0 && colIdx < row.length ? row[colIdx] : null);

  for (let i = startRow; i < matrix.length; i++) {
    const rawRow = matrix[i];
    if (!rawRow || rawRow.length === 0) continue;

    const rawContainer = getCell(rawRow, mapping.container);
    const container = normalizeContainer(rawContainer);
    if (!container) continue;

    const excelRowNumber = startRowOffset + i + 1;
    const rawSerial = getCell(rawRow, mapping.serial);
    const serial = isEmptyValue(rawSerial) ? '' : String(rawSerial).trim();

    const rawDate = getCell(rawRow, mapping.date);
    const date = normalizeDate(rawDate);
    if (date) datesSet.add(date);

    const rawTime = getCell(rawRow, mapping.time);
    const time = normalizeTime(rawTime);

    const rawInspector = getCell(rawRow, mapping.inspector);
    const inspector = cleanInspectorDisplay(rawInspector);
    const inspectorKey = compactInspectorKey(rawInspector);
    if (inspector) inspectorsSet.add(inspector);

    const rawSize = getCell(rawRow, mapping.size);
    const size = normalizeSize(rawSize);

    const rawType = getCell(rawRow, mapping.type);
    const type = normalizeType(rawType);

    const rawLine = getCell(rawRow, mapping.line);
    const line = normalizeLine(rawLine);

    const rawDmg = getCell(rawRow, mapping.dmg);
    const dmg = normalizeDmg(rawDmg);

    const rawDmgDesc = getCell(rawRow, mapping.dmgDesc);
    const dmgDesc = isEmptyValue(rawDmgDesc) ? '' : String(rawDmgDesc).trim();

    const rawLocation = getCell(rawRow, mapping.location);
    const location = isEmptyValue(rawLocation) ? '' : String(rawLocation).trim();

    const rawStatus = getCell(rawRow, mapping.status);
    const status = isEmptyValue(rawStatus) ? '' : String(rawStatus).trim();

    const rawGrade = getCell(rawRow, mapping.grade);
    const grade = isEmptyValue(rawGrade) ? '' : String(rawGrade).trim();

    const rawReviewedBy = getCell(rawRow, mapping.reviewedBy);
    const reviewedBy = isEmptyValue(rawReviewedBy) ? '' : String(rawReviewedBy).trim();

    const rawPicsLoc = getCell(rawRow, mapping.picsLoc);
    const picsLoc = isEmptyValue(rawPicsLoc) ? '' : String(rawPicsLoc).trim();

    const missingFields = [];
    if (!size) missingFields.push('SIZE');
    if (!type) missingFields.push('TYPE');
    if (!line) missingFields.push('Shipping Line');
    if (!dmg) missingFields.push('DMG');

    const formattingAnomaly = hasContainerFormattingAnomaly(rawContainer, container);
    const validISO = isValidISOContainer(container);

    const record = {
      rowIndex: i,
      excelRowNumber,
      serial,
      rawContainer: String(rawContainer ?? ''),
      container,
      hasFormattingAnomaly: formattingAnomaly,
      isValidISO: validISO,
      date,
      rawDate: rawDate ?? '',
      time,
      inspector,
      inspectorKey,
      rawInspector: rawInspector ?? '',
      size,
      rawSize: isEmptyValue(rawSize) ? '' : String(rawSize).trim(),
      type,
      rawType: isEmptyValue(rawType) ? '' : String(rawType).trim(),
      line,
      rawLine: isEmptyValue(rawLine) ? '' : String(rawLine).trim(),
      dmg,
      rawDmg: isEmptyValue(rawDmg) ? '' : String(rawDmg).trim(),
      dmgDesc,
      location,
      status,
      grade,
      reviewedBy,
      picsLoc,
      missingFields,
    };

    rows.push(record);
    if (formattingAnomaly || !validISO) {
      formattingAnomalies.push(record);
    }
  }

  const availableDates = Array.from(datesSet).sort((a, b) => b.localeCompare(a));
  const availableInspectors = Array.from(inspectorsSet).sort((a, b) =>
    a.toLowerCase().localeCompare(b.toLowerCase())
  );

  return {
    fileName: loadedWorkbook.fileName,
    sheetName: targetSheet,
    headers: sheetMeta.headers,
    mapping,
    rows,
    availableDates,
    availableInspectors,
    formattingAnomalies,
    totalRawRows: matrix.length - startRow,
  };
}
