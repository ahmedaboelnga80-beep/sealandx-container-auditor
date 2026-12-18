import { parsePdfTextPages } from '../core/pdfParser.js';
import {
  cleanInspectorDisplay,
  compactInspectorKey,
  normalizeContainer,
  normalizeDate,
  normalizeDmg,
  normalizeLine,
  normalizeSize,
  normalizeTime,
  normalizeType,
} from '../core/normalizer.js';

/**
 * Generates an interactive in-memory demo dataset modeled directly on the PSCCHC DEC workflow:
 *  - Report 1 (MOHAMEDAYMAN): 12 PDF containers -> 11 matched + 1 under abdelrman hussien (MRSU5862283) + 1 DMG diff
 *  - Report 2 (MOHMED IBRAHIM): 10 PDF containers -> 8 matched + 2 missing completely (CSNU8539175, TXGU6814980)
 *  - Extra container in Excel for Mohamedtarek & abdelrman hussien + 1 container on previous date
 */
export function buildDemoDataset() {
  const rawExcelRows = [
    // mohamedayman (11 matching + 1 extra in Excel)
    [3501, 'CSNU8966602', '40 ft', 'COS', 'H.C', 'EXT', '2026-12-17', '01:03:00', 'mohamedayman', 'NO', 'R.H.S DENT', '', '', 'DIRTY', 'REEM'],
    [3502, 'BEAU5944356', '40 ft', 'SPL', 'H.C', 'EXT', '2026-12-17', '01:25:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3503, 'CSNU8349560', '40 ft', 'COS', 'H.C', 'HM2', '2026-12-17', '01:54:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3504, 'MSGU5409970', '40 ft', 'MSC', 'H.C', 'GATE', '2026-12-17', '02:10:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3505, 'OOLU9545924', '40 ft', 'COS', 'H.C', 'EXT', '2026-12-17', '02:28:00', 'mohamedayman', 'YES', 'FLOOR GOUGE', '', '', 'DIRTY', 'REEM'],
    [3506, 'FBLU0065909', '40 ft', '', 'H.C', 'EXT', '2026-12-17', '03:15:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3507, 'CAIU9308589', '40 ft', 'MSK', 'H.C', 'EXT', '2026-12-17', '03:32:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3508, 'CMAU9572320', '40 ft', 'CMA', 'H.C', 'HM2', '2026-12-17', '04:05:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3509, 'FFAU4214976', '40 ft', 'MSK', 'H.C', 'GATE', '2026-12-17', '04:40:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3510, 'UETU6655563', '20 ft', 'MSC', 'D.V', 'EXT', '2026-12-17', '05:12:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3511, 'TGHU7788991', '40 ft', 'COS', 'H.C', 'EXT', '2026-12-17', '05:50:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],
    // Extra in Excel for mohamedayman (not in PDF)
    [3512, 'MSCU1122334', '40 ft', 'MSC', 'H.C', 'EXT', '2026-12-17', '06:30:00', 'mohamedayman', 'NO', '', '', '', 'CLEANED', 'REEM'],

    // abdelrman hussien (includes MRSU5862283 from MOHAMEDAYMAN's PDF!)
    [3634, 'MRSU5862283', '40 ft', 'MSK', 'H.C', 'EXT', '2026-12-17', '02:55:00', 'abdelrman hussien', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3635, 'HLBU9988776', '40 ft', 'HLL', 'H.C', 'HM2', '2026-12-17', '03:10:00', 'abdelrman hussien', 'NO', '', '', '', 'CLEANED', 'REEM'],

    // Mohmed Ibrahim (8 matching out of 10 in PDF -> CSNU8539175 & TXGU6814980 are MISSING!)
    [3701, 'BSIU8454291', '40 ft', 'COS', 'H.C', 'EXT', '2026-12-17', '05:44:00', 'Mohmed Ibrahim', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3702, 'FFAU3027522', '40 ft', 'COS', 'H.C', 'EXT', '2026-12-17', '05:46:00', 'Mohmed Ibrahim', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3703, 'BEAU5565671', '40 ft', 'COS', 'H.C', 'EXT', '2026-12-17', '05:49:00', 'Mohmed Ibrahim', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3704, 'SEGU6772227', '40 ft', 'YML', 'H.C', 'EXT', '2026-12-17', '05:49:00', 'Mohmed Ibrahim', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3705, 'GLDU9926293', '20 ft', 'MSC', 'D.V', 'GATE', '2026-12-17', '08:36:00', 'Mohmed Ibrahim', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3706, 'HLBU1481060', '40 ft', 'HLL', 'H.C', 'EXT', '2026-12-17', '08:39:00', 'Mohmed Ibrahim', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3707, 'FSCU8433325', '40 ft', 'HLL', 'H.C', 'EXT', '2026-12-17', '08:45:00', 'Mohmed Ibrahim', 'NO', '', '', '', 'CLEANED', 'REEM'], // DMG mismatch: PDF says YES, Excel says NO!
    [3708, 'TLLU5140974', '40 ft', 'MSC', 'H.C', 'EXT', '2026-12-17', '09:15:00', 'Mohmed Ibrahim', 'NO', '', '', '', 'CLEANED', 'REEM'],

    // Previous day record (wrong date demo)
    [3100, 'HAMU4873424', '40 ft', 'HLL', 'H.C', 'EXT', '2026-12-16', '08:54:00', 'Mohmed Ibrahim', 'YES', 'SIDE DENT', '', '', 'DIRTY', 'REEM'],

    // Mohamedtarek (no PDF uploaded yet)
    [3801, 'TCNU4332077', '40 ft', 'HLL', 'H.C', 'EXT', '2026-12-17', '09:00:00', 'Mohamedtarek', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3802, 'BMOU6628969', '40 ft', 'HLL', 'H.C', 'EXT', '2026-12-17', '09:10:00', 'Mohamedtarek', 'NO', '', '', '', 'CLEANED', 'REEM'],
    [3803, 'UETU6746616', '40 ft', 'HLL', 'H.C', 'EXT', '2026-12-17', '09:20:00', 'Mohamedtarek', 'NO', '', '', '', 'CLEANED', 'REEM'],
  ];

  const rows = rawExcelRows.map((r, idx) => {
    const container = normalizeContainer(r[1]);
    const size = normalizeSize(r[2]);
    const line = normalizeLine(r[3]);
    const type = normalizeType(r[4]);
    const dmg = normalizeDmg(r[9]);
    const missingFields = [];
    if (!size) missingFields.push('SIZE');
    if (!type) missingFields.push('TYPE');
    if (!line) missingFields.push('Shipping Line');
    if (!dmg) missingFields.push('DMG');

    return {
      rowIndex: idx + 1,
      excelRowNumber: idx + 2,
      serial: String(r[0]),
      rawContainer: r[1],
      container,
      hasFormattingAnomaly: false,
      isValidISO: true,
      date: normalizeDate(r[6]),
      rawDate: r[6],
      time: normalizeTime(r[7]),
      inspector: cleanInspectorDisplay(r[8]),
      inspectorKey: compactInspectorKey(r[8]),
      rawInspector: r[8],
      size,
      rawSize: r[2],
      type,
      rawType: r[4],
      line,
      rawLine: r[3],
      dmg,
      rawDmg: r[9],
      dmgDesc: r[10],
      location: r[5],
      status: r[13],
      grade: r[12],
      reviewedBy: r[14],
      picsLoc: r[11],
      missingFields,
    };
  });

  const excelParsed = {
    fileName: 'PSCCHC-DEC Data-Entry (Demo).xlsx',
    sheetName: 'DEC',
    headers: ['No.', 'Container no', 'SIZE', 'Shipping Line', 'TYPE', 'LOCATION', 'DATE', 'Time', 'Inspector', 'DMG', 'DMG_Description', 'PICS-LOC', 'GRADE', 'STATUS', 'REVIEWED BY'],
    mapping: { serial: 0, container: 1, size: 2, line: 3, type: 4, location: 5, date: 6, time: 7, inspector: 8, dmg: 9, dmgDesc: 10, picsLoc: 11, grade: 12, status: 13, reviewedBy: 14 },
    rows,
    availableDates: ['2026-12-17', '2026-12-16'],
    availableInspectors: ['abdelrman hussien', 'mohamedayman', 'Mohamedtarek', 'Mohmed Ibrahim'],
    formattingAnomalies: [],
    totalRawRows: rows.length,
  };

  const pdf1 = parsePdfTextPages(
    [
      {
        pageNumber: 1,
        lines: [
          'PSCCHC Daily Inspection Report',
          'Inspector: MOHAMEDAYMAN',
          'Date: 2026-12-17',
          'No Container Size Type Line DMG Time',
          '1 CSNU8966602 40 H.C COS NO 01:03 PM',
          '2 BEAU5944356 40 H.C SPL NO 01:25 PM',
          '3 CSNU8349560 40 H.C COS NO 01:54 PM',
          '4 MSGU5409970 40 H.C MSC NO 02:10 PM',
          '5 OOLU9545924 40 H.C COS YES 02:28 PM',
          '6 FBLU0065909 40 H.C COS NO 03:15 PM',
          '7 CAIU9308589 40 H.C MSK NO 03:32 PM',
        ],
      },
      {
        pageNumber: 2,
        lines: [
          '8 CMAU9572320 40 H.C CMA NO 04:05 PM',
          '9 FFAU4214976 40 H.C MSK NO 04:40 PM',
          '10 UETU6655563 20 D.V MSC NO 05:12 PM',
          '11 TGHU7788991 40 H.C COS NO 05:50 PM',
          '51 MRSU5862283 40 H.C MSK NO 06:08PM',
        ],
      },
    ],
    'Daily_20261217_MOHAMEDAYMAN.pdf'
  );

  const pdf2 = parsePdfTextPages(
    [
      {
        pageNumber: 1,
        lines: [
          'PSCCHC Daily Inspection Report',
          'Inspector: MOHMED IBRAHIM',
          'Date: 2026-12-17',
          '1 BSIU8454291 40 HC COS NO 05:44 PM',
          '2 FFAU3027522 40 HC COS NO 05:46 PM',
          '3 BEAU5565671 40 HC COS NO 05:49 PM',
          '4 SEGU6772227 40 HC YML NO 05:49 PM',
          '5 CSNU8539175 40 HC COS NO 05:53 PM',
          '6 GLDU9926293 20 DV MSC NO 08:36 PM',
          '7 HLBU1481060 40 HC HLL NO 08:39 PM',
          '12 FSCU8433325 40 HC HLL YES 08:45 PM',
          '19 HAMU4873424 40 HC HLL YES 08:54 PM',
          '34 TXGU6814980 40 HC HLL NO 09:11 PM',
          '38 TLLU5140974 40 HC MSC NO 09:15 PM',
        ],
      },
    ],
    'Daily_20261217_MOHMED_IBRAHIM.pdf'
  );

  const loadedWorkbook = {
    fileName: excelParsed.fileName,
    sheetNames: ['DEC'],
    sheets: [
      {
        name: 'DEC',
        rowCount: rows.length,
        headerRowIndex: 0,
        headers: excelParsed.headers,
        autoMapping: excelParsed.mapping,
        score: 120,
        hasContainerCol: true,
        hasDateCol: true,
        hasInspectorCol: true,
      },
    ],
    defaultSheet: 'DEC',
    isDemo: true,
    _demoParsed: excelParsed,
  };

  return {
    loadedWorkbook,
    excelParsed,
    pdfEntries: [
      { id: 'demo-pdf-1', parsed: pdf1, selectedInspector: '__AUTO__' },
      { id: 'demo-pdf-2', parsed: pdf2, selectedInspector: '__AUTO__' },
    ],
  };
}
