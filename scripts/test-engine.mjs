/**
 * End-to-end automated verification test reproducing Turns 1, 2, and 3
 * from the real PSCCHC DEC workflow + multi-PDF, duplicates, field mismatches, and Excel export.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import PDFDocument from 'pdfkit';
import * as pdfjsLegacy from 'pdfjs-dist/legacy/build/pdf.mjs';

import { loadExcelWorkbook, parseExcelSheet } from '../src/core/excelParser.js';
import { parsePdfWithLib } from '../src/core/pdfParser.js';
import { DATE_PER_PDF, INSPECTOR_AUTO, resolveDefaultDate, runReconciliation } from '../src/core/reconciler.js';
import { generateAuditReportBuffer } from '../src/core/reportExporter.js';

const OUT_DIR = path.join(process.cwd(), 'test-output');
fs.mkdirSync(OUT_DIR, { recursive: true });

function makeContainer(prefix, num) {
  return `${prefix}${String(num).padStart(7, '0')}`;
}

function createPdfFile(filePath, title, inspectorName, dateStr, rows) {
  return new Promise((resolve, reject) => {
    const doc = new PDFDocument({ size: 'A4', margin: 36 });
    const stream = fs.createWriteStream(filePath);
    doc.pipe(stream);

    doc.fontSize(14).text(title);
    doc.fontSize(11).text(`Inspector: ${inspectorName}`);
    doc.fontSize(10).text(`Date: ${dateStr}`);
    doc.moveDown(0.5);
    doc.fontSize(9).text('No  Container    Size  Type  Line  DMG  Time');
    doc.moveDown(0.3);

    rows.forEach((r, idx) => {
      if (idx > 0 && idx % 45 === 0) {
        doc.addPage();
        doc.fontSize(9).text('No  Container    Size  Type  Line  DMG  Time');
        doc.moveDown(0.3);
      }
      doc.fontSize(9).text(`${r.no} ${r.container} ${r.size} ${r.type} ${r.line} ${r.dmg} ${r.time}`);
    });

    doc.end();
    stream.on('finish', resolve);
    stream.on('error', reject);
  });
}

async function main() {
  console.log('1. Building realistic PSCCHC-DEC Excel workbook (6 sheets, 330 rows on 2026-12-17)...');

  // Prepare 128 containers for MOHAMEDAYMAN (127 under mohamedayman + #51 MRSU5862283 under abdelrman hussien)
  const maPdfRows = [];
  for (let i = 1; i <= 128; i++) {
    let container = makeContainer('CSNU', 8000000 + i);
    let size = '40';
    let type = 'H.C';
    let line = i % 3 === 0 ? 'MSK' : i % 2 === 0 ? 'COS' : 'MSC';
    let dmg = i === 15 ? 'YES' : 'NO';
    let time = i === 51 ? '06:08PM' : `0${(i % 9) + 1}:${String(i % 60).padStart(2, '0')} PM`;

    if (i === 51) {
      container = 'MRSU5862283';
      line = 'MSK';
      dmg = 'NO';
    } else if (i === 75) {
      container = 'FBLU0065909';
      line = 'N/A';
    } else if (i === 76) {
      container = 'CAIU9308589';
      size = 'N/A';
      type = 'N/A';
      line = 'N/A';
    }

    maPdfRows.push({ no: i, container, size, type, line, dmg, time });
  }

  // Exact 38 containers from Turn 3 for MOHMED IBRAHIM (#5 CSNU8539175 and #34 TXGU6814980 missing from Excel!)
  const miPdfData = [
    [1, 'BSIU8454291', '40', 'HC', 'COS', 'NO', '05:44 PM'],
    [2, 'FFAU3027522', '40', 'HC', 'COS', 'NO', '05:46 PM'],
    [3, 'BEAU5565671', '40', 'HC', 'COS', 'NO', '05:49 PM'],
    [4, 'SEGU6772227', '40', 'HC', 'YML', 'NO', '05:49 PM'],
    [5, 'CSNU8539175', '40', 'HC', 'COS', 'NO', '05:53 PM'],
    [6, 'GLDU9926293', '20', 'DV', 'MSC', 'NO', '08:36 PM'],
    [7, 'HLBU1481060', '40', 'HC', 'HLL', 'NO', '08:39 PM'],
    [8, 'FANU1150491', '40', 'HC', 'HLL', 'NO', '08:40 PM'],
    [9, 'FANU1483701', '40', 'HC', 'HLL', 'NO', '08:41 PM'],
    [10, 'FANU1597330', '40', 'HC', 'HLL', 'NO', '08:43 PM'],
    [11, 'BEAU4564773', '40', 'HC', 'HLL', 'NO', '08:44 PM'],
    [12, 'FSCU8433325', '40', 'HC', 'HLL', 'YES', '08:45 PM'],
    [13, 'FFAU7795051', '40', 'HC', 'HLL', 'NO', '08:47 PM'],
    [14, 'FANU1087716', '40', 'HC', 'HLL', 'NO', '08:48 PM'],
    [15, 'FANU3374021', '40', 'HC', 'HLL', 'NO', '08:49 PM'],
    [16, 'SEGU4664645', '40', 'HC', 'HLL', 'NO', '08:51 PM'],
    [17, 'HLXU8577114', '40', 'HC', 'HLL', 'NO', '08:52 PM'],
    [18, 'CAJU5546330', '40', 'HC', 'HLL', 'NO', '08:53 PM'],
    [19, 'HAMU4873424', '40', 'HC', 'HLL', 'YES', '08:54 PM'],
    [20, 'TCNU4332077', '40', 'HC', 'HLL', 'NO', '08:55 PM'],
    [21, 'HAMU2047104', '40', 'HC', 'HLL', 'NO', '08:57 PM'],
    [22, 'UETU6516700', '40', 'HC', 'HLL', 'NO', '08:59 PM'],
    [23, 'FANU3406860', '40', 'HC', 'HLL', 'NO', '08:59 PM'],
    [24, 'TCKU6601720', '40', 'HC', 'HLL', 'NO', '09:00 PM'],
    [25, 'TEMU8666555', '40', 'HC', 'HLL', 'NO', '09:01 PM'],
    [26, 'FFAU8531583', '40', 'HC', 'HLL', 'NO', '09:02 PM'],
    [27, 'HAMU1596809', '40', 'HC', 'HLL', 'NO', '09:03 PM'],
    [28, 'OOLU4296583', '40', 'DV', 'COEU', 'NO', '09:05 PM'],
    [29, 'CSLU2279181', '20', 'DV', 'COEU', 'NO', '09:06 PM'],
    [30, 'LYGU1597547', '20', 'DV', 'MSC', 'NO', '09:06 PM'],
    [31, 'CAJU5546089', '40', 'HC', 'HLL', 'NO', '09:08 PM'],
    [32, 'BMOU6628969', '40', 'HC', 'HLL', 'NO', '09:09 PM'],
    [33, 'UETU6746616', '40', 'HC', 'HLL', 'NO', '09:10 PM'],
    [34, 'TXGU6814980', '40', 'HC', 'HLL', 'NO', '09:11 PM'],
    [35, 'FANU1424015', '40', 'HC', 'HLL', 'NO', '09:12 PM'],
    [36, 'TEMU6834990', '40', 'HC', 'HLL', 'YES', '09:13 PM'],
    [37, 'HPCU4778639', '40', 'HC', 'HLL', 'NO', '09:14 PM'],
    [38, 'TLLU5140974', '40', 'HC', 'MSC', 'NO', '09:15 PM'],
  ].map(([no, container, size, type, line, dmg, time]) => ({ no, container, size, type, line, dmg, time }));

  // Build realistic Excel file matching exact PSCCHC-DEC schema
  const wb = new ExcelJS.Workbook();
  const decSheet = wb.addWorksheet('DEC');
  decSheet.addRow([
    'No.', 'Container no', 'SIZE', 'Shipping Line', 'TYPE', 'LOCATION', 'DATE', 'Time',
    'Inspector', 'DMG', 'DMG_Description', 'PICS-LOC', 'GRADE ', 'STATUS', 'Unnamed: 14', 'REVIEWED BY',
  ]);

  let serial = 3500;
  // Earlier date row (2026-12-01)
  decSheet.addRow([
    1, 'OOLU9545924', '40 ft', 'COS', 'H.C', 'EXT', new Date(Date.UTC(2026, 11, 1)), '00:28:00',
    'abdelrman hussien', 'NO', 'FLOOR GOUGE', '', null, 'DIRTY', null, 'REEM',
  ]);

  // 127 rows for mohamedayman on 2026-12-17 (skip #51 MRSU5862283)
  for (const r of maPdfRows) {
    if (r.container === 'MRSU5862283') continue;
    serial++;
    decSheet.addRow([
      serial,
      r.container,
      r.size === 'N/A' ? null : `${r.size} ft`,
      r.line === 'N/A' ? null : r.line,
      r.type === 'N/A' ? null : r.type,
      'EXT',
      new Date(Date.UTC(2026, 11, 17)),
      '01:05:00',
      'mohamedayman',
      r.dmg,
      null,
      'https://drive.google.com/file/d/demo/view',
      null,
      'CLEANED',
      null,
      'REEM',
    ]);
  }

  // 126 rows for Mohamedtarek on 2026-12-17
  for (let i = 1; i <= 126; i++) {
    serial++;
    decSheet.addRow([
      serial, makeContainer('MSCU', 5000000 + i), '40 ft', 'MSC', 'H.C', 'HM2',
      new Date(Date.UTC(2026, 11, 17)), '02:00:00', 'Mohamedtarek', 'NO', null, '', null, 'CLEANED', null, 'REEM',
    ]);
  }

  // 36 rows for Mohmed Ibrahim on 2026-12-17 (skip CSNU8539175 and TXGU6814980; introduce 1 DMG diff on FSCU8433325!)
  for (const r of miPdfData) {
    if (r.container === 'CSNU8539175' || r.container === 'TXGU6814980') continue;
    serial++;
    const excelDmg = r.container === 'FSCU8433325' ? 'NO' : r.dmg; // Intentional DMG mismatch test!
    decSheet.addRow([
      serial,
      r.container,
      `${r.size} ft`,
      r.line,
      r.type === 'HC' ? 'H.C' : 'D.V',
      'GATE',
      new Date(Date.UTC(2026, 11, 17)),
      '08:40:00',
      'Mohmed Ibrahim',
      excelDmg,
      null,
      '',
      null,
      'CLEANED',
      null,
      'REEM',
    ]);
  }

  // 21 rows for Abdelrahman on 2026-12-17
  for (let i = 1; i <= 21; i++) {
    serial++;
    decSheet.addRow([
      serial, makeContainer('CMAU', 6000000 + i), '40 ft', 'CMA', 'H.C', 'EXT',
      new Date(Date.UTC(2026, 11, 17)), '03:00:00', 'Abdelrahman', 'NO', null, '', null, 'CLEANED', null, 'REEM',
    ]);
  }

  // 20 rows for abdelrman hussien on 2026-12-17 — INCLUDING #3634 MRSU5862283!
  decSheet.addRow([
    3634, 'MRSU5862283', '40 ft', 'MSK', 'H.C', 'EXT',
    new Date(Date.UTC(2026, 11, 17)), '02:55:00', 'abdelrman hussien', 'NO', null, '', null, 'CLEANED', null, 'REEM',
  ]);
  for (let i = 1; i <= 19; i++) {
    serial++;
    decSheet.addRow([
      serial, makeContainer('HLBU', 7000000 + i), '40 ft', 'HLL', 'H.C', 'EXT',
      new Date(Date.UTC(2026, 11, 17)), '03:15:00', 'abdelrman hussien', 'NO', null, '', null, 'CLEANED', null, 'REEM',
    ]);
  }

  // Add secondary sheets just like real PSCCHC workbook
  wb.addWorksheet('الورقة1');
  wb.addWorksheet('تحليل').addRow(['تحليل عدد الحاويات الفارغة السليمة و المصابة لكل خط يوميا']);
  const wsSheet1 = wb.addWorksheet('ورقة1');
  wsSheet1.addRow(['OLD', 'Column1', 'CONV']);
  wsSheet1.addRow(['CAIU970569 - 4', null, 'CAIU9705694']);
  const revSheet = wb.addWorksheet('مراجعة الكشوفات');
  revSheet.addRow(['Unnamed: 0', 'VESCD', 'VESSEL NAME', 'VOYAGE', 'ATA', 'LINE', 'CONTAINER N', 'SIZE', 'TYPE', 'Yard', 'يومية']);
  revSheet.addRow([1, null, null, null, null, null, 'ARKU2218292', null, null, null, '2026-07-01']);
  wb.addWorksheet('Lists & Qury').addRow(['Cont_Type', 'Cont_Size']);

  const excelPath = path.join(OUT_DIR, 'PSCCHC-DEC-Test.xlsx');
  await wb.xlsx.writeFile(excelPath);

  // Create real binary PDFs
  const pdf1Path = path.join(OUT_DIR, 'Daily_20261217.pdf');
  const pdf2Path = path.join(OUT_DIR, 'Daily_20261217_2.pdf');
  await createPdfFile(pdf1Path, 'PSCCHC Daily Inspection Report', 'MOHAMEDAYMAN', '2026-12-17', maPdfRows);
  await createPdfFile(pdf2Path, 'PSCCHC Daily Inspection Report', 'MOHMED IBRAHIM', '2026-12-17', miPdfData);

  console.log('2. Testing Excel parser...');
  const excelBuf = fs.readFileSync(excelPath);
  const loaded = loadExcelWorkbook(excelBuf, 'PSCCHC-DEC-Test.xlsx');
  assert.equal(loaded.defaultSheet, 'DEC', 'Should auto-select DEC sheet over auxiliary sheets');

  const excelParsed = parseExcelSheet(loaded, loaded.defaultSheet);
  const dec17Rows = excelParsed.rows.filter((r) => r.date === '2026-12-17');
  assert.equal(dec17Rows.length, 330, 'Should parse exactly 330 rows on 2026-12-17 with zero timezone shift');

  console.log('3. Testing PDF parser (pdfjs-dist) on both multi-page PDFs...');
  const pdf1Parsed = await parsePdfWithLib(fs.readFileSync(pdf1Path), 'Daily_20261217.pdf', pdfjsLegacy);
  const pdf2Parsed = await parsePdfWithLib(fs.readFileSync(pdf2Path), 'Daily_20261217_2.pdf', pdfjsLegacy);

  assert.equal(pdf1Parsed.uniqueCount, 128, 'PDF 1 should extract all 128 containers');
  assert.equal(pdf1Parsed.detectedDate, '2026-12-17', 'PDF 1 should detect date 2026-12-17');
  assert.equal(pdf1Parsed.detectedInspector, 'MOHAMEDAYMAN', 'PDF 1 should detect inspector MOHAMEDAYMAN');

  assert.equal(pdf2Parsed.uniqueCount, 38, 'PDF 2 should extract all 38 containers');
  assert.equal(pdf2Parsed.detectedInspector, 'MOHMED IBRAHIM', 'PDF 2 should detect inspector MOHMED IBRAHIM');

  console.log('4. Testing Turn 1 & Turn 2 reconciliation (MOHAMEDAYMAN)...');
  const res1 = runReconciliation(excelParsed, [{ id: 'pdf-1', parsed: pdf1Parsed, selectedInspector: INSPECTOR_AUTO }], {
    targetDate: '2026-12-17',
  });
  assert.equal(res1.perPdfResults[0].resolvedInspectorName, 'mohamedayman');
  assert.equal(res1.summary.matchedCount, 127);
  assert.equal(res1.summary.missingCompletelyCount, 0);
  assert.equal(res1.summary.wrongInspectorCount, 1);
  assert.equal(res1.wrongInspector[0].container, 'MRSU5862283');
  assert.equal(res1.wrongInspector[0].excelRow.inspector, 'abdelrman hussien');
  assert.equal(res1.wrongInspector[0].excelRow.serial, '3634');
  assert.equal(res1.summary.extraInExcelCount, 0);
  assert.equal(res1.summary.totalDuplicatesCount, 0);
  // Check that "40" vs "40 ft" and "H.C" vs "H.C" caused ZERO false mismatches!
  assert.equal(res1.summary.fieldMismatchesCount, 0, 'Normalized Size (40 vs 40 ft) and N/A in PDF must not cause false mismatches');

  console.log('5. Testing Turn 3 reconciliation (MOHMED IBRAHIM)...');
  const res2 = runReconciliation(excelParsed, [{ id: 'pdf-2', parsed: pdf2Parsed, selectedInspector: INSPECTOR_AUTO }], {
    targetDate: '2026-12-17',
  });
  assert.equal(res2.perPdfResults[0].resolvedInspectorName, 'Mohmed Ibrahim');
  assert.equal(res2.summary.matchedCount, 36);
  assert.equal(res2.summary.missingCompletelyCount, 2);
  const missingIds = res2.missingCompletely.map((m) => m.container).sort();
  assert.deepEqual(missingIds, ['CSNU8539175', 'TXGU6814980']);
  // Verify intentional DMG mismatch on FSCU8433325 (PDF YES vs Excel NO) was caught, while "HC" vs "H.C" was NOT flagged!
  assert.equal(res2.summary.fieldMismatchesCount, 1);
  assert.equal(res2.fieldMismatches[0].container, 'FSCU8433325');
  assert.equal(res2.fieldMismatches[0].diffs[0].field, 'DMG');

  console.log('6. Testing Multi-PDF combined reconciliation (PDF 1 + PDF 2 together)...');
  const resCombined = runReconciliation(
    excelParsed,
    [
      { id: 'pdf-1', parsed: pdf1Parsed, selectedInspector: INSPECTOR_AUTO },
      { id: 'pdf-2', parsed: pdf2Parsed, selectedInspector: INSPECTOR_AUTO },
    ],
    { targetDate: '2026-12-17' }
  );
  assert.equal(resCombined.summary.pdfFilesCount, 2);
  assert.equal(resCombined.summary.pdfUniqueRecords, 166);
  assert.equal(resCombined.summary.matchedCount, 163);
  assert.equal(resCombined.summary.missingCompletelyCount, 2);
  assert.equal(resCombined.summary.wrongInspectorCount, 1);
  assert.equal(resCombined.inspectorsSummary.length, 5);

  console.log('7. Testing formatted Arabic RTL Excel Report export...');
  const exportBytes = await generateAuditReportBuffer(resCombined, {
    excelFileName: 'PSCCHC-DEC-Test.xlsx',
    excelSheetName: 'DEC',
  });
  const exportPath = path.join(OUT_DIR, 'Audit_Report_2026-12-17.xlsx');
  fs.writeFileSync(exportPath, exportBytes);

  const reloadedReport = loadExcelWorkbook(exportBytes, 'Audit_Report_2026-12-17.xlsx');
  assert.equal(reloadedReport.sheetNames.length, 8, 'Exported workbook should contain all 8 Arabic RTL audit sheets');
  assert.deepEqual(reloadedReport.sheetNames, [
    'ملخص المراجعة',
    'الناقص بالكامل',
    'باسم مفتش آخر',
    'بتاريخ مختلف',
    'زيادة في الشيت',
    'التكرارات',
    'اختلاف البيانات',
    'المطابقة الكاملة',
  ]);

  console.log('8. Stress-testing 100 real multi-day PDFs (20 days x 5 inspectors = 2,000 containers)...');
  const batchDir = path.join(OUT_DIR, 'batch-100-pdfs');
  fs.mkdirSync(batchDir, { recursive: true });

  const batchInspectors = ['MOHAMEDAYMAN', 'Mohamedtarek', 'Mohmed Ibrahim', 'Abdelrahman', 'abdelrman hussien'];
  const batchWb = new ExcelJS.Workbook();
  const batchSheet = batchWb.addWorksheet('DEC');
  batchSheet.addRow([
    'No.', 'Container no', 'SIZE', 'Shipping Line', 'TYPE', 'LOCATION', 'DATE', 'Time', 'Inspector', 'DMG',
  ]);

  const batchPdfPaths = [];
  let batchSerial = 1;
  let expectedMissing = 0;
  let expectedWrongInspector = 0;
  let expectedDmgMismatch = 0;

  for (let day = 1; day <= 20; day++) {
    const dayStr = `2026-12-${String(day).padStart(2, '0')}`;
    const excelDateObj = new Date(Date.UTC(2026, 11, day));

    for (let inspIdx = 0; inspIdx < batchInspectors.length; inspIdx++) {
      const pdfIdx = (day - 1) * batchInspectors.length + inspIdx + 1; // 1..100
      const inspName = batchInspectors[inspIdx];
      const otherInsp = batchInspectors[(inspIdx + 1) % batchInspectors.length];
      const pdfRows = [];

      for (let c = 1; c <= 20; c++) {
        const container = makeContainer('SLXU', pdfIdx * 100 + c);
        const dmg = c === 5 && pdfIdx % 10 === 0 ? 'YES' : 'NO';
        pdfRows.push({
          no: c,
          container,
          size: '40',
          type: 'HC',
          line: 'MSK',
          dmg,
          time: `09:${String(c).padStart(2, '0')} AM`,
        });

        // Deliberate discrepancies across the 100 PDFs
        if (c === 1 && pdfIdx % 20 === 0) {
          // 5 completely missing containers (PDFs 20, 40, 60, 80, 100)
          expectedMissing++;
          continue;
        }
        const excelInspector = c === 2 && pdfIdx % 25 === 0 ? otherInsp : inspName;
        if (excelInspector !== inspName) expectedWrongInspector++;

        const excelDmg = c === 5 && pdfIdx % 10 === 0 ? 'NO' : dmg;
        if (excelDmg !== dmg) expectedDmgMismatch++;

        batchSheet.addRow([
          batchSerial++,
          container,
          '40 ft',
          'MSK',
          'H.C',
          'EXT',
          excelDateObj,
          '09:30:00',
          excelInspector,
          excelDmg,
        ]);
      }

      const fileName = `Daily_202612${String(day).padStart(2, '0')}_P${String(pdfIdx).padStart(3, '0')}.pdf`;
      const pPath = path.join(batchDir, fileName);
      await createPdfFile(pPath, 'PSCCHC Daily Inspection Report', inspName, dayStr, pdfRows);
      batchPdfPaths.push({ filePath: pPath, fileName });
    }
  }

  const batchExcelPath = path.join(OUT_DIR, 'PSCCHC-DEC-100PDFs-Test.xlsx');
  await batchWb.xlsx.writeFile(batchExcelPath);
  const batchLoaded = loadExcelWorkbook(fs.readFileSync(batchExcelPath), 'PSCCHC-DEC-100PDFs-Test.xlsx');
  const batchExcelParsed = parseExcelSheet(batchLoaded, batchLoaded.defaultSheet);

  const t0 = Date.now();
  const batchEntries = [];
  for (let i = 0; i < batchPdfPaths.length; i++) {
    const item = batchPdfPaths[i];
    const parsed = await parsePdfWithLib(fs.readFileSync(item.filePath), item.fileName, pdfjsLegacy);
    batchEntries.push({
      id: `batch-${i + 1}`,
      parsed,
      selectedInspector: INSPECTOR_AUTO,
    });
  }
  const parseMs = Date.now() - t0;

  assert.equal(batchEntries.length, 100, 'Should parse all 100 PDFs');
  const autoMode = resolveDefaultDate(batchExcelParsed, batchEntries.map((e) => e.parsed));
  assert.equal(autoMode, DATE_PER_PDF, 'Multi-day 100 PDFs should auto-select DATE_PER_PDF mode');

  const tRec = Date.now();
  const batchRes = runReconciliation(batchExcelParsed, batchEntries, { targetDate: autoMode });
  const recMs = Date.now() - tRec;

  assert.equal(batchRes.summary.pdfFilesCount, 100);
  assert.equal(batchRes.summary.pdfUniqueRecords, 2000);
  assert.equal(batchRes.summary.missingCompletelyCount, expectedMissing);
  assert.equal(batchRes.summary.wrongInspectorCount, expectedWrongInspector);
  assert.equal(batchRes.summary.fieldMismatchesCount, expectedDmgMismatch);
  assert.equal(batchRes.summary.matchedCount, 2000 - expectedMissing - expectedWrongInspector);

  const batchExportBytes = await generateAuditReportBuffer(batchRes, {
    excelFileName: 'PSCCHC-DEC-100PDFs-Test.xlsx',
    excelSheetName: 'DEC',
  });
  const batchReloaded = loadExcelWorkbook(batchExportBytes, 'Audit_Report_100PDFs.xlsx');
  assert.equal(batchReloaded.sheetNames.length, 8);
  console.log(
    `   -> 100 PDFs parsed in ${parseMs}ms, reconciled in ${recMs}ms, exported ${(batchExportBytes.byteLength / 1024).toFixed(1)} KB Excel report!`
  );

  console.log('\n✅ ALL 8 END-TO-END TESTS (INCLUDING 100-PDF STRESS TEST) PASSED SUCCESSFULLY!');
}

main().catch((err) => {
  console.error('❌ Test failed:', err);
  process.exit(1);
});
