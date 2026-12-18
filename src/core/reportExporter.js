import ExcelJSImport from 'exceljs';

const ExcelJS = ExcelJSImport?.Workbook ? ExcelJSImport : ExcelJSImport?.default || ExcelJSImport;

const COLORS = {
  navy: 'FF0F172A',
  slateHeader: 'FF1E293B',
  blueAccent: 'FF1D4ED8',
  redHeader: 'FFB91C1C',
  redSoft: 'FFFEE2E2',
  amberHeader: 'FFB45309',
  amberSoft: 'FFFEF3C7',
  purpleHeader: 'FF6D28D9',
  purpleSoft: 'FFEDE9FE',
  greenHeader: 'FF15803D',
  greenSoft: 'FFDCFCE7',
  cyanHeader: 'FF0E7490',
  cyanSoft: 'FFCFFAFE',
  zebra: 'FFF8FAFC',
  border: 'FFCBD5E1',
  white: 'FFFFFFFF',
};

function applyBorder(cell) {
  cell.border = {
    top: { style: 'thin', color: { argb: COLORS.border } },
    left: { style: 'thin', color: { argb: COLORS.border } },
    bottom: { style: 'thin', color: { argb: COLORS.border } },
    right: { style: 'thin', color: { argb: COLORS.border } },
  };
}

function styleHeaderRow(row, bgArgb = COLORS.slateHeader) {
  row.height = 26;
  row.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: COLORS.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    applyBorder(cell);
  });
}

function styleDataRow(row, isZebra = false, highlightArgb = null) {
  row.height = 21;
  row.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 10.5, color: { argb: 'FF0F172A' } };
    if (highlightArgb) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: highlightArgb } };
    } else if (isZebra) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    applyBorder(cell);
  });
}

function createStyledSheet(workbook, name, columns, headerColor = COLORS.slateHeader) {
  const sheet = workbook.addWorksheet(name, {
    views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }],
  });
  sheet.columns = columns;
  styleHeaderRow(sheet.getRow(1), headerColor);
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: columns.length },
  };
  return sheet;
}

/**
 * Export full reconciliation result as a styled Arabic RTL Excel workbook (.xlsx) Uint8Array.
 * Works identically on Web, iPhone Safari, Android Capacitor, Electron Desktop, and Node.js.
 */
export async function generateAuditReportBuffer(result, meta = {}) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Sealandx Container Auditor';
  workbook.created = new Date();

  const { summary } = result;
  const excelName = meta.excelFileName || '—';
  const sheetName = meta.excelSheetName || '—';
  const nowStr = new Date().toLocaleString('en-GB', { hour12: true });

  // =========================================================================
  // 1. Summary Sheet (ملخص المراجعة)
  // =========================================================================
  const summarySheet = workbook.addWorksheet('ملخص المراجعة', {
    views: [{ rightToLeft: true }],
  });

  summarySheet.columns = [
    { key: 'c1', width: 28 },
    { key: 'c2', width: 18 },
    { key: 'c3', width: 14 },
    { key: 'c4', width: 14 },
    { key: 'c5', width: 14 },
    { key: 'c6', width: 14 },
    { key: 'c7', width: 14 },
    { key: 'c8', width: 14 },
    { key: 'c9', width: 16 },
    { key: 'c10', width: 22 },
  ];

  summarySheet.mergeCells('A1:J1');
  const titleCell = summarySheet.getCell('A1');
  titleCell.value = 'تقرير مراجعة ومطابقة الحاويات اليومية — Sealandx Container Auditor';
  titleCell.font = { name: 'Calibri', size: 15, bold: true, color: { argb: COLORS.white } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
  summarySheet.getRow(1).height = 34;

  const targetDateLabel =
    summary.targetDate === '__ALL__'
      ? 'كل التواريخ'
      : summary.targetDate === '__PER_PDF__'
      ? `تلقائي حسب تاريخ كل PDF (${summary.scopedDatesCount || 0} يوم)`
      : summary.targetDate;

  const metaRows = [
    ['ملف الإكسيل', excelName, 'اسم الشيت', sheetName, 'تاريخ المراجعة المستهدف', targetDateLabel],
    ['عدد ملفات الـ PDF', summary.pdfFilesCount, 'إجمالي صفوف الإكسيل بالنطاق', summary.excelRowsOnDate, 'وقت إنشاء التقرير', nowStr],
  ];

  metaRows.forEach((vals, idx) => {
    const r = summarySheet.getRow(idx + 3);
    r.height = 22;
    r.getCell(1).value = vals[0];
    r.getCell(2).value = vals[1];
    r.getCell(4).value = vals[2];
    r.getCell(5).value = vals[3];
    r.getCell(7).value = vals[4];
    r.getCell(8).value = vals[5];
    [1, 4, 7].forEach((c) => {
      r.getCell(c).font = { name: 'Calibri', size: 11, bold: true };
      r.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
      r.getCell(c).alignment = { vertical: 'middle', horizontal: 'center' };
      applyBorder(r.getCell(c));
    });
    [2, 5, 8].forEach((c) => {
      r.getCell(c).font = { name: 'Calibri', size: 11 };
      r.getCell(c).alignment = { vertical: 'middle', horizontal: 'center' };
      applyBorder(r.getCell(c));
    });
  });

  // KPI Table
  const kpiHeaderRow = summarySheet.getRow(6);
  kpiHeaderRow.values = ['المؤشر', 'العدد', 'الحالة'];
  styleHeaderRow(kpiHeaderRow, COLORS.blueAccent);
  // Clear trailing cells past column 3 on row 6
  for (let c = 4; c <= 10; c++) {
    kpiHeaderRow.getCell(c).fill = undefined;
    kpiHeaderRow.getCell(c).border = undefined;
  }

  const kpis = [
    ['إجمالي الحاويات الفريدة في الـ PDF', summary.pdfUniqueRecords, 'معلومات', null],
    ['مطابقة تماماً (نفس التاريخ ونفس المفتش)', summary.matchedCount, 'سليم', COLORS.greenSoft],
    ['ناقصة بالكامل من الشيت', summary.missingCompletelyCount, summary.missingCompletelyCount > 0 ? 'يتطلب إضافة' : 'لا يوجد', summary.missingCompletelyCount > 0 ? COLORS.redSoft : COLORS.greenSoft],
    ['موجودة بنفس اليوم باسم مفتش آخر', summary.wrongInspectorCount, summary.wrongInspectorCount > 0 ? 'مراجعة اسم المفتش' : 'لا يوجد', summary.wrongInspectorCount > 0 ? COLORS.amberSoft : COLORS.greenSoft],
    ['موجودة بالشيت بتاريخ مختلف', summary.wrongDateCount, summary.wrongDateCount > 0 ? 'مراجعة التاريخ' : 'لا يوجد', summary.wrongDateCount > 0 ? COLORS.purpleSoft : COLORS.greenSoft],
    ['زيادة في الشيت (غير موجودة بالـ PDF)', summary.extraInExcelCount, summary.extraInExcelCount > 0 ? 'مراجعة الزيادة' : 'لا يوجد', summary.extraInExcelCount > 0 ? COLORS.cyanSoft : COLORS.greenSoft],
    ['إجمالي التكرارات (PDF + شيت)', summary.totalDuplicatesCount, summary.totalDuplicatesCount > 0 ? 'يتطلب تنظيف' : 'لا يوجد', summary.totalDuplicatesCount > 0 ? COLORS.amberSoft : COLORS.greenSoft],
    ['اختلافات في البيانات (DMG / مقاس / نوع / خط)', summary.fieldMismatchesCount, summary.fieldMismatchesCount > 0 ? 'مراجعة البيانات' : 'لا يوجد', summary.fieldMismatchesCount > 0 ? COLORS.amberSoft : COLORS.greenSoft],
  ];

  kpis.forEach((k, idx) => {
    const row = summarySheet.getRow(7 + idx);
    row.getCell(1).value = k[0];
    row.getCell(2).value = k[1];
    row.getCell(3).value = k[2];
    row.height = 21;
    [1, 2, 3].forEach((c) => {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10.5, bold: c === 2 };
      if (k[3]) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: k[3] } };
      cell.alignment = { vertical: 'middle', horizontal: c === 1 ? 'right' : 'center' };
      applyBorder(cell);
    });
  });

  // Inspectors Breakdown Table
  const inspStartRow = 17;
  summarySheet.mergeCells(`A${inspStartRow}:J${inspStartRow}`);
  const inspTitle = summarySheet.getCell(`A${inspStartRow}`);
  inspTitle.value = 'ملخص المفتشين في اليوم المحدد (مقارنة الشيت مع تقارير الـ PDF)';
  inspTitle.font = { name: 'Calibri', size: 12, bold: true, color: { argb: COLORS.white } };
  inspTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.slateHeader } };
  inspTitle.alignment = { vertical: 'middle', horizontal: 'center' };
  summarySheet.getRow(inspStartRow).height = 26;

  const inspHeader = summarySheet.getRow(inspStartRow + 1);
  inspHeader.values = [
    'المفتش (Inspector)',
    'عدد الشيت',
    'عدد الـ PDF',
    'مطابق',
    'ناقص بالكامل',
    'باسم مفتش آخر',
    'بتاريخ مختلف',
    'زيادة بالشيت',
    'اختلاف بيانات',
    'حالة المراجعة',
  ];
  styleHeaderRow(inspHeader, COLORS.blueAccent);

  result.inspectorsSummary.forEach((insp, idx) => {
    const row = summarySheet.getRow(inspStartRow + 2 + idx);
    const statusLabel =
      insp.auditStatus === 'exact_match'
        ? 'مطابق 100%'
        : insp.auditStatus === 'has_issues'
        ? 'يوجد فروقات'
        : 'لم يُرفع PDF';
    row.values = [
      insp.inspectorName,
      insp.excelRows,
      insp.hasPdf ? insp.pdfUnique : '—',
      insp.hasPdf ? insp.matchedCount : '—',
      insp.hasPdf ? insp.missingCount : '—',
      insp.hasPdf ? insp.wrongInspCount : '—',
      insp.hasPdf ? insp.wrongDateCount : '—',
      insp.hasPdf ? insp.extraCount : '—',
      insp.hasPdf ? insp.mismatchCount : '—',
      statusLabel,
    ];
    const hl =
      insp.auditStatus === 'exact_match'
        ? COLORS.greenSoft
        : insp.auditStatus === 'has_issues'
        ? COLORS.amberSoft
        : null;
    styleDataRow(row, idx % 2 === 1, hl);
  });

  // =========================================================================
  // 2. Missing Completely Sheet (الناقص بالكامل)
  // =========================================================================
  const missingSheet = createStyledSheet(
    workbook,
    'الناقص بالكامل',
    [
      { header: 'ملف الـ PDF', key: 'fileName', width: 24 },
      { header: 'المفتش', key: 'inspector', width: 20 },
      { header: 'الصفحة', key: 'page', width: 10 },
      { header: '# في الـ PDF', key: 'pdfNo', width: 12 },
      { header: 'رقم الحاوية', key: 'container', width: 18 },
      { header: 'المقاس', key: 'size', width: 10 },
      { header: 'النوع', key: 'type', width: 10 },
      { header: 'الخط الملاحي', key: 'line', width: 14 },
      { header: 'الإصابة (DMG)', key: 'dmg', width: 14 },
      { header: 'الوقت', key: 'time', width: 14 },
      { header: 'السطر الأصلي في PDF', key: 'raw', width: 42 },
    ],
    COLORS.redHeader
  );

  result.missingCompletely.forEach((item, idx) => {
    const r = missingSheet.addRow({
      fileName: item.fileName,
      inspector: item.pdfInspector,
      page: item.pdfRecord.page,
      pdfNo: item.pdfRecord.pdfNo || '—',
      container: item.container,
      size: item.pdfRecord.rawSize || item.pdfRecord.size || '—',
      type: item.pdfRecord.rawType || item.pdfRecord.type || '—',
      line: item.pdfRecord.rawLine || item.pdfRecord.line || '—',
      dmg: item.pdfRecord.rawDmg || item.pdfRecord.dmg || '—',
      time: item.pdfRecord.time || '—',
      raw: item.pdfRecord.rawTextLine,
    });
    styleDataRow(r, idx % 2 === 1, COLORS.redSoft);
  });

  // =========================================================================
  // 3. Wrong Inspector Sheet (باسم مفتش آخر)
  // =========================================================================
  const wrongInspSheet = createStyledSheet(
    workbook,
    'باسم مفتش آخر',
    [
      { header: 'رقم الحاوية', key: 'container', width: 18 },
      { header: 'ملف الـ PDF', key: 'fileName', width: 22 },
      { header: 'مفتش الـ PDF', key: 'pdfInspector', width: 20 },
      { header: 'مفتش الشيت', key: 'excelInspector', width: 20 },
      { header: 'صفحة / # PDF', key: 'pdfRef', width: 14 },
      { header: 'مسلسل / صف الشيت', key: 'excelRef', width: 16 },
      { header: 'وقت الـ PDF', key: 'pdfTime', width: 14 },
      { header: 'وقت الشيت', key: 'excelTime', width: 14 },
      { header: 'المقاس/النوع (PDF)', key: 'pdfSpec', width: 16 },
      { header: 'المقاس/النوع (الشيت)', key: 'excelSpec', width: 18 },
      { header: 'الخط / DMG (الشيت)', key: 'excelLineDmg', width: 18 },
    ],
    COLORS.amberHeader
  );

  result.wrongInspector.forEach((item, idx) => {
    const ex = item.excelRow;
    const p = item.pdfRecord;
    const r = wrongInspSheet.addRow({
      container: item.container,
      fileName: item.fileName,
      pdfInspector: item.pdfInspector,
      excelInspector: ex?.inspector || '—',
      pdfRef: `ص${p.page} / #${p.pdfNo || '—'}`,
      excelRef: `#${ex?.serial || '—'} (صف ${ex?.excelRowNumber || '—'})`,
      pdfTime: p.time || '—',
      excelTime: ex?.time || '—',
      pdfSpec: `${p.rawSize || p.size || '—'} / ${p.rawType || p.type || '—'}`,
      excelSpec: `${ex?.rawSize || ex?.size || '—'} / ${ex?.rawType || ex?.type || '—'}`,
      excelLineDmg: `${ex?.line || '—'} / ${ex?.dmg || '—'}`,
    });
    styleDataRow(r, idx % 2 === 1, COLORS.amberSoft);
  });

  // =========================================================================
  // 4. Wrong Date Sheet (بتاريخ مختلف)
  // =========================================================================
  const wrongDateSheet = createStyledSheet(
    workbook,
    'بتاريخ مختلف',
    [
      { header: 'رقم الحاوية', key: 'container', width: 18 },
      { header: 'ملف الـ PDF', key: 'fileName', width: 22 },
      { header: 'تاريخ المراجعة', key: 'targetDate', width: 14 },
      { header: 'التاريخ في الشيت', key: 'excelDate', width: 15 },
      { header: 'مفتش الـ PDF', key: 'pdfInspector', width: 20 },
      { header: 'مفتش الشيت', key: 'excelInspector', width: 20 },
      { header: 'مسلسل / صف الشيت', key: 'excelRef', width: 16 },
      { header: 'الوقت في الشيت', key: 'excelTime', width: 14 },
    ],
    COLORS.purpleHeader
  );

  result.wrongDate.forEach((item, idx) => {
    const ex = item.excelRow;
    const r = wrongDateSheet.addRow({
      container: item.container,
      fileName: item.fileName,
      targetDate: summary.targetDate,
      excelDate: ex?.date || '—',
      pdfInspector: item.pdfInspector,
      excelInspector: ex?.inspector || '—',
      excelRef: `#${ex?.serial || '—'} (صف ${ex?.excelRowNumber || '—'})`,
      excelTime: ex?.time || '—',
    });
    styleDataRow(r, idx % 2 === 1, COLORS.purpleSoft);
  });

  // =========================================================================
  // 5. Extra in Excel Sheet (زيادة في الشيت)
  // =========================================================================
  const extraSheet = createStyledSheet(
    workbook,
    'زيادة في الشيت',
    [
      { header: 'المفتش', key: 'inspector', width: 20 },
      { header: 'رقم الحاوية', key: 'container', width: 18 },
      { header: 'مسلسل الشيت (No.)', key: 'serial', width: 15 },
      { header: 'رقم الصف', key: 'rowNum', width: 11 },
      { header: 'التاريخ', key: 'date', width: 14 },
      { header: 'الوقت', key: 'time', width: 14 },
      { header: 'المقاس', key: 'size', width: 12 },
      { header: 'النوع', key: 'type', width: 10 },
      { header: 'الخط الملاحي', key: 'line', width: 14 },
      { header: 'DMG', key: 'dmg', width: 10 },
      { header: 'مقابل ملف PDF', key: 'pdfName', width: 24 },
    ],
    COLORS.cyanHeader
  );

  result.extraInExcel.forEach((item, idx) => {
    const ex = item.excelRow;
    const r = extraSheet.addRow({
      inspector: item.inspectorName,
      container: item.container,
      serial: ex.serial || '—',
      rowNum: ex.excelRowNumber,
      date: ex.date || '—',
      time: ex.time || '—',
      size: ex.rawSize || ex.size || '—',
      type: ex.rawType || ex.type || '—',
      line: ex.line || '—',
      dmg: ex.dmg || '—',
      pdfName: item.fileName,
    });
    styleDataRow(r, idx % 2 === 1, COLORS.cyanSoft);
  });

  // =========================================================================
  // 6. Duplicates Sheet (التكرارات)
  // =========================================================================
  const dupSheet = createStyledSheet(
    workbook,
    'التكرارات',
    [
      { header: 'نوع التكرار', key: 'kind', width: 24 },
      { header: 'رقم الحاوية', key: 'container', width: 18 },
      { header: 'عدد مرات الظهور', key: 'count', width: 15 },
      { header: 'التفاصيل', key: 'details', width: 58 },
    ],
    COLORS.amberHeader
  );

  let dupIdx = 0;
  for (const d of result.duplicates.pdfInternal) {
    const r = dupSheet.addRow({
      kind: 'تكرار داخل نفس الـ PDF',
      container: d.container,
      count: d.count,
      details: `${d.fileName} (${d.inspectorName}): ${d.records.map((x) => `ص${x.page} #${x.pdfNo || '—'} (${x.time || '—'})`).join(' | ')}`,
    });
    styleDataRow(r, dupIdx++ % 2 === 1);
  }
  for (const d of result.duplicates.crossPdf) {
    const r = dupSheet.addRow({
      kind: 'تكرار بين عدة ملفات PDF',
      container: d.container,
      count: d.count,
      details: d.occurrences.map((o) => `${o.fileName} [${o.inspectorName}] ص${o.page} #${o.pdfNo || '—'}`).join(' | '),
    });
    styleDataRow(r, dupIdx++ % 2 === 1);
  }
  for (const d of result.duplicates.excelSameDay) {
    const r = dupSheet.addRow({
      kind: d.scope === 'cross_inspector' ? 'تكرار بالشيت (بين مفتشين)' : 'تكرار بالشيت (نفس المفتش)',
      container: d.container,
      count: d.count,
      details: d.rows.map((x) => `صف ${x.excelRowNumber} (#${x.serial || '—'}) - ${x.inspector || '—'} - ${x.time || '—'}`).join(' | '),
    });
    styleDataRow(r, dupIdx++ % 2 === 1);
  }

  // =========================================================================
  // 7. Field Mismatches Sheet (اختلاف البيانات)
  // =========================================================================
  const mismatchSheet = createStyledSheet(
    workbook,
    'اختلاف البيانات',
    [
      { header: 'رقم الحاوية', key: 'container', width: 18 },
      { header: 'المفتش', key: 'inspector', width: 20 },
      { header: 'ملف الـ PDF', key: 'fileName', width: 22 },
      { header: 'صف الشيت', key: 'excelRow', width: 11 },
      { header: 'الحقل المختلف', key: 'field', width: 18 },
      { header: 'القيمة في الـ PDF', key: 'pdfVal', width: 16 },
      { header: 'القيمة في الشيت', key: 'excelVal', width: 16 },
      { header: 'نوع الملاحظة', key: 'kind', width: 18 },
    ],
    COLORS.amberHeader
  );

  let mmIdx = 0;
  for (const item of result.fieldMismatches) {
    for (const diff of item.diffs) {
      const r = mismatchSheet.addRow({
        container: item.container,
        inspector: item.pdfInspector,
        fileName: item.fileName,
        excelRow: item.excelRow?.excelRowNumber || '—',
        field: diff.label,
        pdfVal: diff.pdfValue,
        excelVal: diff.excelValue,
        kind: diff.kind === 'excel_empty' ? 'خانة فارغة بالشيت' : 'اختلاف قيمة',
      });
      styleDataRow(r, mmIdx++ % 2 === 1, diff.field === 'DMG' && diff.kind === 'value_diff' ? COLORS.redSoft : null);
    }
  }

  // =========================================================================
  // 8. Matched Sheet (المطابقة الكاملة)
  // =========================================================================
  const matchedSheet = createStyledSheet(
    workbook,
    'المطابقة الكاملة',
    [
      { header: 'ملف الـ PDF', key: 'fileName', width: 22 },
      { header: 'المفتش', key: 'inspector', width: 20 },
      { header: '# PDF', key: 'pdfNo', width: 10 },
      { header: 'مسلسل الشيت', key: 'excelNo', width: 13 },
      { header: 'صف الشيت', key: 'excelRow', width: 10 },
      { header: 'رقم الحاوية', key: 'container', width: 18 },
      { header: 'المقاس', key: 'size', width: 10 },
      { header: 'النوع', key: 'type', width: 10 },
      { header: 'الخط', key: 'line', width: 12 },
      { header: 'DMG', key: 'dmg', width: 10 },
      { header: 'ملاحظات البيانات', key: 'notes', width: 26 },
    ],
    COLORS.greenHeader
  );

  result.matched.forEach((item, idx) => {
    const ex = item.excelRow;
    const r = matchedSheet.addRow({
      fileName: item.fileName,
      inspector: item.pdfInspector,
      pdfNo: item.pdfRecord.pdfNo || '—',
      excelNo: ex?.serial || '—',
      excelRow: ex?.excelRowNumber || '—',
      container: item.container,
      size: ex?.rawSize || item.pdfRecord.size || '—',
      type: ex?.rawType || item.pdfRecord.type || '—',
      line: ex?.line || item.pdfRecord.line || '—',
      dmg: ex?.dmg || item.pdfRecord.dmg || '—',
      notes: item.diffs.length > 0 ? item.diffs.map((d) => `${d.field}: ${d.pdfValue} ≠ ${d.excelValue}`).join(' | ') : 'مطابق تماماً',
    });
    styleDataRow(r, idx % 2 === 1);
  });

  const buffer = await workbook.xlsx.writeBuffer();
  return new Uint8Array(buffer);
}
