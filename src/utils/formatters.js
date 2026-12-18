/**
 * Format WhatsApp-ready Arabic summary report (similar to operational audit reports).
 */
export function buildWhatsAppSummary(result, meta = {}) {
  const { summary } = result;
  const dateLabel =
    summary.targetDate === '__ALL__'
      ? 'كل التواريخ'
      : summary.targetDate === '__PER_PDF__'
      ? `تلقائي حسب كل PDF (${summary.scopedDatesCount || 0} يوم)`
      : summary.targetDate;
  const lines = [];

  lines.push(`📋 *تقرير مراجعة ومطابقة الحاويات*`);
  lines.push(`📅 التاريخ: ${dateLabel}`);
  if (meta.excelFileName) {
    lines.push(`📊 الشيت: ${meta.excelFileName} (${meta.excelSheetName || '—'})`);
  }
  lines.push(`📄 ملفات الـ PDF: ${summary.pdfFilesCount} | إجمالي الحاويات: ${summary.pdfUniqueRecords}`);
  lines.push(`────────────────────`);
  lines.push(`✅ مطابق تماماً: *${summary.matchedCount}*`);
  lines.push(`❌ ناقص بالكامل من الشيت: *${summary.missingCompletelyCount}*`);
  lines.push(`⚠️ موجود باسم مفتش آخر: *${summary.wrongInspectorCount}*`);
  if (summary.wrongDateCount > 0) {
    lines.push(`🗓️ موجود بتاريخ مختلف: *${summary.wrongDateCount}*`);
  }
  if (summary.extraInExcelCount > 0) {
    lines.push(`➕ زيادة في الشيت (غير بالـ PDF): *${summary.extraInExcelCount}*`);
  }
  if (summary.totalDuplicatesCount > 0) {
    lines.push(`🔁 تكرارات: *${summary.totalDuplicatesCount}*`);
  }
  if (summary.fieldMismatchesCount > 0) {
    lines.push(`🔎 اختلافات بيانات: *${summary.fieldMismatchesCount}*`);
  }

  if (result.missingCompletely.length > 0) {
    lines.push('');
    lines.push(`🔴 *الحاويات الناقصة بالكامل (${result.missingCompletely.length}):*`);
    result.missingCompletely.forEach((item, i) => {
      const p = item.pdfRecord;
      lines.push(
        `${i + 1}. \`${item.container}\` | ${item.pdfInspector} | #${p.pdfNo || '—'} | ${p.size || '—'}/${p.type || '—'} | ${p.line || '—'} | DMG: ${p.dmg || '—'} | ${p.time || '—'}`
      );
    });
  }

  if (result.wrongInspector.length > 0) {
    lines.push('');
    lines.push(`🟠 *حاويات مسجلة باسم مفتش آخر (${result.wrongInspector.length}):*`);
    result.wrongInspector.forEach((item, i) => {
      const p = item.pdfRecord;
      const ex = item.excelRow;
      lines.push(
        `${i + 1}. \`${item.container}\` | بالـ PDF: ${item.pdfInspector} (#${p.pdfNo || '—'}) ← بالشيت: ${ex?.inspector || '—'} (مسلسل ${ex?.serial || '—'} / صف ${ex?.excelRowNumber || '—'})`
      );
    });
  }

  if (result.wrongDate.length > 0) {
    lines.push('');
    lines.push(`🟣 *حاويات مسجلة بتاريخ مختلف (${result.wrongDate.length}):*`);
    result.wrongDate.forEach((item, i) => {
      const ex = item.excelRow;
      lines.push(
        `${i + 1}. \`${item.container}\` | تاريخ الشيت: ${ex?.date || '—'} | المفتش: ${ex?.inspector || '—'}`
      );
    });
  }

  if (result.extraInExcel.length > 0 && result.extraInExcel.length <= 25) {
    lines.push('');
    lines.push(`🔵 *زيادة في الشيت غير موجودة بالـ PDF (${result.extraInExcel.length}):*`);
    result.extraInExcel.forEach((item, i) => {
      const ex = item.excelRow;
      lines.push(
        `${i + 1}. \`${item.container}\` | ${item.inspectorName} | مسلسل ${ex.serial || '—'} (صف ${ex.excelRowNumber})`
      );
    });
  }

  return lines.join('\n');
}

export function detectionMethodLabel(method) {
  switch (method) {
    case 'header+overlap':
      return 'تلقائي (الاسم + تطابق الحاويات)';
    case 'overlap':
      return 'تلقائي (تطابق الحاويات)';
    case 'header':
      return 'تلقائي (عنوان الـ PDF)';
    case 'manual':
      return 'تحديد يدوي';
    default:
      return 'مقارنة بكل المفتشين';
  }
}
