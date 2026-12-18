import React from 'react';
import {
  CheckCircle2,
  XCircle,
  UserX,
  PlusCircle,
  CopyCheck,
  FileWarning,
  Users,
  CalendarClock,
} from 'lucide-react';

export default function SummaryDashboard({
  dark,
  result,
  activePdfFilter,
  onSelectTab,
  onSelectPdfFilter,
}) {
  if (!result) return null;
  const { summary, inspectorsSummary } = result;

  const kpiCards = [
    {
      id: 'matched',
      label: 'مطابقة تماماً',
      value: summary.matchedCount,
      sub: `من أصل ${summary.pdfUniqueRecords} حاوية بالـ PDF`,
      icon: CheckCircle2,
      color: 'emerald',
    },
    {
      id: 'missing',
      label: 'ناقصة بالكامل',
      value: summary.missingCompletelyCount,
      sub: summary.missingCompletelyCount === 0 ? 'لا توجد حاويات مفقودة' : 'غير مسجلة بالشيت نهائياً',
      icon: XCircle,
      color: summary.missingCompletelyCount > 0 ? 'rose' : 'slate',
    },
    {
      id: 'wrong_inspector',
      label: 'باسم مفتش آخر',
      value: summary.wrongInspectorCount,
      sub: 'موجودة بنفس اليوم بمفتش مختلف',
      icon: UserX,
      color: summary.wrongInspectorCount > 0 ? 'amber' : 'slate',
    },
    {
      id: 'wrong_date',
      label: 'بتاريخ مختلف',
      value: summary.wrongDateCount,
      sub: 'مسجلة بالشيت في يوم آخر',
      icon: CalendarClock,
      color: summary.wrongDateCount > 0 ? 'violet' : 'slate',
    },
    {
      id: 'extra',
      label: 'زيادة في الشيت',
      value: summary.extraInExcelCount,
      sub: 'بالإكسيل وغير موجودة بالـ PDF',
      icon: PlusCircle,
      color: summary.extraInExcelCount > 0 ? 'cyan' : 'slate',
    },
    {
      id: 'duplicates',
      label: 'تكرارات / اختلافات',
      value: summary.totalDuplicatesCount + summary.fieldMismatchesCount,
      sub: `تكرار: ${summary.totalDuplicatesCount} • اختلاف: ${summary.fieldMismatchesCount}`,
      icon: summary.totalDuplicatesCount > 0 ? CopyCheck : FileWarning,
      color: summary.totalDuplicatesCount + summary.fieldMismatchesCount > 0 ? 'orange' : 'slate',
      targetTab: summary.totalDuplicatesCount > 0 ? 'duplicates' : 'mismatches',
    },
  ];

  const colorStyles = {
    emerald: dark
      ? 'bg-emerald-950/40 border-emerald-800/60 text-emerald-300'
      : 'bg-emerald-50/70 border-emerald-200 text-emerald-800',
    rose: dark
      ? 'bg-rose-950/50 border-rose-800/70 text-rose-300'
      : 'bg-rose-50 border-rose-200 text-rose-800',
    amber: dark
      ? 'bg-amber-950/45 border-amber-800/70 text-amber-300'
      : 'bg-amber-50 border-amber-200 text-amber-800',
    violet: dark
      ? 'bg-violet-950/45 border-violet-800/70 text-violet-300'
      : 'bg-violet-50 border-violet-200 text-violet-800',
    cyan: dark
      ? 'bg-cyan-950/45 border-cyan-800/70 text-cyan-300'
      : 'bg-cyan-50 border-cyan-200 text-cyan-800',
    orange: dark
      ? 'bg-orange-950/45 border-orange-800/70 text-orange-300'
      : 'bg-orange-50 border-orange-200 text-orange-800',
    slate: dark
      ? 'bg-slate-900 border-slate-800 text-slate-300'
      : 'bg-white border-slate-200 text-slate-700',
  };

  return (
    <section className="space-y-4">
      {/* KPI Cards */}
      <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
        {kpiCards.map((card) => {
          const Icon = card.icon;
          return (
            <button
              key={card.id}
              type="button"
              onClick={() => onSelectTab(card.targetTab || card.id)}
              className={`rounded-2xl border p-3.5 text-right transition hover:scale-[1.01] hover:shadow-md cursor-pointer ${colorStyles[card.color]}`}
            >
              <div className="flex items-center justify-between gap-2 mb-1.5">
                <span className="text-xs font-bold opacity-90">{card.label}</span>
                <Icon className="w-4 h-4 opacity-80 shrink-0" />
              </div>
              <div className="text-2xl sm:text-3xl font-extrabold tracking-tight tabular-nums">
                {card.value.toLocaleString('en-US')}
              </div>
              <div className="text-[11px] opacity-75 mt-1 truncate" title={card.sub}>
                {card.sub}
              </div>
            </button>
          );
        })}
      </div>

      {/* Daily Inspectors Breakdown Table */}
      {inspectorsSummary.length > 0 && (
        <div
          className={`rounded-2xl border shadow-sm overflow-hidden ${
            dark ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200'
          }`}
        >
          <div
            className={`px-4 py-3 border-b flex flex-wrap items-center justify-between gap-2 ${
              dark ? 'border-slate-800 bg-slate-900/80' : 'border-slate-200 bg-slate-50/70'
            }`}
          >
            <div className="flex items-center gap-2">
              <Users className="w-4 h-4 text-blue-600" />
              <h3 className="font-bold text-sm">
                ملخص جميع المفتشين في الشيت (
                {summary.targetDate === '__ALL__'
                  ? 'كل التواريخ'
                  : summary.targetDate === '__PER_PDF__'
                  ? `متعدد الأيام — ${summary.scopedDatesCount || 0} يوم`
                  : summary.targetDate}
                )
              </h3>
              <span
                className={`text-xs px-2 py-0.5 rounded-full font-semibold ${
                  dark ? 'bg-slate-800 text-slate-300' : 'bg-slate-200 text-slate-700'
                }`}
              >
                إجمالي اليوم بالشيت: {summary.excelRowsOnDate} صف
              </span>
            </div>
            <span className={`text-xs ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
              اضغط على أي مفتش مرفوع له PDF لتصفية الجداول عليه
            </span>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-xs sm:text-sm text-right">
              <thead className={dark ? 'bg-slate-800/70 text-slate-300' : 'bg-slate-100/80 text-slate-600'}>
                <tr>
                  <th className="py-2.5 px-3 font-bold">المفتش (Inspector)</th>
                  <th className="py-2.5 px-3 font-bold text-center">في الشيت</th>
                  <th className="py-2.5 px-3 font-bold text-center">في الـ PDF</th>
                  <th className="py-2.5 px-3 font-bold text-center">مطابق</th>
                  <th className="py-2.5 px-3 font-bold text-center">ناقص</th>
                  <th className="py-2.5 px-3 font-bold text-center">مفتش آخر</th>
                  <th className="py-2.5 px-3 font-bold text-center">زيادة بالشيت</th>
                  <th className="py-2.5 px-3 font-bold text-center">اختلاف بيانات</th>
                  <th className="py-2.5 px-3 font-bold text-center">الحالة</th>
                </tr>
              </thead>
              <tbody className={`divide-y ${dark ? 'divide-slate-800' : 'divide-slate-100'}`}>
                {inspectorsSummary.map((insp) => {
                  const firstPdfId = insp.pdfFiles[0]?.pdfId;
                  const isActive = firstPdfId && activePdfFilter === firstPdfId;
                  return (
                    <tr
                      key={insp.inspectorKey}
                      onClick={() => {
                        if (firstPdfId) {
                          onSelectPdfFilter(isActive ? 'ALL' : firstPdfId);
                        }
                      }}
                      className={`transition ${
                        firstPdfId ? 'cursor-pointer' : ''
                      } ${
                        isActive
                          ? dark
                            ? 'bg-blue-950/60'
                            : 'bg-blue-50'
                          : dark
                          ? 'hover:bg-slate-800/50'
                          : 'hover:bg-slate-50'
                      }`}
                    >
                      <td className="py-2.5 px-3 font-bold">
                        <div className="flex items-center gap-2">
                          <span>{insp.inspectorName}</span>
                          {insp.excelDuplicates > 0 && (
                            <span className="px-1.5 py-0.5 rounded bg-orange-500/20 text-orange-600 dark:text-orange-300 text-[10px] font-bold">
                              تكرار بالشيت: {insp.excelDuplicates}
                            </span>
                          )}
                        </div>
                        {insp.pdfFiles.length > 0 && (
                          <div className={`text-[11px] font-normal mono-ltr text-right truncate max-w-[240px] ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
                            {insp.pdfFiles.length <= 2
                              ? insp.pdfFiles.map((f) => f.fileName).join(' + ')
                              : `${insp.pdfFiles.length} ملفات PDF (${insp.pdfFiles[0].fileName} ...)`}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center font-bold tabular-nums">{insp.excelRows}</td>
                      <td className="py-2.5 px-3 text-center font-bold tabular-nums">
                        {insp.hasPdf ? insp.pdfUnique : '—'}
                      </td>
                      <td className="py-2.5 px-3 text-center font-bold tabular-nums text-emerald-600 dark:text-emerald-400">
                        {insp.hasPdf ? insp.matchedCount : '—'}
                      </td>
                      <td className="py-2.5 px-3 text-center font-bold tabular-nums">
                        {insp.hasPdf ? (
                          <span className={insp.missingCount > 0 ? 'text-rose-600 dark:text-rose-400' : 'opacity-50'}>
                            {insp.missingCount}
                          </span>
                        ) : (
                          '—'
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center font-bold tabular-nums">
                        {insp.hasPdf ? (
                          <span className={insp.wrongInspCount > 0 ? 'text-amber-600 dark:text-amber-400' : 'opacity-50'}>
                            {insp.wrongInspCount}
                          </span>
                        ) : (
                          '—'
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center font-bold tabular-nums">
                        {insp.hasPdf ? (
                          <span className={insp.extraCount > 0 ? 'text-cyan-600 dark:text-cyan-400' : 'opacity-50'}>
                            {insp.extraCount}
                          </span>
                        ) : (
                          '—'
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center font-bold tabular-nums">
                        {insp.hasPdf ? (
                          <span className={insp.mismatchCount > 0 ? 'text-orange-600 dark:text-orange-400' : 'opacity-50'}>
                            {insp.mismatchCount}
                          </span>
                        ) : (
                          '—'
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        {insp.auditStatus === 'exact_match' ? (
                          <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-emerald-500/15 text-emerald-700 dark:text-emerald-300">
                            مطابق 100%
                          </span>
                        ) : insp.auditStatus === 'has_issues' ? (
                          <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-amber-500/15 text-amber-700 dark:text-amber-300">
                            يوجد فروقات
                          </span>
                        ) : (
                          <span className={`inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-medium ${dark ? 'bg-slate-800 text-slate-400' : 'bg-slate-100 text-slate-500'}`}>
                            بانتظار PDF
                          </span>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </section>
  );
}
