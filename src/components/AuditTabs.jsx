import React, { useEffect, useMemo, useState } from 'react';
import {
  Search,
  Copy,
  MessageSquareText,
  Eye,
  XCircle,
  UserX,
  CalendarClock,
  PlusCircle,
  CopyCheck,
  FileWarning,
  ShieldAlert,
  CheckCircle2,
} from 'lucide-react';

export default function AuditTabs({
  dark,
  result,
  activeTab,
  activePdfFilter,
  onSelectTab,
  onSelectPdfFilter,
  onInspectItem,
  onCopyContainers,
  onCopyWhatsApp,
}) {
  const [query, setQuery] = useState('');
  const [mismatchFilter, setMismatchFilter] = useState('all'); // 'all' | 'value_diff' | 'excel_empty'
  const [matchedLimit, setMatchedLimit] = useState(100);

  const q = query.trim().toLowerCase();

  useEffect(() => {
    setMatchedLimit(100);
  }, [activeTab, activePdfFilter, q, mismatchFilter]);

  const matchesPdf = (item) => {
    if (activePdfFilter === 'ALL') return true;
    if (item.pdfId === activePdfFilter) return true;
    if (Array.isArray(item.linkedPdfIds) && item.linkedPdfIds.includes(activePdfFilter)) return true;
    return false;
  };

  const matchesQuery = (fields) => {
    if (!q) return true;
    return fields.some((f) => String(f || '').toLowerCase().includes(q));
  };

  const filtered = useMemo(() => {
    if (!result) return null;

    const missing = result.missingCompletely.filter(
      (x) =>
        matchesPdf(x) &&
        matchesQuery([x.container, x.pdfInspector, x.fileName, x.pdfRecord.line, x.pdfRecord.pdfNo, x.pdfRecord.dmg])
    );

    const wrongInspector = result.wrongInspector.filter(
      (x) =>
        matchesPdf(x) &&
        matchesQuery([
          x.container,
          x.pdfInspector,
          x.excelRow?.inspector,
          x.fileName,
          x.pdfRecord.line,
          x.pdfRecord.pdfNo,
          x.excelRow?.serial,
        ])
    );

    const wrongDate = result.wrongDate.filter(
      (x) =>
        matchesPdf(x) &&
        matchesQuery([
          x.container,
          x.pdfInspector,
          x.excelRow?.inspector,
          x.excelRow?.date,
          x.fileName,
          x.excelRow?.serial,
        ])
    );

    const extra = result.extraInExcel.filter(
      (x) =>
        matchesPdf(x) &&
        matchesQuery([x.container, x.inspectorName, x.excelRow.line, x.excelRow.serial, x.fileName])
    );

    const mismatches = result.fieldMismatches
      .filter((x) => matchesPdf(x))
      .filter((x) => {
        if (mismatchFilter === 'value_diff') return x.hasValueDiff;
        if (mismatchFilter === 'excel_empty') return x.hasExcelEmpty;
        return true;
      })
      .filter((x) =>
        matchesQuery([
          x.container,
          x.pdfInspector,
          x.fileName,
          x.excelRow?.serial,
          ...x.diffs.map((d) => `${d.field} ${d.pdfValue} ${d.excelValue}`),
        ])
      );

    const pdfInternalDups = result.duplicates.pdfInternal.filter(
      (d) =>
        (activePdfFilter === 'ALL' || d.pdfId === activePdfFilter) &&
        matchesQuery([d.container, d.fileName, d.inspectorName])
    );
    const crossPdfDups = result.duplicates.crossPdf.filter(
      (d) =>
        (activePdfFilter === 'ALL' || d.occurrences.some((o) => o.pdfId === activePdfFilter)) &&
        matchesQuery([d.container, ...d.occurrences.map((o) => `${o.fileName} ${o.inspectorName}`)])
    );
    const excelDups = result.duplicates.excelSameDay.filter((d) =>
      matchesQuery([d.container, ...d.inspectors])
    );

    const qualityRows = [
      ...result.formattingAnomalies.map((r) => ({ kind: 'format', row: r })),
      ...result.missingCellRows.map((r) => ({ kind: 'missing_cell', row: r })),
    ].filter((x) =>
      matchesQuery([x.row.container, x.row.rawContainer, x.row.inspector, x.row.serial, ...x.row.missingFields])
    );

    const matched = result.matched.filter(
      (x) =>
        matchesPdf(x) &&
        matchesQuery([
          x.container,
          x.pdfInspector,
          x.fileName,
          x.pdfRecord.line,
          x.pdfRecord.pdfNo,
          x.excelRow?.serial,
        ])
    );

    return {
      missing,
      wrongInspector,
      wrongDate,
      extra,
      mismatches,
      duplicatesTotal: pdfInternalDups.length + crossPdfDups.length + excelDups.length,
      pdfInternalDups,
      crossPdfDups,
      excelDups,
      qualityRows,
      matched,
    };
  }, [result, activePdfFilter, q, mismatchFilter]);

  if (!result || !filtered) return null;

  const tabs = [
    { id: 'missing', label: 'الناقص بالكامل', count: filtered.missing.length, icon: XCircle, accent: 'rose' },
    { id: 'wrong_inspector', label: 'باسم مفتش آخر', count: filtered.wrongInspector.length, icon: UserX, accent: 'amber' },
    { id: 'wrong_date', label: 'بتاريخ مختلف', count: filtered.wrongDate.length, icon: CalendarClock, accent: 'violet' },
    { id: 'extra', label: 'زيادة بالشيت', count: filtered.extra.length, icon: PlusCircle, accent: 'cyan' },
    { id: 'duplicates', label: 'التكرارات', count: filtered.duplicatesTotal, icon: CopyCheck, accent: 'orange' },
    { id: 'mismatches', label: 'اختلاف البيانات', count: filtered.mismatches.length, icon: FileWarning, accent: 'amber' },
    { id: 'quality', label: 'جودة الشيت', count: filtered.qualityRows.length, icon: ShieldAlert, accent: 'slate' },
    { id: 'matched', label: 'المطابقة الكاملة', count: filtered.matched.length, icon: CheckCircle2, accent: 'emerald' },
  ];

  // Collect container numbers in the currently visible tab for 1-click Copy
  const getCurrentTabContainers = () => {
    switch (activeTab) {
      case 'missing':
        return filtered.missing.map((x) => x.container);
      case 'wrong_inspector':
        return filtered.wrongInspector.map((x) => x.container);
      case 'wrong_date':
        return filtered.wrongDate.map((x) => x.container);
      case 'extra':
        return filtered.extra.map((x) => x.container);
      case 'mismatches':
        return filtered.mismatches.map((x) => x.container);
      case 'duplicates':
        return [
          ...new Set([
            ...filtered.pdfInternalDups.map((d) => d.container),
            ...filtered.crossPdfDups.map((d) => d.container),
            ...filtered.excelDups.map((d) => d.container),
          ]),
        ];
      case 'quality':
        return [...new Set(filtered.qualityRows.map((x) => x.row.container))];
      case 'matched':
        return filtered.matched.map((x) => x.container);
      default:
        return [];
    }
  };

  const currentContainers = getCurrentTabContainers();

  const cardBg = dark ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200';
  const thCls = dark ? 'bg-slate-800/80 text-slate-300' : 'bg-slate-100 text-slate-600';
  const rowHover = dark ? 'hover:bg-slate-800/50' : 'hover:bg-slate-50';
  const divideCls = dark ? 'divide-slate-800' : 'divide-slate-100';

  const badgeColors = {
    rose: 'bg-rose-500/15 text-rose-600 dark:text-rose-400',
    amber: 'bg-amber-500/15 text-amber-700 dark:text-amber-300',
    violet: 'bg-violet-500/15 text-violet-700 dark:text-violet-300',
    cyan: 'bg-cyan-500/15 text-cyan-700 dark:text-cyan-300',
    orange: 'bg-orange-500/15 text-orange-700 dark:text-orange-300',
    emerald: 'bg-emerald-500/15 text-emerald-700 dark:text-emerald-300',
    slate: dark ? 'bg-slate-800 text-slate-300' : 'bg-slate-200 text-slate-700',
  };

  const renderEmpty = (title, subtitle) => (
    <div className="py-12 px-4 text-center">
      <CheckCircle2 className="w-10 h-10 mx-auto text-emerald-500 mb-2 opacity-90" />
      <p className="font-bold text-sm sm:text-base">{title}</p>
      {subtitle && <p className={`text-xs mt-1 ${dark ? 'text-slate-400' : 'text-slate-500'}`}>{subtitle}</p>}
    </div>
  );

  return (
    <section className={`rounded-2xl border shadow-sm overflow-hidden ${cardBg}`}>
      {/* Top Toolbar: PDF Filter Pills (<=6) or Select Dropdown (>6 for 100+ PDFs) + Search + Copy Actions */}
      <div className={`p-3.5 sm:p-4 border-b space-y-3 ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
        {/* Multi-PDF Filter Bar */}
        {result.perPdfResults.length > 1 && result.perPdfResults.length <= 6 && (
          <div className="flex items-center gap-1.5 flex-wrap">
            <span className={`text-xs font-bold ml-1 ${dark ? 'text-slate-400' : 'text-slate-500'}`}>تصفية حسب الملف:</span>
            <button
              type="button"
              onClick={() => onSelectPdfFilter('ALL')}
              className={`px-3 py-1 rounded-full text-xs font-bold transition cursor-pointer ${
                activePdfFilter === 'ALL'
                  ? 'bg-blue-600 text-white shadow-xs'
                  : dark
                  ? 'bg-slate-800 text-slate-300 hover:bg-slate-700'
                  : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
              }`}
            >
              الكل (مجمع — {result.perPdfResults.length} ملفات)
            </button>
            {result.perPdfResults.map((p) => (
              <button
                key={p.pdfId}
                type="button"
                onClick={() => onSelectPdfFilter(p.pdfId)}
                className={`px-3 py-1 rounded-full text-xs font-semibold transition cursor-pointer ${
                  activePdfFilter === p.pdfId
                    ? 'bg-blue-600 text-white shadow-xs'
                    : dark
                    ? 'bg-slate-800 text-slate-300 hover:bg-slate-700'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                {p.resolvedInspectorName} ({p.pdfUniqueCount})
              </button>
            ))}
          </div>
        )}

        {result.perPdfResults.length > 6 && (
          <div className="flex items-center gap-2 flex-wrap">
            <label htmlFor="pdf-scope-select" className={`text-xs font-bold ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
              تصفية حسب ملف PDF ({result.perPdfResults.length} ملف):
            </label>
            <select
              id="pdf-scope-select"
              name="pdf-scope-select"
              value={activePdfFilter}
              onChange={(e) => onSelectPdfFilter(e.target.value)}
              className={`rounded-xl border px-3 py-1.5 text-xs font-semibold max-w-full sm:max-w-md focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                dark
                  ? 'bg-slate-800 border-slate-700 text-slate-100'
                  : 'bg-slate-50 border-slate-300 text-slate-900'
              }`}
            >
              <option value="ALL">الكل (مجمع — {result.perPdfResults.length} ملف PDF)</option>
              {result.perPdfResults.map((p) => (
                <option key={p.pdfId} value={p.pdfId}>
                  {p.fileName} — {p.resolvedInspectorName}
                  {p.effectiveDate ? ` [${p.effectiveDate}]` : ''} ({p.pdfUniqueCount} حاوية
                  {p.missingCompletely.length > 0 ? ` • ناقص ${p.missingCompletely.length}` : ''})
                </option>
              ))}
            </select>
          </div>
        )}

        {/* Search + Copy Actions */}
        <div className="flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-2.5">
          <div className="relative flex-1 max-w-md">
            <Search className={`w-4 h-4 absolute right-3 top-1/2 -translate-y-1/2 ${dark ? 'text-slate-400' : 'text-slate-400'}`} />
            <input
              id="audit-search"
              name="audit-search"
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="بحث برقم الحاوية، المفتش، الخط الملاحي، المسلسل..."
              className={`w-full pr-9 pl-3 py-2 rounded-xl border text-xs sm:text-sm focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                dark
                  ? 'bg-slate-800 border-slate-700 text-slate-100 placeholder-slate-400'
                  : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-400'
              }`}
            />
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              type="button"
              disabled={currentContainers.length === 0}
              onClick={() => onCopyContainers(currentContainers)}
              className={`inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-bold border transition cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
                dark
                  ? 'bg-slate-800 border-slate-700 hover:bg-slate-700 text-slate-100'
                  : 'bg-white border-slate-300 hover:bg-slate-50 text-slate-800'
              }`}
            >
              <Copy className="w-3.5 h-3.5" />
              نسخ الأرقام ({currentContainers.length})
            </button>
            <button
              type="button"
              onClick={onCopyWhatsApp}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-bold bg-emerald-600 hover:bg-emerald-700 text-white transition cursor-pointer shadow-xs"
            >
              <MessageSquareText className="w-3.5 h-3.5" />
              نسخ ملخص واتساب
            </button>
          </div>
        </div>
      </div>

      {/* Tabs Strip */}
      <div
        className={`flex items-center gap-1 overflow-x-auto px-3 pt-2.5 border-b ${
          dark ? 'border-slate-800 bg-slate-950/40' : 'border-slate-200 bg-slate-50/80'
        }`}
      >
        {tabs.map((tab) => {
          const Icon = tab.icon;
          const isSelected = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              onClick={() => onSelectTab(tab.id)}
              className={`inline-flex items-center gap-1.5 px-3 py-2.5 text-xs sm:text-sm font-bold whitespace-nowrap border-b-2 transition cursor-pointer ${
                isSelected
                  ? 'border-blue-600 text-blue-600 dark:text-blue-400'
                  : dark
                  ? 'border-transparent text-slate-400 hover:text-slate-200'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              <Icon className="w-4 h-4 shrink-0" />
              <span>{tab.label}</span>
              <span
                className={`px-1.5 py-0.5 rounded-full text-[11px] font-extrabold tabular-nums ${
                  tab.count > 0 ? badgeColors[tab.accent] : dark ? 'bg-slate-800 text-slate-500' : 'bg-slate-200/80 text-slate-500'
                }`}
              >
                {tab.count}
              </span>
            </button>
          );
        })}
      </div>

      {/* Tab Content Area */}
      <div className="overflow-x-auto">
        {/* 1. Missing Completely */}
        {activeTab === 'missing' && (
          filtered.missing.length === 0 ? (
            renderEmpty('ممتاز! لا توجد أي حاويات ناقصة بالكامل من الشيت', 'جميع حاويات الـ PDF موجودة في ملف الإكسيل.')
          ) : (
            <table className="w-full text-xs sm:text-sm text-right">
              <thead className={thCls}>
                <tr>
                  <th className="py-2.5 px-3 font-bold"># PDF</th>
                  <th className="py-2.5 px-3 font-bold">رقم الحاوية</th>
                  <th className="py-2.5 px-3 font-bold">المفتش</th>
                  <th className="py-2.5 px-3 font-bold text-center">المقاس / النوع</th>
                  <th className="py-2.5 px-3 font-bold text-center">الخط</th>
                  <th className="py-2.5 px-3 font-bold text-center">DMG</th>
                  <th className="py-2.5 px-3 font-bold text-center">الوقت</th>
                  <th className="py-2.5 px-3 font-bold text-center">صفحة</th>
                  <th className="py-2.5 px-3 font-bold text-center">تفاصيل</th>
                </tr>
              </thead>
              <tbody className={`divide-y ${divideCls}`}>
                {filtered.missing.slice(0, matchedLimit).map((item, idx) => (
                  <tr
                    key={`${item.pdfId}-${item.container}-${idx}`}
                    onClick={() => onInspectItem({ ...item, targetDate: result.summary.targetDate })}
                    className={`cursor-pointer transition ${rowHover}`}
                  >
                    <td className="py-2.5 px-3 font-bold tabular-nums">{item.pdfRecord.pdfNo || '—'}</td>
                    <td className="py-2.5 px-3 font-extrabold mono-ltr text-right text-rose-600 dark:text-rose-400">
                      {item.container}
                    </td>
                    <td className="py-2.5 px-3 font-medium">{item.pdfInspector}</td>
                    <td className="py-2.5 px-3 text-center">
                      {item.pdfRecord.size || '—'} / {item.pdfRecord.rawType || item.pdfRecord.type || '—'}
                    </td>
                    <td className="py-2.5 px-3 text-center font-semibold">{item.pdfRecord.line || '—'}</td>
                    <td className="py-2.5 px-3 text-center">
                      <span
                        className={`px-2 py-0.5 rounded-full text-[11px] font-bold ${
                          item.pdfRecord.dmg === 'YES'
                            ? 'bg-rose-500/15 text-rose-600 dark:text-rose-400'
                            : 'bg-slate-500/10 text-slate-600 dark:text-slate-300'
                        }`}
                      >
                        {item.pdfRecord.dmg || '—'}
                      </span>
                    </td>
                    <td className="py-2.5 px-3 text-center mono-ltr">{item.pdfRecord.time || '—'}</td>
                    <td className="py-2.5 px-3 text-center tabular-nums">ص{item.pdfRecord.page}</td>
                    <td className="py-2.5 px-3 text-center">
                      <span className="inline-flex items-center gap-1 text-blue-600 dark:text-blue-400 font-semibold text-xs">
                        <Eye className="w-3.5 h-3.5" />
                        عرض
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )
        )}

        {/* 2. Wrong Inspector */}
        {activeTab === 'wrong_inspector' && (
          filtered.wrongInspector.length === 0 ? (
            renderEmpty('لا توجد حاويات مسجلة باسم مفتش آخر', 'كل الحاويات المطابقة في هذا اليوم مسجلة تحت اسم المفتش الصحيح.')
          ) : (
            <table className="w-full text-xs sm:text-sm text-right">
              <thead className={thCls}>
                <tr>
                  <th className="py-2.5 px-3 font-bold">رقم الحاوية</th>
                  <th className="py-2.5 px-3 font-bold">مفتش الـ PDF</th>
                  <th className="py-2.5 px-3 font-bold">مفتش الشيت (المسجل فعلياً)</th>
                  <th className="py-2.5 px-3 font-bold text-center">مسلسل PDF / الشيت</th>
                  <th className="py-2.5 px-3 font-bold text-center">الخط / DMG</th>
                  <th className="py-2.5 px-3 font-bold text-center">الوقت (PDF ← شيت)</th>
                  <th className="py-2.5 px-3 font-bold text-center">مقارنة</th>
                </tr>
              </thead>
              <tbody className={`divide-y ${divideCls}`}>
                {filtered.wrongInspector.slice(0, matchedLimit).map((item, idx) => (
                  <tr
                    key={`${item.pdfId}-${item.container}-${idx}`}
                    onClick={() => onInspectItem({ ...item, targetDate: result.summary.targetDate })}
                    className={`cursor-pointer transition ${rowHover}`}
                  >
                    <td className="py-2.5 px-3 font-extrabold mono-ltr text-right text-amber-600 dark:text-amber-400">
                      {item.container}
                    </td>
                    <td className="py-2.5 px-3 font-bold">{item.pdfInspector}</td>
                    <td className="py-2.5 px-3">
                      <span className="px-2 py-0.5 rounded-lg bg-amber-500/15 text-amber-700 dark:text-amber-300 font-bold">
                        {item.excelRow?.inspector || '—'}
                      </span>
                    </td>
                    <td className="py-2.5 px-3 text-center text-xs">
                      PDF #{item.pdfRecord.pdfNo || '—'} (ص{item.pdfRecord.page}) • شيت #{item.excelRow?.serial || '—'} (صف {item.excelRow?.excelRowNumber})
                    </td>
                    <td className="py-2.5 px-3 text-center">
                      {item.excelRow?.line || item.pdfRecord.line || '—'} / {item.excelRow?.dmg || '—'}
                    </td>
                    <td className="py-2.5 px-3 text-center mono-ltr text-xs">
                      {item.pdfRecord.time || '—'} ← {item.excelRow?.time || '—'}
                    </td>
                    <td className="py-2.5 px-3 text-center">
                      <span className="inline-flex items-center gap-1 text-blue-600 dark:text-blue-400 font-semibold text-xs">
                        <Eye className="w-3.5 h-3.5" />
                        جنباً إلى جنب
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )
        )}

        {/* 3. Wrong Date */}
        {activeTab === 'wrong_date' && (
          filtered.wrongDate.length === 0 ? (
            renderEmpty('لا توجد حاويات مسجلة بتاريخ مختلف', 'لا يوجد ترحيل تواريخ بين تقارير الـ PDF وشيت الإكسيل.')
          ) : (
            <table className="w-full text-xs sm:text-sm text-right">
              <thead className={thCls}>
                <tr>
                  <th className="py-2.5 px-3 font-bold">رقم الحاوية</th>
                  <th className="py-2.5 px-3 font-bold">مفتش الـ PDF</th>
                  <th className="py-2.5 px-3 font-bold text-center">التاريخ المسجل بالشيت</th>
                  <th className="py-2.5 px-3 font-bold">مفتش الشيت</th>
                  <th className="py-2.5 px-3 font-bold text-center">مسلسل / صف الشيت</th>
                  <th className="py-2.5 px-3 font-bold text-center">تفاصيل</th>
                </tr>
              </thead>
              <tbody className={`divide-y ${divideCls}`}>
                {filtered.wrongDate.slice(0, matchedLimit).map((item, idx) => (
                  <tr
                    key={`${item.pdfId}-${item.container}-${idx}`}
                    onClick={() => onInspectItem({ ...item, targetDate: result.summary.targetDate })}
                    className={`cursor-pointer transition ${rowHover}`}
                  >
                    <td className="py-2.5 px-3 font-extrabold mono-ltr text-right text-violet-600 dark:text-violet-400">
                      {item.container}
                    </td>
                    <td className="py-2.5 px-3 font-semibold">{item.pdfInspector}</td>
                    <td className="py-2.5 px-3 text-center">
                      <span className="px-2 py-0.5 rounded-lg bg-violet-500/15 text-violet-700 dark:text-violet-300 font-bold mono-ltr">
                        {item.excelRow?.date || '—'}
                      </span>
                    </td>
                    <td className="py-2.5 px-3">{item.excelRow?.inspector || '—'}</td>
                    <td className="py-2.5 px-3 text-center">
                      #{item.excelRow?.serial || '—'} (صف {item.excelRow?.excelRowNumber})
                    </td>
                    <td className="py-2.5 px-3 text-center">
                      <span className="inline-flex items-center gap-1 text-blue-600 dark:text-blue-400 font-semibold text-xs">
                        <Eye className="w-3.5 h-3.5" />
                        عرض
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )
        )}

        {/* 4. Extra in Excel */}
        {activeTab === 'extra' && (
          filtered.extra.length === 0 ? (
            renderEmpty('لا توجد حاويات زائدة في الشيت', 'كل الحاويات المسجلة للمفتشين المرفوع لهم PDF موجودة بالفعل في تقاريرهم.')
          ) : (
            <table className="w-full text-xs sm:text-sm text-right">
              <thead className={thCls}>
                <tr>
                  <th className="py-2.5 px-3 font-bold">مسلسل الشيت</th>
                  <th className="py-2.5 px-3 font-bold text-center">صف الشيت</th>
                  <th className="py-2.5 px-3 font-bold">رقم الحاوية</th>
                  <th className="py-2.5 px-3 font-bold">المفتش</th>
                  <th className="py-2.5 px-3 font-bold text-center">المقاس / النوع</th>
                  <th className="py-2.5 px-3 font-bold text-center">الخط</th>
                  <th className="py-2.5 px-3 font-bold text-center">DMG</th>
                  <th className="py-2.5 px-3 font-bold text-center">الوقت</th>
                </tr>
              </thead>
              <tbody className={`divide-y ${divideCls}`}>
                {filtered.extra.slice(0, matchedLimit).map((item, idx) => (
                  <tr
                    key={`${item.inspectorName}-${item.container}-${idx}`}
                    onClick={() =>
                      onInspectItem({
                        status: 'extra',
                        container: item.container,
                        pdfInspector: item.inspectorName,
                        fileName: item.fileName,
                        pdfRecord: null,
                        excelRow: item.excelRow,
                        targetDate: result.summary.targetDate,
                      })
                    }
                    className={`cursor-pointer transition ${rowHover}`}
                  >
                    <td className="py-2.5 px-3 font-bold tabular-nums">{item.excelRow.serial || '—'}</td>
                    <td className="py-2.5 px-3 text-center tabular-nums">صف {item.excelRow.excelRowNumber}</td>
                    <td className="py-2.5 px-3 font-extrabold mono-ltr text-right text-cyan-600 dark:text-cyan-400">
                      {item.container}
                    </td>
                    <td className="py-2.5 px-3 font-semibold">{item.inspectorName}</td>
                    <td className="py-2.5 px-3 text-center">
                      {item.excelRow.rawSize || '—'} / {item.excelRow.rawType || '—'}
                    </td>
                    <td className="py-2.5 px-3 text-center">{item.excelRow.line || '—'}</td>
                    <td className="py-2.5 px-3 text-center">{item.excelRow.dmg || '—'}</td>
                    <td className="py-2.5 px-3 text-center mono-ltr">{item.excelRow.time || '—'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )
        )}

        {/* 5. Duplicates */}
        {activeTab === 'duplicates' && (
          filtered.duplicatesTotal === 0 ? (
            renderEmpty('لا توجد أي تكرارات!', 'تم فحص كل ملف PDF داخلياً، وبين ملفات الـ PDF، وداخل شيت الإكسيل لليوم بالكامل.')
          ) : (
            <div className="p-4 space-y-5">
              {filtered.pdfInternalDups.length > 0 && (
                <div>
                  <h4 className="font-bold text-xs sm:text-sm mb-2 text-orange-600 dark:text-orange-400">
                    تكرارات داخل نفس ملف الـ PDF ({filtered.pdfInternalDups.length})
                  </h4>
                  <div className={`rounded-xl border overflow-hidden ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
                    <table className="w-full text-xs sm:text-sm text-right">
                      <thead className={thCls}>
                        <tr>
                          <th className="py-2 px-3">رقم الحاوية</th>
                          <th className="py-2 px-3">ملف الـ PDF / المفتش</th>
                          <th className="py-2 px-3 text-center">مرات الظهور</th>
                          <th className="py-2 px-3">المواضع</th>
                        </tr>
                      </thead>
                      <tbody className={`divide-y ${divideCls}`}>
                        {filtered.pdfInternalDups.slice(0, matchedLimit).map((d, i) => (
                          <tr key={i}>
                            <td className="py-2 px-3 font-extrabold mono-ltr text-right">{d.container}</td>
                            <td className="py-2 px-3">{d.fileName} ({d.inspectorName})</td>
                            <td className="py-2 px-3 text-center font-bold">{d.count}</td>
                            <td className="py-2 px-3 text-xs">
                              {d.records.map((r) => `ص${r.page} #${r.pdfNo || '—'} (${r.time || '—'})`).join(' | ')}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {filtered.crossPdfDups.length > 0 && (
                <div>
                  <h4 className="font-bold text-xs sm:text-sm mb-2 text-rose-600 dark:text-rose-400">
                    حاويات مكررة بين أكثر من ملف PDF ({filtered.crossPdfDups.length})
                  </h4>
                  <div className={`rounded-xl border overflow-hidden ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
                    <table className="w-full text-xs sm:text-sm text-right">
                      <thead className={thCls}>
                        <tr>
                          <th className="py-2 px-3">رقم الحاوية</th>
                          <th className="py-2 px-3 text-center">عدد الملفات</th>
                          <th className="py-2 px-3">المفتشون / الملفات</th>
                        </tr>
                      </thead>
                      <tbody className={`divide-y ${divideCls}`}>
                        {filtered.crossPdfDups.slice(0, matchedLimit).map((d, i) => (
                          <tr key={i}>
                            <td className="py-2 px-3 font-extrabold mono-ltr text-right">{d.container}</td>
                            <td className="py-2 px-3 text-center font-bold">{d.pdfCount}</td>
                            <td className="py-2 px-3 text-xs">
                              {d.occurrences.map((o) => `${o.inspectorName} (${o.fileName} #${o.pdfNo || '—'})`).join(' • ')}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {filtered.excelDups.length > 0 && (
                <div>
                  <h4 className="font-bold text-xs sm:text-sm mb-2 text-amber-600 dark:text-amber-400">
                    تكرارات داخل شيت الإكسيل في نفس اليوم ({filtered.excelDups.length})
                  </h4>
                  <div className={`rounded-xl border overflow-hidden ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
                    <table className="w-full text-xs sm:text-sm text-right">
                      <thead className={thCls}>
                        <tr>
                          <th className="py-2 px-3">رقم الحاوية</th>
                          <th className="py-2 px-3 text-center">النوع</th>
                          <th className="py-2 px-3 text-center">التكرار</th>
                          <th className="py-2 px-3">صفوف الشيت</th>
                        </tr>
                      </thead>
                      <tbody className={`divide-y ${divideCls}`}>
                        {filtered.excelDups.slice(0, matchedLimit).map((d, i) => (
                          <tr key={i}>
                            <td className="py-2 px-3 font-extrabold mono-ltr text-right">{d.container}</td>
                            <td className="py-2 px-3 text-center">
                              <span className="px-2 py-0.5 rounded-full text-[11px] font-bold bg-amber-500/15 text-amber-700 dark:text-amber-300">
                                {d.scope === 'cross_inspector' ? 'بين مفتشين مختلفين' : 'نفس المفتش'}
                              </span>
                            </td>
                            <td className="py-2 px-3 text-center font-bold">{d.count}</td>
                            <td className="py-2 px-3 text-xs">
                              {d.rows.map((r) => `صف ${r.excelRowNumber} (#${r.serial || '—'} - ${r.inspector} - ${r.time || '—'})`).join(' | ')}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )
        )}

        {/* 6. Field Mismatches */}
        {activeTab === 'mismatches' && (
          <div>
            <div className={`px-4 py-2.5 border-b flex items-center gap-2 flex-wrap ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
              <span className="text-xs font-bold">عرض:</span>
              {[
                { id: 'all', label: 'الكل' },
                { id: 'value_diff', label: 'اختلاف قيمة فعلي (DMG / مقاس / نوع / خط)' },
                { id: 'excel_empty', label: 'خانات فارغة بالشيت وموجودة بالـ PDF' },
              ].map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => setMismatchFilter(opt.id)}
                  className={`px-2.5 py-1 rounded-lg text-xs font-semibold cursor-pointer ${
                    mismatchFilter === opt.id
                      ? 'bg-blue-600 text-white'
                      : dark
                      ? 'bg-slate-800 text-slate-300 hover:bg-slate-700'
                      : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>

            {filtered.mismatches.length === 0 ? (
              renderEmpty('لا توجد اختلافات في البيانات!', 'جميع القيم (الإصابة DMG، المقاس، النوع، الخط الملاحي) متطابقة بين الـ PDF والإكسيل.')
            ) : (
              <table className="w-full text-xs sm:text-sm text-right">
                <thead className={thCls}>
                  <tr>
                    <th className="py-2.5 px-3 font-bold">رقم الحاوية</th>
                    <th className="py-2.5 px-3 font-bold">المفتش</th>
                    <th className="py-2.5 px-3 font-bold text-center">صف الشيت</th>
                    <th className="py-2.5 px-3 font-bold">تفاصيل الاختلاف (PDF ← الشيت)</th>
                    <th className="py-2.5 px-3 font-bold text-center">مقارنة</th>
                  </tr>
                </thead>
                <tbody className={`divide-y ${divideCls}`}>
                  {filtered.mismatches.slice(0, matchedLimit).map((item, idx) => (
                    <tr
                      key={`${item.pdfId}-${item.container}-${idx}`}
                      onClick={() => onInspectItem({ ...item, targetDate: result.summary.targetDate })}
                      className={`cursor-pointer transition ${rowHover}`}
                    >
                      <td className="py-2.5 px-3 font-extrabold mono-ltr text-right">{item.container}</td>
                      <td className="py-2.5 px-3 font-medium">{item.pdfInspector}</td>
                      <td className="py-2.5 px-3 text-center tabular-nums">
                        #{item.excelRow?.serial || '—'} (صف {item.excelRow?.excelRowNumber})
                      </td>
                      <td className="py-2.5 px-3">
                        <div className="flex flex-wrap gap-1.5">
                          {item.diffs.map((d, di) => (
                            <span
                              key={di}
                              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-lg text-xs font-bold ${
                                d.field === 'DMG' && d.kind === 'value_diff'
                                  ? 'bg-rose-500/15 text-rose-600 dark:text-rose-400'
                                  : d.kind === 'value_diff'
                                  ? 'bg-amber-500/15 text-amber-700 dark:text-amber-300'
                                  : dark
                                  ? 'bg-slate-800 text-slate-300'
                                  : 'bg-slate-100 text-slate-700'
                              }`}
                            >
                              {d.field}: {d.pdfValue} ≠ {d.excelValue}
                            </span>
                          ))}
                        </div>
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        <span className="inline-flex items-center gap-1 text-blue-600 dark:text-blue-400 font-semibold text-xs">
                          <Eye className="w-3.5 h-3.5" />
                          عرض
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {/* 7. Sheet Quality (Empty cells + Formatting anomalies) */}
        {activeTab === 'quality' && (
          filtered.qualityRows.length === 0 ? (
            renderEmpty('جودة بيانات الشيت ممتازة!', 'لا توجد خانات أساسية فارغة ولا أخطاء تنسيق في أرقام الحاويات في هذا اليوم.')
          ) : (
            <table className="w-full text-xs sm:text-sm text-right">
              <thead className={thCls}>
                <tr>
                  <th className="py-2.5 px-3 font-bold">صف الشيت</th>
                  <th className="py-2.5 px-3 font-bold">رقم الحاوية</th>
                  <th className="py-2.5 px-3 font-bold">المفتش</th>
                  <th className="py-2.5 px-3 font-bold">نوع الملاحظة</th>
                  <th className="py-2.5 px-3 font-bold">التفاصيل</th>
                </tr>
              </thead>
              <tbody className={`divide-y ${divideCls}`}>
                {filtered.qualityRows.slice(0, matchedLimit).map((qItem, idx) => (
                  <tr key={idx} className={rowHover}>
                    <td className="py-2.5 px-3 tabular-nums">
                      #{qItem.row.serial || '—'} (صف {qItem.row.excelRowNumber})
                    </td>
                    <td className="py-2.5 px-3 font-bold mono-ltr text-right">{qItem.row.rawContainer}</td>
                    <td className="py-2.5 px-3">{qItem.row.inspector || '—'}</td>
                    <td className="py-2.5 px-3">
                      <span
                        className={`px-2 py-0.5 rounded-full text-[11px] font-bold ${
                          qItem.kind === 'format'
                            ? 'bg-rose-500/15 text-rose-600 dark:text-rose-400'
                            : 'bg-amber-500/15 text-amber-700 dark:text-amber-300'
                        }`}
                      >
                        {qItem.kind === 'format' ? 'تنسيق رقم حاوية' : 'خانات فارغة'}
                      </span>
                    </td>
                    <td className="py-2.5 px-3 text-xs">
                      {qItem.kind === 'format'
                        ? !qItem.row.isValidISO
                          ? `لا يطابق تنسيق ISO القياسي (4 أحرف + 7 أرقام): "${qItem.row.rawContainer}"`
                          : `مسافات/رموز زائدة: "${qItem.row.rawContainer}" ← "${qItem.row.container}"`
                        : `خانات فارغة: ${qItem.row.missingFields.join('، ')}`}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )
        )}

        {/* 8. All Matched */}
        {activeTab === 'matched' && (
          filtered.matched.length === 0 ? (
            renderEmpty('لا توجد نتائج مطابقة للعرض', 'ارفع ملف الإكسيل وتقارير الـ PDF لبدء المراجعة.')
          ) : (
            <div>
              <table className="w-full text-xs sm:text-sm text-right">
                <thead className={thCls}>
                  <tr>
                    <th className="py-2.5 px-3 font-bold"># PDF</th>
                    <th className="py-2.5 px-3 font-bold">رقم الحاوية</th>
                    <th className="py-2.5 px-3 font-bold">المفتش</th>
                    <th className="py-2.5 px-3 font-bold text-center">مسلسل / صف الشيت</th>
                    <th className="py-2.5 px-3 font-bold text-center">المقاس / النوع</th>
                    <th className="py-2.5 px-3 font-bold text-center">الخط</th>
                    <th className="py-2.5 px-3 font-bold text-center">DMG</th>
                    <th className="py-2.5 px-3 font-bold text-center">ملاحظة</th>
                  </tr>
                </thead>
                <tbody className={`divide-y ${divideCls}`}>
                  {filtered.matched.slice(0, matchedLimit).map((item, idx) => (
                    <tr
                      key={`${item.pdfId}-${item.container}-${idx}`}
                      onClick={() => onInspectItem({ ...item, targetDate: result.summary.targetDate })}
                      className={`cursor-pointer transition ${rowHover}`}
                    >
                      <td className="py-2 px-3 tabular-nums">{item.pdfRecord.pdfNo || '—'}</td>
                      <td className="py-2 px-3 font-bold mono-ltr text-right text-emerald-700 dark:text-emerald-400">
                        {item.container}
                      </td>
                      <td className="py-2 px-3">{item.pdfInspector}</td>
                      <td className="py-2 px-3 text-center tabular-nums">
                        #{item.excelRow?.serial || '—'} (صف {item.excelRow?.excelRowNumber})
                      </td>
                      <td className="py-2 px-3 text-center">
                        {item.excelRow?.rawSize || item.pdfRecord.size || '—'} / {item.excelRow?.rawType || item.pdfRecord.type || '—'}
                      </td>
                      <td className="py-2 px-3 text-center">{item.excelRow?.line || item.pdfRecord.line || '—'}</td>
                      <td className="py-2 px-3 text-center">{item.excelRow?.dmg || item.pdfRecord.dmg || '—'}</td>
                      <td className="py-2 px-3 text-center">
                        {item.diffs.length > 0 ? (
                          <span className="px-2 py-0.5 rounded-full text-[11px] font-bold bg-amber-500/15 text-amber-700 dark:text-amber-300">
                            {item.diffs.length} ملاحظة
                          </span>
                        ) : (
                          <span className="text-emerald-600 dark:text-emerald-400 text-xs font-semibold">سليم ✓</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {filtered.matched.length > matchedLimit && (
                <div className="p-3 text-center border-t border-slate-200 dark:border-slate-800">
                  <button
                    type="button"
                    onClick={() => setMatchedLimit((n) => n + 200)}
                    className="px-4 py-1.5 rounded-lg text-xs font-bold bg-blue-600/10 text-blue-600 hover:bg-blue-600/20 cursor-pointer"
                  >
                    عرض المزيد ({filtered.matched.length - matchedLimit} حاوية متبقية)
                  </button>
                </div>
              )}
            </div>
          )
        )}

        {/* Generic Load More for other large tabs when handling 100+ PDFs */}
        {((activeTab === 'missing' && filtered.missing.length > matchedLimit) ||
          (activeTab === 'wrong_inspector' && filtered.wrongInspector.length > matchedLimit) ||
          (activeTab === 'wrong_date' && filtered.wrongDate.length > matchedLimit) ||
          (activeTab === 'extra' && filtered.extra.length > matchedLimit) ||
          (activeTab === 'mismatches' && filtered.mismatches.length > matchedLimit) ||
          (activeTab === 'quality' && filtered.qualityRows.length > matchedLimit) ||
          (activeTab === 'duplicates' &&
            (filtered.pdfInternalDups.length > matchedLimit ||
              filtered.crossPdfDups.length > matchedLimit ||
              filtered.excelDups.length > matchedLimit))) && (
          <div className="p-3 text-center border-t border-slate-200 dark:border-slate-800">
            <button
              type="button"
              onClick={() => setMatchedLimit((n) => n + 200)}
              className="px-4 py-1.5 rounded-lg text-xs font-bold bg-blue-600/10 text-blue-600 hover:bg-blue-600/20 cursor-pointer"
            >
              عرض المزيد من النتائج (+200 صف)
            </button>
          </div>
        )}
      </div>
    </section>
  );
}
