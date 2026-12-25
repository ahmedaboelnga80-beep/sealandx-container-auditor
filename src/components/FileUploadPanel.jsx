import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  FileSpreadsheet,
  FileText,
  Upload,
  Trash2,
  Plus,
  FolderPlus,
  AlertTriangle,
  CheckCircle2,
  Sparkles,
  UserCheck,
  Search,
  X,
} from 'lucide-react';
import { INSPECTOR_ALL, INSPECTOR_AUTO } from '../core/reconciler.js';
import { detectionMethodLabel } from '../utils/formatters.js';

/**
 * Recursively collect dropped File objects (supports dropping 100+ PDFs OR dropping entire folders!).
 */
async function collectDroppedPdfFiles(dataTransfer) {
  const items = Array.from(dataTransfer?.items || []);
  const entries = items
    .map((item) => (typeof item.webkitGetAsEntry === 'function' ? item.webkitGetAsEntry() : null))
    .filter(Boolean);

  if (entries.length === 0) {
    return Array.from(dataTransfer?.files || []).filter(
      (f) => f.type === 'application/pdf' || f.name.toLowerCase().endsWith('.pdf')
    );
  }

  const collected = [];
  const readEntry = async (entry) => {
    if (entry.isFile) {
      if (entry.name.toLowerCase().endsWith('.pdf')) {
        const file = await new Promise((res, rej) => entry.file(res, rej));
        collected.push(file);
      }
    } else if (entry.isDirectory) {
      const reader = entry.createReader();
      let batch;
      do {
        batch = await new Promise((res, rej) => reader.readEntries(res, rej));
        for (const child of batch) {
          await readEntry(child);
        }
      } while (batch.length > 0);
    }
  };

  for (const entry of entries) {
    try {
      await readEntry(entry);
    } catch {
      // ignore unreadable entries
    }
  }
  collected.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
  return collected;
}

export default function FileUploadPanel({
  dark,
  platform,
  excelWorkbook,
  excelParsed,
  pdfEntries,
  failedPdfImports = [],
  perPdfResults,
  availableInspectors,
  isBusy,
  onExcelFile,
  onPdfFiles,
  onNativeSelectPdfFiles,
  onNativeSelectPdfFolder,
  onRemovePdf,
  onClearPdfs,
  onClearFailedImports,
  onChangePdfInspector,
  onLoadDemo,
}) {
  const excelInputRef = useRef(null);
  const pdfInputRef = useRef(null);
  const pdfFolderInputRef = useRef(null);

  const [dragExcel, setDragExcel] = useState(false);
  const [dragPdf, setDragPdf] = useState(false);
  const [pdfSearch, setPdfSearch] = useState('');
  const [visiblePdfLimit, setVisiblePdfLimit] = useState(15);

  const isElectron = platform === 'electron' && Boolean(window.electronAPI?.selectPdfFiles);
  const isTouchMobile =
    platform === 'android' ||
    platform === 'ios' ||
    (typeof navigator !== 'undefined' &&
      (/iPhone|iPad|iPod|Android/i.test(navigator.userAgent || '') ||
        (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)));
  const showFolderPicker = isElectron || !isTouchMobile;

  useEffect(() => {
    if (pdfFolderInputRef.current) {
      pdfFolderInputRef.current.webkitdirectory = true;
      pdfFolderInputRef.current.setAttribute('webkitdirectory', '');
      pdfFolderInputRef.current.setAttribute('directory', '');
    }
  }, []);

  const resultMap = useMemo(
    () => new Map((perPdfResults || []).map((r) => [r.pdfId, r])),
    [perPdfResults]
  );

  const filteredPdfEntries = useMemo(() => {
    const q = pdfSearch.trim().toLowerCase();
    if (!q) return pdfEntries;
    return pdfEntries.filter((entry) => {
      const r = resultMap.get(entry.id);
      return (
        entry.parsed.fileName.toLowerCase().includes(q) ||
        (entry.parsed.detectedDate || '').toLowerCase().includes(q) ||
        (r?.resolvedInspectorName || '').toLowerCase().includes(q)
      );
    });
  }, [pdfEntries, pdfSearch, resultMap]);

  const handleExcelDrop = (e) => {
    e.preventDefault();
    setDragExcel(false);
    const file = e.dataTransfer?.files?.[0];
    if (file) onExcelFile(file);
  };

  const handlePdfDrop = async (e) => {
    e.preventDefault();
    setDragPdf(false);
    const hasDroppedItems =
      (e.dataTransfer?.items?.length || 0) > 0 || (e.dataTransfer?.files?.length || 0) > 0;
    const files = await collectDroppedPdfFiles(e.dataTransfer);
    if (files.length > 0 || hasDroppedItems) {
      onPdfFiles(files, { fromFolderOrDrop: true });
    }
  };

  const triggerAddPdfs = () => {
    if (isElectron && onNativeSelectPdfFiles) {
      onNativeSelectPdfFiles();
    } else {
      pdfInputRef.current?.click();
    }
  };

  const triggerAddPdfFolder = () => {
    if (isElectron && onNativeSelectPdfFolder) {
      onNativeSelectPdfFolder();
    } else {
      pdfFolderInputRef.current?.click();
    }
  };

  const cardBase = dark
    ? 'bg-slate-900 border-slate-800 text-slate-100'
    : 'bg-white border-slate-200 text-slate-900';

  const totalPdfContainers = useMemo(
    () => pdfEntries.reduce((sum, e) => sum + (e.parsed?.uniqueCount || 0), 0),
    [pdfEntries]
  );

  const countBadgeText =
    pdfEntries.length <= 100
      ? `${pdfEntries.length} / 100 ملف`
      : `${pdfEntries.length} ملف`;

  return (
    <section className="grid grid-cols-1 lg:grid-cols-12 gap-4">
      {/* Excel Upload Card */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setDragExcel(true);
        }}
        onDragLeave={(e) => {
          if (!e.currentTarget.contains(e.relatedTarget)) setDragExcel(false);
        }}
        onDrop={handleExcelDrop}
        className={`lg:col-span-5 rounded-2xl border shadow-sm p-4 sm:p-5 flex flex-col justify-between transition ${cardBase} ${
          dragExcel ? 'ring-2 ring-emerald-500' : ''
        }`}
      >
        <div>
          <div className="flex items-center justify-between gap-2 mb-3">
            <div className="flex items-center gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-emerald-500/15 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
                <FileSpreadsheet className="w-5 h-5" />
              </div>
              <div>
                <h2 className="font-bold text-sm sm:text-base">1. ملف شيت الإكسيل (Data-Entry)</h2>
                <p className={`text-xs ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
                  يدعم XLSX / XLS / XLSM / CSV — يقرأ جميع الشيتات تلقائياً
                </p>
              </div>
            </div>
            {!excelWorkbook && (
              <button
                type="button"
                onClick={onLoadDemo}
                className="inline-flex items-center gap-1.5 text-xs font-semibold px-2.5 py-1.5 rounded-lg bg-blue-600/10 text-blue-600 hover:bg-blue-600/20 transition cursor-pointer shrink-0"
                title="تحميل بيانات محاكاة للتجربة السريعة"
              >
                <Sparkles className="w-3.5 h-3.5" />
                بيانات تجريبية
              </button>
            )}
          </div>

          <input
            id="excel-file-input"
            name="excel-file-input"
            ref={excelInputRef}
            type="file"
            accept=".xlsx,.xls,.xlsm,.csv"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onExcelFile(f);
              e.target.value = '';
            }}
          />

          {!excelWorkbook ? (
            <div
              onClick={() => excelInputRef.current?.click()}
              className={`border-2 border-dashed rounded-xl p-6 text-center cursor-pointer transition ${
                dragExcel
                  ? 'border-emerald-500 bg-emerald-500/10'
                  : dark
                  ? 'border-slate-700 hover:border-emerald-500/70 hover:bg-slate-800/60'
                  : 'border-slate-300 hover:border-emerald-500 hover:bg-emerald-50/40'
              }`}
            >
              <Upload className="w-8 h-8 mx-auto mb-2 text-emerald-600" />
              <p className="font-semibold text-sm">اسحب ملف الإكسيل هنا أو اضغط للاختيار</p>
              <p className={`text-xs mt-1 ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
                مثال: <span className="mono-ltr">PSCCHC-DEC Data-Entry.xlsx</span>
              </p>
            </div>
          ) : (
            <div
              className={`rounded-xl border p-3.5 transition ${
                dragExcel
                  ? 'border-emerald-500 bg-emerald-500/10'
                  : dark
                  ? 'border-emerald-800/70 bg-emerald-950/30'
                  : 'border-emerald-200 bg-emerald-50/60'
              }`}
            >
              <div className="flex items-start justify-between gap-2">
                <div className="min-w-0">
                  <div className="flex items-center gap-1.5 text-emerald-600 dark:text-emerald-400 text-xs font-semibold mb-1">
                    <CheckCircle2 className="w-4 h-4 shrink-0" />
                    <span>تم تحميل الشيت بنجاح</span>
                    {excelWorkbook.isDemo && (
                      <span className="px-1.5 py-0.5 rounded bg-blue-600 text-white text-[10px]">تجريبي</span>
                    )}
                  </div>
                  <p className="font-bold text-sm truncate mono-ltr text-right" title={excelWorkbook.fileName}>
                    {excelWorkbook.fileName}
                  </p>
                  <div className={`flex flex-wrap gap-x-3 gap-y-1 text-xs mt-1.5 ${dark ? 'text-slate-300' : 'text-slate-600'}`}>
                    <span>الشيت: <strong>{excelParsed?.sheetName}</strong></span>
                    <span>•</span>
                    <span>الصفوف: <strong>{excelParsed?.rows?.length?.toLocaleString('en-US')}</strong></span>
                    <span>•</span>
                    <span>التواريخ: <strong>{excelParsed?.availableDates?.length || 0}</strong></span>
                    <span>•</span>
                    <span>المفتشون: <strong>{excelParsed?.availableInspectors?.length || 0}</strong></span>
                  </div>
                </div>
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={() => excelInputRef.current?.click()}
                  className={`shrink-0 px-3 py-1.5 rounded-lg text-xs font-semibold border transition cursor-pointer ${
                    dark
                      ? 'border-slate-700 bg-slate-800 hover:bg-slate-700 text-slate-200'
                      : 'border-slate-300 bg-white hover:bg-slate-50 text-slate-700'
                  }`}
                >
                  تغيير الملف
                </button>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* Multi-PDF Upload Card (Supports 100+ PDFs & Folder Import) */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setDragPdf(true);
        }}
        onDragLeave={(e) => {
          if (!e.currentTarget.contains(e.relatedTarget)) setDragPdf(false);
        }}
        onDrop={handlePdfDrop}
        className={`lg:col-span-7 rounded-2xl border shadow-sm p-4 sm:p-5 flex flex-col transition ${cardBase} ${
          dragPdf ? 'ring-2 ring-blue-500' : ''
        }`}
      >
        <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-xl bg-blue-500/15 text-blue-600 dark:text-blue-400 flex items-center justify-center shrink-0">
              <FileText className="w-5 h-5" />
            </div>
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <h2 className="font-bold text-sm sm:text-base">2. تقارير الـ PDF اليومية</h2>
                <span className="px-2 py-0.5 rounded-full text-[11px] font-bold bg-blue-600/15 text-blue-600 dark:text-blue-400">
                  {countBadgeText}
                </span>
                {totalPdfContainers > 0 && (
                  <span className="px-2 py-0.5 rounded-full text-[11px] font-bold bg-emerald-600/15 text-emerald-700 dark:text-emerald-300">
                    {totalPdfContainers.toLocaleString('en-US')} حاوية
                  </span>
                )}
              </div>
              <p className={`text-xs ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
                {showFolderPicker
                  ? 'يدعم إضافة حتى 100+ ملف PDF دفعة واحدة أو اختيار مجلد كامل — مع كشف تلقائي للمفتش والتاريخ'
                  : 'يدعم اختيار حتى 100+ ملف PDF دفعة واحدة من تطبيق الملفات (اضغط تحديد الكل) — مع كشف تلقائي للمفتش والتاريخ'}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1.5 flex-wrap">
            {pdfEntries.length > 0 && (
              <button
                type="button"
                disabled={isBusy}
                onClick={onClearPdfs}
                className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-semibold transition cursor-pointer ${
                  dark ? 'text-rose-400 hover:bg-rose-950/60' : 'text-rose-600 hover:bg-rose-50'
                }`}
              >
                <Trash2 className="w-3.5 h-3.5" />
                مسح الكل
              </button>
            )}
            {showFolderPicker && (
              <button
                type="button"
                disabled={isBusy}
                onClick={triggerAddPdfFolder}
                className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-semibold border transition cursor-pointer ${
                  dark
                    ? 'border-slate-700 bg-slate-800 hover:bg-slate-700 text-slate-100'
                    : 'border-slate-300 bg-slate-50 hover:bg-slate-100 text-slate-800'
                }`}
                title="استيراد كل ملفات الـ PDF داخل مجلد بضغطة واحدة"
              >
                <FolderPlus className="w-3.5 h-3.5 text-blue-600" />
                مجلد PDFs
              </button>
            )}
            <button
              type="button"
              disabled={isBusy}
              onClick={triggerAddPdfs}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-blue-600 hover:bg-blue-700 text-white transition cursor-pointer shadow-xs"
            >
              <Plus className="w-3.5 h-3.5" />
              إضافة PDF (متعدد)
            </button>
          </div>
        </div>

        {/* Hidden native HTML inputs (kept for Web/Mobile, Drag & Drop, and automated DOM tests) */}
        <input
          id="pdf-files-input"
          name="pdf-files-input"
          ref={pdfInputRef}
          type="file"
          accept=".pdf,application/pdf"
          multiple
          className="hidden"
          onChange={(e) => {
            const files = Array.from(e.target.files || []);
            onPdfFiles(files, { fromFolderOrDrop: true });
            e.target.value = '';
          }}
        />
        <input
          id="pdf-folder-input"
          name="pdf-folder-input"
          ref={pdfFolderInputRef}
          type="file"
          accept=".pdf,application/pdf"
          webkitdirectory=""
          directory=""
          multiple
          className="hidden"
          onChange={(e) => {
            const files = Array.from(e.target.files || []);
            onPdfFiles(files, { fromFolderOrDrop: true });
            e.target.value = '';
          }}
        />

        {/* Failed PDFs warning banner (if any file failed in a 100-PDF batch) */}
        {failedPdfImports.length > 0 && (
          <div className="mb-2.5 rounded-xl border border-rose-500/40 bg-rose-500/10 px-3 py-2 text-xs text-rose-700 dark:text-rose-300 flex items-start justify-between gap-2">
            <div className="space-y-0.5 min-w-0">
              <div className="font-bold flex items-center gap-1.5">
                <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                <span>تعذر قراءة {failedPdfImports.length} ملف أثناء الاستيراد:</span>
              </div>
              <div className="truncate opacity-90">
                {failedPdfImports.slice(0, 4).map((f) => f.fileName).join('، ')}
                {failedPdfImports.length > 4 ? ` (+${failedPdfImports.length - 4} أخرى)` : ''}
              </div>
            </div>
            <button
              type="button"
              onClick={onClearFailedImports}
              className="p-1 rounded hover:bg-rose-500/20 cursor-pointer shrink-0"
              title="إغلاق التنبيه"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        )}

        {pdfEntries.length === 0 ? (
          <div
            onClick={triggerAddPdfs}
            className={`border-2 border-dashed rounded-xl p-6 text-center cursor-pointer transition flex-1 flex flex-col items-center justify-center ${
              dragPdf
                ? 'border-blue-500 bg-blue-500/10'
                : dark
                ? 'border-slate-700 hover:border-blue-500/70 hover:bg-slate-800/60'
                : 'border-slate-300 hover:border-blue-500 hover:bg-blue-50/40'
            }`}
          >
            <Upload className="w-8 h-8 mx-auto mb-2 text-blue-600" />
            <p className="font-semibold text-sm">
              {showFolderPicker
                ? 'اسحب حتى 100+ ملف PDF (أو مجلد كامل) هنا أو اضغط للاختيار'
                : 'اضغط هنا لاختيار حتى 100+ ملف PDF دفعة واحدة'}
            </p>
            <p className={`text-xs mt-1 ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
              مثال: <span className="mono-ltr">Daily_20261217.pdf</span> — يدعم مراجعة يوم واحد أو شهر كامل دفعة واحدة
            </p>
          </div>
        ) : (
          <div className="space-y-2">
            {/* Search box when > 6 PDFs are loaded */}
            {pdfEntries.length > 6 && (
              <div className="relative">
                <Search className="w-3.5 h-3.5 absolute right-3 top-1/2 -translate-y-1/2 text-slate-400" />
                <input
                  id="pdf-list-search"
                  name="pdf-list-search"
                  type="text"
                  value={pdfSearch}
                  onChange={(e) => {
                    setPdfSearch(e.target.value);
                    setVisiblePdfLimit(15);
                  }}
                  placeholder={`ابحث في الـ ${pdfEntries.length} ملف PDF (بالاسم، المفتش، أو التاريخ)...`}
                  className={`w-full pr-8 pl-3 py-1.5 rounded-xl border text-xs focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                    dark
                      ? 'bg-slate-800 border-slate-700 text-slate-100 placeholder-slate-400'
                      : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-400'
                  }`}
                />
              </div>
            )}

            <div className="space-y-2 max-h-64 overflow-y-auto pr-0.5 rounded-xl">
              {filteredPdfEntries.slice(0, visiblePdfLimit).map((entry) => {
                const p = entry.parsed;
                const res = resultMap.get(entry.id);
                const hasIssues =
                  res &&
                  (res.missingCompletely.length > 0 ||
                    res.wrongInspector.length > 0 ||
                    res.wrongDate.length > 0 ||
                    res.pdfInternalDuplicates.length > 0);

                return (
                  <div
                    key={entry.id}
                    className={`rounded-xl border p-2.5 sm:p-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2 ${
                      dark
                        ? 'bg-slate-800/70 border-slate-700'
                        : 'bg-slate-50 border-slate-200'
                    }`}
                  >
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center gap-2 flex-wrap">
                        <span className="font-bold text-xs sm:text-sm mono-ltr truncate max-w-[230px]" title={p.fileName}>
                          {p.fileName}
                        </span>
                        <span className="px-2 py-0.5 rounded-full text-[11px] font-bold bg-blue-600/15 text-blue-600 dark:text-blue-400">
                          {p.uniqueCount} حاوية
                        </span>
                        <span className={`text-[11px] ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
                          ({p.pageCount} {p.pageCount === 1 ? 'صفحة' : 'صفحات'})
                        </span>
                        {p.detectedDate && (
                          <span className={`px-1.5 py-0.5 rounded text-[11px] mono-ltr ${dark ? 'bg-slate-700 text-slate-200' : 'bg-slate-200 text-slate-700'}`}>
                            {p.detectedDate}
                          </span>
                        )}
                        {res && (
                          <span
                            className={`px-2 py-0.5 rounded-full text-[11px] font-bold ${
                              hasIssues
                                ? 'bg-amber-500/15 text-amber-700 dark:text-amber-300'
                                : 'bg-emerald-500/15 text-emerald-700 dark:text-emerald-300'
                            }`}
                          >
                            {hasIssues
                              ? `ناقص: ${res.missingCompletely.length} | مفتش آخر: ${res.wrongInspector.length}`
                              : `مطابق ${res.matched.length}/${res.pdfUniqueCount}`}
                          </span>
                        )}
                      </div>

                      {p.isScannedWarning && (
                        <div className="mt-1 flex items-center gap-1.5 text-xs text-rose-600 dark:text-rose-400 font-semibold">
                          <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                          <span>تحذير: هذا الملف يبدو كصورة ممسوحة ضوئياً ولا يحتوي على نص قابل للقراءة!</span>
                        </div>
                      )}

                      {res && (
                        <div className={`mt-1 flex items-center gap-1.5 text-[11px] ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
                          <UserCheck className="w-3.5 h-3.5 text-emerald-500 shrink-0" />
                          <span>
                            المفتش: <strong className={dark ? 'text-slate-200' : 'text-slate-800'}>{res.resolvedInspectorName}</strong>
                          </span>
                          <span>•</span>
                          <span>{detectionMethodLabel(res.detectionMethod)}</span>
                        </div>
                      )}
                    </div>

                    <div className="flex items-center gap-2 shrink-0">
                      <select
                        id={`pdf-inspector-${entry.id}`}
                        name={`pdf-inspector-${entry.id}`}
                        aria-label={`تحديد المفتش لملف ${p.fileName}`}
                        value={entry.selectedInspector || INSPECTOR_AUTO}
                        onChange={(e) => onChangePdfInspector(entry.id, e.target.value)}
                        className={`text-xs rounded-lg border px-2 py-1.5 font-medium max-w-[175px] focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                          dark
                            ? 'bg-slate-900 border-slate-700 text-slate-100'
                            : 'bg-white border-slate-300 text-slate-800'
                        }`}
                      >
                        <option value={INSPECTOR_AUTO}>
                          تلقائي {res ? `(${res.resolvedInspectorName})` : ''}
                        </option>
                        <option value={INSPECTOR_ALL}>كل المفتشين (بدون تصفية)</option>
                        {(availableInspectors || []).map((insp) => (
                          <option key={insp} value={insp}>
                            {insp}
                          </option>
                        ))}
                      </select>

                      <button
                        type="button"
                        onClick={() => onRemovePdf(entry.id)}
                        className={`p-1.5 rounded-lg transition cursor-pointer ${
                          dark
                            ? 'text-slate-400 hover:text-rose-400 hover:bg-slate-700'
                            : 'text-slate-400 hover:text-rose-600 hover:bg-rose-50'
                        }`}
                        title="حذف ملف الـ PDF"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                );
              })}

              {filteredPdfEntries.length > visiblePdfLimit && (
                <div className="pt-1 text-center">
                  <button
                    type="button"
                    onClick={() => setVisiblePdfLimit((n) => n + 25)}
                    className="px-4 py-1.5 rounded-lg text-xs font-bold bg-blue-600/10 text-blue-600 hover:bg-blue-600/20 cursor-pointer"
                  >
                    عرض المزيد ({filteredPdfEntries.length - visiblePdfLimit} ملف PDF متبقي)
                  </button>
                </div>
              )}
            </div>
          </div>
        )}
      </div>
    </section>
  );
}
