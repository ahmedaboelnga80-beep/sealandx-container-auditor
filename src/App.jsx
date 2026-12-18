import React, { useEffect, useMemo, useState } from 'react';
import {
  Container,
  Download,
  Moon,
  Sun,
  Calendar,
  FileSpreadsheet,
  SlidersHorizontal,
  CheckCircle2,
  AlertCircle,
  Loader2,
  Smartphone,
  FolderOpen,
  Sparkles,
  RotateCcw,
} from 'lucide-react';
import { loadExcelWorkbook, parseExcelSheet } from './core/excelParser.js';
import { parsePdfArrayBuffer } from './core/pdfBrowserLoader.js';
import { DATE_ALL, INSPECTOR_AUTO, resolveDefaultDate, runReconciliation } from './core/reconciler.js';
import { generateAuditReportBuffer } from './core/reportExporter.js';
import { buildWhatsAppSummary } from './utils/formatters.js';
import {
  copyToClipboard,
  getRuntimePlatform,
  isIOSSafariBrowser,
  revealInExplorer,
  saveExcelExport,
} from './utils/platform.js';
import { buildDemoDataset } from './utils/demoData.js';
import FileUploadPanel from './components/FileUploadPanel.jsx';
import SummaryDashboard from './components/SummaryDashboard.jsx';
import AuditTabs from './components/AuditTabs.jsx';
import SideBySideModal from './components/SideBySideModal.jsx';
import ColumnMapModal from './components/ColumnMapModal.jsx';

export default function App() {
  const [dark, setDark] = useState(() => {
    try {
      return localStorage.getItem('sealandx_theme') === 'dark';
    } catch {
      return false;
    }
  });

  const [excelWorkbook, setExcelWorkbook] = useState(null);
  const [selectedSheet, setSelectedSheet] = useState('');
  const [customMapping, setCustomMapping] = useState(null);
  const [excelParsed, setExcelParsed] = useState(null);

  const [pdfEntries, setPdfEntries] = useState([]);
  const [targetDate, setTargetDate] = useState('');

  const [activeTab, setActiveTab] = useState('missing');
  const [activePdfFilter, setActivePdfFilter] = useState('ALL');
  const [inspectedItem, setInspectedItem] = useState(null);
  const [showColumnModal, setShowColumnModal] = useState(false);
  const [showIosTip, setShowIosTip] = useState(() => isIOSSafariBrowser());

  const [isBusy, setIsBusy] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [toast, setToast] = useState(null);

  const platform = useMemo(() => getRuntimePlatform(), []);

  useEffect(() => {
    try {
      localStorage.setItem('sealandx_theme', dark ? 'dark' : 'light');
    } catch {
      // ignore storage errors
    }
  }, [dark]);

  // Prevent browser/Electron from navigating away when a file is dropped outside a dropzone
  useEffect(() => {
    const prevent = (e) => e.preventDefault();
    window.addEventListener('dragover', prevent);
    window.addEventListener('drop', prevent);
    return () => {
      window.removeEventListener('dragover', prevent);
      window.removeEventListener('drop', prevent);
    };
  }, []);

  const showToast = (message, type = 'success', action = null) => {
    setToast({ message, type, action, id: Date.now() });
  };

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), toast.action ? 8000 : 3500);
    return () => clearTimeout(t);
  }, [toast]);

  // Re-parse Excel whenever sheet or customMapping changes
  useEffect(() => {
    if (!excelWorkbook) {
      setExcelParsed(null);
      return;
    }
    if (excelWorkbook.isDemo) {
      setExcelParsed(excelWorkbook._demoParsed);
      return;
    }
    const parsed = parseExcelSheet(excelWorkbook, selectedSheet, customMapping);
    setExcelParsed(parsed);
  }, [excelWorkbook, selectedSheet, customMapping]);

  // Auto-resolve targetDate when Excel or PDFs change if not manually chosen
  useEffect(() => {
    if (!excelParsed) return;
    const autoDate = resolveDefaultDate(
      excelParsed,
      pdfEntries.map((e) => e.parsed)
    );
    setTargetDate((prev) => {
      if (prev && (prev === DATE_ALL || excelParsed.availableDates.includes(prev))) {
        return prev;
      }
      return autoDate;
    });
  }, [excelParsed, pdfEntries]);

  // Live Reconciliation Result
  const result = useMemo(() => {
    if (!excelParsed) return null;
    return runReconciliation(excelParsed, pdfEntries, { targetDate });
  }, [excelParsed, pdfEntries, targetDate]);

  // Smart default tab when new audit finishes
  useEffect(() => {
    if (!result || pdfEntries.length === 0) return;
    if (result.summary.missingCompletelyCount > 0) setActiveTab('missing');
    else if (result.summary.wrongInspectorCount > 0) setActiveTab('wrong_inspector');
    else if (result.summary.wrongDateCount > 0) setActiveTab('wrong_date');
    else if (result.summary.extraInExcelCount > 0) setActiveTab('extra');
    else if (result.summary.totalDuplicatesCount > 0) setActiveTab('duplicates');
    else if (result.summary.fieldMismatchesCount > 0) setActiveTab('mismatches');
    else setActiveTab('matched');
  }, [pdfEntries.length, selectedSheet, targetDate]);

  const handleExcelFile = async (file) => {
    setIsBusy(true);
    try {
      const buf = await file.arrayBuffer();
      const loaded = loadExcelWorkbook(buf, file.name);
      setExcelWorkbook(loaded);
      setSelectedSheet(loaded.defaultSheet);
      setCustomMapping(null);
      setTargetDate('');
      showToast(`تم قراءة ملف الإكسيل "${file.name}" (الشيت: ${loaded.defaultSheet})`);
    } catch (err) {
      console.error(err);
      showToast(`تعذر قراءة ملف الإكسيل: ${err?.message || 'صيغة غير مدعومة'}`, 'error');
    } finally {
      setIsBusy(false);
    }
  };

  const handlePdfFiles = async (files) => {
    setIsBusy(true);
    try {
      const newEntries = [];
      for (const file of files) {
        const buf = await file.arrayBuffer();
        const parsed = await parsePdfArrayBuffer(buf, file.name);
        newEntries.push({
          id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
          parsed,
          selectedInspector: INSPECTOR_AUTO,
        });
      }
      setPdfEntries((prev) => [...prev, ...newEntries]);
      // If a PDF brings a specific date that exists in Excel, align targetDate automatically
      if (excelParsed && newEntries.length > 0) {
        const pdfDate = newEntries.find((e) => e.parsed.detectedDate)?.parsed.detectedDate;
        if (pdfDate && excelParsed.availableDates.includes(pdfDate)) {
          setTargetDate(pdfDate);
        }
      }
      const totalC = newEntries.reduce((s, e) => s + e.parsed.uniqueCount, 0);
      showToast(`تمت إضافة ${newEntries.length} ملف PDF (إجمالي ${totalC} حاوية)`);
    } catch (err) {
      console.error(err);
      showToast(`تعذر قراءة ملف الـ PDF: ${err?.message || 'خطأ غير متوقع'}`, 'error');
    } finally {
      setIsBusy(false);
    }
  };

  const handleRemovePdf = (pdfId) => {
    setPdfEntries((prev) => prev.filter((p) => p.id !== pdfId));
    if (activePdfFilter === pdfId) setActivePdfFilter('ALL');
  };

  const handleClearPdfs = () => {
    setPdfEntries([]);
    setActivePdfFilter('ALL');
  };

  const handleChangePdfInspector = (pdfId, inspectorValue) => {
    setPdfEntries((prev) =>
      prev.map((p) => (p.id === pdfId ? { ...p, selectedInspector: inspectorValue } : p))
    );
  };

  const handleLoadDemo = () => {
    const demo = buildDemoDataset();
    setExcelWorkbook(demo.loadedWorkbook);
    setSelectedSheet('DEC');
    setCustomMapping(null);
    setExcelParsed(demo.excelParsed);
    setPdfEntries(demo.pdfEntries);
    setTargetDate('2026-12-17');
    setActivePdfFilter('ALL');
    showToast('تم تحميل بيانات المحاكاة (تقرير MOHAMEDAYMAN + تقرير MOHMED IBRAHIM)');
  };

  const handleResetAll = () => {
    setExcelWorkbook(null);
    setExcelParsed(null);
    setSelectedSheet('');
    setCustomMapping(null);
    setPdfEntries([]);
    setTargetDate('');
    setActivePdfFilter('ALL');
    setInspectedItem(null);
  };

  const handleExportExcel = async () => {
    if (!result) return;
    setIsExporting(true);
    try {
      const dateTag =
        result.summary.targetDate && result.summary.targetDate !== DATE_ALL
          ? result.summary.targetDate
          : new Date().toISOString().slice(0, 10);
      const fileName = `Audit_Report_${dateTag}.xlsx`;
      const uint8 = await generateAuditReportBuffer(result, {
        excelFileName: excelWorkbook?.fileName,
        excelSheetName: excelParsed?.sheetName,
      });
      const res = await saveExcelExport(uint8, fileName);
      if (res.canceled) return;

      if (res.platform === 'electron' && res.filePath) {
        showToast(`تم حفظ تقرير الإكسيل بنجاح`, 'success', {
          label: 'فتح المجلد',
          onClick: () => revealInExplorer(res.filePath),
        });
      } else if (res.platform === 'android' || res.platform === 'ios') {
        showToast('تم تجهيز التقرير وفتح نافذة الحفظ/المشاركة');
      } else {
        showToast(`تم تحميل ملف التقرير: ${fileName}`);
      }
    } catch (err) {
      console.error(err);
      showToast(`فشل تصدير التقرير: ${err?.message || 'خطأ غير متوقع'}`, 'error');
    } finally {
      setIsExporting(false);
    }
  };

  const handleCopyContainers = async (containers) => {
    const ok = await copyToClipboard(containers.join('\n'));
    if (ok) {
      showToast(`تم نسخ ${containers.length} رقم حاوية إلى الحافظة`);
    } else {
      showToast('تعذر النسخ التلقائي للحافظة', 'error');
    }
  };

  const handleCopyWhatsApp = async () => {
    if (!result) return;
    const text = buildWhatsAppSummary(result, {
      excelFileName: excelWorkbook?.fileName,
      excelSheetName: excelParsed?.sheetName,
    });
    const ok = await copyToClipboard(text);
    if (ok) {
      showToast('تم نسخ ملخص المراجعة بصيغة جاهزة لواتساب ✓');
    } else {
      showToast('تعذر النسخ التلقائي للحافظة', 'error');
    }
  };

  const currentSheetMeta = excelWorkbook?.sheets?.find((s) => s.name === selectedSheet);

  const platformBadge =
    platform === 'electron'
      ? 'نسخة ويندوز'
      : platform === 'android'
      ? 'نسخة أندرويد'
      : platform === 'ios'
      ? 'نسخة آيفون'
      : 'نسخة ويب / أوفلاين';

  return (
    <div
      className={`min-h-screen transition-colors ${
        dark ? 'bg-slate-950 text-slate-100' : 'bg-slate-100 text-slate-900'
      }`}
    >
      {/* Maritime Navy Header */}
      <header className="sticky top-0 z-30 bg-[#0B192C] text-white shadow-md border-b border-slate-800">
        <div className="max-w-7xl mx-auto px-3 sm:px-6 py-3 flex items-center justify-between gap-3">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-gradient-to-br from-blue-500 to-emerald-500 flex items-center justify-center shadow-lg shrink-0">
              <Container className="w-6 h-6 text-white" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2 flex-wrap">
                <h1 className="font-extrabold text-sm sm:text-lg tracking-tight truncate">
                  Sealandx — مراجعة ومطابقة الحاويات
                </h1>
                <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-blue-500/25 text-blue-200 border border-blue-400/30">
                  {platformBadge}
                </span>
              </div>
              <p className="text-[11px] sm:text-xs text-slate-300 truncate">
                مطابقة تقارير الـ PDF اليومية مع شيت الإكسيل (يعمل أوفلاين 100% بخصوصية تامة)
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {(excelWorkbook || pdfEntries.length > 0) && (
              <button
                type="button"
                onClick={handleResetAll}
                className="inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-1.5 rounded-xl text-xs font-semibold bg-white/10 hover:bg-white/20 text-slate-100 transition cursor-pointer"
                title="بدء مراجعة جديدة"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">جديد</span>
              </button>
            )}

            {result && pdfEntries.length > 0 && (
              <button
                type="button"
                disabled={isExporting}
                onClick={handleExportExcel}
                className="inline-flex items-center gap-1.5 px-3 sm:px-4 py-2 rounded-xl text-xs sm:text-sm font-bold bg-emerald-500 hover:bg-emerald-600 text-white shadow-sm transition cursor-pointer disabled:opacity-60"
              >
                {isExporting ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Download className="w-4 h-4" />
                )}
                <span className="hidden xs:inline">تصدير Excel</span>
                <span className="xs:hidden">Excel</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => setDark((d) => !d)}
              className="p-2 rounded-xl bg-white/10 hover:bg-white/20 text-slate-100 transition cursor-pointer"
              title={dark ? 'الوضع الفاتح' : 'الوضع الداكن'}
            >
              {dark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
            </button>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="max-w-7xl mx-auto px-3 sm:px-6 py-4 sm:py-6 space-y-5">
        {/* iOS Safari Add to Home Screen Tip */}
        {showIosTip && (
          <div className="rounded-2xl border border-blue-500/30 bg-blue-600/10 px-4 py-3 flex items-center justify-between gap-3 text-xs sm:text-sm">
            <div className="flex items-center gap-2.5">
              <Smartphone className="w-5 h-5 text-blue-600 shrink-0" />
              <span>
                <strong>لتثبيت البرنامج كتطبيق على الآيفون:</strong> اضغط زر المشاركة (Share) أسفل Safari ثم اختر{' '}
                <strong>إضافة إلى الشاشة الرئيسية (Add to Home Screen)</strong>.
              </span>
            </div>
            <button
              type="button"
              onClick={() => setShowIosTip(false)}
              className="text-xs font-bold text-blue-600 hover:underline shrink-0 cursor-pointer"
            >
              إخفاء
            </button>
          </div>
        )}

        {/* Upload Zone */}
        <FileUploadPanel
          dark={dark}
          excelWorkbook={excelWorkbook}
          excelParsed={excelParsed}
          pdfEntries={pdfEntries}
          perPdfResults={result?.perPdfResults}
          availableInspectors={excelParsed?.availableInspectors}
          isBusy={isBusy}
          onExcelFile={handleExcelFile}
          onPdfFiles={handlePdfFiles}
          onRemovePdf={handleRemovePdf}
          onClearPdfs={handleClearPdfs}
          onChangePdfInspector={handleChangePdfInspector}
          onLoadDemo={handleLoadDemo}
        />

        {/* Loading indicator */}
        {isBusy && (
          <div className="flex items-center justify-center gap-2 py-4 text-sm font-bold text-blue-600">
            <Loader2 className="w-5 h-5 animate-spin" />
            <span>جاري قراءة وتحليل الملفات...</span>
          </div>
        )}

        {/* Excel Config Bar (Sheet + Date + Column Mapping) */}
        {excelWorkbook && excelParsed && (
          <section
            className={`rounded-2xl border shadow-sm p-3.5 sm:p-4 flex flex-wrap items-center justify-between gap-3 ${
              dark ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200'
            }`}
          >
            <div className="flex flex-wrap items-center gap-3">
              {/* Sheet selector */}
              <label className="flex items-center gap-2 text-xs sm:text-sm">
                <FileSpreadsheet className="w-4 h-4 text-emerald-600 shrink-0" />
                <span className="font-bold">الشيت:</span>
                <select
                  id="sheet-selector"
                  name="sheet-selector"
                  value={selectedSheet}
                  onChange={(e) => {
                    setSelectedSheet(e.target.value);
                    setCustomMapping(null);
                  }}
                  className={`rounded-xl border px-2.5 py-1.5 text-xs sm:text-sm font-semibold focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                    dark
                      ? 'bg-slate-800 border-slate-700 text-slate-100'
                      : 'bg-slate-50 border-slate-300 text-slate-900'
                  }`}
                >
                  {excelWorkbook.sheets.map((s) => (
                    <option key={s.name} value={s.name}>
                      {s.name} ({s.rowCount} صف)
                    </option>
                  ))}
                </select>
              </label>

              {/* Date selector */}
              <label className="flex items-center gap-2 text-xs sm:text-sm">
                <Calendar className="w-4 h-4 text-blue-600 shrink-0" />
                <span className="font-bold">التاريخ:</span>
                <select
                  id="date-selector"
                  name="date-selector"
                  value={targetDate}
                  onChange={(e) => setTargetDate(e.target.value)}
                  className={`rounded-xl border px-2.5 py-1.5 text-xs sm:text-sm font-semibold mono-ltr focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                    dark
                      ? 'bg-slate-800 border-slate-700 text-slate-100'
                      : 'bg-slate-50 border-slate-300 text-slate-900'
                  }`}
                >
                  <option value={DATE_ALL}>كل التواريخ ({excelParsed.rows.length} صف)</option>
                  {excelParsed.availableDates.map((d) => (
                    <option key={d} value={d}>
                      {d}
                    </option>
                  ))}
                </select>
              </label>
            </div>

            <div className="flex items-center gap-2">
              {!excelWorkbook.isDemo && (
                <button
                  type="button"
                  onClick={() => setShowColumnModal(true)}
                  className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border text-xs font-bold transition cursor-pointer ${
                    dark
                      ? 'bg-slate-800 border-slate-700 hover:bg-slate-700 text-slate-200'
                      : 'bg-slate-50 border-slate-300 hover:bg-slate-100 text-slate-700'
                  }`}
                >
                  <SlidersHorizontal className="w-3.5 h-3.5" />
                  تخصيص الأعمدة
                </button>
              )}
              {pdfEntries.length > 0 && (
                <button
                  type="button"
                  disabled={isExporting}
                  onClick={handleExportExcel}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-xs font-bold bg-emerald-600 hover:bg-emerald-700 text-white transition cursor-pointer shadow-xs disabled:opacity-60"
                >
                  <Download className="w-3.5 h-3.5" />
                  تصدير تقرير المراجعة (.xlsx)
                </button>
              )}
            </div>
          </section>
        )}

        {/* Empty State Guide when nothing loaded yet */}
        {!excelWorkbook && pdfEntries.length === 0 && (
          <section
            className={`rounded-2xl border p-6 sm:p-8 text-center space-y-4 ${
              dark ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200'
            }`}
          >
            <div className="w-14 h-14 mx-auto rounded-2xl bg-blue-600/10 text-blue-600 flex items-center justify-center">
              <Sparkles className="w-7 h-7" />
            </div>
            <div className="max-w-xl mx-auto space-y-1.5">
              <h2 className="text-lg font-extrabold">ابدأ المراجعة في 3 خطوات سريعة</h2>
              <p className={`text-xs sm:text-sm ${dark ? 'text-slate-400' : 'text-slate-600'}`}>
                1) ارفع شيت الإكسيل الشهري (مثل <span className="mono-ltr">PSCCHC-DEC Data-Entry.xlsx</span>) — 2) ارفع ملف PDF واحد أو عدة ملفات للمفتشين — 3) شاهد فوراً الحاويات الناقصة، المسجلة باسم مفتش آخر، الزيادة، التكرارات، واختلافات البيانات، وصدّر تقرير Excel منسق بضغطة زر!
              </p>
            </div>
            <button
              type="button"
              onClick={handleLoadDemo}
              className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-bold bg-blue-600 hover:bg-blue-700 text-white shadow-sm transition cursor-pointer"
            >
              <Sparkles className="w-4 h-4" />
              جرّب البرنامج الآن ببيانات محاكاة واقعية
            </button>
          </section>
        )}

        {/* Results Dashboard + Audit Tables */}
        {result && (
          <>
            <SummaryDashboard
              dark={dark}
              result={result}
              activePdfFilter={activePdfFilter}
              onSelectTab={setActiveTab}
              onSelectPdfFilter={setActivePdfFilter}
            />

            <AuditTabs
              dark={dark}
              result={result}
              activeTab={activeTab}
              activePdfFilter={activePdfFilter}
              onSelectTab={setActiveTab}
              onSelectPdfFilter={setActivePdfFilter}
              onInspectItem={setInspectedItem}
              onCopyContainers={handleCopyContainers}
              onCopyWhatsApp={handleCopyWhatsApp}
            />
          </>
        )}
      </main>

      {/* Modals */}
      <SideBySideModal
        dark={dark}
        item={inspectedItem}
        onClose={() => setInspectedItem(null)}
        onCopy={(c) => handleCopyContainers([c])}
      />

      {showColumnModal && currentSheetMeta && (
        <ColumnMapModal
          dark={dark}
          headers={currentSheetMeta.headers}
          currentMapping={excelParsed?.mapping || currentSheetMeta.autoMapping}
          autoMapping={currentSheetMeta.autoMapping}
          onApply={(newMap) => {
            setCustomMapping(newMap);
            showToast('تم تحديث ربط الأعمدة وإعادة الفحص');
          }}
          onClose={() => setShowColumnModal(false)}
        />
      )}

      {/* Toast Notification */}
      {toast && (
        <div className="fixed bottom-4 left-4 right-4 sm:right-auto sm:left-6 z-50 flex justify-center sm:justify-start pointer-events-none">
          <div
            className={`pointer-events-auto flex items-center gap-2.5 px-4 py-3 rounded-2xl shadow-xl border text-xs sm:text-sm font-bold max-w-md ${
              toast.type === 'error'
                ? 'bg-rose-600 text-white border-rose-500'
                : 'bg-slate-900 text-white border-slate-700'
            }`}
          >
            {toast.type === 'error' ? (
              <AlertCircle className="w-4 h-4 shrink-0" />
            ) : (
              <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
            )}
            <span>{toast.message}</span>
            {toast.action && (
              <button
                type="button"
                onClick={toast.action.onClick}
                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-white/15 hover:bg-white/25 text-white text-xs cursor-pointer shrink-0"
              >
                <FolderOpen className="w-3.5 h-3.5" />
                {toast.action.label}
              </button>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
