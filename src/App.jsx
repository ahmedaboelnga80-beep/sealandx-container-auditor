import React, { useEffect, useMemo, useRef, useState } from 'react';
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
  Square,
} from 'lucide-react';
import { loadExcelWorkbook, parseExcelSheet } from './core/excelParser.js';
import { parsePdfArrayBuffer, releasePdfWorker } from './core/pdfBrowserLoader.js';
import {
  DATE_ALL,
  DATE_PER_PDF,
  INSPECTOR_AUTO,
  resolveDefaultDate,
  runReconciliation,
} from './core/reconciler.js';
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

const MAX_PDF_LIMIT = 200; // Advertised 100+ PDFs with safe ceiling of 200

function nextTick() {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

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
  const [failedPdfImports, setFailedPdfImports] = useState([]);
  const [targetDate, setTargetDate] = useState('');

  const [activeTab, setActiveTab] = useState('missing');
  const [activePdfFilter, setActivePdfFilter] = useState('ALL');
  const [inspectedItem, setInspectedItem] = useState(null);
  const [showColumnModal, setShowColumnModal] = useState(false);
  const [showIosTip, setShowIosTip] = useState(() => isIOSSafariBrowser());

  const [isBusy, setIsBusy] = useState(false);
  const [importProgress, setImportProgress] = useState(null); // { current, total, fileName, ok, failed }
  const cancelImportRef = useRef(false);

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

  // Prevent browser/Electron from navigating away when files are dropped outside a dropzone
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
    const t = setTimeout(() => setToast(null), toast.action ? 8000 : 4000);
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
      if (
        prev &&
        (prev === DATE_ALL || prev === DATE_PER_PDF || excelParsed.availableDates.includes(prev))
      ) {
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

  /**
   * Core resilient batch PDF importer supporting up to 100+ PDFs with:
   *  - Streaming byte reads (one file at a time, minimal RAM)
   *  - Live progress bar + Cancel button
   *  - Per-file error isolation (1 bad PDF never blocks the other 99)
   *  - Automatic DATE_PER_PDF switching when PDFs span multiple days
   */
  const runBatchPdfImport = async (items) => {
    if (!items || items.length === 0) return;

    const remainingSlots = Math.max(0, MAX_PDF_LIMIT - pdfEntries.length);
    if (remainingSlots === 0) {
      showToast(`وصلت للحد الأقصى (${MAX_PDF_LIMIT} ملف PDF). امسح بعض الملفات أولاً لإضافة المزيد.`, 'error');
      return;
    }

    const batch = items.slice(0, remainingSlots);
    const truncatedCount = items.length - batch.length;

    cancelImportRef.current = false;
    setIsBusy(true);
    setImportProgress({
      current: 0,
      total: batch.length,
      fileName: batch[0]?.fileName || '',
      ok: 0,
      failed: 0,
    });

    const newEntries = [];
    const newFailures = [];
    let okCount = 0;
    let lastYieldTime = 0;

    try {
      for (let i = 0; i < batch.length; i++) {
        if (cancelImportRef.current) break;

        const item = batch[i];
        const now = typeof performance !== 'undefined' ? performance.now() : Date.now();
        if (i === 0 || now - lastYieldTime >= 32) {
          setImportProgress({
            current: i + 1,
            total: batch.length,
            fileName: item.fileName,
            ok: okCount,
            failed: newFailures.length,
          });
          // Yield periodically (~30fps) so progress bar & Cancel stay responsive without throttling 100+ PDFs
          await nextTick();
          lastYieldTime = typeof performance !== 'undefined' ? performance.now() : Date.now();
        }

        try {
          const bytes = await item.readBytes();
          const parsed = await parsePdfArrayBuffer(bytes, item.fileName);
          newEntries.push({
            id: `${Date.now()}-${i}-${Math.random().toString(36).slice(2, 7)}`,
            parsed,
            selectedInspector: INSPECTOR_AUTO,
          });
          okCount++;
        } catch (err) {
          console.error(`Failed to parse PDF "${item.fileName}":`, err);
          newFailures.push({
            fileName: item.fileName,
            error: err?.message || 'خطأ غير متوقع',
          });
        }
      }

      if (newEntries.length > 0) {
        const combinedAfter = [...pdfEntries, ...newEntries];
        setPdfEntries(combinedAfter);

        if (excelParsed) {
          const excelDateSet = new Set(excelParsed.availableDates || []);
          const uniquePdfDates = [
            ...new Set(combinedAfter.map((e) => e.parsed.detectedDate).filter(Boolean)),
          ];
          if (uniquePdfDates.length >= 2) {
            setTargetDate(DATE_PER_PDF);
          } else if (uniquePdfDates.length === 1 && excelDateSet.has(uniquePdfDates[0])) {
            setTargetDate(uniquePdfDates[0]);
          }
        }
      }

      if (newFailures.length > 0) {
        setFailedPdfImports((prev) => [...newFailures, ...prev].slice(0, 50));
      }

      const totalContainers = newEntries.reduce((s, e) => s + e.parsed.uniqueCount, 0);
      if (newEntries.length > 0 && newFailures.length === 0) {
        const extraNote = truncatedCount > 0 ? ` (تم تجاهل ${truncatedCount} ملف لتجاوز الحد)` : '';
        const cancelNote = cancelImportRef.current ? ' (تم الإيقاف يدوياً)' : '';
        showToast(
          `تمت إضافة ${newEntries.length} ملف PDF بنجاح (إجمالي ${totalContainers.toLocaleString('en-US')} حاوية)${extraNote}${cancelNote}`
        );
      } else if (newEntries.length > 0 && newFailures.length > 0) {
        showToast(
          `تمت إضافة ${newEntries.length} ملف (${totalContainers} حاوية) وتعذر قراءة ${newFailures.length} ملف`,
          'error'
        );
      } else if (newFailures.length > 0) {
        showToast(
          `تعذر قراءة ملف الـ PDF: ${newFailures[0].error}`,
          'error'
        );
      }
    } finally {
      releasePdfWorker();
      setIsBusy(false);
      setImportProgress(null);
      cancelImportRef.current = false;
    }
  };

  const handlePdfFiles = async (files, meta = {}) => {
    const allFiles = Array.from(files || []);
    if (allFiles.length === 0) {
      if (meta.fromFolderOrDrop) {
        showToast('لم يتم العثور على أي ملفات PDF داخل الملفات أو المجلد المختار', 'error');
      }
      return;
    }

    const pdfFiles = allFiles
      .filter((f) => f && (f.type === 'application/pdf' || f.name.toLowerCase().endsWith('.pdf')))
      .sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));

    if (pdfFiles.length === 0) {
      showToast('لم يتم العثور على أي ملفات PDF داخل الملفات أو المجلد المختار', 'error');
      return;
    }

    const items = pdfFiles.map((file) => ({
      fileName: file.name,
      readBytes: () => file.arrayBuffer(),
    }));
    await runBatchPdfImport(items);
  };

  // Native Electron multi-PDF picker (supports 100+ PDFs with no Windows HTML input path cap)
  const handleNativeSelectPdfFiles = async () => {
    if (!window.electronAPI?.selectPdfFiles) return;
    const res = await window.electronAPI.selectPdfFiles();
    if (res.canceled || !res.files || res.files.length === 0) return;
    const items = res.files.map((f) => ({
      fileName: f.fileName,
      readBytes: () => window.electronAPI.readFileBytes(f.filePath),
    }));
    await runBatchPdfImport(items);
  };

  // Native Electron folder picker (import an entire folder of 100+ PDFs in 1 click)
  const handleNativeSelectPdfFolder = async () => {
    if (!window.electronAPI?.selectPdfFolder) return;
    const res = await window.electronAPI.selectPdfFolder();
    if (res.canceled) return;
    if (!res.files || res.files.length === 0) {
      showToast('لم يتم العثور على أي ملفات PDF داخل المجلد المختار', 'error');
      return;
    }
    const items = res.files.map((f) => ({
      fileName: f.fileName,
      readBytes: () => window.electronAPI.readFileBytes(f.filePath),
    }));
    await runBatchPdfImport(items);
  };

  const handleRemovePdf = (pdfId) => {
    setPdfEntries((prev) => prev.filter((p) => p.id !== pdfId));
    if (activePdfFilter === pdfId) setActivePdfFilter('ALL');
  };

  const handleClearPdfs = () => {
    setPdfEntries([]);
    setFailedPdfImports([]);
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
    setFailedPdfImports([]);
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
    setFailedPdfImports([]);
    setTargetDate('');
    setActivePdfFilter('ALL');
    setInspectedItem(null);
  };

  const handleExportExcel = async () => {
    if (!result) return;
    setIsExporting(true);
    try {
      const dateTag =
        result.summary.targetDate === DATE_PER_PDF
          ? `MultiDay_${result.summary.pdfFilesCount}PDFs`
          : result.summary.targetDate && result.summary.targetDate !== DATE_ALL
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
      ? 'نسخة ويندوز (حتى 100+ PDF)'
      : platform === 'android'
      ? 'نسخة أندرويد (حتى 100+ PDF)'
      : platform === 'ios'
      ? 'نسخة آيفون (حتى 100+ PDF)'
      : 'نسخة ويب / آيفون (حتى 100+ PDF)';

  const progressPct =
    importProgress && importProgress.total > 0
      ? Math.round((importProgress.current / importProgress.total) * 100)
      : 0;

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
                مطابقة تقارير الـ PDF اليومية (حتى 100+ ملف دفعة واحدة) مع شيت الإكسيل — أوفلاين 100%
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
          platform={platform}
          excelWorkbook={excelWorkbook}
          excelParsed={excelParsed}
          pdfEntries={pdfEntries}
          failedPdfImports={failedPdfImports}
          perPdfResults={result?.perPdfResults}
          availableInspectors={excelParsed?.availableInspectors}
          isBusy={isBusy}
          onExcelFile={handleExcelFile}
          onPdfFiles={handlePdfFiles}
          onNativeSelectPdfFiles={handleNativeSelectPdfFiles}
          onNativeSelectPdfFolder={handleNativeSelectPdfFolder}
          onRemovePdf={handleRemovePdf}
          onClearPdfs={handleClearPdfs}
          onClearFailedImports={() => setFailedPdfImports([])}
          onChangePdfInspector={handleChangePdfInspector}
          onLoadDemo={handleLoadDemo}
        />

        {/* Batch PDF Import Progress Bar */}
        {isBusy && (
          <section
            className={`rounded-2xl border p-4 shadow-sm space-y-2.5 ${
              dark ? 'bg-slate-900 border-blue-800/70' : 'bg-white border-blue-200'
            }`}
          >
            <div className="flex items-center justify-between gap-3 flex-wrap">
              <div className="flex items-center gap-2.5 min-w-0">
                <Loader2 className="w-5 h-5 animate-spin text-blue-600 shrink-0" />
                <div className="min-w-0">
                  <p className="text-xs sm:text-sm font-bold text-blue-600 dark:text-blue-400">
                    {importProgress
                      ? `جاري قراءة ملف ${importProgress.current} من ${importProgress.total} (${progressPct}%)${
                          importProgress.total > 1
                            ? ` — نجح: ${importProgress.ok}${importProgress.failed > 0 ? ` | تعذر: ${importProgress.failed}` : ''}`
                            : ''
                        }`
                      : 'جاري قراءة وتحليل الملف...'}
                  </p>
                  {importProgress?.fileName && (
                    <p className={`text-xs truncate mono-ltr text-right ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
                      {importProgress.fileName}
                    </p>
                  )}
                </div>
              </div>
              {importProgress && importProgress.total > 1 && (
                <button
                  type="button"
                  onClick={() => {
                    cancelImportRef.current = true;
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-bold bg-rose-600/15 text-rose-600 dark:text-rose-400 hover:bg-rose-600/25 transition cursor-pointer"
                >
                  <Square className="w-3 h-3 fill-current" />
                  إيقاف الاستيراد
                </button>
              )}
            </div>
            {importProgress && (
              <div className={`w-full h-2.5 rounded-full overflow-hidden ${dark ? 'bg-slate-800' : 'bg-slate-200'}`}>
                <div
                  className="h-full bg-gradient-to-l from-blue-500 to-emerald-500 transition-all duration-150"
                  style={{ width: `${progressPct}%` }}
                />
              </div>
            )}
          </section>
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
                  className={`rounded-xl border px-2.5 py-1.5 text-xs sm:text-sm font-semibold focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                    dark
                      ? 'bg-slate-800 border-slate-700 text-slate-100'
                      : 'bg-slate-50 border-slate-300 text-slate-900'
                  }`}
                >
                  <option value={DATE_PER_PDF}>تلقائي حسب تاريخ كل PDF (متعدد الأيام)</option>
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
                1) ارفع شيت الإكسيل الشهري (مثل <span className="mono-ltr">PSCCHC-DEC Data-Entry.xlsx</span>) — 2) ارفع ملف PDF واحد أو حتى <strong>100+ ملف PDF</strong> (أو اختر مجلداً كاملاً دفعة واحدة) — 3) شاهد فوراً الحاويات الناقصة، المسجلة باسم مفتش آخر، الزيادة، التكرارات، واختلافات البيانات، وصدّر تقرير Excel منسق بضغطة زر!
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
