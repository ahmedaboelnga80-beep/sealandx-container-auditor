import React from 'react';
import { X, Copy, ExternalLink } from 'lucide-react';

export default function SideBySideModal({ dark, item, onClose, onCopy }) {
  if (!item) return null;

  const p = item.pdfRecord;
  const ex = item.excelRow;

  const statusMeta = {
    matched: { label: 'مطابق تماماً', cls: 'bg-emerald-500/15 text-emerald-600 dark:text-emerald-400' },
    missing: { label: 'ناقص بالكامل من الشيت', cls: 'bg-rose-500/15 text-rose-600 dark:text-rose-400' },
    wrong_inspector: { label: 'مسجل باسم مفتش آخر', cls: 'bg-amber-500/15 text-amber-600 dark:text-amber-400' },
    wrong_date: { label: 'مسجل بتاريخ مختلف', cls: 'bg-violet-500/15 text-violet-600 dark:text-violet-400' },
    extra: { label: 'زيادة في الشيت (غير بالـ PDF)', cls: 'bg-cyan-500/15 text-cyan-600 dark:text-cyan-400' },
  }[item.status] || { label: 'تفاصيل الحاوية', cls: 'bg-slate-500/15 text-slate-600' };

  const rows = [
    {
      label: 'رقم الحاوية',
      pdfVal: p?.container || '—',
      excelVal: ex?.rawContainer || ex?.container || '—',
      diff: false,
      mono: true,
    },
    {
      label: 'المسلسل / الصف',
      pdfVal: p ? `ص${p.page} — #${p.pdfNo || '—'}` : '—',
      excelVal: ex ? `#${ex.serial || '—'} (صف ${ex.excelRowNumber})` : 'غير مسجل',
      diff: false,
    },
    {
      label: 'المفتش (Inspector)',
      pdfVal: item.pdfInspector || '—',
      excelVal: ex?.inspector || '—',
      diff: item.status === 'wrong_inspector',
    },
    {
      label: 'التاريخ (Date)',
      pdfVal: item.targetDate || '—',
      excelVal: ex?.date || '—',
      diff: item.status === 'wrong_date',
    },
    {
      label: 'الوقت (Time)',
      pdfVal: p?.time || '—',
      excelVal: ex?.time || '—',
      diff: false,
      ltr: true,
    },
    {
      label: 'المقاس (Size)',
      pdfVal: p ? p.rawSize || p.size || '—' : '—',
      excelVal: ex ? ex.rawSize || ex.size || '(فارغ)' : '—',
      diff: Boolean(p && ex && p.size && p.size !== ex.size),
      ltr: true,
    },
    {
      label: 'النوع (Type)',
      pdfVal: p ? p.rawType || p.type || '—' : '—',
      excelVal: ex ? ex.rawType || ex.type || '(فارغ)' : '—',
      diff: Boolean(p && ex && p.type && p.type !== ex.type),
    },
    {
      label: 'الخط الملاحي (Line)',
      pdfVal: p ? p.rawLine || p.line || '—' : '—',
      excelVal: ex ? ex.rawLine || ex.line || '(فارغ)' : '—',
      diff: Boolean(p && ex && p.line && p.line !== ex.line),
    },
    {
      label: 'الإصابة (DMG)',
      pdfVal: p ? p.rawDmg || p.dmg || '—' : '—',
      excelVal: ex ? ex.rawDmg || ex.dmg || '(فارغ)' : '—',
      diff: Boolean(p && ex && p.dmg && p.dmg !== ex.dmg),
    },
  ];

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className={`w-full max-w-2xl rounded-2xl border shadow-2xl overflow-hidden max-h-[90vh] flex flex-col ${
          dark ? 'bg-slate-900 border-slate-700 text-slate-100' : 'bg-white border-slate-200 text-slate-900'
        }`}
      >
        {/* Header */}
        <div className={`px-5 py-4 border-b flex items-center justify-between gap-3 ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
          <div className="flex items-center gap-3 flex-wrap">
            <span className="text-lg sm:text-xl font-extrabold mono-ltr">{item.container}</span>
            <span className={`px-2.5 py-0.5 rounded-full text-xs font-bold ${statusMeta.cls}`}>
              {statusMeta.label}
            </span>
          </div>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => onCopy(item.container)}
              className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-semibold transition cursor-pointer ${
                dark ? 'bg-slate-800 hover:bg-slate-700 text-slate-200' : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
              }`}
            >
              <Copy className="w-3.5 h-3.5" />
              نسخ الرقم
            </button>
            <button
              type="button"
              onClick={onClose}
              className={`p-1.5 rounded-lg transition cursor-pointer ${
                dark ? 'hover:bg-slate-800 text-slate-400' : 'hover:bg-slate-100 text-slate-500'
              }`}
            >
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>

        {/* Comparison Table */}
        <div className="p-4 sm:p-5 overflow-y-auto space-y-4">
          <div className={`rounded-xl border overflow-hidden ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
            <table className="w-full text-xs sm:text-sm">
              <thead className={dark ? 'bg-slate-800 text-slate-300' : 'bg-slate-100 text-slate-700'}>
                <tr>
                  <th className="py-2.5 px-3 text-right font-bold">البيان</th>
                  <th className="py-2.5 px-3 text-center font-bold">في ملف الـ PDF</th>
                  <th className="py-2.5 px-3 text-center font-bold">في شيت الإكسيل</th>
                </tr>
              </thead>
              <tbody className={`divide-y ${dark ? 'divide-slate-800' : 'divide-slate-100'}`}>
                {rows.map((r) => (
                  <tr
                    key={r.label}
                    className={
                      r.diff
                        ? dark
                          ? 'bg-amber-950/40'
                          : 'bg-amber-50'
                        : ''
                    }
                  >
                    <td className={`py-2.5 px-3 font-semibold ${dark ? 'text-slate-300' : 'text-slate-600'}`}>
                      {r.label}
                    </td>
                    <td className={`py-2.5 px-3 text-center font-bold ${r.mono ? 'mono-ltr' : ''}`}>
                      <span dir={r.ltr || r.mono ? 'ltr' : undefined} className="inline-block">
                        {r.pdfVal}
                      </span>
                    </td>
                    <td
                      className={`py-2.5 px-3 text-center font-bold ${r.mono ? 'mono-ltr' : ''} ${
                        r.diff ? 'text-amber-600 dark:text-amber-400' : ''
                      }`}
                    >
                      <span dir={r.ltr || r.mono ? 'ltr' : undefined} className="inline-block">
                        {r.excelVal}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* Extra Excel details */}
          {ex && (ex.dmgDesc || ex.location || ex.status || ex.reviewedBy || ex.picsLoc) && (
            <div className={`rounded-xl border p-3.5 text-xs space-y-1.5 ${dark ? 'bg-slate-800/50 border-slate-800' : 'bg-slate-50 border-slate-200'}`}>
              <p className="font-bold text-sm mb-1">بيانات إضافية من الإكسيل:</p>
              <div className="grid grid-cols-2 gap-2">
                {ex.location && <div>الموقع: <strong>{ex.location}</strong></div>}
                {ex.status && <div>الحالة: <strong>{ex.status}</strong></div>}
                {ex.reviewedBy && <div>المراجع: <strong>{ex.reviewedBy}</strong></div>}
                {ex.grade && <div>الدرجة: <strong>{ex.grade}</strong></div>}
              </div>
              {ex.dmgDesc && (
                <div>وصف الإصابة: <strong className="text-rose-600 dark:text-rose-400">{ex.dmgDesc}</strong></div>
              )}
              {ex.picsLoc && /^https?:\/\//i.test(ex.picsLoc) && (
                <div className="pt-1">
                  <a
                    href={ex.picsLoc}
                    target="_blank"
                    rel="noreferrer"
                    className="inline-flex items-center gap-1 text-blue-600 hover:underline font-semibold"
                  >
                    <ExternalLink className="w-3.5 h-3.5" />
                    فتح رابط صور الحاوية
                  </a>
                </div>
              )}
            </div>
          )}

          {/* Raw PDF line */}
          {p?.rawTextLine && (
            <div className={`rounded-xl border p-3 text-xs ${dark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'}`}>
              <div className={`mb-1 font-semibold ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
                السطر الأصلي المستخرج من الـ PDF ({item.fileName} — صفحة {p.page}):
              </div>
              <div className="mono-ltr text-left break-all font-medium">{p.rawTextLine}</div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
