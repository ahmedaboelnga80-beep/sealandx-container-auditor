import React, { useState } from 'react';
import { X, SlidersHorizontal, RotateCcw } from 'lucide-react';

const FIELD_DEFINITIONS = [
  { key: 'container', label: 'رقم الحاوية (Container no) *', required: true },
  { key: 'date', label: 'التاريخ (DATE)' },
  { key: 'inspector', label: 'المفتش (Inspector)' },
  { key: 'serial', label: 'المسلسل (No.)' },
  { key: 'size', label: 'المقاس (SIZE)' },
  { key: 'type', label: 'النوع (TYPE)' },
  { key: 'line', label: 'الخط الملاحي (Shipping Line)' },
  { key: 'dmg', label: 'الإصابة (DMG)' },
  { key: 'time', label: 'الوقت (Time)' },
  { key: 'location', label: 'الموقع (LOCATION)' },
  { key: 'dmgDesc', label: 'وصف الإصابة (DMG_Description)' },
  { key: 'status', label: 'الحالة (STATUS)' },
];

export default function ColumnMapModal({ dark, headers, currentMapping, autoMapping, onApply, onClose }) {
  const [draft, setDraft] = useState({ ...currentMapping });

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className={`w-full max-w-xl rounded-2xl border shadow-2xl overflow-hidden max-h-[90vh] flex flex-col ${
          dark ? 'bg-slate-900 border-slate-700 text-slate-100' : 'bg-white border-slate-200 text-slate-900'
        }`}
      >
        <div className={`px-5 py-4 border-b flex items-center justify-between ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
          <div className="flex items-center gap-2">
            <SlidersHorizontal className="w-5 h-5 text-blue-600" />
            <h3 className="font-bold text-base">تخصيص أعمدة الإكسيل</h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className={`p-1.5 rounded-lg cursor-pointer ${dark ? 'hover:bg-slate-800' : 'hover:bg-slate-100'}`}
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-4 sm:p-5 overflow-y-auto grid grid-cols-1 sm:grid-cols-2 gap-3">
          {FIELD_DEFINITIONS.map((f) => (
            <label key={f.key} className="block text-xs space-y-1">
              <span className={`font-semibold block ${dark ? 'text-slate-300' : 'text-slate-700'}`}>
                {f.label}
              </span>
              <select
                value={draft[f.key] ?? -1}
                onChange={(e) => setDraft((prev) => ({ ...prev, [f.key]: Number(e.target.value) }))}
                className={`w-full rounded-lg border px-2.5 py-2 text-xs font-medium ${
                  dark
                    ? 'bg-slate-800 border-slate-700 text-slate-100'
                    : 'bg-white border-slate-300 text-slate-800'
                }`}
              >
                <option value={-1}>— غير محدد —</option>
                {(headers || []).map((h, idx) => (
                  <option key={idx} value={idx}>
                    {idx + 1}. {h}
                  </option>
                ))}
              </select>
            </label>
          ))}
        </div>

        <div className={`px-5 py-3.5 border-t flex items-center justify-between gap-2 ${dark ? 'border-slate-800' : 'border-slate-200'}`}>
          <button
            type="button"
            onClick={() => setDraft({ ...autoMapping })}
            className={`inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-semibold cursor-pointer ${
              dark ? 'bg-slate-800 hover:bg-slate-700 text-slate-200' : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
            }`}
          >
            <RotateCcw className="w-3.5 h-3.5" />
            استعادة التلقائي
          </button>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className={`px-3.5 py-2 rounded-lg text-xs font-semibold cursor-pointer ${
                dark ? 'hover:bg-slate-800 text-slate-300' : 'hover:bg-slate-100 text-slate-600'
              }`}
            >
              إلغاء
            </button>
            <button
              type="button"
              onClick={() => {
                onApply(draft);
                onClose();
              }}
              className="px-4 py-2 rounded-lg text-xs font-bold bg-blue-600 hover:bg-blue-700 text-white cursor-pointer"
            >
              حفظ وتطبيق
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
