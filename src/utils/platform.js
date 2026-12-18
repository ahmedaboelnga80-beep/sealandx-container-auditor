import { Capacitor } from '@capacitor/core';
import { Directory, Filesystem } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';

/**
 * Detect runtime platform: 'electron' | 'android' | 'ios' | 'web'
 */
export function getRuntimePlatform() {
  if (typeof window !== 'undefined' && window.electronAPI?.isElectron) {
    return 'electron';
  }
  if (Capacitor.isNativePlatform()) {
    return Capacitor.getPlatform(); // 'android' | 'ios'
  }
  return 'web';
}

export function isIOSSafariBrowser() {
  if (typeof navigator === 'undefined') return false;
  const ua = navigator.userAgent || '';
  const isIOS = /iPad|iPhone|iPod/.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  const isStandalone = window.matchMedia?.('(display-mode: standalone)')?.matches || navigator.standalone;
  return isIOS && !isStandalone && !Capacitor.isNativePlatform();
}

function uint8ToBase64(uint8) {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < uint8.length; i += chunkSize) {
    const chunk = uint8.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

/**
 * Copy text to clipboard reliably across Electron, Android WebView, iPhone Safari, and desktop browsers.
 */
export async function copyToClipboard(text) {
  if (!text) return false;
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // Fallback below
  }
  try {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', '');
    ta.style.position = 'fixed';
    ta.style.top = '-9999px';
    ta.style.left = '-9999px';
    document.body.appendChild(ta);
    ta.select();
    ta.setSelectionRange(0, text.length);
    const ok = document.execCommand('copy');
    document.body.removeChild(ta);
    return ok;
  } catch {
    return false;
  }
}

/**
 * Save or share an exported .xlsx file across Windows Desktop (Electron), Android (Capacitor), and Web/iPhone Safari.
 */
export async function saveExcelExport(uint8Array, filename) {
  const platform = getRuntimePlatform();

  // 1. Windows Desktop (Electron) -> Native Save As dialog
  if (platform === 'electron' && window.electronAPI?.saveExcelFile) {
    const res = await window.electronAPI.saveExcelFile(Array.from(uint8Array), filename);
    return {
      saved: Boolean(res?.saved),
      canceled: Boolean(res?.canceled),
      filePath: res?.filePath || '',
      platform: 'electron',
    };
  }

  // 2. Android / iOS Native (Capacitor) -> Write to Cache + Open Native Share/Save Sheet
  if (platform === 'android' || platform === 'ios') {
    const base64Data = uint8ToBase64(uint8Array);
    const safeName = filename.replace(/[^\w.\-\u0600-\u06FF]+/g, '_');
    const writeRes = await Filesystem.writeFile({
      path: safeName,
      data: base64Data,
      directory: Directory.Cache,
    });
    await Share.share({
      title: 'تقرير مراجعة الحاويات',
      text: `تقرير مراجعة الحاويات اليومية: ${safeName}`,
      url: writeRes.uri,
      dialogTitle: 'حفظ أو مشاركة تقرير الإكسيل',
    });
    return { saved: true, canceled: false, filePath: writeRes.uri, platform };
  }

  // 3. Web / iPhone Safari PWA -> Browser download (with Web Share fallback option)
  const blob = new Blob([uint8Array], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  return { saved: true, canceled: false, filePath: filename, platform: 'web' };
}

/**
 * Reveal a saved file in Windows Explorer (Electron only).
 */
export async function revealInExplorer(filePath) {
  if (window.electronAPI?.revealFile && filePath) {
    await window.electronAPI.revealFile(filePath);
  }
}
