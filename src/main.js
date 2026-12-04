import './style.css';
import { PDFDocument, StandardFonts, rgb, degrees } from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.js?url';
import mammothPkg from 'mammoth/mammoth.browser.min.js';
import * as docxPreview from 'docx-preview';
import html2canvas from 'html2canvas';
import { Document as _DocxDocument, Packer, Paragraph as _DocxParagraph, TextRun as _DocxTextRun, AlignmentType, Table as _DocxTable, TableRow as _DocxTableRow, TableCell as _DocxTableCell, WidthType, BorderStyle, ImageRun, TableLayoutType, ShadingType, HeadingLevel, VerticalAlign, PageOrientation } from 'docx';

const _safeInt = (v, min = 0) => (typeof v === 'number' ? Math.max(min, Math.round(Number.isFinite(v) ? v : min)) : v);
function _normalizeColWidths(arr, totalDxa) {
  const safe = (arr || []).map((n) => (Number.isFinite(n) && n > 0 ? Math.max(400, Math.round(n)) : 1000));
  if (!safe.length) return [Math.max(1000, Math.round(totalDxa || 9000))];
  const sum = safe.reduce((a, b) => a + b, 0);
  const scaled = safe.map((n) => Math.max(400, Math.round((n / sum) * totalDxa)));
  const diff = Math.round(totalDxa) - scaled.reduce((a, b) => a + b, 0);
  scaled[scaled.length - 1] = Math.max(400, scaled[scaled.length - 1] + diff);
  return scaled;
}
function _sanitizeDocx(obj) {
  if (obj === null || obj === undefined || typeof obj !== 'object') return obj;
  if (ArrayBuffer.isView(obj) || obj instanceof ArrayBuffer) return obj;
  if (Array.isArray(obj)) {
    return obj.filter((v) => v !== undefined && v !== null).map((v) => (typeof v === 'number' ? _safeInt(v, 1) : _sanitizeDocx(v)));
  }
  const proto = Object.getPrototypeOf(obj);
  if (proto !== Object.prototype && proto !== null) return obj;
  const out = {};
  for (const [k, v] of Object.entries(obj)) {
    if (v === undefined || v === null) continue;
    if (k === 'columnWidths' && Array.isArray(v)) {
      out[k] = v.map((n) => _safeInt(n, 200));
    } else if (typeof v === 'number') {
      if (['before', 'after', 'line', 'top', 'bottom', 'left', 'right', 'firstLine', 'hanging', 'header', 'footer', 'gutter'].includes(k)) {
        out[k] = _safeInt(v, 0);
      } else if (['size', 'width', 'height', 'value', 'columnSpan', 'rowSpan', 'space'].includes(k)) {
        out[k] = _safeInt(v, 1);
      } else {
        out[k] = Number.isFinite(v) ? v : 0;
      }
    } else {
      out[k] = _sanitizeDocx(v);
    }
  }
  return out;
}
class Document extends _DocxDocument { constructor(...a) { super(...(a.length && a[0] && typeof a[0] === 'object' ? [_sanitizeDocx(a[0]), ...a.slice(1)] : a)); } }
class Paragraph extends _DocxParagraph { constructor(...a) { super(...(a.length && a[0] && typeof a[0] === 'object' ? [_sanitizeDocx(a[0]), ...a.slice(1)] : a)); } }
class TextRun extends _DocxTextRun { constructor(...a) { super(...(a.length && a[0] && typeof a[0] === 'object' ? [_sanitizeDocx(a[0]), ...a.slice(1)] : a)); } }
class Table extends _DocxTable { constructor(...a) { super(...(a.length && a[0] && typeof a[0] === 'object' ? [_sanitizeDocx(a[0]), ...a.slice(1)] : a)); } }
class TableRow extends _DocxTableRow { constructor(...a) { super(...(a.length && a[0] && typeof a[0] === 'object' ? [_sanitizeDocx(a[0]), ...a.slice(1)] : a)); } }
class TableCell extends _DocxTableCell { constructor(...a) { super(...(a.length && a[0] && typeof a[0] === 'object' ? [_sanitizeDocx(a[0]), ...a.slice(1)] : a)); } }
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { Capacitor } from '@capacitor/core';
import { Filesystem, Directory } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import { Browser } from '@capacitor/browser';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;
const mammoth = mammothPkg?.convertToHtml ? mammothPkg : window.mammoth;
const renderDocxAsync = docxPreview?.renderAsync || docxPreview?.default?.renderAsync;

const APP_VERSION = '1.4.5';
const GITHUB_REPO = 'tuahwa1990-cpu/DocuPro-Offline';
const HISTORY_KEY = 'docupro_converted_files_v1';

const TOOLS = {
  pdf2word: {
    title: 'PDF → Word (.docx OOXML)',
    desc: 'Hasilkan fail .docx rasmi Microsoft Word terkini dengan pengesanan bold, saiz font, penjajaran & jadual.',
    accept: '.pdf,application/pdf',
    multiple: false,
    hint: 'Pilih 1 fail PDF'
  },
  word2pdf: {
    title: 'Word (.docx) → PDF',
    desc: 'Tukar dokumen Microsoft Word kepada PDF mengikut susun atur halaman, margin, kepala surat & jadual sebenar.',
    accept: '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    multiple: false,
    hint: 'Pilih 1 fail .docx'
  },
  pdf2excel: {
    title: 'PDF → Excel (.xlsx OOXML)',
    desc: 'Ekstrak baris & lajur jadual daripada PDF kepada fail Microsoft Excel (.xlsx) terkini yang boleh disunting.',
    accept: '.pdf,application/pdf',
    multiple: false,
    hint: 'Pilih 1 fail PDF berjadual'
  },
  excel2pdf: {
    title: 'Excel (.xlsx / .csv) → PDF',
    desc: 'Tukar hamparan Microsoft Excel atau CSV kepada dokumen PDF A4 kemas berjadual.',
    accept: '.xlsx,.xls,.ods,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv',
    multiple: false,
    hint: 'Pilih 1 fail .xlsx, .xls, .ods atau .csv'
  },
  scanpdf: {
    title: '📷 Imbas Kamera Pintar → PDF',
    desc: 'Tangkap gambar dokumen/resit satu demi satu dengan penapis jelas terus jadi PDF A4.',
    accept: 'image/*',
    multiple: true,
    hint: 'Atau pilih gambar sedia ada daripada Galeri'
  },
  signpdf: {
    title: '✍️ Tandatangan Digital PDF',
    desc: 'Lukis tandatangan anda dan tampal terus pada halaman PDF pilihan.',
    accept: '.pdf,application/pdf',
    multiple: false,
    hint: 'Pilih 1 fail PDF untuk ditandatangani'
  },
  watermark: {
    title: '🛡️ Cap Air & Nombor Halaman PDF',
    desc: 'Lindungi salinan dokumen rasmi atau IC dengan teks palang pepenjuru dan nombor muka surat.',
    accept: '.pdf,application/pdf',
    multiple: false,
    hint: 'Pilih 1 fail PDF'
  },
  pdf2img: {
    title: 'PDF → Imej (JPG / PNG)',
    desc: 'Tukar setiap muka surat PDF kepada gambar berkualiti tinggi.',
    accept: '.pdf,application/pdf',
    multiple: false,
    hint: 'Pilih 1 fail PDF'
  },
  img2pdf: {
    title: 'Imej → PDF',
    desc: 'Gabungkan satu atau banyak gambar menjadi satu fail PDF.',
    accept: 'image/*',
    multiple: true,
    hint: 'Pilih 1 atau banyak gambar (JPG, PNG, WEBP)'
  },
  merge: {
    title: 'Gabung PDF (Merge)',
    desc: 'Cantumkan beberapa fail PDF mengikut urutan pilihan.',
    accept: '.pdf,application/pdf',
    multiple: true,
    hint: 'Pilih 2 atau lebih fail PDF'
  },
  split: {
    title: 'Pecah PDF (Split)',
    desc: 'Ambil muka surat tertentu sahaja daripada fail PDF.',
    accept: '.pdf,application/pdf',
    multiple: false,
    hint: 'Pilih 1 fail PDF'
  },
  compress: {
    title: 'Kecilkan Saiz PDF (Compress)',
    desc: 'Mampatkan PDF untuk mengurangkan saiz fail dengan ketara.',
    accept: '.pdf,application/pdf',
    multiple: false,
    hint: 'Pilih 1 fail PDF'
  }
};

let currentTool = null;
let selectedFiles = [];
let lastSavedUri = null;
let lastBlob = null;
let lastBlobUrl = null;
let lastFileName = null;
const webFileCache = new Map();

let sigCanvas = null;
let sigCtx = null;
let sigHasStroke = false;
let sigInkColor = '#0f172a';

const readerState = {
  type: null, // 'pdf' | 'docx-print' | 'html' | 'xlsx' | 'pptx' | 'epub' | 'zip' | 'text' | 'image'
  pdfDoc: null,
  page: 1,
  total: 1,
  zoom: 1.0,
  themeIdx: 0,
  workbook: null,
  slides: [],
  epubChapters: [],
  zipObj: null,
  zipName: null,
  docxBuffer: null,
  docxPrintMode: true,
  objectUrls: [],
  currentShareUri: null,
  currentBlob: null,
  currentName: null,
  busy: false
};

const THEMES = [
  { cls: 'theme-light', label: '☀️ Cerah' },
  { cls: 'theme-sepia', label: '📜 Sepia' },
  { cls: 'theme-ocean', label: '🌊 Lautan' },
  { cls: 'theme-dark',  label: '🌙 Gelap' }
];

// Elemen DOM
const homeView = document.getElementById('home-view');
const workspace = document.getElementById('workspace');
const readerView = document.getElementById('reader-view');
const filesView = document.getElementById('files-view');
const navItems = document.querySelectorAll('.nav-item');

const toolTitle = document.getElementById('tool-title');
const toolDesc = document.getElementById('tool-desc');
const cameraBar = document.getElementById('camera-bar');
const scanCamInput = document.getElementById('scan-cam-input');
const fileInput = document.getElementById('file-input');
const dropText = document.getElementById('drop-text');
const fileHint = document.getElementById('file-hint');
const fileListEl = document.getElementById('file-list');
const optionsEl = document.getElementById('tool-options');
const autoOpenChk = document.getElementById('auto-open-chk');
const convertBtn = document.getElementById('convert-btn');
const progressBox = document.getElementById('progress-box');
const progressText = document.getElementById('progress-text');
const resultBox = document.getElementById('result-box');
const resultTitle = document.getElementById('result-title');
const resultMeta = document.getElementById('result-meta');
const previewResultBtn = document.getElementById('preview-result-btn');
const shareBtn = document.getElementById('share-btn');

// Elemen Reader
const readerFileInput = document.getElementById('reader-file-input');
const readerEmpty = document.getElementById('reader-empty');
const readerContainer = document.getElementById('reader-container');
const readerBadge = document.getElementById('reader-badge');
const readerFilename = document.getElementById('reader-filename');
const readerShareBtn = document.getElementById('reader-share-btn');
const readerStage = document.getElementById('reader-stage');
const zoomLabel = document.getElementById('zoom-label');
const themeBtn = document.getElementById('theme-btn');
const docxModeBtn = document.getElementById('docx-mode-btn');
const zipBackBtn = document.getElementById('zip-back-btn');
const pagerNav = document.getElementById('pager-nav');
const pagerPrefix = document.getElementById('pager-prefix');
const pagerInput = document.getElementById('pager-input');
const pagerTotal = document.getElementById('pager-total');
const sheetTabs = document.getElementById('sheet-tabs');

const savedFilesList = document.getElementById('saved-files-list');

const updateBtn = document.getElementById('update-btn');
const updateDot = document.getElementById('update-dot');
const updateModal = document.getElementById('update-modal');
const updateStatus = document.getElementById('update-status');
const updateNotes = document.getElementById('update-notes');
const downloadApkBtn = document.getElementById('download-apk-btn');
let latestApkUrl = null;

document.getElementById('ver-label').textContent = `v${APP_VERSION}`;
document.getElementById('cur-ver-txt').textContent = `v${APP_VERSION}`;

// ===== NAVIGASI =====
document.querySelectorAll('.tool-card[data-tool]').forEach(btn => {
  btn.addEventListener('click', () => openTool(btn.dataset.tool));
});
document.getElementById('open-reader-card').addEventListener('click', () => showView('reader'));
document.getElementById('back-btn').addEventListener('click', () => showView('home'));
document.getElementById('reader-back-btn').addEventListener('click', () => showView('home'));
document.getElementById('refresh-files-btn').addEventListener('click', renderSavedFiles);

navItems.forEach(item => {
  item.addEventListener('click', () => showView(item.dataset.nav));
});

function showView(name) {
  homeView.classList.toggle('hidden', name !== 'home');
  workspace.classList.toggle('hidden', name !== 'workspace');
  readerView.classList.toggle('hidden', name !== 'reader');
  filesView.classList.toggle('hidden', name !== 'files');

  const navKey = name === 'workspace' ? 'home' : name;
  navItems.forEach(n => n.classList.toggle('active', n.dataset.nav === navKey));
  if (name === 'files') renderSavedFiles();
}

// ==================================================
// 0. PENGENDALI "OPEN WITH" ANDROID
// ==================================================
async function checkIncomingNativeFile() {
  try {
    if (!window.DocuProNative?.consumePendingFile) return;
    const raw = window.DocuProNative.consumePendingFile();
    if (!raw) return;
    const info = JSON.parse(raw);
    if (!info?.path) return;

    const webUrl = Capacitor.convertFileSrc(info.path);
    const res = await fetch(webUrl);
    if (!res.ok) throw new Error('Gagal membaca fail masuk.');
    const blob = await res.blob();
    await openFileInReader(blob, info.name || 'dokumen', { shareUri: null });
  } catch (err) {
    console.error('Incoming file error:', err);
  }
}

window.onDocuProIncomingFile = () => setTimeout(checkIncomingNativeFile, 120);
document.addEventListener('visibilitychange', () => {
  if (!document.hidden) checkIncomingNativeFile();
});
setTimeout(checkIncomingNativeFile, 350);

// ==================================================
// 1. KEMASKINI 1-KETIK DALAM APLIKASI
// ==================================================
updateBtn.addEventListener('click', () => {
  updateModal.classList.remove('hidden');
  checkForUpdates(false);
});
document.getElementById('close-update-btn').addEventListener('click', () => updateModal.classList.add('hidden'));
document.getElementById('recheck-update-btn').addEventListener('click', () => checkForUpdates(false));

window.onDocuProUpdateProgress = (pct, msg) => {
  updateStatus.innerHTML = pct >= 0
    ? `📥 <strong>${escapeHtml(msg)}</strong><div style="margin-top:8px;height:8px;background:#1e293b;border-radius:99px;overflow:hidden"><div style="height:100%;width:${pct}%;background:linear-gradient(90deg,#6366f1,#10b981);transition:width .2s"></div></div>`
    : `⚠️ ${escapeHtml(msg)}`;
  if (pct < 0 || pct >= 100) downloadApkBtn.disabled = false;
};

if (window.DocuProDesktop?.onUpdateProgress) { window.DocuProDesktop.onUpdateProgress((pct, msg) => { window.onDocuProUpdateProgress?.(pct, msg); if (pct < 0) downloadApkBtn.disabled = false; }); }
downloadApkBtn.addEventListener('click', async () => {
  if (!latestApkUrl) return;
  if (window.DocuProDesktop?.installUpdate) { downloadApkBtn.disabled = true; window.DocuProDesktop.installUpdate(latestApkUrl); } else if (window.DocuProNative?.installUpdate) {
    downloadApkBtn.disabled = true;
    window.DocuProNative.installUpdate(latestApkUrl);
  } else if (Capacitor.isNativePlatform()) {
    await Browser.open({ url: latestApkUrl });
  } else {
    window.open(latestApkUrl, '_blank');
  }
});

async function checkForUpdates(silent = false) {
  if (!silent) {
    updateStatus.textContent = 'Menyemak versi terkini di GitHub...';
    updateNotes.classList.add('hidden');
    downloadApkBtn.classList.add('hidden');
    downloadApkBtn.disabled = false;
  }
  if (!navigator.onLine) {
    if (!silent) updateStatus.textContent = 'Tiada sambungan internet. Sambungkan data/Wi-Fi untuk menyemak kemaskini.';
    return;
  }

  try {
    const res = await fetch(`https://api.github.com/repos/${GITHUB_REPO}/releases/latest`, {
      headers: { Accept: 'application/vnd.github+json' }
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const rel = await res.json();

    const remoteTag = (rel.tag_name || '').trim();
    const remoteVer = remoteTag.replace(/^v/i, '').split('-')[0];
    const apkAsset = (rel.assets || []).find(a => a.name.toLowerCase().endsWith(window.DocuProDesktop?.isElectron ? '.exe' : '.apk'));
    latestApkUrl = apkAsset ? apkAsset.browser_download_url : rel.html_url;

    const hasUpdate = isNewerVersion(remoteVer, APP_VERSION);
    updateDot.classList.toggle('hidden', !hasUpdate);
    if (silent) return;

    if (hasUpdate) {
      updateStatus.innerHTML = `🚀 <strong>Versi baharu tersedia: ${escapeHtml(remoteTag)}</strong><br>Ketik butang di bawah untuk muat turun dan kemaskini terus.`;
      downloadApkBtn.textContent = '⬇ Muat Turun & Pasang Sekarang';
      downloadApkBtn.classList.remove('hidden');
      if (rel.body) {
        updateNotes.textContent = rel.body;
        updateNotes.classList.remove('hidden');
      }
    } else {
      updateStatus.innerHTML = `✅ <strong>Aplikasi anda sudah versi terkini (${escapeHtml(remoteTag || 'v' + APP_VERSION)}).</strong>`;
      if (apkAsset) {
        downloadApkBtn.textContent = '⬇ Muat Turun Semula Pemasang';
        downloadApkBtn.classList.remove('hidden');
      }
    }
  } catch (err) {
    if (!silent) updateStatus.textContent = `Gagal menyemak kemaskini (${err.message}). Cuba sebentar lagi.`;
  }
}

function isNewerVersion(remote, local) {
  const r = remote.split('.').map(n => parseInt(n, 10) || 0);
  const l = local.split('.').map(n => parseInt(n, 10) || 0);
  const len = Math.max(r.length, l.length);
  for (let i = 0; i < len; i++) {
    if ((r[i] || 0) > (l[i] || 0)) return true;
    if ((r[i] || 0) < (l[i] || 0)) return false;
  }
  return false;
}
setTimeout(() => checkForUpdates(true), 2200);

// ==================================================
// 2. PEMBACA DOKUMEN UNIVERSAL (TERMASUK SUSUN ATUR MS WORD)
// ==================================================
readerFileInput.addEventListener('change', async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  readerFileInput.value = '';
  await openFileInReader(file, file.name);
});

document.getElementById('zoom-in-btn').addEventListener('click', () => changeZoom(0.2));
document.getElementById('zoom-out-btn').addEventListener('click', () => changeZoom(-0.2));
themeBtn.addEventListener('click', () => {
  readerState.themeIdx = (readerState.themeIdx + 1) % THEMES.length;
  applyReaderTheme();
});

docxModeBtn.addEventListener('click', async () => {
  if (!readerState.docxBuffer) return;
  readerState.docxPrintMode = !readerState.docxPrintMode;
  readerState.zoom = 1.0;
  zoomLabel.textContent = '100%';
  await renderDocxInReader(readerState.docxBuffer);
});

document.getElementById('pager-prev').addEventListener('click', () => goPager(readerState.page - 1));
document.getElementById('pager-next').addEventListener('click', () => goPager(readerState.page + 1));
pagerInput.addEventListener('change', () => {
  const p = parseInt(pagerInput.value, 10);
  if (!isNaN(p)) goPager(p);
});

zipBackBtn.addEventListener('click', () => {
  if (readerState.zipObj) renderZipDirectory(readerState.zipObj, readerState.zipName);
});

readerShareBtn.addEventListener('click', async () => {
  if (Capacitor.isNativePlatform() && readerState.currentShareUri) {
    await Share.share({
      title: readerState.currentName,
      text: `Dokumen daripada DocuPro Offline: ${readerState.currentName}`,
      url: readerState.currentShareUri
    });
  } else if (readerState.currentBlob) {
    const url = URL.createObjectURL(readerState.currentBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = readerState.currentName || 'dokumen';
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }
});

function clearReaderUrls() {
  readerState.objectUrls.forEach(u => URL.revokeObjectURL(u));
  readerState.objectUrls = [];
}

function applyReaderTheme() {
  const t = THEMES[readerState.themeIdx];
  readerStage.classList.remove('theme-light', 'theme-sepia', 'theme-ocean', 'theme-dark');
  readerStage.classList.add(t.cls);
  themeBtn.textContent = t.label;
}

async function openFileInReader(blobOrFile, name, opts = {}) {
  showView('reader');
  readerEmpty.classList.add('hidden');
  readerContainer.classList.remove('hidden');
  readerFilename.textContent = name;
  pagerNav.classList.add('hidden');
  sheetTabs.classList.add('hidden');
  docxModeBtn.classList.add('hidden');
  if (!opts.fromZip) {
    readerState.zipObj = null;
    readerState.zipName = null;
    zipBackBtn.classList.add('hidden');
  } else {
    zipBackBtn.classList.remove('hidden');
  }

  readerState.currentBlob = blobOrFile;
  readerState.currentName = name;
  readerState.currentShareUri = opts.shareUri || null;
  readerState.docxBuffer = null;
  readerState.docxPrintMode = true;
  readerShareBtn.classList.toggle('hidden', !readerState.currentShareUri && Capacitor.isNativePlatform());

  readerStage.innerHTML = '<div class="progress-box"><div class="spinner"></div><span>Membuka dokumen...</span></div>';

  clearReaderUrls();
  readerState.pdfDoc = null;
  readerState.workbook = null;
  readerState.slides = [];
  readerState.epubChapters = [];
  readerState.zoom = 1.0;
  zoomLabel.textContent = '100%';
  applyReaderTheme();

  const ext = (name.split('.').pop() || '').toLowerCase();
  readerBadge.textContent = ext.length <= 5 ? ext.toUpperCase() : 'FAIL';

  try {
    if (ext === 'pdf' || blobOrFile.type === 'application/pdf') {
      readerState.type = 'pdf';
      readerBadge.textContent = 'PDF';
      const data = new Uint8Array(await blobOrFile.arrayBuffer());
      readerState.pdfDoc = await pdfjsLib.getDocument({ data }).promise;
      setupPager('Hal', readerState.pdfDoc.numPages);
      await renderCurrentPdfPage();
    } else if (ext === 'docx') {
      readerBadge.textContent = 'WORD';
      readerState.docxBuffer = await blobOrFile.arrayBuffer();
      docxModeBtn.classList.remove('hidden');
      await renderDocxInReader(readerState.docxBuffer);
    } else if (['xlsx', 'xls', 'ods', 'csv'].includes(ext)) {
      readerState.type = 'xlsx';
      readerBadge.textContent = ext.toUpperCase();
      const ab = await blobOrFile.arrayBuffer();
      const wb = XLSX.read(ab, { type: 'array' });
      readerState.workbook = wb;
      renderWorkbook(wb, 0);
    } else if (ext === 'pptx') {
      readerState.type = 'pptx';
      readerBadge.textContent = 'PPTX';
      await loadPptx(await blobOrFile.arrayBuffer());
    } else if (ext === 'epub') {
      readerState.type = 'epub';
      readerBadge.textContent = 'EPUB';
      await loadEpub(await blobOrFile.arrayBuffer());
    } else if (ext === 'zip') {
      readerState.type = 'zip';
      readerBadge.textContent = 'ZIP';
      const zip = await JSZip.loadAsync(await blobOrFile.arrayBuffer());
      readerState.zipObj = zip;
      readerState.zipName = name;
      renderZipDirectory(zip, name);
    } else if (ext === 'md') {
      readerState.type = 'html';
      readerBadge.textContent = 'MD';
      readerStage.innerHTML = `<div class="doc-content" style="font-size:15px">${renderMarkdown(await blobOrFile.text())}</div>`;
    } else if (ext === 'html' || ext === 'htm') {
      readerState.type = 'html';
      readerBadge.textContent = 'HTML';
      readerStage.innerHTML = `<div class="doc-content" style="font-size:15px">${sanitizeHtml(await blobOrFile.text())}</div>`;
    } else if (ext === 'rtf') {
      readerState.type = 'text';
      readerBadge.textContent = 'RTF';
      renderPlainText(parseRtfToText(await blobOrFile.text()));
    } else if (['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp', 'svg'].includes(ext) || blobOrFile.type.startsWith('image/')) {
      readerState.type = 'image';
      readerBadge.textContent = 'IMEJ';
      const url = URL.createObjectURL(blobOrFile);
      readerState.objectUrls.push(url);
      readerStage.innerHTML = `<img class="reader-img" src="${url}" style="width:100%" />`;
    } else {
      readerState.type = 'text';
      let txt = await blobOrFile.text();
      if (ext === 'json') {
        try { txt = JSON.stringify(JSON.parse(txt), null, 2); } catch (_) {}
      }
      renderPlainText(txt);
    }
  } catch (err) {
    readerStage.innerHTML = `<p style="color:#ef4444;font-weight:700">Tidak dapat membuka fail ini: ${escapeHtml(err?.message || err)}</p>`;
  }
}

async function renderDocxInReader(arrayBuffer) {
  if (readerState.docxPrintMode && renderDocxAsync) {
    try {
      readerState.type = 'docx-print';
      docxModeBtn.textContent = '📱 Mod Teks';
      readerStage.innerHTML = '<div id="docx-word-desk" class="docx-word-desk"></div>';
      const desk = document.getElementById('docx-word-desk');

      await renderDocxAsync(arrayBuffer.slice(0), desk, desk, {
        className: 'docx',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true,
        useBase64URL: true
      });

      await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
      const sections = Array.from(desk.querySelectorAll('section.docx'));
      if (!sections.length) throw new Error('Tiada halaman Word ditemui');

      sections.forEach(sec => {
        const w = sec.offsetWidth || parseFloat(getComputedStyle(sec).width) || 794;
        const h = sec.offsetHeight || parseFloat(getComputedStyle(sec).height) || 1123;
        sec.dataset.origW = String(w);
        sec.dataset.origH = String(h);
        const frame = document.createElement('div');
        frame.className = 'docx-page-frame';
        sec.parentNode.insertBefore(frame, sec);
        frame.appendChild(sec);
      });

      rescaleDocxPages();
      return;
    } catch (e) {
      console.warn('docx-preview fallback to mammoth:', e);
    }
  }

  // Mod Teks Responsif (Mammoth)
  readerState.type = 'html';
  docxModeBtn.textContent = '📄 Susun Atur Word';
  const res = await mammoth.convertToHtml({ arrayBuffer: arrayBuffer.slice(0) });
  readerStage.innerHTML = `<div class="doc-content" style="font-size:${Math.round(15 * readerState.zoom)}px">${sanitizeHtml(res.value) || '<p>(Dokumen kosong)</p>'}</div>`;
}

function rescaleDocxPages() {
  const frames = readerStage.querySelectorAll('.docx-page-frame');
  const availW = Math.max(250, readerStage.clientWidth - 44);
  frames.forEach(frame => {
    const sec = frame.querySelector('section.docx');
    if (!sec) return;
    const origW = parseFloat(sec.dataset.origW) || 794;
    const origH = parseFloat(sec.dataset.origH) || 1123;
    const scale = (availW / origW) * readerState.zoom;
    sec.style.margin = '0';
    sec.style.transformOrigin = 'top left';
    sec.style.transform = `scale(${scale})`;
    frame.style.width = `${Math.floor(origW * scale)}px`;
    frame.style.height = `${Math.floor(origH * scale)}px`;
  });
}

function setupPager(prefix, total) {
  readerState.page = 1;
  readerState.total = Math.max(1, total);
  pagerPrefix.textContent = prefix;
  pagerTotal.textContent = readerState.total;
  pagerInput.max = readerState.total;
  pagerInput.value = 1;
  pagerNav.classList.remove('hidden');
}

function goPager(num) {
  const clamped = Math.max(1, Math.min(readerState.total, num));
  readerState.page = clamped;
  pagerInput.value = clamped;
  if (readerState.type === 'pdf') renderCurrentPdfPage();
  else if (readerState.type === 'pptx') renderCurrentSlide();
  else if (readerState.type === 'epub') renderCurrentEpubChapter();
}

async function renderCurrentPdfPage() {
  if (!readerState.pdfDoc || readerState.busy) return;
  readerState.busy = true;
  try {
    const page = await readerState.pdfDoc.getPage(readerState.page);
    const stageWidth = Math.max(260, readerStage.clientWidth - 34);
    const baseVp = page.getViewport({ scale: 1 });
    const fitScale = stageWidth / baseVp.width;
    const renderScale = fitScale * readerState.zoom;
    const dpr = Math.min(window.devicePixelRatio || 1.5, 2);
    const vp = page.getViewport({ scale: renderScale * dpr });

    const canvas = document.createElement('canvas');
    canvas.className = 'pdf-canvas';
    canvas.width = Math.floor(vp.width);
    canvas.height = Math.floor(vp.height);
    canvas.style.width = `${Math.floor(baseVp.width * renderScale)}px`;
    canvas.style.height = `${Math.floor(baseVp.height * renderScale)}px`;

    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;

    readerStage.innerHTML = '';
    readerStage.appendChild(canvas);
  } finally {
    readerState.busy = false;
  }
}

function renderWorkbook(wb, activeIdx) {
  sheetTabs.innerHTML = '';
  if (wb.SheetNames.length > 1) {
    sheetTabs.classList.remove('hidden');
    wb.SheetNames.forEach((name, idx) => {
      const btn = document.createElement('button');
      btn.className = 'sheet-tab' + (idx === activeIdx ? ' active' : '');
      btn.textContent = name;
      btn.addEventListener('click', () => renderWorkbook(wb, idx));
      sheetTabs.appendChild(btn);
    });
  }
  const sheet = wb.Sheets[wb.SheetNames[activeIdx]];
  const html = XLSX.utils.sheet_to_html(sheet);
  readerStage.innerHTML = `<div class="xlsx-table" style="font-size:${Math.round(14 * readerState.zoom)}px">${sanitizeHtml(html)}</div>`;
}

async function loadPptx(arrayBuffer) {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const slideFiles = Object.keys(zip.files)
    .filter(k => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
    .sort((a, b) => parseInt(a.match(/slide(\d+)/i)[1], 10) - parseInt(b.match(/slide(\d+)/i)[1], 10));
  if (!slideFiles.length) throw new Error('Tiada slaid ditemui dalam fail PPTX ini.');

  const parser = new DOMParser();
  const slides = [];
  for (const path of slideFiles) {
    const doc = parser.parseFromString(await zip.file(path).async('text'), 'application/xml');
    const paragraphs = [];
    for (const p of doc.getElementsByTagNameNS('*', 'p')) {
      const line = Array.from(p.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join('').trim();
      if (line) paragraphs.push(line);
    }
    const imgs = [];
    const relsPath = path.replace('ppt/slides/', 'ppt/slides/_rels/') + '.rels';
    if (zip.file(relsPath)) {
      const relXml = parser.parseFromString(await zip.file(relsPath).async('text'), 'application/xml');
      for (const r of relXml.getElementsByTagName('Relationship')) {
        const target = r.getAttribute('Target') || '';
        if (/\.(png|jpe?g|gif|webp)$/i.test(target)) {
          const mediaPath = 'ppt/' + target.replace(/^\.\.\//, '');
          if (zip.file(mediaPath)) {
            const url = URL.createObjectURL(await zip.file(mediaPath).async('blob'));
            readerState.objectUrls.push(url);
            imgs.push(url);
          }
        }
      }
    }
    slides.push({ paragraphs, imgs });
  }
  readerState.slides = slides;
  setupPager('Slaid', slides.length);
  renderCurrentSlide();
}

function renderCurrentSlide() {
  const s = readerState.slides[readerState.page - 1];
  if (!s) return;
  const textHtml = s.paragraphs.length
    ? s.paragraphs.map((t, i) => `<p class="slide-p ${i === 0 ? 'first' : ''}">${escapeHtml(t)}</p>`).join('')
    : '<p class="muted">(Slaid tanpa teks)</p>';
  const imgHtml = s.imgs.length ? `<div class="slide-imgs">${s.imgs.map(u => `<img src="${u}" />`).join('')}</div>` : '';
  readerStage.innerHTML = `<div class="slide-card doc-content" style="font-size:${Math.round(15 * readerState.zoom)}px"><div class="slide-num">Slaid ${readerState.page} daripada ${readerState.total}</div>${textHtml}${imgHtml}</div>`;
}

async function loadEpub(arrayBuffer) {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const parser = new DOMParser();
  const containerXml = await zip.file('META-INF/container.xml')?.async('text');
  if (!containerXml) throw new Error('Format EPUB tidak sah.');
  const opfPath = parser.parseFromString(containerXml, 'application/xml').querySelector('rootfile')?.getAttribute('full-path');
  if (!opfPath || !zip.file(opfPath)) throw new Error('Fail kandungan EPUB tidak ditemui.');

  const baseDir = opfPath.includes('/') ? opfPath.slice(0, opfPath.lastIndexOf('/') + 1) : '';
  const opfDoc = parser.parseFromString(await zip.file(opfPath).async('text'), 'application/xml');
  const manifest = new Map();
  opfDoc.querySelectorAll('manifest > item').forEach(it => manifest.set(it.getAttribute('id'), it.getAttribute('href')));

  const chapters = [];
  for (const ref of opfDoc.querySelectorAll('spine > itemref')) {
    const href = manifest.get(ref.getAttribute('idref'));
    if (href && zip.file(baseDir + href)) {
      const html = await zip.file(baseDir + href).async('text');
      const m = html.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
      chapters.push(m ? m[1] : html);
    }
  }
  if (!chapters.length) throw new Error('Tiada bab boleh dibaca dalam EPUB ini.');
  readerState.epubChapters = chapters;
  setupPager('Bab', chapters.length);
  renderCurrentEpubChapter();
}

function renderCurrentEpubChapter() {
  const ch = readerState.epubChapters[readerState.page - 1] || '';
  readerStage.innerHTML = `<div class="doc-content" style="font-size:${Math.round(15 * readerState.zoom)}px">${sanitizeHtml(ch)}</div>`;
  readerStage.scrollTop = 0;
}

function renderZipDirectory(zip, zipName) {
  readerFilename.textContent = zipName;
  readerBadge.textContent = 'ZIP';
  pagerNav.classList.add('hidden');
  sheetTabs.classList.add('hidden');
  zipBackBtn.classList.add('hidden');

  const entries = Object.values(zip.files).filter(f => !f.dir);
  if (!entries.length) {
    readerStage.innerHTML = '<p>(Arkib ZIP kosong)</p>';
    return;
  }

  readerStage.innerHTML = '<div style="font-weight:700;margin-bottom:10px">📦 Kandungan ZIP (Ketik fail untuk buka):</div>';
  entries.forEach(entry => {
    const row = document.createElement('div');
    row.className = 'zip-item';
    const shortName = entry.name.split('/').pop();
    row.innerHTML = `<span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">📄 ${escapeHtml(entry.name)}</span><small style="opacity:.7">Buka →</small>`;
    row.addEventListener('click', async () => {
      await openFileInReader(await entry.async('blob'), shortName, { fromZip: true });
    });
    readerStage.appendChild(row);
  });
}

function renderPlainText(txt) {
  const pre = document.createElement('pre');
  pre.className = 'txt-pre';
  pre.style.fontSize = `${Math.round(14 * readerState.zoom)}px`;
  pre.textContent = txt || '(Fail kosong)';
  readerStage.innerHTML = '';
  readerStage.appendChild(pre);
}

function changeZoom(delta) {
  readerState.zoom = Math.max(0.6, Math.min(2.6, +(readerState.zoom + delta).toFixed(2)));
  zoomLabel.textContent = `${Math.round(readerState.zoom * 100)}%`;

  if (readerState.type === 'pdf') renderCurrentPdfPage();
  else if (readerState.type === 'docx-print') rescaleDocxPages();
  else if (['html', 'pptx', 'epub'].includes(readerState.type)) {
    const el = readerStage.querySelector('.doc-content');
    if (el) el.style.fontSize = `${Math.round(15 * readerState.zoom)}px`;
  } else if (readerState.type === 'xlsx') {
    const el = readerStage.querySelector('.xlsx-table');
    if (el) el.style.fontSize = `${Math.round(14 * readerState.zoom)}px`;
  } else if (readerState.type === 'text') {
    const el = readerStage.querySelector('.txt-pre');
    if (el) el.style.fontSize = `${Math.round(14 * readerState.zoom)}px`;
  } else if (readerState.type === 'image') {
    const img = readerStage.querySelector('.reader-img');
    if (img) img.style.width = `${Math.round(100 * readerState.zoom)}%`;
  }
}

// ==================================================
// 3. TAB "FAIL SAYA"
// ==================================================
function getHistory() {
  try { return JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]'); }
  catch { return []; }
}

function saveToHistory(entry) {
  const list = getHistory().filter(i => i.name !== entry.name);
  list.unshift(entry);
  localStorage.setItem(HISTORY_KEY, JSON.stringify(list.slice(0, 40)));
}

async function renderSavedFiles() {
  const items = getHistory();
  savedFilesList.innerHTML = '';

  if (!items.length) {
    savedFilesList.innerHTML = `
      <div class="panel center-box">
        <div class="big-emoji">🗂️</div>
        <h3>Belum Ada Fail Ditukar</h3>
        <p class="muted">Dokumen yang ditukar, diimbas, atau ditandatangani akan muncul di sini.</p>
      </div>`;
    return;
  }

  items.forEach((item, idx) => {
    const ext = (item.name.split('.').pop() || 'FILE').toUpperCase();
    const colorClass = ext === 'PDF' ? 'c-red' : ext === 'DOCX' ? 'c-blue' : ext === 'XLSX' ? 'c-green' : ext === 'ZIP' ? 'c-amber' : 'c-purple';
    const card = document.createElement('div');
    card.className = 'saved-card';
    card.innerHTML = `
      <div class="saved-main">
        <div class="saved-ico ${colorClass}">${escapeHtml(ext.slice(0, 4))}</div>
        <div class="saved-info">
          <div class="saved-name">${escapeHtml(item.name)}</div>
          <div class="saved-meta">${formatBytes(item.size || 0)} • ${escapeHtml(item.date || '')}</div>
        </div>
      </div>
      <div class="saved-btns">
        <button class="icon-mini" data-act="open" title="Buka">📖</button>
        <button class="icon-mini" data-act="share" title="Kongsi">📤</button>
        <button class="icon-mini" data-act="del" title="Padam">🗑️</button>
      </div>`;

    const openHandler = () => openSavedHistoryItem(item);
    card.querySelector('.saved-main').addEventListener('click', openHandler);
    card.querySelector('[data-act="open"]').addEventListener('click', openHandler);
    card.querySelector('[data-act="share"]').addEventListener('click', async () => {
      if (Capacitor.isNativePlatform() && item.uri) {
        await Share.share({ title: item.name, url: item.uri });
      } else {
        const blob = webFileCache.get(item.name);
        if (blob) {
          const u = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = u; a.download = item.name; a.click();
          setTimeout(() => URL.revokeObjectURL(u), 3000);
        }
      }
    });
    card.querySelector('[data-act="del"]').addEventListener('click', async () => {
      const next = getHistory();
      next.splice(idx, 1);
      localStorage.setItem(HISTORY_KEY, JSON.stringify(next));
      if (Capacitor.isNativePlatform() && item.path) {
        try {
          await Filesystem.deleteFile({
            path: item.path,
            directory: item.dir === 'CACHE' ? Directory.Cache : Directory.Documents
          });
        } catch (_) {}
      }
      renderSavedFiles();
    });

    savedFilesList.appendChild(card);
  });
}

async function openSavedHistoryItem(item) {
  try {
    if (Capacitor.isNativePlatform()) {
      const dir = item.dir === 'CACHE' ? Directory.Cache : Directory.Documents;
      const res = await Filesystem.readFile({ path: item.path, directory: dir });
      const blob = base64ToBlob(res.data, guessMime(item.name));
      await openFileInReader(blob, item.name, { shareUri: item.uri });
    } else {
      const blob = webFileCache.get(item.name);
      if (!blob) throw new Error('Fail sementara pelayar telah tamat tempoh.');
      await openFileInReader(blob, item.name);
    }
  } catch (err) {
    alert('Gagal membuka fail tersimpan: ' + (err?.message || err));
  }
}

// ==================================================
// 4. ENJIN PENUKAR MICROSOFT OFFICE & ALAT PDF
// ==================================================
fileInput.addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  if (!files.length) return;
  selectedFiles = TOOLS[currentTool].multiple ? [...selectedFiles, ...files] : [files[0]];
  fileInput.value = '';
  await renderFileList();
});

scanCamInput.addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  if (!files.length) return;
  selectedFiles = [...selectedFiles, ...files];
  scanCamInput.value = '';
  await renderFileList();
});

convertBtn.addEventListener('click', runConversion);
shareBtn.addEventListener('click', handleShareOrDownload);
previewResultBtn.addEventListener('click', () => {
  if (lastBlob && lastFileName) openFileInReader(lastBlob, lastFileName, { shareUri: lastSavedUri });
});

function openTool(toolKey) {
  currentTool = toolKey;
  selectedFiles = [];
  lastSavedUri = null;
  lastBlob = null;
  if (lastBlobUrl) URL.revokeObjectURL(lastBlobUrl);
  lastBlobUrl = null;

  const cfg = TOOLS[toolKey];
  toolTitle.textContent = cfg.title;
  toolDesc.textContent = cfg.desc;
  fileInput.accept = cfg.accept;
  fileInput.multiple = cfg.multiple;
  fileHint.textContent = cfg.hint;

  cameraBar.classList.toggle('hidden', toolKey !== 'scanpdf');
  dropText.textContent = toolKey === 'scanpdf' ? '🖼️ Pilih Gambar dari Galeri' : 'Ketik untuk Pilih Fail';

  resultBox.classList.add('hidden');
  progressBox.classList.add('hidden');
  renderOptions(toolKey);
  renderFileList();
  showView('workspace');
}

function renderOptions(toolKey) {
  optionsEl.innerHTML = '';
  sigCanvas = null;
  sigCtx = null;
  sigHasStroke = false;

  if (toolKey === 'pdf2word') {
    optionsEl.innerHTML = `
      <label>Mod Penukaran Microsoft Word (.docx)
        <select id="opt-p2w-mode">
          <option value="auto" selected>🤖 Auto Pintar (Boleh Sunting MS Word + Auto Imbasan)</option>
          <option value="smart">📝 Boleh Sunting Pintar (Bold, Saiz, Penjajaran & Jadual)</option>
          <option value="exact">📐 Kekal Susun Atur 100% (Imej — Tidak Boleh Sunting Teks)</option>
        </select>
      </label>`;
  } else if (toolKey === 'pdf2excel') {
    optionsEl.innerHTML = `
      <label>Susunan Lembaran Excel (.xlsx)
        <select id="opt-p2x-mode">
          <option value="perpage" selected>📑 1 Halaman PDF = 1 Lembaran (Sheet)</option>
          <option value="single">📊 Gabung Semua Halaman dalam 1 Lembaran</option>
        </select>
      </label>`;
  } else if (toolKey === 'excel2pdf') {
    optionsEl.innerHTML = `
      <div class="opt-row-2">
        <label>Orientasi Kertas A4
          <select id="opt-x2p-orient">
            <option value="landscape" selected>Landskap (Jadual Lebar)</option>
            <option value="portrait">Potret (Menegak)</option>
          </select>
        </label>
        <label>Pilihan Lembaran
          <select id="opt-x2p-sheets">
            <option value="all" selected>Semua Lembaran</option>
            <option value="first">Lembaran Pertama</option>
          </select>
        </label>
      </div>`;
  } else if (toolKey === 'scanpdf') {
    optionsEl.innerHTML = `
      <label>Penapis Imbasan Dokumen
        <select id="opt-scan-filter">
          <option value="magic" selected>✨ Dokumen Cerah (Disyorkan)</option>
          <option value="bw">🖨️ Fotostat Hitam Putih (B&W)</option>
          <option value="orig">🎨 Warna Asal</option>
        </select>
      </label>`;
  } else if (toolKey === 'signpdf') {
    optionsEl.innerHTML = `
      <div class="sig-wrap">
        <div class="sig-head">
          <strong style="font-size:.84rem">✍️ Lukis Tandatangan di Sini</strong>
          <div class="ink-dots">
            <button type="button" class="ink-btn active" data-ink="#0f172a" style="background:#0f172a" title="Hitam"></button>
            <button type="button" class="ink-btn" data-ink="#1d4ed8" style="background:#1d4ed8" title="Biru"></button>
            <button type="button" class="ink-btn" data-ink="#dc2626" style="background:#dc2626" title="Merah"></button>
            <button type="button" id="sig-clear-btn" class="rm-btn">Padam</button>
          </div>
        </div>
        <canvas id="sig-canvas" class="sig-canvas"></canvas>
      </div>
      <div class="opt-row-2">
        <label>Muka Surat
          <select id="opt-sig-page-mode">
            <option value="last" selected>Halaman Terakhir</option>
            <option value="first">Halaman Pertama</option>
            <option value="custom">Nombor Pilihan</option>
          </select>
        </label>
        <label>Kedudukan
          <select id="opt-sig-pos">
            <option value="br" selected>Bawah Kanan</option>
            <option value="bl">Bawah Kiri</option>
            <option value="bc">Bawah Tengah</option>
            <option value="center">Tengah Halaman</option>
          </select>
        </label>
      </div>
      <div id="sig-custom-page-wrap" class="hidden">
        <label>Nombor Muka Surat Pilihan
          <input id="opt-sig-page-num" type="number" min="1" value="1" />
        </label>
      </div>
      <label>Saiz Tandatangan
        <select id="opt-sig-size">
          <option value="small">Kecil</option>
          <option value="med" selected>Sederhana (Standard)</option>
          <option value="large">Besar</option>
        </select>
      </label>
      <label class="toggle-row" style="margin-bottom:0">
        <input id="opt-sig-date" type="checkbox" checked />
        <span>📅 Sertakan tarikh hari ini di bawah tandatangan</span>
      </label>
      <small id="sign-page-info" class="muted"></small>`;

    initSignaturePad();
    const modeSel = document.getElementById('opt-sig-page-mode');
    const customWrap = document.getElementById('sig-custom-page-wrap');
    modeSel.addEventListener('change', () => {
      customWrap.classList.toggle('hidden', modeSel.value !== 'custom');
    });
  } else if (toolKey === 'watermark') {
    optionsEl.innerHTML = `
      <label>Teks Cap Air (Watermark)
        <input id="opt-wm-text" type="text" value="UNTUK URUSAN RASMI SAHAJA" />
      </label>
      <div class="preset-row">
        <button type="button" class="preset-pill" data-wm="UNTUK URUSAN RASMI SAHAJA">Urusan Rasmi</button>
        <button type="button" class="preset-pill" data-wm="URUSAN BANK SAHAJA">Palang IC Bank</button>
        <button type="button" class="preset-pill" data-wm="SULIT & PERSENDIRIAN">Sulit</button>
        <button type="button" class="preset-pill" data-wm="SALINAN">Salinan</button>
      </div>
      <div class="opt-row-2">
        <label>Warna Cap Air
          <select id="opt-wm-color">
            <option value="red" selected>Merah (Rasmi)</option>
            <option value="gray">Kelabu (Halus)</option>
            <option value="blue">Biru</option>
          </select>
        </label>
        <label>Kejelasan
          <select id="opt-wm-opacity">
            <option value="0.2">Halus (20%)</option>
            <option value="0.35" selected>Sederhana (35%)</option>
            <option value="0.55">Jelas (55%)</option>
          </select>
        </label>
      </div>
      <label class="toggle-row" style="margin-bottom:0">
        <input id="opt-wm-pagenum" type="checkbox" checked />
        <span>🔢 Tambah nombor halaman automatik (cth: 1 / 5)</span>
      </label>`;

    optionsEl.querySelectorAll('.preset-pill').forEach(btn => {
      btn.addEventListener('click', () => {
        document.getElementById('opt-wm-text').value = btn.dataset.wm;
      });
    });
  } else if (toolKey === 'pdf2img') {
    optionsEl.innerHTML = `
      <label>Format Imej
        <select id="opt-img-fmt">
          <option value="jpeg" selected>JPG (Saiz lebih kecil)</option>
          <option value="png">PNG (Kualiti tanpa mampatan)</option>
        </select>
      </label>
      <label>Kualiti Resolusi
        <select id="opt-img-scale">
          <option value="1.5">Standard (Pantas)</option>
          <option value="2.2" selected>HD (Disyorkan)</option>
        </select>
      </label>`;
  } else if (toolKey === 'split') {
    optionsEl.innerHTML = `
      <label>Julat Halaman (Contoh: 1-3, 5, 8-10)
        <input id="opt-split-range" type="text" placeholder="1-2, 4" />
      </label>
      <small id="split-page-info" class="muted"></small>`;
  } else if (toolKey === 'compress') {
    optionsEl.innerHTML = `
      <label>Tahap Mampatan
        <select id="opt-comp-level">
          <option value="low">Ringan (Kualiti tinggi)</option>
          <option value="med" selected>Sederhana (Seimbang)</option>
          <option value="high">Maksimum (Saiz paling kecil)</option>
        </select>
      </label>`;
  }
}

function initSignaturePad() {
  sigCanvas = document.getElementById('sig-canvas');
  if (!sigCanvas) return;
  sigCanvas.width = 640;
  sigCanvas.height = 300;
  sigCtx = sigCanvas.getContext('2d');
  sigCtx.lineCap = 'round';
  sigCtx.lineJoin = 'round';
  sigCtx.lineWidth = 5;
  sigInkColor = '#0f172a';
  sigHasStroke = false;

  let drawing = false;
  const getPos = (e) => {
    const r = sigCanvas.getBoundingClientRect();
    return {
      x: (e.clientX - r.left) * (sigCanvas.width / r.width),
      y: (e.clientY - r.top) * (sigCanvas.height / r.height)
    };
  };

  sigCanvas.addEventListener('pointerdown', (e) => {
    e.preventDefault();
    sigCanvas.setPointerCapture(e.pointerId);
    drawing = true;
    sigHasStroke = true;
    const p = getPos(e);
    sigCtx.strokeStyle = sigInkColor;
    sigCtx.beginPath();
    sigCtx.moveTo(p.x, p.y);
  });
  sigCanvas.addEventListener('pointermove', (e) => {
    if (!drawing) return;
    e.preventDefault();
    const p = getPos(e);
    sigCtx.lineTo(p.x, p.y);
    sigCtx.stroke();
  });
  const endDraw = () => { drawing = false; };
  sigCanvas.addEventListener('pointerup', endDraw);
  sigCanvas.addEventListener('pointercancel', endDraw);

  document.getElementById('sig-clear-btn').addEventListener('click', () => {
    sigCtx.clearRect(0, 0, sigCanvas.width, sigCanvas.height);
    sigHasStroke = false;
  });

  optionsEl.querySelectorAll('.ink-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      optionsEl.querySelectorAll('.ink-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      sigInkColor = btn.dataset.ink;
    });
  });
}

async function renderFileList() {
  fileListEl.innerHTML = '';
  selectedFiles.forEach((f, idx) => {
    const row = document.createElement('div');
    row.className = 'file-item';
    row.innerHTML = `
      <span class="file-name">${idx + 1}. ${escapeHtml(f.name)} (${formatBytes(f.size)})</span>
      <button class="rm-btn">Buang</button>`;
    row.querySelector('.rm-btn').addEventListener('click', () => {
      selectedFiles.splice(idx, 1);
      renderFileList();
    });
    fileListEl.appendChild(row);
  });

  if ((currentTool === 'split' || currentTool === 'signpdf') && selectedFiles.length === 1) {
    try {
      const pdf = await PDFDocument.load(await selectedFiles[0].arrayBuffer());
      const cnt = pdf.getPageCount();
      const info = document.getElementById(currentTool === 'split' ? 'split-page-info' : 'sign-page-info');
      if (info) info.textContent = `Jumlah muka surat PDF ini: ${cnt}`;
      const pageNumIn = document.getElementById('opt-sig-page-num');
      if (pageNumIn) { pageNumIn.max = cnt; pageNumIn.value = cnt; }
    } catch (_) {}
  }

  const minFiles = currentTool === 'merge' ? 2 : 1;
  convertBtn.disabled = selectedFiles.length < minFiles;
}

function setProgress(msg) {
  progressBox.classList.remove('hidden');
  progressText.textContent = msg;
}

async function runConversion() {
  if (currentTool === 'signpdf' && !sigHasStroke) {
    alert('Sila lukis tandatangan anda di ruang putih terlebih dahulu.');
    return;
  }

  convertBtn.disabled = true;
  resultBox.classList.add('hidden');
  setProgress('Memulakan pemprosesan...');

  try {
    let outBlob, outName, extraNote = '';
    const baseName = selectedFiles[0].name.replace(/\.[^.]+$/, '');

    if (currentTool === 'pdf2word') {
      const mode = document.getElementById('opt-p2w-mode').value;
      outBlob = await convertPdfToWord(selectedFiles[0], mode);
      outName = `${baseName}.docx`;
      extraNote = 'Format OOXML (.docx) rasmi serasi Microsoft Word terkini.';
    } else if (currentTool === 'word2pdf') {
      outBlob = await convertWordToPdf(selectedFiles[0]);
      outName = `${baseName}.pdf`;
      extraNote = 'PDF dijana tepat mengikut susun atur halaman Microsoft Word.';
    } else if (currentTool === 'pdf2excel') {
      const mode = document.getElementById('opt-p2x-mode').value;
      outBlob = await convertPdfToExcel(selectedFiles[0], mode);
      outName = `${baseName}.xlsx`;
      extraNote = 'Format OOXML (.xlsx) rasmi serasi Microsoft Excel terkini.';
    } else if (currentTool === 'excel2pdf') {
      const orient = document.getElementById('opt-x2p-orient').value;
      const sheetOpt = document.getElementById('opt-x2p-sheets').value;
      outBlob = await convertExcelToPdf(selectedFiles[0], orient, sheetOpt);
      outName = `${baseName}.pdf`;
      extraNote = 'Hamparan Excel berjaya ditukar kepada PDF A4.';
    } else if (currentTool === 'scanpdf') {
      const filter = document.getElementById('opt-scan-filter').value;
      outBlob = await scanImagesToPdf(selectedFiles, filter);
      outName = `Imbasan_${Date.now()}.pdf`;
      extraNote = `${selectedFiles.length} halaman dokumen berjaya diimbas ke PDF.`;
    } else if (currentTool === 'signpdf') {
      outBlob = await signPdfDocument(selectedFiles[0]);
      outName = `${baseName}_bertandatangan.pdf`;
      extraNote = 'Tandatangan digital berjaya ditampal pada PDF.';
    } else if (currentTool === 'watermark') {
      outBlob = await watermarkPdfDocument(selectedFiles[0]);
      outName = `${baseName}_capair.pdf`;
      extraNote = 'Cap air keselamatan berjaya ditambah pada semua halaman.';
    } else if (currentTool === 'pdf2img') {
      const fmt = document.getElementById('opt-img-fmt').value;
      const scale = parseFloat(document.getElementById('opt-img-scale').value);
      const res = await convertPdfToImages(selectedFiles[0], fmt, scale);
      outBlob = res.blob;
      outName = `${baseName}.${res.ext}`;
      extraNote = res.note;
    } else if (currentTool === 'img2pdf') {
      outBlob = await convertImagesToPdf(selectedFiles);
      outName = `Imej_Gabung_${Date.now()}.pdf`;
    } else if (currentTool === 'merge') {
      outBlob = await mergePdfs(selectedFiles);
      outName = `Gabung_${Date.now()}.pdf`;
    } else if (currentTool === 'split') {
      const rangeStr = document.getElementById('opt-split-range').value.trim();
      outBlob = await splitPdf(selectedFiles[0], rangeStr);
      outName = `${baseName}_pecah.pdf`;
    } else if (currentTool === 'compress') {
      const level = document.getElementById('opt-comp-level').value;
      const origSize = selectedFiles[0].size;
      outBlob = await compressPdf(selectedFiles[0], level);
      outName = `${baseName}_kecil.pdf`;
      const savedPct = Math.max(0, Math.round((1 - outBlob.size / origSize) * 100));
      extraNote = `Asal: ${formatBytes(origSize)} → Baru: ${formatBytes(outBlob.size)} (Jimat ${savedPct}%)`;
    }

    setProgress('Menyimpan fail...');
    await saveOutputFile(outBlob, outName);

    progressBox.classList.add('hidden');
    resultTitle.textContent = `Siap: ${outName}`;
    resultMeta.textContent = extraNote || `Saiz: ${formatBytes(outBlob.size)} • Disimpan dalam Fail Saya`;
    previewResultBtn.classList.remove('hidden');
    resultBox.classList.remove('hidden');

    if (autoOpenChk.checked) {
      await openFileInReader(outBlob, outName, { shareUri: lastSavedUri });
    }
  } catch (err) {
    progressBox.classList.add('hidden');
    alert('Ralat semasa memproses: ' + (err?.message || err));
  } finally {
    convertBtn.disabled = false;
  }
}

// ===== PDF → WORD (OOXML MICROSOFT WORD TERKINI) =====
async function extractStructuredPdfLines(page) {
  try { await page.getOperatorList(); } catch (_) {}
  const vp = page.getViewport({ scale: 1 });
  const content = await page.getTextContent();
  const styles = content.styles || {};

  const items = [];
  for (const it of content.items) {
    if (!it.str) continue;
    const text = it.str;
    if (!text.trim()) continue;
    const fontSize = Math.max(7, Math.min(48, Math.hypot(it.transform[0], it.transform[1]) || it.height || 11));
    let realFontName = it.fontName || '';
    try {
      const fObj = page.commonObjs?.get(it.fontName);
      if (fObj?.name) realFontName = fObj.name;
    } catch (_) {}
    const family = styles[it.fontName]?.fontFamily || '';
    const fontInfo = `${realFontName} ${family}`;
    const bold = /bold|black|heavy|demi|semibold|medi/i.test(fontInfo);
    const italics = /italic|oblique|slant/i.test(fontInfo);

    items.push({
      text,
      x: it.transform[4],
      y: it.transform[5],
      width: it.width || (text.length * fontSize * 0.48),
      fontSize,
      bold,
      italics
    });
  }

  items.sort((a, b) => b.y - a.y || a.x - b.x);

  const lines = [];
  for (const it of items) {
    const tol = Math.max(3, it.fontSize * 0.45);
    let line = lines.find(l => Math.abs(l.y - it.y) <= tol);
    if (!line) {
      line = { y: it.y, items: [] };
      lines.push(line);
    }
    line.items.push(it);
  }

  lines.sort((a, b) => b.y - a.y);

  return {
    pageWidth: vp.width,
    pageHeight: vp.height,
    lines: lines.map(l => {
      l.items.sort((a, b) => a.x - b.x);
      const cols = [];
      let curCol = { x: l.items[0].x, endX: l.items[0].x + l.items[0].width, runs: [l.items[0]] };
      for (let i = 1; i < l.items.length; i++) {
        const prev = l.items[i - 1];
        const curr = l.items[i];
        const gap = curr.x - (prev.x + prev.width);
        const colThreshold = Math.max(16, curr.fontSize * 1.85);
        if (gap >= colThreshold) {
          cols.push(curCol);
          curCol = { x: curr.x, endX: curr.x + curr.width, runs: [curr] };
        } else {
          curCol.runs.push({ ...curr, needSpace: gap > Math.max(1.4, curr.fontSize * 0.15) });
          curCol.endX = Math.max(curCol.endX, curr.x + curr.width);
        }
      }
      cols.push(curCol);

      const minX = l.items[0].x;
      const maxX = Math.max(...l.items.map(i => i.x + i.width));
      const maxSize = Math.max(...l.items.map(i => i.fontSize));
      const plain = cols.map(c => runsToPlain(c.runs)).join('   ');

      let align = AlignmentType.LEFT;
      const leftM = minX;
      const rightM = vp.width - maxX;
      if (cols.length === 1) {
        if (Math.abs(leftM - rightM) < 32 && leftM > 68 && rightM > 68) align = AlignmentType.CENTER;
        else if (leftM > vp.width * 0.46 && rightM < 105) align = AlignmentType.RIGHT;
      }

      return { y: l.y, minX, maxX, maxSize, cols, plain, align };
    })
  };
}

function runsToPlain(runs) {
  return runs.map((r, idx) => (idx > 0 && r.needSpace ? ' ' : '') + r.text).join('').trim();
}

function buildTextRuns(runs) {
  return runs.map((r, idx) => new TextRun({
    text: (idx > 0 && r.needSpace ? ' ' : '') + r.text,
    bold: r.bold,
    italics: r.italics,
    size: Math.round(r.fontSize * 2),
    font: 'Calibri'
  }));
}

function clusterColumnAnchors(lines) {
  const xs = [];
  for (const l of lines) {
    if (l.cols.length < 2) continue;
    for (const c of l.cols) xs.push(c.x);
  }
  xs.sort((a, b) => a - b);
  const clusters = [];
  for (const x of xs) {
    const last = clusters[clusters.length - 1];
    if (last && x - last.max <= 28) {
      last.sum += x;
      last.count++;
      last.max = x;
      last.min = Math.min(last.min, x);
    } else {
      clusters.push({ min: x, max: x, sum: x, count: 1 });
    }
  }
  return clusters.map(c => c.min);
}

function findColumnIndex(segX, anchors) {
  let bestIdx = 0;
  let bestDist = Infinity;
  for (let i = 0; i < anchors.length; i++) {
    const dist = Math.abs(segX - anchors[i]);
    if (segX >= anchors[i] - 20 && (i === anchors.length - 1 || segX < anchors[i + 1] - 18)) {
      return i;
    }
    if (dist < bestDist) {
      bestDist = dist;
      bestIdx = i;
    }
  }
  return bestIdx;
}

function fitsWithinTableColumn(line, anchors) {
  if (!anchors.length || line.cols.length !== 1) return false;
  const seg = line.cols[0];
  const colIdx = findColumnIndex(seg.x, anchors);
  const anchor = anchors[colIdx];
  if (Math.abs(seg.x - anchor) > 30) return false;
  if (colIdx < anchors.length - 1) {
    const nextAnchor = anchors[colIdx + 1];
    if (seg.endX > nextAnchor + 12) return false;
  }
  return true;
}

function isNewListItem(text) {
  return /^([•\-–—*]|\d+[.)]|[a-zA-Z][.)]|Bab\s+\d+|Bahagian\s+\d+|Unit\s+\d+)/i.test(text.trim());
}

function computeColumnWidthsDxa(anchors, maxTableX, pageWidth, contentWidthDxa) {
  const rightEdge = Math.max(maxTableX + 10, pageWidth - 54);
  const raw = anchors.map((ax, i) => {
    const nextX = i < anchors.length - 1 ? anchors[i + 1] : rightEdge;
    return Math.max(40, nextX - ax);
  });
  const totalRaw = raw.reduce((a, b) => a + b, 0) || 1;
  const minDxa = Math.round(contentWidthDxa * 0.11);
  const dxa = raw.map(w => Math.max(minDxa, Math.round((w / totalRaw) * contentWidthDxa)));
  const sum = dxa.reduce((a, b) => a + b, 0);
  dxa[dxa.length - 1] += (contentWidthDxa - sum);
  return dxa;
}

function groupTableLogicalRows(tableLines, anchors) {
  const numCols = anchors.length;
  const dys = [];
  for (let i = 1; i < tableLines.length; i++) {
    const d = tableLines[i - 1].y - tableLines[i].y;
    if (d > 4 && d < 40) dys.push(d);
  }
  dys.sort((a, b) => a - b);
  const medianDy = dys.length ? dys[Math.floor(dys.length / 2)] : 14;

  const mapped = tableLines.map(l => {
    const slots = Array.from({ length: numCols }, () => []);
    for (const c of l.cols) {
      const idx = findColumnIndex(c.x, anchors);
      if (slots[idx].length > 0) {
        slots[idx].push({ ...c.runs[0], needSpace: true }, ...c.runs.slice(1));
      } else {
        slots[idx].push(...c.runs);
      }
    }
    const allBold = l.cols.every(c => c.runs.every(r => r.bold));
    const col0Text = runsToPlain(slots[0]);
    const col0BoldStart = slots[0].length > 0 && slots[0][0].bold;
    const filledCount = slots.filter(s => s.length > 0).length;
    return { y: l.y, maxSize: l.maxSize, slots, allBold, col0Text, col0BoldStart, filledCount };
  });

  const rows = [];
  for (let i = 0; i < mapped.length; i++) {
    const cur = mapped[i];
    const prev = i > 0 ? mapped[i - 1] : null;
    const curRow = rows[rows.length - 1];

    let startNewRow = false;
    if (i === 0) {
      startNewRow = true;
    } else {
      const dy = prev.y - cur.y;
      const largeGap = dy > Math.max(medianDy * 1.42, cur.maxSize * 1.85);
      const prevWasHeader = curRow.isHeader && !cur.allBold;
      const freshCol0Lead = cur.col0Text && (
        isNewListItem(cur.col0Text) ||
        (cur.col0BoldStart && !prev.col0BoldStart && curRow.cells[0].length > 0)
      );
      if (largeGap || prevWasHeader || freshCol0Lead) {
        startNewRow = true;
      }
    }

    if (startNewRow) {
      rows.push({
        isHeader: i === 0 && (cur.allBold || cur.filledCount >= 2),
        cells: cur.slots.map(runs => (runs.length ? [runs] : []))
      });
    } else {
      for (let c = 0; c < numCols; c++) {
        const runs = cur.slots[c];
        if (!runs.length) continue;
        const cellParas = curRow.cells[c];
        const plain = runsToPlain(runs);
        if (!cellParas.length || isNewListItem(plain)) {
          cellParas.push(runs);
        } else {
          const lastPara = cellParas[cellParas.length - 1];
          const lastRun = lastPara[lastPara.length - 1];
          const needsSpace = lastRun && !lastRun.text.endsWith('-');
          lastPara.push({ ...runs[0], needSpace: needsSpace }, ...runs.slice(1));
        }
      }
    }
  }
  return rows;
}

async function convertPdfToWord(file, mode = 'auto') {
  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const sections = [];

  async function buildExactPageSection(page) {
    const origVp = page.getViewport({ scale: 1 });
    const vp = page.getViewport({ scale: 2.0 });
    const canvas = document.createElement('canvas');
    canvas.width = vp.width;
    canvas.height = vp.height;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;

    const jpgBytes = await dataUrlToBytes(canvas.toDataURL('image/jpeg', 0.92));
    const rawWTwip = Math.max(4000, Math.round(origVp.width * 20));
    const rawHTwip = Math.max(4000, Math.round(origVp.height * 20));
    const isLand = rawWTwip > rawHTwip;
    const mTwip = 360;
    const usableW = Math.max(1000, rawWTwip - mTwip * 2);
    const usableH = Math.max(1000, rawHTwip - mTwip * 2);
    const scaleFit = Math.min(usableW / rawWTwip, usableH / rawHTwip);
    const pxW = Math.max(100, Math.round(origVp.width * (96 / 72) * scaleFit));
    const pxH = Math.max(100, Math.round(origVp.height * (96 / 72) * scaleFit));

    return {
      properties: {
        page: {
          size: {
            width: Math.min(rawWTwip, rawHTwip),
            height: Math.max(rawWTwip, rawHTwip),
            orientation: isLand ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT
          },
          margin: { top: mTwip, right: mTwip, bottom: mTwip, left: mTwip, header: 360, footer: 360, gutter: 0 }
        }
      },
      children: [
        new Paragraph({
          spacing: { before: 0, after: 0 },
          children: [new ImageRun({ data: jpgBytes, transformation: { width: pxW, height: pxH } })]
        })
      ]
    };
  }

  if (mode === 'exact') {
    for (let p = 1; p <= pdf.numPages; p++) {
      setProgress(`Menyalin susun atur tepat halaman ${p}/${pdf.numPages}...`);
      const page = await pdf.getPage(p);
      sections.push(await buildExactPageSection(page));
    }
  } else {
    const THIN = { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1' };
    const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    const HEADER_SHADE = { type: ShadingType.CLEAR, fill: 'F1F5F9', color: 'auto' };

    for (let p = 1; p <= pdf.numPages; p++) {
      setProgress(`Menyusun jadual & gaya MS Word halaman ${p}/${pdf.numPages}...`);
      const page = await pdf.getPage(p);
      const info = await extractStructuredPdfLines(page);
      if (mode === 'auto' && (!info.lines || info.lines.length === 0)) {
        sections.push(await buildExactPageSection(page));
        continue;
      }
      const pageWTwip = Math.max(4000, Math.round(info.pageWidth * 20));
      const pageHTwip = Math.max(4000, Math.round(info.pageHeight * 20));
      const isLandscape = pageWTwip > pageHTwip;
      const marginTwip = isLandscape ? 1080 : 1440;
      const contentWidthDxa = Math.max(4000, pageWTwip - marginTwip * 2);
      const children = [];

      let i = 0;
      while (i < info.lines.length) {
        const line = info.lines[i];

        if (line.cols.length >= 2) {
          const tableLines = [line];
          let anchors = clusterColumnAnchors(tableLines);
          let j = i + 1;

          while (j < info.lines.length) {
            const nextL = info.lines[j];
            const prevL = tableLines[tableLines.length - 1];
            const dy = prevL.y - nextL.y;
            if (dy > 52) break;

            if (nextL.cols.length >= 2) {
              tableLines.push(nextL);
              anchors = clusterColumnAnchors(tableLines);
              j++;
            } else if (tableLines.length >= 2 && fitsWithinTableColumn(nextL, anchors)) {
              tableLines.push(nextL);
              j++;
            } else if (tableLines.length === 1 && dy <= 24 && fitsWithinTableColumn(nextL, anchors)) {
              // Semak jika ada baris berbilang kolum lagi selepas baris sambungan ini
              const peek = info.lines[j + 1];
              if (peek && (nextL.y - peek.y) <= 46 && (peek.cols.length >= 2 || fitsWithinTableColumn(peek, anchors))) {
                tableLines.push(nextL);
                j++;
              } else {
                break;
              }
            } else {
              break;
            }
          }

          const isRealTable = tableLines.length >= 2 && anchors.length >= 2;

          if (!isRealTable) {
            const colCount = line.cols.length;
            const colW = Math.floor(contentWidthDxa / colCount);
            const widths = Array.from({ length: colCount }, () => colW);
            const cells = line.cols.map((col, cIdx) => new TableCell({
              width: { size: widths[cIdx], type: WidthType.DXA },
              borders: { top: NONE, bottom: NONE, left: NONE, right: NONE },
              margins: { top: 40, bottom: 40, left: 60, right: 60 },
              children: [new Paragraph({
                alignment: colCount === 2 && cIdx === 1 ? AlignmentType.RIGHT : AlignmentType.LEFT,
                spacing: { after: 40 },
                children: buildTextRuns(col.runs)
              })]
            }));
            children.push(new Table({
              width: { size: contentWidthDxa, type: WidthType.DXA },
              columnWidths: widths,
              layout: TableLayoutType.FIXED,
              rows: [new TableRow({ children: cells })]
            }));
            children.push(new Paragraph({ spacing: { after: 80 }, children: [] }));
          } else {
            const maxTableX = Math.max(...tableLines.map(tl => tl.maxX));
            const colWidthsDxa = _normalizeColWidths(computeColumnWidthsDxa(anchors, maxTableX, info.pageWidth, contentWidthDxa), contentWidthDxa);
            const logicalRows = groupTableLogicalRows(tableLines, anchors);
            const cellBorder = { top: THIN, bottom: THIN, left: THIN, right: THIN };

            const wordRows = logicalRows.map((row, rIdx) => {
              const cells = row.cells.map((paras, cIdx) => new TableCell({
                width: { size: colWidthsDxa[cIdx], type: WidthType.DXA },
                borders: cellBorder,
                verticalAlign: VerticalAlign.TOP,
                shading: rIdx === 0 && row.isHeader ? HEADER_SHADE : undefined,
                margins: { top: 100, bottom: 100, left: 130, right: 130 },
                children: paras.length
                  ? paras.map((runs, pIdx) => new Paragraph({
                      spacing: { before: pIdx > 0 ? 60 : 0, after: 40, line: 276 },
                      children: buildTextRuns(runs)
                    }))
                  : [new Paragraph({ spacing: { after: 0 }, children: [new TextRun('')] })]
              }));

              return new TableRow({
                tableHeader: rIdx === 0 && row.isHeader,
                cantSplit: true,
                children: cells
              });
            });

            children.push(new Table({
              width: { size: contentWidthDxa, type: WidthType.DXA },
              columnWidths: colWidthsDxa,
              layout: TableLayoutType.FIXED,
              rows: wordRows
            }));
            children.push(new Paragraph({ spacing: { after: 120 }, children: [] }));
          }

          i = j;
          continue;
        }

        // Baris teks biasa: gabung ayat sambungan jika perenggan melimpah ke baris baharu
        const mergedRuns = [...line.cols[0].runs];
        let lastLine = line;
        let k = i + 1;
        const isHeading1 = line.maxSize >= 15;
        const isHeading2 = !isHeading1 && line.maxSize >= 12.5 && line.cols[0].runs.every(r => r.bold) && line.plain.length < 100;

        if (!isHeading1 && !isHeading2 && line.align === AlignmentType.LEFT) {
          while (k < info.lines.length) {
            const nxt = info.lines[k];
            const dy = lastLine.y - nxt.y;
            if (nxt.cols.length >= 2 || nxt.align !== AlignmentType.LEFT) break;
            if (dy > lastLine.maxSize * 1.65) break;
            if (Math.abs(nxt.minX - line.minX) > 12) break;
            if (lastLine.maxX < info.pageWidth * 0.62) break;
            if (isNewListItem(nxt.plain)) break;

            const prevLast = mergedRuns[mergedRuns.length - 1];
            const needSp = prevLast && !prevLast.text.endsWith('-');
            mergedRuns.push({ ...nxt.cols[0].runs[0], needSpace: needSp }, ...nxt.cols[0].runs.slice(1));
            lastLine = nxt;
            k++;
          }
        }

        const prevY = i > 0 ? info.lines[i - 1].y : line.y;
        const gapAbove = i > 0 ? Math.max(0, prevY - line.y - line.maxSize) : 0;

        children.push(new Paragraph({
          heading: isHeading1 ? HeadingLevel.HEADING_1 : isHeading2 ? HeadingLevel.HEADING_2 : undefined,
          alignment: line.align,
          spacing: {
            before: gapAbove > 14 ? 140 : 0,
            after: isHeading1 || isHeading2 ? 120 : 90,
            line: 276
          },
          children: buildTextRuns(mergedRuns)
        }));
        i = k;
      }

      if (!children.length) {
        children.push(new Paragraph({
          children: [new TextRun({ text: 'Tiada teks ditemui (gunakan Mod Kekal Susun Atur 100% untuk PDF imbasan).', font: 'Calibri', size: 22 })]
        }));
      }

      sections.push({
        properties: {
          page: {
            size: {
              width: Math.min(pageWTwip, pageHTwip),
              height: Math.max(pageWTwip, pageHTwip),
              orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT
            },
            margin: {
              top: marginTwip,
              right: marginTwip,
              bottom: marginTwip,
              left: marginTwip,
              header: 720,
              footer: 720,
              gutter: 0
            }
          }
        },
        children
      });
    }
  }

  const doc = new Document({
    creator: 'DocuPro Offline',
    title: file.name.replace(/\.[^.]+$/, ''),
    styles: {
      default: {
        heading1: {
          run: { font: 'Calibri', size: 32, bold: true, color: '0F172A' },
          paragraph: { spacing: { before: 180, after: 120 } }
        },
        heading2: {
          run: { font: 'Calibri', size: 26, bold: true, color: '1E293B' },
          paragraph: { spacing: { before: 140, after: 80 } }
        },
        document: {
          run: { font: 'Calibri', size: 22, color: '111827' },
          paragraph: { spacing: { line: 276, after: 90 } }
        }
      }
    },
    sections
  });

  return await Packer.toBlob(doc);
}

// ===== WORD (.docx) → PDF (SUSUN ATUR HALAMAN MS WORD SEBENAR) =====
async function convertWordToPdf(file) {
  setProgress('Membaca susun atur Microsoft Word...');
  const arrayBuffer = await file.arrayBuffer();
  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(file.name.replace(/\.[^.]+$/, ''));
  pdfDoc.setCreator('DocuPro Offline');
  pdfDoc.setProducer('DocuPro MS Office PDF Engine');
  pdfDoc.setCreationDate(new Date());

  if (renderDocxAsync) {
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-14000px;top:0;width:1200px;background:#ffffff;pointer-events:none;z-index:-1;';
    document.body.appendChild(host);
    try {
      await renderDocxAsync(arrayBuffer.slice(0), host, host, {
        className: 'docx',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true,
        useBase64URL: true
      });
      await new Promise(r => setTimeout(r, 180));
      const sections = Array.from(host.querySelectorAll('section.docx'));
      if (sections.length > 0) {
        for (let i = 0; i < sections.length; i++) {
          setProgress(`Menjana halaman PDF ${i + 1}/${sections.length} (Susun atur Word)...`);
          const sec = sections[i];
          const rect = sec.getBoundingClientRect();
          const ptW = Math.max(200, (rect.width || 794) * 0.75);
          const ptH = Math.max(200, (rect.height || 1123) * 0.75);

          const canvas = await html2canvas(sec, {
            scale: 2.2,
            backgroundColor: '#ffffff',
            useCORS: true,
            logging: false
          });
          const jpgBytes = await dataUrlToBytes(canvas.toDataURL('image/jpeg', 0.94));
          const img = await pdfDoc.embedJpg(jpgBytes);
          const page = pdfDoc.addPage([ptW, ptH]);
          page.drawImage(img, { x: 0, y: 0, width: ptW, height: ptH });
        }
        return new Blob([await pdfDoc.save()], { type: 'application/pdf' });
      }
    } catch (e) {
      console.warn('docx-preview to PDF fallback:', e);
    } finally {
      host.remove();
    }
  }

  // Fallback jika fail .docx tidak standard
  const result = await mammoth.convertToHtml({ arrayBuffer: arrayBuffer.slice(0) });
  const container = document.createElement('div');
  container.style.cssText = 'position:fixed;left:-10000px;top:0;width:794px;padding:48px;background:#fff;color:#111;font-family:Calibri,Arial,sans-serif;font-size:14px;line-height:1.6;box-sizing:border-box;';
  container.innerHTML = `<style>table{border-collapse:collapse;width:100%;margin:12px 0;}td,th{border:1px solid #94a3b8;padding:6px 8px;text-align:left;}img{max-width:100%;height:auto;}</style>${sanitizeHtml(result.value)}`;
  document.body.appendChild(container);
  try {
    const canvas = await html2canvas(container, { scale: 2, backgroundColor: '#ffffff', useCORS: true });
    const pageW = 595.28;
    const pageH = 841.89;
    const sliceH = Math.floor(canvas.width * (pageH / pageW));
    const totalPages = Math.max(1, Math.ceil(canvas.height / sliceH));

    for (let i = 0; i < totalPages; i++) {
      setProgress(`Menjana halaman PDF ${i + 1}/${totalPages}...`);
      const curH = Math.min(sliceH, canvas.height - i * sliceH);
      const sc = document.createElement('canvas');
      sc.width = canvas.width;
      sc.height = sliceH;
      const ctx = sc.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, sc.width, sc.height);
      ctx.drawImage(canvas, 0, i * sliceH, canvas.width, curH, 0, 0, canvas.width, curH);
      const img = await pdfDoc.embedJpg(await dataUrlToBytes(sc.toDataURL('image/jpeg', 0.93)));
      const page = pdfDoc.addPage([pageW, pageH]);
      page.drawImage(img, { x: 0, y: 0, width: pageW, height: pageH });
    }
    return new Blob([await pdfDoc.save()], { type: 'application/pdf' });
  } finally {
    container.remove();
  }
}

// ===== PDF → EXCEL (.xlsx OOXML MICROSOFT EXCEL TERKINI) =====
async function convertPdfToExcel(file, mode = 'perpage') {
  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const wb = XLSX.utils.book_new();
  const combinedRows = [];

  for (let p = 1; p <= pdf.numPages; p++) {
    setProgress(`Mengekstrak jadual halaman ${p}/${pdf.numPages}...`);
    const page = await pdf.getPage(p);
    const info = await extractStructuredPdfLines(page);

    const pageRows = info.lines.map(l =>
      l.cols.map(c => {
        const val = c.runs.map((r, idx) => (idx > 0 && r.needSpace ? ' ' : '') + r.text).join('').trim();
        const cleanedNum = val.replace(/,/g, '');
        if (/^-?\d+(\.\d+)?$/.test(cleanedNum) && val.length <= 15) return Number(cleanedNum);
        return val;
      })
    );

    if (mode === 'single') {
      if (p > 1) combinedRows.push([]);
      combinedRows.push([`--- Halaman ${p} ---`]);
      combinedRows.push(...pageRows);
    } else {
      const ws = XLSX.utils.aoa_to_sheet(pageRows.length ? pageRows : [['(Tiada data teks ditemui)']]);
      ws['!cols'] = computeAutoCols(pageRows);
      XLSX.utils.book_append_sheet(wb, ws, `Halaman_${p}`);
    }
  }

  if (mode === 'single') {
    const ws = XLSX.utils.aoa_to_sheet(combinedRows.length ? combinedRows : [['(Tiada data teks ditemui)']]);
    ws['!cols'] = computeAutoCols(combinedRows);
    XLSX.utils.book_append_sheet(wb, ws, 'Data_PDF');
  }

  const xlsxArr = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Blob([xlsxArr], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

function computeAutoCols(rows) {
  const widths = [];
  rows.forEach(r => {
    r.forEach((cell, idx) => {
      const len = String(cell ?? '').length;
      widths[idx] = Math.min(48, Math.max(widths[idx] || 10, len + 3));
    });
  });
  return widths.map(wch => ({ wch }));
}

// ===== EXCEL (.xlsx / .csv) → PDF =====
async function convertExcelToPdf(file, orient = 'landscape', sheetOpt = 'all') {
  setProgress('Membaca fail Excel...');
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: 'array' });
  const targetNames = sheetOpt === 'first' ? [wb.SheetNames[0]] : wb.SheetNames;

  const isLand = orient === 'landscape';
  const pageW = isLand ? 841.89 : 595.28;
  const pageH = isLand ? 595.28 : 841.89;
  const htmlW = isLand ? 1122 : 794;

  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(file.name.replace(/\.[^.]+$/, ''));
  pdfDoc.setCreator('DocuPro Offline');
  pdfDoc.setCreationDate(new Date());

  for (let s = 0; s < targetNames.length; s++) {
    const name = targetNames[s];
    setProgress(`Menjana PDF lembaran "${name}" (${s + 1}/${targetNames.length})...`);
    const htmlTable = XLSX.utils.sheet_to_html(wb.Sheets[name]);

    const box = document.createElement('div');
    box.style.cssText = `position:fixed;left:-14000px;top:0;width:${htmlW}px;padding:28px;background:#fff;color:#111;font-family:Calibri,Arial,sans-serif;font-size:12px;box-sizing:border-box;`;
    box.innerHTML = `<style>
      h2{margin:0 0 12px;font-size:16px;color:#0f172a;border-bottom:2px solid #16a34a;padding-bottom:6px;}
      table{border-collapse:collapse;width:100%;table-layout:auto;}
      td,th{border:1px solid #cbd5e1;padding:5px 7px;text-align:left;word-break:break-word;}
      tr:first-child td, th{background:#dcfce7;font-weight:700;color:#14532d;}
      tr:nth-child(even) td{background:#f8fafc;}
    </style><h2>${escapeHtml(name)}</h2>${sanitizeHtml(htmlTable)}`;
    document.body.appendChild(box);

    try {
      const canvas = await html2canvas(box, { scale: 1.8, backgroundColor: '#ffffff' });
      const sliceH = Math.floor(canvas.width * (pageH / pageW));
      const totalSlices = Math.max(1, Math.ceil(canvas.height / sliceH));

      for (let i = 0; i < totalSlices; i++) {
        const curH = Math.min(sliceH, canvas.height - i * sliceH);
        const sc = document.createElement('canvas');
        sc.width = canvas.width;
        sc.height = sliceH;
        const ctx = sc.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, sc.width, sc.height);
        ctx.drawImage(canvas, 0, i * sliceH, canvas.width, curH, 0, 0, canvas.width, curH);

        const img = await pdfDoc.embedJpg(await dataUrlToBytes(sc.toDataURL('image/jpeg', 0.92)));
        const page = pdfDoc.addPage([pageW, pageH]);
        page.drawImage(img, { x: 0, y: 0, width: pageW, height: pageH });
      }
    } finally {
      box.remove();
    }
  }

  return new Blob([await pdfDoc.save()], { type: 'application/pdf' });
}

// ===== SCAN, SIGN, WATERMARK & ALAT PDF LAIN =====
async function scanImagesToPdf(files, filter) {
  const pdfDoc = await PDFDocument.create();
  const pageW = 595.28;
  const pageH = 841.89;
  const margin = 18;

  for (let i = 0; i < files.length; i++) {
    setProgress(`Menapis & mengimbas halaman ${i + 1}/${files.length}...`);
    const jpgBytes = await processScannedImage(files[i], filter);
    const img = await pdfDoc.embedJpg(jpgBytes);
    const page = pdfDoc.addPage([pageW, pageH]);
    const maxW = pageW - margin * 2;
    const maxH = pageH - margin * 2;
    const ratio = Math.min(maxW / img.width, maxH / img.height);
    const drawW = img.width * ratio;
    const drawH = img.height * ratio;
    page.drawImage(img, { x: (pageW - drawW) / 2, y: (pageH - drawH) / 2, width: drawW, height: drawH });
  }
  return new Blob([await pdfDoc.save()], { type: 'application/pdf' });
}

async function processScannedImage(file, filter) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((resolve, reject) => {
      const i = new Image();
      i.onload = () => resolve(i);
      i.onerror = reject;
      i.src = url;
    });
    const maxSide = 1650;
    const scale = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
    const w = Math.max(1, Math.round(img.naturalWidth * scale));
    const h = Math.max(1, Math.round(img.naturalHeight * scale));
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(img, 0, 0, w, h);

    if (filter !== 'orig') {
      const imgData = ctx.getImageData(0, 0, w, h);
      const d = imgData.data;
      if (filter === 'bw') {
        for (let i = 0; i < d.length; i += 4) {
          const gray = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
          let v = (gray - 128) * 1.9 + 148;
          v = v > 178 ? 255 : v < 65 ? 0 : v;
          d[i] = d[i + 1] = d[i + 2] = Math.max(0, Math.min(255, v));
        }
      } else if (filter === 'magic') {
        for (let i = 0; i < d.length; i += 4) {
          for (let c = 0; c < 3; c++) {
            let v = (d[i + c] - 128) * 1.32 + 144;
            if (v > 225) v = 255;
            d[i + c] = Math.max(0, Math.min(255, v));
          }
        }
      }
      ctx.putImageData(imgData, 0, 0);
    }
    return await dataUrlToBytes(canvas.toDataURL('image/jpeg', 0.88));
  } finally {
    URL.revokeObjectURL(url);
  }
}

async function signPdfDocument(file) {
  setProgress('Menampal tandatangan pada PDF...');
  const pdfDoc = await PDFDocument.load(await file.arrayBuffer());
  const pages = pdfDoc.getPages();
  const mode = document.getElementById('opt-sig-page-mode').value;
  let pageIdx = pages.length - 1;
  if (mode === 'first') pageIdx = 0;
  else if (mode === 'custom') {
    const n = parseInt(document.getElementById('opt-sig-page-num').value, 10) || 1;
    pageIdx = Math.max(0, Math.min(pages.length - 1, n - 1));
  }

  const addDate = document.getElementById('opt-sig-date').checked;
  const outCanvas = document.createElement('canvas');
  outCanvas.width = sigCanvas.width;
  outCanvas.height = addDate ? sigCanvas.height + 54 : sigCanvas.height;
  const octx = outCanvas.getContext('2d');
  octx.drawImage(sigCanvas, 0, 0);

  if (addDate) {
    const today = new Date().toLocaleDateString('ms-MY', { day: '2-digit', month: '2-digit', year: 'numeric' });
    octx.font = 'bold 26px sans-serif';
    octx.fillStyle = sigInkColor;
    octx.textAlign = 'center';
    octx.fillText(`Tarikh: ${today}`, outCanvas.width / 2, sigCanvas.height + 34);
  }

  const pngBytes = await dataUrlToBytes(outCanvas.toDataURL('image/png'));
  const sigImg = await pdfDoc.embedPng(pngBytes);
  const page = pages[pageIdx];
  const { width, height } = page.getSize();
  const sizeMap = { small: 0.22, med: 0.30, large: 0.40 };
  const drawW = width * (sizeMap[document.getElementById('opt-sig-size').value] || 0.30);
  const drawH = drawW * (outCanvas.height / outCanvas.width);
  const pad = 36;

  const pos = document.getElementById('opt-sig-pos').value;
  let x = width - drawW - pad;
  let y = pad + 18;
  if (pos === 'bl') { x = pad; y = pad + 18; }
  else if (pos === 'bc') { x = (width - drawW) / 2; y = pad + 18; }
  else if (pos === 'center') { x = (width - drawW) / 2; y = (height - drawH) / 2; }

  page.drawImage(sigImg, { x, y, width: drawW, height: drawH });
  return new Blob([await pdfDoc.save()], { type: 'application/pdf' });
}

async function watermarkPdfDocument(file) {
  setProgress('Menambah cap air keselamatan...');
  const pdfDoc = await PDFDocument.load(await file.arrayBuffer());
  const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const rawText = (document.getElementById('opt-wm-text').value || '').trim() || 'SALINAN';
  const safeText = rawText.replace(/[^\x20-\x7E]/g, '') || 'SALINAN';
  const opacity = parseFloat(document.getElementById('opt-wm-opacity').value) || 0.35;
  const colorKey = document.getElementById('opt-wm-color').value;
  const addPageNums = document.getElementById('opt-wm-pagenum').checked;

  const colorMap = { red: rgb(0.82, 0.12, 0.16), gray: rgb(0.35, 0.38, 0.44), blue: rgb(0.11, 0.34, 0.78) };
  const wmColor = colorMap[colorKey] || colorMap.red;
  const pages = pdfDoc.getPages();
  const total = pages.length;

  pages.forEach((page, i) => {
    const { width, height } = page.getSize();
    const fontSize = Math.max(18, Math.min(44, (width * 0.78) / Math.max(8, safeText.length * 0.6)));
    const textWidth = font.widthOfTextAtSize(safeText, fontSize);

    page.drawText(safeText, {
      x: Math.max(24, (width - textWidth * 0.72) / 2),
      y: height * 0.36,
      size: fontSize,
      font,
      color: wmColor,
      opacity,
      rotate: degrees(38)
    });

    if (addPageNums) {
      const numLabel = `${i + 1} / ${total}`;
      const nw = font.widthOfTextAtSize(numLabel, 10);
      page.drawText(numLabel, { x: (width - nw) / 2, y: 16, size: 10, font, color: rgb(0.35, 0.35, 0.35), opacity: 0.85 });
    }
  });
  return new Blob([await pdfDoc.save()], { type: 'application/pdf' });
}

async function convertPdfToImages(file, fmt, scale) {
  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const mime = fmt === 'png' ? 'image/png' : 'image/jpeg';
  const ext = fmt === 'png' ? 'png' : 'jpg';

  if (pdf.numPages === 1) {
    setProgress('Menjana imej halaman 1/1...');
    const blob = await renderPdfPageToBlob(pdf, 1, scale, mime, 0.92);
    return { blob, ext, note: `1 gambar (${ext.toUpperCase()}) berjaya dijana.` };
  }

  const zip = new JSZip();
  for (let p = 1; p <= pdf.numPages; p++) {
    setProgress(`Menjana imej halaman ${p}/${pdf.numPages}...`);
    const blob = await renderPdfPageToBlob(pdf, p, scale, mime, 0.9);
    zip.file(`halaman_${String(p).padStart(3, '0')}.${ext}`, blob);
  }
  setProgress('Membungkus semua imej ke fail ZIP...');
  return { blob: await zip.generateAsync({ type: 'blob' }), ext: 'zip', note: `${pdf.numPages} gambar dibungkus dalam 1 fail ZIP.` };
}

async function convertImagesToPdf(files) {
  const pdfDoc = await PDFDocument.create();
  const pageW = 595.28;
  const pageH = 841.89;
  const margin = 24;

  for (let i = 0; i < files.length; i++) {
    setProgress(`Memproses gambar ${i + 1}/${files.length}...`);
    const jpgBytes = await imageFileToJpegBytes(files[i]);
    const img = await pdfDoc.embedJpg(jpgBytes);
    const page = pdfDoc.addPage([pageW, pageH]);
    const maxW = pageW - margin * 2;
    const maxH = pageH - margin * 2;
    const ratio = Math.min(maxW / img.width, maxH / img.height);
    const drawW = img.width * ratio;
    const drawH = img.height * ratio;
    page.drawImage(img, { x: (pageW - drawW) / 2, y: (pageH - drawH) / 2, width: drawW, height: drawH });
  }
  return new Blob([await pdfDoc.save()], { type: 'application/pdf' });
}

async function mergePdfs(files) {
  const merged = await PDFDocument.create();
  for (let i = 0; i < files.length; i++) {
    setProgress(`Menggabung fail ${i + 1}/${files.length}...`);
    const src = await PDFDocument.load(await files[i].arrayBuffer());
    const copied = await merged.copyPages(src, src.getPageIndices());
    copied.forEach(p => merged.addPage(p));
  }
  return new Blob([await merged.save()], { type: 'application/pdf' });
}

async function splitPdf(file, rangeStr) {
  const src = await PDFDocument.load(await file.arrayBuffer());
  const total = src.getPageCount();
  const indices = parsePageRanges(rangeStr || `1-${total}`, total);
  if (!indices.length) throw new Error('Julat halaman tidak sah. Contoh: 1-3, 5');
  setProgress(`Mengekstrak ${indices.length} muka surat...`);
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, indices);
  copied.forEach(p => out.addPage(p));
  return new Blob([await out.save()], { type: 'application/pdf' });
}

async function compressPdf(file, level) {
  const cfg = { low: { scale: 1.5, quality: 0.78 }, med: { scale: 1.2, quality: 0.62 }, high: { scale: 0.95, quality: 0.45 } }[level] || { scale: 1.2, quality: 0.62 };
  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const outDoc = await PDFDocument.create();

  for (let p = 1; p <= pdf.numPages; p++) {
    setProgress(`Memampatkan halaman ${p}/${pdf.numPages}...`);
    const page = await pdf.getPage(p);
    const vp = page.getViewport({ scale: cfg.scale });
    const canvas = document.createElement('canvas');
    canvas.width = vp.width;
    canvas.height = vp.height;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;

    const jpgBytes = await dataUrlToBytes(canvas.toDataURL('image/jpeg', cfg.quality));
    const img = await outDoc.embedJpg(jpgBytes);
    const origVp = page.getViewport({ scale: 1 });
    const newPage = outDoc.addPage([origVp.width, origVp.height]);
    newPage.drawImage(img, { x: 0, y: 0, width: origVp.width, height: origVp.height });
  }
  return new Blob([await outDoc.save({ useObjectStreams: true })], { type: 'application/pdf' });
}

async function renderPdfPageToBlob(pdf, pageNum, scale, mime, quality) {
  const page = await pdf.getPage(pageNum);
  const vp = page.getViewport({ scale });
  const canvas = document.createElement('canvas');
  canvas.width = vp.width;
  canvas.height = vp.height;
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport: vp }).promise;
  return await new Promise(res => canvas.toBlob(res, mime, quality));
}

async function imageFileToJpegBytes(file) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((resolve, reject) => {
      const i = new Image();
      i.onload = () => resolve(i);
      i.onerror = reject;
      i.src = url;
    });
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, 0, 0);
    return await dataUrlToBytes(canvas.toDataURL('image/jpeg', 0.9));
  } finally {
    URL.revokeObjectURL(url);
  }
}

function parsePageRanges(str, max) {
  const set = new Set();
  str.split(',').forEach(part => {
    const seg = part.trim();
    if (!seg) return;
    if (seg.includes('-')) {
      const [a, b] = seg.split('-').map(n => parseInt(n.trim(), 10));
      if (!isNaN(a) && !isNaN(b)) {
        for (let i = Math.max(1, a); i <= Math.min(max, b); i++) set.add(i - 1);
      }
    } else {
      const n = parseInt(seg, 10);
      if (!isNaN(n) && n >= 1 && n <= max) set.add(n - 1);
    }
  });
  return [...set].sort((a, b) => a - b);
}

async function saveOutputFile(blob, fileName) {
  lastBlob = blob;
  lastFileName = fileName;
  webFileCache.set(fileName, blob);
  if (lastBlobUrl) URL.revokeObjectURL(lastBlobUrl);
  lastBlobUrl = URL.createObjectURL(blob);

  const nowStr = new Date().toLocaleString('ms-MY', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' });

  if (!Capacitor.isNativePlatform()) {
    saveToHistory({ name: fileName, size: blob.size, date: nowStr, path: null, dir: 'WEB', uri: null });
    return;
  }

  const base64 = await blobToBase64(blob);
  let savedPath = `DocuPro/${fileName}`;
  let savedDir = 'DOCUMENTS';
  try {
    const res = await Filesystem.writeFile({ path: savedPath, data: base64, directory: Directory.Documents, recursive: true });
    lastSavedUri = res.uri;
  } catch {
    savedPath = fileName;
    savedDir = 'CACHE';
    const res = await Filesystem.writeFile({ path: savedPath, data: base64, directory: Directory.Cache });
    lastSavedUri = res.uri;
  }
  saveToHistory({ name: fileName, size: blob.size, date: nowStr, path: savedPath, dir: savedDir, uri: lastSavedUri });
}

async function handleShareOrDownload() {
  if (Capacitor.isNativePlatform() && lastSavedUri) {
    await Share.share({ title: lastFileName, text: `Fail siap daripada DocuPro Offline: ${lastFileName}`, url: lastSavedUri });
  } else if (lastBlobUrl) {
    const a = document.createElement('a');
    a.href = lastBlobUrl;
    a.download = lastFileName;
    a.click();
  }
}

function sanitizeHtml(html) {
  if (!html) return '';
  const doc = new DOMParser().parseFromString(html, 'text/html');
  doc.querySelectorAll('script,iframe,object,embed,link').forEach(el => el.remove());
  doc.querySelectorAll('*').forEach(el => {
    for (const attr of Array.from(el.attributes)) {
      if (attr.name.toLowerCase().startsWith('on') || attr.value.trim().toLowerCase().startsWith('javascript:')) {
        el.removeAttribute(attr.name);
      }
    }
  });
  return doc.body.innerHTML;
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
}

function renderMarkdown(md) {
  let html = escapeHtml(md)
    .replace(/^### (.*)$/gm, '<h3>$1</h3>')
    .replace(/^## (.*)$/gm, '<h2>$1</h2>')
    .replace(/^# (.*)$/gm, '<h1>$1</h1>')
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/\*(.+?)\*/g, '<em>$1</em>')
    .replace(/`([^`]+)`/g, '<code style="background:rgba(148,163,184,0.25);padding:2px 5px;border-radius:4px">$1</code>')
    .replace(/^\s*[-*] (.*)$/gm, '<li>$1</li>')
    .replace(/\n{2,}/g, '</p><p>')
    .replace(/\n/g, '<br>');
  return `<p>${html}</p>`;
}

function parseRtfToText(rtf) {
  return rtf
    .replace(/\{\\[^{}]*\}/g, '')
    .replace(/\\par[d]?/g, '\n')
    .replace(/\\tab/g, '\t')
    .replace(/\\'([0-9a-fA-F]{2})/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)))
    .replace(/\\[a-z]+-?\d* ?/gi, '')
    .replace(/[{}]/g, '')
    .trim();
}

function guessMime(name) {
  const ext = (name.split('.').pop() || '').toLowerCase();
  const map = {
    pdf: 'application/pdf',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    epub: 'application/epub+zip',
    zip: 'application/zip',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    png: 'image/png',
    txt: 'text/plain'
  };
  return map[ext] || 'application/octet-stream';
}

function base64ToBlob(b64, mime) {
  const bin = atob(b64);
  const len = bin.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) bytes[i] = bin.charCodeAt(i);
  return new Blob([bytes], { type: mime });
}

async function dataUrlToBytes(dataUrl) {
  const res = await fetch(dataUrl);
  return new Uint8Array(await res.arrayBuffer());
}

function blobToBase64(blob) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onloadend = () => resolve(r.result.split(',')[1]);
    r.onerror = reject;
    r.readAsDataURL(blob);
  });
}

function formatBytes(b) {
  if (b < 1024) return `${b} B`;
  if (b < 1048576) return `${(b / 1024).toFixed(1)} KB`;
  return `${(b / 1048576).toFixed(2)} MB`;
}

// === SOKONGAN BUKA FAIL DI MS WORD / PILIH READER (WINDOWS) ===
(function _initDocuProDesktopReader() {
  if (!window.DocuProDesktop?.openExternalFile) return;

  const rdrWordBtn = document.getElementById('reader-open-word-btn');
  const rdrPickBtn = document.getElementById('reader-open-with-btn');
  const resWordBtn = document.getElementById('result-open-word-btn');
  const resPickBtn = document.getElementById('result-open-with-btn');

  function labelForFile(name) {
    const low = (name || '').toLowerCase();
    if (low.endsWith('.docx') || low.endsWith('.doc')) return '📝 Buka di MS Word';
    if (low.endsWith('.xlsx') || low.endsWith('.xls')) return '📊 Buka di MS Excel';
    if (low.endsWith('.pdf')) return '📄 Buka di PDF App';
    return '📝 Buka di App';
  }

  async function openBlobExternal(blob, filename, mode) {
    if (!blob) {
      alert('Tiada fail aktif ditemui. Sila buka atau tukar fail dahulu.');
      return;
    }
    const buf = new Uint8Array(await blob.arrayBuffer());
    const res = await window.DocuProDesktop.openExternalFile({
      filename: filename || 'Dokumen-DocuPro.docx',
      buffer: buf,
      mode
    });
    if (!res?.ok) alert('Gagal membuka fail: ' + (res?.error || 'Ralat tidak diketahui'));
  }

  function syncReaderButtons() {
    const active = Boolean(readerState?.currentBlob) || (readerShareBtn && !readerShareBtn.classList.contains('hidden'));
    if (rdrWordBtn) {
      rdrWordBtn.classList.toggle('hidden', !active);
      if (active) rdrWordBtn.textContent = labelForFile(readerState?.currentName);
    }
    if (rdrPickBtn) rdrPickBtn.classList.toggle('hidden', !active);
  }

  if (rdrWordBtn) {
    rdrWordBtn.addEventListener('click', () => openBlobExternal(readerState?.currentBlob, readerState?.currentName, 'default'));
  }
  if (rdrPickBtn) {
    rdrPickBtn.addEventListener('click', () => openBlobExternal(readerState?.currentBlob, readerState?.currentName, 'openwith'));
  }

  if (resWordBtn) {
    resWordBtn.classList.remove('hidden');
    resWordBtn.addEventListener('click', async () => {
      if (!lastBlobUrl) return alert('Tiada fail hasil dikesan.');
      const blob = await (await fetch(lastBlobUrl)).blob();
      await openBlobExternal(blob, lastFileName, 'default');
    });
  }
  if (resPickBtn) {
    resPickBtn.classList.remove('hidden');
    resPickBtn.addEventListener('click', async () => {
      if (!lastBlobUrl) return alert('Tiada fail hasil dikesan.');
      const blob = await (await fetch(lastBlobUrl)).blob();
      await openBlobExternal(blob, lastFileName, 'openwith');
    });
  }

  if (readerShareBtn) {
    new MutationObserver(syncReaderButtons).observe(readerShareBtn, { attributes: true, attributeFilter: ['class'] });
  }
  setInterval(syncReaderButtons, 800);
  syncReaderButtons();
})();
