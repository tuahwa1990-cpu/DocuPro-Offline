import './style.css';
import { PDFDocument, StandardFonts, rgb, degrees } from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.js?url';
import mammothPkg from 'mammoth/mammoth.browser.min.js';
import html2canvas from 'html2canvas';
import { Document, Packer, Paragraph, TextRun, PageBreak } from 'docx';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { Capacitor } from '@capacitor/core';
import { Filesystem, Directory } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import { Browser } from '@capacitor/browser';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;
const mammoth = mammothPkg?.convertToHtml ? mammothPkg : window.mammoth;

const APP_VERSION = '1.3.0';
const GITHUB_REPO = 'tuahwa1990-cpu/DocuPro-Offline';
const HISTORY_KEY = 'docupro_converted_files_v1';

const TOOLS = {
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
  pdf2word: {
    title: 'PDF → Word (.docx)',
    desc: 'Ekstrak teks daripada PDF kepada dokumen Word yang boleh disunting.',
    accept: '.pdf,application/pdf',
    multiple: false,
    hint: 'Pilih 1 fail PDF'
  },
  word2pdf: {
    title: 'Word (.docx) → PDF',
    desc: 'Tukar dokumen Word kepada format PDF saiz A4.',
    accept: '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    multiple: false,
    hint: 'Pilih 1 fail .docx'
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

// State Pad Tandatangan
let sigCanvas = null;
let sigCtx = null;
let sigHasStroke = false;
let sigInkColor = '#0f172a';

// State Reader Universal
const readerState = {
  type: null,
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
const zipBackBtn = document.getElementById('zip-back-btn');
const pagerNav = document.getElementById('pager-nav');
const pagerPrefix = document.getElementById('pager-prefix');
const pagerInput = document.getElementById('pager-input');
const pagerTotal = document.getElementById('pager-total');
const sheetTabs = document.getElementById('sheet-tabs');

const savedFilesList = document.getElementById('saved-files-list');

// Elemen Update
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

downloadApkBtn.addEventListener('click', async () => {
  if (!latestApkUrl) return;
  if (window.DocuProNative?.installUpdate) {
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
    const apkAsset = (rel.assets || []).find(a => a.name.toLowerCase().endsWith('.apk'));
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
        downloadApkBtn.textContent = '⬇ Muat Turun Semula APK';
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
// 2. PEMBACA DOKUMEN UNIVERSAL (MULTI-FORMAT)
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
      readerState.type = 'html';
      readerBadge.textContent = 'WORD';
      const ab = await blobOrFile.arrayBuffer();
      const res = await mammoth.convertToHtml({ arrayBuffer: ab });
      readerStage.innerHTML = `<div class="doc-content" style="font-size:15px">${sanitizeHtml(res.value) || '<p>(Dokumen kosong)</p>'}</div>`;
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
    const colorClass = ext === 'PDF' ? 'c-red' : ext === 'DOCX' ? 'c-blue' : ext === 'ZIP' ? 'c-amber' : 'c-purple';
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
// 4. ALAT PENUKAR, SCANNER, TANDATANGAN & CAP AIR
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

  if (toolKey === 'scanpdf') {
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

    if (currentTool === 'scanpdf') {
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
    } else if (currentTool === 'pdf2word') {
      outBlob = await convertPdfToWord(selectedFiles[0]);
      outName = `${baseName}.docx`;
    } else if (currentTool === 'word2pdf') {
      outBlob = await convertWordToPdf(selectedFiles[0]);
      outName = `${baseName}.pdf`;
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

    page.drawImage(img, {
      x: (pageW - drawW) / 2,
      y: (pageH - drawH) / 2,
      width: drawW,
      height: drawH
    });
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

  const colorMap = {
    red: rgb(0.82, 0.12, 0.16),
    gray: rgb(0.35, 0.38, 0.44),
    blue: rgb(0.11, 0.34, 0.78)
  };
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
      page.drawText(numLabel, {
        x: (width - nw) / 2,
        y: 16,
        size: 10,
        font,
        color: rgb(0.35, 0.35, 0.35),
        opacity: 0.85
      });
    }
  });

  return new Blob([await pdfDoc.save()], { type: 'application/pdf' });
}

async function convertPdfToWord(file) {
  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const children = [];

  for (let p = 1; p <= pdf.numPages; p++) {
    setProgress(`Mengekstrak halaman ${p} daripada ${pdf.numPages}...`);
    const page = await pdf.getPage(p);
    const content = await page.getTextContent();
    const lines = new Map();

    for (const item of content.items) {
      if (!item.str) continue;
      const y = Math.round(item.transform[5] / 4) * 4;
      if (!lines.has(y)) lines.set(y, []);
      lines.get(y).push({ x: item.transform[4], text: item.str });
    }

    const sortedY = [...lines.keys()].sort((a, b) => b - a);
    for (const y of sortedY) {
      const text = lines.get(y)
        .sort((a, b) => a.x - b.x)
        .map(i => i.text)
        .join(' ')
        .replace(/\s+/g, ' ')
        .trim();
      if (text) {
        children.push(new Paragraph({
          spacing: { after: 120 },
          children: [new TextRun({ text, size: 22 })]
        }));
      }
    }
    if (p < pdf.numPages) children.push(new Paragraph({ children: [new PageBreak()] }));
  }

  if (!children.length) {
    children.push(new Paragraph({ children: [new TextRun('Tiada teks boleh diekstrak (PDF mungkin berbentuk gambar imbasan).')] }));
  }

  const doc = new Document({ sections: [{ children }] });
  return await Packer.toBlob(doc);
}

async function convertWordToPdf(file) {
  setProgress('Membaca dokumen Word...');
  const arrayBuffer = await file.arrayBuffer();
  const result = await mammoth.convertToHtml({ arrayBuffer });

  setProgress('Menyusun halaman PDF...');
  const container = document.createElement('div');
  container.style.cssText = 'position:fixed;left:-10000px;top:0;width:794px;padding:48px;background:#fff;color:#111;font-family:Arial,sans-serif;font-size:14px;line-height:1.6;box-sizing:border-box;';
  container.innerHTML = `<style>
    table{border-collapse:collapse;width:100%;margin:12px 0;}
    td,th{border:1px solid #94a3b8;padding:6px 8px;text-align:left;}
    h1,h2,h3{margin:14px 0 6px;color:#000;}
    p{margin:0 0 8px;}
    img{max-width:100%;height:auto;}
  </style>${sanitizeHtml(result.value)}`;
  document.body.appendChild(container);

  const canvas = await html2canvas(container, { scale: 1.8, backgroundColor: '#ffffff', useCORS: true });
  document.body.removeChild(container);

  const pdfDoc = await PDFDocument.create();
  const pageW = 595.28;
  const pageH = 841.89;
  const sliceH = Math.floor(canvas.width * (pageH / pageW));
  const totalPages = Math.max(1, Math.ceil(canvas.height / sliceH));

  for (let i = 0; i < totalPages; i++) {
    setProgress(`Menjana halaman PDF ${i + 1}/${totalPages}...`);
    const curH = Math.min(sliceH, canvas.height - i * sliceH);
    const sliceCanvas = document.createElement('canvas');
    sliceCanvas.width = canvas.width;
    sliceCanvas.height = sliceH;
    const ctx = sliceCanvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
    ctx.drawImage(canvas, 0, i * sliceH, canvas.width, curH, 0, 0, canvas.width, curH);

    const jpgBytes = await dataUrlToBytes(sliceCanvas.toDataURL('image/jpeg', 0.92));
    const img = await pdfDoc.embedJpg(jpgBytes);
    const page = pdfDoc.addPage([pageW, pageH]);
    page.drawImage(img, { x: 0, y: 0, width: pageW, height: pageH });
  }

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
  const zipBlob = await zip.generateAsync({ type: 'blob' });
  return { blob: zipBlob, ext: 'zip', note: `${pdf.numPages} gambar dibungkus dalam 1 fail ZIP.` };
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

    page.drawImage(img, {
      x: (pageW - drawW) / 2,
      y: (pageH - drawH) / 2,
      width: drawW,
      height: drawH
    });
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
  const cfg = {
    low: { scale: 1.5, quality: 0.78 },
    med: { scale: 1.2, quality: 0.62 },
    high: { scale: 0.95, quality: 0.45 }
  }[level] || { scale: 1.2, quality: 0.62 };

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
    const res = await Filesystem.writeFile({
      path: savedPath,
      data: base64,
      directory: Directory.Documents,
      recursive: true
    });
    lastSavedUri = res.uri;
  } catch {
    savedPath = fileName;
    savedDir = 'CACHE';
    const res = await Filesystem.writeFile({
      path: savedPath,
      data: base64,
      directory: Directory.Cache
    });
    lastSavedUri = res.uri;
  }

  saveToHistory({ name: fileName, size: blob.size, date: nowStr, path: savedPath, dir: savedDir, uri: lastSavedUri });
}

async function handleShareOrDownload() {
  if (Capacitor.isNativePlatform() && lastSavedUri) {
    await Share.share({
      title: lastFileName,
      text: `Fail siap daripada DocuPro Offline: ${lastFileName}`,
      url: lastSavedUri
    });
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
