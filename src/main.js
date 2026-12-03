import './style.css';
import { PDFDocument } from 'pdf-lib';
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

// ===== VERSI & REPO =====
const APP_VERSION = '1.2.1';
const GITHUB_REPO = 'tuahwa1990-cpu/DocuPro-Offline';
const HISTORY_KEY = 'docupro_converted_files_v1';

const TOOLS = {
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

// State Reader Universal
const readerState = {
  type: null, // 'pdf' | 'html' | 'xlsx' | 'pptx' | 'epub' | 'zip' | 'text' | 'image'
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
const fileInput = document.getElementById('file-input');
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

// Fail Saya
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
// 0. PENGENDALI "OPEN WITH" ANDROID (NATIVE INTENT)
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

window.onDocuProIncomingFile = () => {
  setTimeout(checkIncomingNativeFile, 120);
};
document.addEventListener('visibilitychange', () => {
  if (!document.hidden) checkIncomingNativeFile();
});
setTimeout(checkIncomingNativeFile, 350);

// ==================================================
// 1. KEMASKINI DALAM APLIKASI (IN-APP UPDATE)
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
      updateStatus.innerHTML = `🚀 <strong>Versi baharu tersedia: ${remoteTag}</strong><br>Ketik butang di bawah untuk muat turun APK terbaru.`;
      downloadApkBtn.textContent = '⬇ Muat Turun APK Terbaru';
      downloadApkBtn.classList.remove('hidden');
      if (rel.body) {
        updateNotes.textContent = rel.body;
        updateNotes.classList.remove('hidden');
      }
    } else {
      updateStatus.innerHTML = `✅ <strong>Aplikasi anda sudah versi terkini (${remoteTag || 'v' + APP_VERSION}).</strong>`;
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
      const mdText = await blobOrFile.text();
      readerStage.innerHTML = `<div class="doc-content" style="font-size:15px">${renderMarkdown(mdText)}</div>`;
    } else if (ext === 'html' || ext === 'htm') {
      readerState.type = 'html';
      readerBadge.textContent = 'HTML';
      const rawHtml = await blobOrFile.text();
      readerStage.innerHTML = `<div class="doc-content" style="font-size:15px">${sanitizeHtml(rawHtml)}</div>`;
    } else if (ext === 'rtf') {
      readerState.type = 'text';
      readerBadge.textContent = 'RTF';
      const rtfTxt = parseRtfToText(await blobOrFile.text());
      renderPlainText(rtfTxt);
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
    readerStage.innerHTML = `<p style="color:#ef4444;font-weight:700">Tidak dapat membuka fail ini: ${err?.message || err}</p>`;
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
    .sort((a, b) => {
      const na = parseInt(a.match(/slide(\d+)/i)[1], 10);
      const nb = parseInt(b.match(/slide(\d+)/i)[1], 10);
      return na - nb;
    });

  if (!slideFiles.length) throw new Error('Tiada slaid ditemui dalam fail PPTX ini.');

  const parser = new DOMParser();
  const slides = [];

  for (const path of slideFiles) {
    const xmlStr = await zip.file(path).async('text');
    const doc = parser.parseFromString(xmlStr, 'application/xml');
    const paragraphs = [];
    const pNodes = doc.getElementsByTagNameNS('*', 'p');
    for (const p of pNodes) {
      const tNodes = p.getElementsByTagNameNS('*', 't');
      const line = Array.from(tNodes).map(t => t.textContent).join('').trim();
      if (line) paragraphs.push(line);
    }

    // Semak imej dalam rels slaid
    const imgs = [];
    const relsPath = path.replace('ppt/slides/', 'ppt/slides/_rels/') + '.rels';
    if (zip.file(relsPath)) {
      const relXml = parser.parseFromString(await zip.file(relsPath).async('text'), 'application/xml');
      const rels = relXml.getElementsByTagName('Relationship');
      for (const r of rels) {
        const target = r.getAttribute('Target') || '';
        if (/\.(png|jpe?g|gif|webp)$/i.test(target)) {
          const mediaPath = 'ppt/' + target.replace(/^\.\.\//, '');
          if (zip.file(mediaPath)) {
            const imgBlob = await zip.file(mediaPath).async('blob');
            const url = URL.createObjectURL(imgBlob);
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
  const imgHtml = s.imgs.length
    ? `<div class="slide-imgs">${s.imgs.map(u => `<img src="${u}" />`).join('')}</div>`
    : '';
  readerStage.innerHTML = `
    <div class="slide-card doc-content" style="font-size:${Math.round(15 * readerState.zoom)}px">
      <div class="slide-num">Slaid ${readerState.page} daripada ${readerState.total}</div>
      ${textHtml}${imgHtml}
    </div>`;
}

async function loadEpub(arrayBuffer) {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const parser = new DOMParser();

  const containerXml = await zip.file('META-INF/container.xml')?.async('text');
  if (!containerXml) throw new Error('Format EPUB tidak sah.');
  const containerDoc = parser.parseFromString(containerXml, 'application/xml');
  const opfPath = containerDoc.querySelector('rootfile')?.getAttribute('full-path');
  if (!opfPath || !zip.file(opfPath)) throw new Error('Fail kandungan EPUB tidak ditemui.');

  const baseDir = opfPath.includes('/') ? opfPath.slice(0, opfPath.lastIndexOf('/') + 1) : '';
  const opfDoc = parser.parseFromString(await zip.file(opfPath).async('text'), 'application/xml');

  const manifest = new Map();
  opfDoc.querySelectorAll('manifest > item').forEach(it => {
    manifest.set(it.getAttribute('id'), it.getAttribute('href'));
  });

  const chapters = [];
  for (const ref of opfDoc.querySelectorAll('spine > itemref')) {
    const href = manifest.get(ref.getAttribute('idref'));
    if (!href) continue;
    const full = baseDir + href;
    if (zip.file(full)) {
      const html = await zip.file(full).async('text');
      const bodyMatch = html.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
      chapters.push(bodyMatch ? bodyMatch[1] : html);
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
      const blob = await entry.async('blob');
      await openFileInReader(blob, shortName, { fromZip: true });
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

  if (readerState.type === 'pdf') {
    renderCurrentPdfPage();
  } else if (['html', 'pptx', 'epub'].includes(readerState.type)) {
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
// 3. TAB "FAIL SAYA" (SEJARAH & BUKA TERUS)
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
        <p class="muted">Dokumen yang ditukar (contoh: Word → PDF) akan muncul di sini dan terus dibuka dengan Reader aplikasi ini.</p>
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
// 4. PENUKAR DOKUMEN (CONVERTER)
// ==================================================
fileInput.addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  if (!files.length) return;
  selectedFiles = TOOLS[currentTool].multiple ? [...selectedFiles, ...files] : [files[0]];
  fileInput.value = '';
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

  resultBox.classList.add('hidden');
  progressBox.classList.add('hidden');
  renderOptions(toolKey);
  renderFileList();
  showView('workspace');
}

function renderOptions(toolKey) {
  optionsEl.innerHTML = '';
  if (toolKey === 'pdf2img') {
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

  if (currentTool === 'split' && selectedFiles.length === 1) {
    try {
      const pdf = await PDFDocument.load(await selectedFiles[0].arrayBuffer());
      const info = document.getElementById('split-page-info');
      if (info) info.textContent = `Jumlah muka surat PDF ini: ${pdf.getPageCount()}`;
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
  convertBtn.disabled = true;
  resultBox.classList.add('hidden');
  setProgress('Memulakan pemprosesan...');

  try {
    let outBlob, outName, extraNote = '';
    const baseName = selectedFiles[0].name.replace(/\.[^.]+$/, '');

    if (currentTool === 'pdf2word') {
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

    // Buka terus dalam Reader sendiri jika diaktifkan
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

// ===== HELPER SANITIZE, MARKDOWN, RTF & BASE64 =====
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
