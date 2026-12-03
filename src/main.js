import './style.css';
import { PDFDocument } from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.js?url';
import mammothPkg from 'mammoth/mammoth.browser.min.js';
import html2canvas from 'html2canvas';
import { Document, Packer, Paragraph, TextRun, PageBreak } from 'docx';
import JSZip from 'jszip';
import { Capacitor } from '@capacitor/core';
import { Filesystem, Directory } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;
const mammoth = mammothPkg?.convertToHtml ? mammothPkg : window.mammoth;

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
let lastBlobUrl = null;
let lastFileName = null;

const homeView = document.getElementById('home-view');
const workspace = document.getElementById('workspace');
const toolTitle = document.getElementById('tool-title');
const toolDesc = document.getElementById('tool-desc');
const fileInput = document.getElementById('file-input');
const fileHint = document.getElementById('file-hint');
const fileListEl = document.getElementById('file-list');
const optionsEl = document.getElementById('tool-options');
const convertBtn = document.getElementById('convert-btn');
const progressBox = document.getElementById('progress-box');
const progressText = document.getElementById('progress-text');
const resultBox = document.getElementById('result-box');
const resultTitle = document.getElementById('result-title');
const resultMeta = document.getElementById('result-meta');
const shareBtn = document.getElementById('share-btn');

document.querySelectorAll('.tool-card').forEach(btn => {
  btn.addEventListener('click', () => openTool(btn.dataset.tool));
});

document.getElementById('back-btn').addEventListener('click', () => {
  workspace.classList.add('hidden');
  homeView.classList.remove('hidden');
});

fileInput.addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  if (!files.length) return;
  if (TOOLS[currentTool].multiple) {
    selectedFiles = [...selectedFiles, ...files];
  } else {
    selectedFiles = [files[0]];
  }
  fileInput.value = '';
  await renderFileList();
});

convertBtn.addEventListener('click', runConversion);
shareBtn.addEventListener('click', handleShareOrDownload);

function openTool(toolKey) {
  currentTool = toolKey;
  selectedFiles = [];
  lastSavedUri = null;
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

  homeView.classList.add('hidden');
  workspace.classList.remove('hidden');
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
      <span class="file-name">${idx + 1}. ${f.name} (${formatBytes(f.size)})</span>
      <button class="rm-btn" data-idx="${idx}">Buang</button>`;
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
    resultMeta.textContent = extraNote || `Saiz fail: ${formatBytes(outBlob.size)} • Disimpan dalam Documents/DocuPro`;
    resultBox.classList.remove('hidden');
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

    if (p < pdf.numPages) {
      children.push(new Paragraph({ children: [new PageBreak()] }));
    }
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
  </style>${result.value}`;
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
  lastFileName = fileName;
  if (lastBlobUrl) URL.revokeObjectURL(lastBlobUrl);
  lastBlobUrl = URL.createObjectURL(blob);

  if (!Capacitor.isNativePlatform()) return;

  const base64 = await blobToBase64(blob);
  try {
    const res = await Filesystem.writeFile({
      path: `DocuPro/${fileName}`,
      data: base64,
      directory: Directory.Documents,
      recursive: true
    });
    lastSavedUri = res.uri;
  } catch {
    const res = await Filesystem.writeFile({
      path: fileName,
      data: base64,
      directory: Directory.Cache
    });
    lastSavedUri = res.uri;
  }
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
