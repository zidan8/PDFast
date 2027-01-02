import { openSplitStudio, initSplitStudioEvents } from './splitStudio.js';
import { TRANSLATIONS } from './i18n.js';
import * as pdfjsLib from 'pdfjs-dist';
import * as docx from 'docx';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas';
import { PDFDocument, PageSizes, StandardFonts, rgb, degrees } from 'pdf-lib';
import JSZip from 'jszip';

pdfjsLib.GlobalWorkerOptions.workerSrc = chrome.runtime.getURL('assets/pdf.worker.min.mjs');

let currentMode = '';
let selectedFile = null;
let mergeFiles = [];

const toolsView = document.getElementById('toolsView');
const workspaceView = document.getElementById('workspaceView');
const toolTitle = document.getElementById('toolTitle');
const toolDesc = document.getElementById('toolDesc');
const fileInput = document.getElementById('fileInput');
const dropZone = document.getElementById('dropZone');
const fileNameDisplay = document.getElementById('fileNameDisplay');
const convertBtn = document.getElementById('convertBtn');
const statusMsg = document.getElementById('statusMsg');

const mergeOptions = document.getElementById('mergeOptions');
const mergeFileList = document.getElementById('mergeFileList');
const splitOptions = document.getElementById('splitOptions');
const splitModeSelect = document.getElementById('splitModeSelect');
const splitRangeGroup = document.getElementById('splitRangeGroup');
const pageRangeInput = document.getElementById('pageRangeInput');
const resizeOptions = document.getElementById('resizeOptions');

document.querySelectorAll('.card').forEach(card => {
  card.addEventListener('click', () => {
    currentMode = card.dataset.mode;
    fileInput.accept = card.dataset.accept;
    fileInput.multiple = card.dataset.multiple === 'true';
    toolTitle.textContent = card.querySelector('h3').textContent;
    toolDesc.textContent = card.querySelector('p').textContent;

    resetWorkspace();
    toolsView.classList.add('hidden');
    const lsEl = document.getElementById('langSwitcher');
    if (lsEl) lsEl.style.display = 'none';
    workspaceView.classList.remove('hidden');
  });
});

document.getElementById('backBtn').addEventListener('click', () => {
  workspaceView.classList.add('hidden');
  toolsView.classList.remove('hidden');
  const lsEl = document.getElementById('langSwitcher');
  if (lsEl) lsEl.style.display = 'inline-block';
});

document.getElementById('selectFileBtn').addEventListener('click', () => fileInput.click());
document.getElementById('addMoreMergeBtn').addEventListener('click', () => fileInput.click());

splitModeSelect.addEventListener('change', () => {
  if (splitModeSelect.value === 'range') {
    splitRangeGroup.classList.remove('hidden');
  } else {
    splitRangeGroup.classList.add('hidden');
  }
});

fileInput.addEventListener('change', (e) => {
  if (e.target.files && e.target.files.length > 0) {
    handleIncomingFiles(Array.from(e.target.files));
  }
});

dropZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropZone.classList.add('dragover');
});

dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));

dropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  dropZone.classList.remove('dragover');
  if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
    handleIncomingFiles(Array.from(e.dataTransfer.files));
  }
});

async function handleIncomingFiles(files) {
  statusMsg.textContent = '';

  if (currentMode === 'merge-pdf') {
    const pdfs = files.filter(f => f.name.toLowerCase().endsWith('.pdf'));
    mergeFiles.push(...pdfs);
    renderMergeList();
    if (mergeFiles.length > 0) {
      mergeOptions.classList.remove('hidden');
      convertBtn.classList.remove('hidden');
      fileNameDisplay.textContent = mergeFiles.length + ' file PDF siap digabung.';
    }
    return;
  }

  selectedFile = files.at(0);
  if (!selectedFile) return;

  if (currentMode === 'edit-pdf') {
    await openPdfStudioEditor(selectedFile);
    return;
  }

  const sizeKb = (selectedFile.size / 1024).toFixed(1);
  fileNameDisplay.textContent = 'File terpilih: ' + selectedFile.name + ' (' + sizeKb + ' KB)';
  convertBtn.classList.remove('hidden');

  if (currentMode === 'split-pdf') {
    await openSplitStudio(selectedFile);
    return;
  } else if (currentMode === 'resize-pdf') {
    resizeOptions.classList.remove('hidden');
  }
}

const mergeThumbCache = new WeakMap();
let draggedMergeIndex = null;

async function getMergeFilePreview(file) {
  if (mergeThumbCache.has(file)) {
    return mergeThumbCache.get(file);
  }
  try {
    const buf = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
    const page = await pdf.getPage(1);
    const vp = page.getViewport({ scale: 0.25 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(vp.width);
    canvas.height = Math.floor(vp.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;

    const info = { dataUrl: canvas.toDataURL('image/jpeg', 0.8), pages: pdf.numPages };
    mergeThumbCache.set(file, info);
    return info;
  } catch (_) {
    return { dataUrl: null, pages: '?' };
  }
}

mergeFileList.addEventListener('dragover', (e) => {
  e.preventDefault();
});
mergeFileList.addEventListener('drop', (e) => {
  e.preventDefault();
  if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
    handleIncomingFiles(Array.from(e.dataTransfer.files));
  }
});

function renderMergeList() {
  mergeFileList.innerHTML = '';
  mergeFiles.forEach((f, idx) => {
    const li = document.createElement('li');
    li.draggable = true;

    li.addEventListener('dragstart', (e) => {
      draggedMergeIndex = idx;
      li.classList.add('dragging');
      if (e.dataTransfer) {
        e.dataTransfer.effectAllowed = 'move';
        e.dataTransfer.setData('text/plain', String(idx));
      }
    });

    li.addEventListener('dragend', () => {
      draggedMergeIndex = null;
      li.classList.remove('dragging');
      mergeFileList.querySelectorAll('li').forEach(el => el.classList.remove('drag-over-item'));
    });

    li.addEventListener('dragover', (e) => {
      e.preventDefault();
      if (draggedMergeIndex !== null && draggedMergeIndex !== idx) {
        li.classList.add('drag-over-item');
      }
    });

    li.addEventListener('dragleave', () => {
      li.classList.remove('drag-over-item');
    });

    li.addEventListener('drop', (e) => {
      e.preventDefault();
      e.stopPropagation();
      li.classList.remove('drag-over-item');

      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        handleIncomingFiles(Array.from(e.dataTransfer.files));
        return;
      }

      if (draggedMergeIndex !== null && draggedMergeIndex !== idx) {
        const movedItem = mergeFiles.splice(draggedMergeIndex, 1).at(0);
        mergeFiles.splice(idx, 0, movedItem);
        draggedMergeIndex = null;
        renderMergeList();
      }
    });

    const leftWrap = document.createElement('div');
    leftWrap.className = 'merge-item-left';

    const grip = document.createElement('span');
    grip.className = 'drag-grip';
    grip.textContent = '⋮⋮';
    grip.title = 'Seret untuk mengubah urutan';

    const thumbBox = document.createElement('div');
    thumbBox.className = 'merge-thumb-wrap';
    thumbBox.innerHTML = '<span class="merge-thumb-loading">PDF</span>';

    const metaBox = document.createElement('div');
    metaBox.className = 'merge-file-meta';

    const titleEl = document.createElement('span');
    titleEl.className = 'merge-file-title';
    titleEl.textContent = (idx + 1) + '. ' + f.name;

    const subEl = document.createElement('span');
    subEl.className = 'merge-file-sub';
    subEl.textContent = (f.size / 1024).toFixed(1) + ' KB • Memuat pratinjau...';

    metaBox.appendChild(titleEl);
    metaBox.appendChild(subEl);

    leftWrap.appendChild(grip);
    leftWrap.appendChild(thumbBox);
    leftWrap.appendChild(metaBox);

    getMergeFilePreview(f).then(info => {
      if (info.dataUrl) {
        thumbBox.innerHTML = '';
        const img = document.createElement('img');
        img.src = info.dataUrl;
        img.alt = 'Halaman 1 ' + f.name;
        thumbBox.appendChild(img);
      }
      subEl.textContent = (f.size / 1024).toFixed(1) + ' KB • ' + info.pages + ' halaman';
    });

    const actions = document.createElement('div');
    actions.className = 'file-actions';

    const upBtn = document.createElement('button');
    upBtn.textContent = '↑';
    upBtn.disabled = idx === 0;
    upBtn.addEventListener('click', () => {
      const temp = mergeFiles.at(idx - 1);
      mergeFiles[idx - 1] = mergeFiles.at(idx);
      mergeFiles[idx] = temp;
      renderMergeList();
    });

    const downBtn = document.createElement('button');
    downBtn.textContent = '↓';
    downBtn.disabled = idx === mergeFiles.length - 1;
    downBtn.addEventListener('click', () => {
      const temp = mergeFiles.at(idx + 1);
      mergeFiles[idx + 1] = mergeFiles.at(idx);
      mergeFiles[idx] = temp;
      renderMergeList();
    });

    const delBtn = document.createElement('button');
    delBtn.textContent = '✕';
    delBtn.className = 'del';
    delBtn.addEventListener('click', () => {
      mergeFiles.splice(idx, 1);
      renderMergeList();
      fileNameDisplay.textContent = mergeFiles.length + ' file PDF siap digabung.';
      if (mergeFiles.length === 0) {
        mergeOptions.classList.add('hidden');
        convertBtn.classList.add('hidden');
      }
    });

    actions.appendChild(upBtn);
    actions.appendChild(downBtn);
    actions.appendChild(delBtn);

    li.appendChild(leftWrap);
    li.appendChild(actions);
    mergeFileList.appendChild(li);
  });
}

function resetWorkspace() {
  selectedFile = null;
  mergeFiles = [];
  fileInput.value = '';
  fileNameDisplay.textContent = '';
  convertBtn.classList.add('hidden');
  mergeOptions.classList.add('hidden');
  splitOptions.classList.add('hidden');
  resizeOptions.classList.add('hidden');
  statusMsg.textContent = '';
}

convertBtn.addEventListener('click', async () => {
  convertBtn.disabled = true;
  statusMsg.textContent = 'Sedang memproses dokumen di perangkat Anda...';

  try {
    if (currentMode === 'merge-pdf') await mergePdfs(mergeFiles);
    else if (currentMode === 'split-pdf') await splitPdf(selectedFile);
    else if (currentMode === 'resize-pdf') await resizeAndCompressPdf(selectedFile);
    else if (currentMode === 'pdf-to-word') await convertPdfToWord(selectedFile);
    else if (currentMode === 'pdf-to-excel') await convertPdfToExcel(selectedFile);
    else if (currentMode === 'word-to-pdf') await convertWordToPdf(selectedFile);
    else if (currentMode === 'excel-to-pdf') await convertExcelToPdf(selectedFile);

    if (!statusMsg.textContent.startsWith('Selesai')) {
      statusMsg.textContent = '';
    }
  } catch (err) {
    console.error('Error proses:', err);
    statusMsg.textContent = 'Gagal memproses: ' + err.message;
  } finally {
    convertBtn.disabled = false;
  }
});

async function mergePdfs(files) {
  if (files.length < 2) throw new Error('Pilih minimal 2 file PDF untuk digabungkan.');
  const mergedDoc = await PDFDocument.create();
  for (const f of files) {
    const buf = await f.arrayBuffer();
    const srcDoc = await PDFDocument.load(buf);
    const copiedPages = await mergedDoc.copyPages(srcDoc, srcDoc.getPageIndices());
    copiedPages.forEach(page => mergedDoc.addPage(page));
  }
  const outBytes = await mergedDoc.save();
  triggerDownload(new Blob([outBytes], { type: 'application/pdf' }), 'PDFast_Gabungan.pdf');
}

async function splitPdf(file) {
  if (!file) return;
  const buf = await file.arrayBuffer();
  const srcDoc = await PDFDocument.load(buf);
  const totalPages = srcDoc.getPageCount();
  const mode = splitModeSelect.value;

  if (mode === 'all') {
    const zip = new JSZip();
    const baseName = file.name.replace(/\.pdf$/i, '');
    for (let i = 0; i < totalPages; i++) {
      const singleDoc = await PDFDocument.create();
      const copied = await singleDoc.copyPages(srcDoc, [i]);
      singleDoc.addPage(copied.at(0));
      const pdfBytes = await singleDoc.save();
      zip.file(baseName + '_halaman_' + (i + 1) + '.pdf', pdfBytes);
    }
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    triggerDownload(zipBlob, baseName + '_terpisah.zip');
  } else {
    const rawRange = pageRangeInput.value.trim();
    if (!rawRange) throw new Error('Masukkan nomor halaman yang ingin diekstrak.');
    const pageIndices = new Set();
    rawRange.split(',').forEach(part => {
      const clean = part.trim();
      if (clean.includes('-')) {
        const bounds = clean.split('-');
        const start = Math.max(1, parseInt(bounds.at(0), 10));
        const end = Math.min(totalPages, parseInt(bounds.at(1), 10));
        for (let p = start; p <= end; p++) pageIndices.add(p - 1);
      } else {
        const num = parseInt(clean, 10);
        if (num >= 1 && num <= totalPages) pageIndices.add(num - 1);
      }
    });
    if (pageIndices.size === 0) throw new Error('Rentang halaman tidak valid.');
    const outDoc = await PDFDocument.create();
    const sortedIndices = Array.from(pageIndices).sort((a, b) => a - b);
    const copied = await outDoc.copyPages(srcDoc, sortedIndices);
    copied.forEach(p => outDoc.addPage(p));
    const outBytes = await outDoc.save();
    triggerDownload(new Blob([outBytes], { type: 'application/pdf' }), file.name.replace(/\.pdf$/i, '_ekstrak.pdf'));
  }
}

let compressedPreviewState = null;

async function renderPdfFirstPageDataUrl(arrayBuffer, scale = 0.85, quality = 0.85) {
  const pdfDoc = await pdfjsLib.getDocument({ data: arrayBuffer.slice(0) }).promise;
  const page = await pdfDoc.getPage(1);
  const vp = page.getViewport({ scale });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.floor(vp.width));
  canvas.height = Math.max(1, Math.floor(vp.height));
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport: vp }).promise;
  return canvas.toDataURL('image/jpeg', quality);
}

function formatKb(bytes) {
  return (bytes / 1024).toFixed(1) + ' KB';
}


async function resizeAndCompressPdf(file) {
  if (!file) return;
  const levelEl = document.getElementById('compressLevelSelect');
  const compressLevel = ['low', 'medium', 'extreme'].includes(levelEl?.value)
    ? levelEl.value
    : 'medium';

  const presets = {
    low:     { scale: 1.85, quality: 0.85, label: 'Ringan' },
    medium:  { scale: 1.35, quality: 0.68, label: 'Sedang' },
    extreme: { scale: 0.85, quality: 0.42, label: 'Ekstrem' }
  };
  const cfg = presets[compressLevel];

  const buf = await file.arrayBuffer();
  const pdfJsDoc = await pdfjsLib.getDocument({ data: buf.slice(0) }).promise;
  const outDoc = await PDFDocument.create();

  for (let i = 1; i <= pdfJsDoc.numPages; i++) {
    statusMsg.textContent = 'Mengompres (' + cfg.label + ') halaman ' + i + ' dari ' + pdfJsDoc.numPages + '...';
    const page = await pdfJsDoc.getPage(i);
    const baseVp = page.getViewport({ scale: 1.0 });
    const renderVp = page.getViewport({ scale: cfg.scale });

    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(renderVp.width));
    canvas.height = Math.max(1, Math.floor(renderVp.height));
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: renderVp }).promise;

    const jpgDataUrl = canvas.toDataURL('image/jpeg', cfg.quality);
    const jpgBase64 = jpgDataUrl.split(',').at(1);
    const jpgBinary = atob(jpgBase64);
    const jpgBytes = new Uint8Array(jpgBinary.length);
    for (let b = 0; b < jpgBinary.length; b++) jpgBytes[b] = jpgBinary.charCodeAt(b);

    const embeddedImg = await outDoc.embedJpg(jpgBytes);
    const newPage = outDoc.addPage([baseVp.width, baseVp.height]);
    newPage.drawImage(embeddedImg, { x: 0, y: 0, width: baseVp.width, height: baseVp.height });
  }

  const outBytes = await outDoc.save({ useObjectStreams: true });
  const blob = new Blob([outBytes], { type: 'application/pdf' });
  const outName = file.name.replace(/\.pdf$/i, '_' + compressLevel + '_compressed.pdf');

  const beforeImgUrl = await renderPdfFirstPageDataUrl(buf, 0.85, 0.88);
  const afterBytes = await blob.arrayBuffer();
  const afterImgUrl = await renderPdfFirstPageDataUrl(afterBytes, 0.85, 0.82);

  compressedPreviewState = { blob, filename: outName };

  const savingsPct = file.size > 0
    ? (((file.size - blob.size) / file.size) * 100).toFixed(1)
    : '0.0';

  const beforeSizeEl = document.getElementById('compressBeforeSize');
  const afterSizeEl  = document.getElementById('compressAfterSize');
  const savingsEl    = document.getElementById('compressSavings');
  const beforeImgEl  = document.getElementById('compressBeforeImg');
  const afterImgEl   = document.getElementById('compressAfterImg');
  const panelEl      = document.getElementById('compressPreviewPanel');

  if (beforeSizeEl) beforeSizeEl.textContent = formatKb(file.size);
  if (afterSizeEl)  afterSizeEl.textContent  = formatKb(blob.size);
  if (savingsEl) {
    const n = Number(savingsPct);
    savingsEl.textContent = n >= 0 ? '-' + n + '%' : '+' + Math.abs(n) + '%';
  }
  if (beforeImgEl) beforeImgEl.src = beforeImgUrl;
  if (afterImgEl)  afterImgEl.src  = afterImgUrl;
  if (panelEl)     panelEl.classList.remove('hidden');

  window.__pdfastReadyPdf = { blob, filename: outName };
  statusMsg.textContent = 'Selesai! Mengunduh ' + outName + '...';
  // auto-download dinonaktifkan
}

document.addEventListener('click', (e) => {
  if (e.target && e.target.id === 'downloadCompressedBtn' && compressedPreviewState) {
    triggerDownload(compressedPreviewState.blob, compressedPreviewState.filename);
    statusMsg.textContent = 'File PDF hasil kompres berhasil diunduh.';
  }
});

document.getElementById('downloadCompressedBtn')?.addEventListener('click', () => {
  if (!compressedPreviewState) return;
  triggerDownload(compressedPreviewState.blob, compressedPreviewState.filename);
  statusMsg.textContent = 'File PDF hasil kompres berhasil diunduh.';
});

let editorPdfBytes = null;
let editorPdfJs = null;
let editorPagesMeta = [];
let editorCurrentPageIdx = 0;
let editorRenderScale = 1.25;
let selectedObjId = null;
let lastActiveObjId = null;
let isEditTextMode = true;

let historyStack = [];
let historyIndex = -1;

const mainNavbar = document.getElementById('mainNavbar');
const mainContainer = document.getElementById('mainContainer');
const editorView = document.getElementById('editorView');
const pdfRenderCanvas = document.getElementById('pdfRenderCanvas');
const detectedTextLayer = document.getElementById('detectedTextLayer');
const overlayLayer = document.getElementById('overlayLayer');
const thumbnailList = document.getElementById('thumbnailList');
const zoomLabel = document.getElementById('zoomLabel');
const editorStatus = document.getElementById('editorStatus');

const undoBtn = document.getElementById('undoBtn');
const redoBtn = document.getElementById('redoBtn');
const historyListEl = document.getElementById('historyList');
const historyCountEl = document.getElementById('historyCount');

const inspectorEmpty = document.getElementById('inspectorEmpty');
const inspectorProps = document.getElementById('inspectorProps');
const propTextBox = document.getElementById('propTextBox');
const propTextInput = document.getElementById('propTextInput');
const propFontRow = document.getElementById('propFontRow');
const propFontSelect = document.getElementById('propFontSelect');
const propSizeInput = document.getElementById('propSizeInput');
const propStyleBtns = document.getElementById('propStyleBtns');
const propBoldBtn = document.getElementById('propBoldBtn');
const propItalicBtn = document.getElementById('propItalicBtn');
const propUnderlineBtn = document.getElementById('propUnderlineBtn');
const propColorBox = document.getElementById('propColorBox');
const propColorInput = document.getElementById('propColorInput');
const propSizeBox = document.getElementById('propSizeBox');
const propWidthInput = document.getElementById('propWidthInput');

function recordHistory(actionLabel) {
  const snapshot = JSON.parse(JSON.stringify(editorPagesMeta));
  if (historyIndex < historyStack.length - 1) {
    historyStack = historyStack.slice(0, historyIndex + 1);
  }
  historyStack.push({ label: actionLabel, state: snapshot, pageIdx: editorCurrentPageIdx });
  historyIndex = historyStack.length - 1;
  updateHistoryUI();
}

function updateHistoryUI() {
  undoBtn.disabled = historyIndex <= 0;
  redoBtn.disabled = historyIndex >= historyStack.length - 1;
  historyCountEl.textContent = String(Math.max(0, historyStack.length - 1));

  historyListEl.innerHTML = '';
  if (historyStack.length <= 1) {
    const emptyLi = document.createElement('li');
    emptyLi.className = 'history-empty';
    emptyLi.textContent = 'Belum ada perubahan';
    historyListEl.appendChild(emptyLi);
    return;
  }

  for (let idx = 0; idx < historyStack.length; idx++) {
    const entry = historyStack.at(idx);
    const li = document.createElement('li');
    if (idx === historyIndex) li.classList.add('active-step');
    if (idx > historyIndex) li.classList.add('future-step');

    const titleSpan = document.createElement('span');
    titleSpan.textContent = (idx === 0 ? 'Awal: ' : idx + '. ') + entry.label;
    li.appendChild(titleSpan);

    li.addEventListener('click', async () => {
      await jumpToHistoryStep(idx);
    });
    historyListEl.appendChild(li);
  }
  historyListEl.scrollTop = historyListEl.scrollHeight;
}

async function jumpToHistoryStep(targetIdx) {
  if (targetIdx < 0 || targetIdx >= historyStack.length) return;
  historyIndex = targetIdx;
  const entry = historyStack.at(historyIndex);
  editorPagesMeta = JSON.parse(JSON.stringify(entry.state));
  editorCurrentPageIdx = Math.min(entry.pageIdx, Math.max(0, getActivePages().length - 1));
  selectedObjId = null;
  showInspector(null);
  updateHistoryUI();
  await renderThumbnails();
  await renderEditorPage();
}

undoBtn.addEventListener('click', async () => {
  if (historyIndex > 0) await jumpToHistoryStep(historyIndex - 1);
});

redoBtn.addEventListener('click', async () => {
  if (historyIndex < historyStack.length - 1) await jumpToHistoryStep(historyIndex + 1);
});

window.addEventListener('keydown', async (e) => {
  if (editorView.classList.contains('hidden')) return;
  if (document.activeElement === propTextInput || (document.activeElement && document.activeElement.isContentEditable)) return;
  if (e.key === 'Delete' && (selectedObjId || lastActiveObjId)) {
    e.preventDefault();
    deleteSelectedEditorObject();
    return;
  }
  if (e.ctrlKey && e.key.toLowerCase() === 'z') {
    e.preventDefault();
    if (historyIndex > 0) await jumpToHistoryStep(historyIndex - 1);
  } else if (e.ctrlKey && e.key.toLowerCase() === 'y') {
    e.preventDefault();
    if (historyIndex < historyStack.length - 1) await jumpToHistoryStep(historyIndex + 1);
  }
});

const toolDetectTextBtn = document.getElementById('toolDetectTextBtn');
toolDetectTextBtn.addEventListener('click', () => {
  isEditTextMode = !isEditTextMode;
  toolDetectTextBtn.classList.toggle('active', isEditTextMode);
  detectedTextLayer.classList.toggle('active-mode', isEditTextMode);
  editorStatus.textContent = isEditTextMode
    ? 'Mode Edit Text Aktif: Klik kotak biru pada teks PDF untuk mengedit langsung.'
    : 'Mode Edit Text Nonaktif.';
});

document.getElementById('editorBackBtn').addEventListener('click', () => {
  editorView.classList.add('hidden');
  mainNavbar.classList.remove('hidden');
  mainContainer.classList.remove('hidden');
  toolsView.classList.remove('hidden');
  const lsEl = document.getElementById('langSwitcher');
  if (lsEl) lsEl.style.display = 'inline-block';
});

async function openPdfStudioEditor(file) {
  editorPdfBytes = await file.arrayBuffer();
  editorPdfJs = await pdfjsLib.getDocument({ data: editorPdfBytes.slice(0) }).promise;

  editorPagesMeta = [];
  for (let i = 0; i < editorPdfJs.numPages; i++) {
    editorPagesMeta.push({ origIndex: i, isBlank: false, rotation: 0, deleted: false, objects: [] });
  }

  editorCurrentPageIdx = 0;
  editorRenderScale = 1.25;
  zoomLabel.textContent = '100%';
  selectedObjId = null;
  showInspector(null);

  historyStack = [];
  historyIndex = -1;
  recordHistory('Dokumen dibuka');

  mainNavbar.classList.add('hidden');
  mainContainer.classList.add('hidden');
  workspaceView.classList.add('hidden');
  editorView.classList.remove('hidden');

  isEditTextMode = true;
  toolDetectTextBtn.classList.add('active');
  detectedTextLayer.classList.add('active-mode');

  await renderThumbnails();
  await renderEditorPage();
}

function getActivePages() {
  return editorPagesMeta.filter(p => !p.deleted);
}

async function insertBlankPageAt(activePosIndex) {
  const activePages = getActivePages();
  const newMeta = { origIndex: -1, isBlank: true, rotation: 0, deleted: false, objects: [] };

  if (activePosIndex <= 0) {
    editorPagesMeta.unshift(newMeta);
    editorCurrentPageIdx = 0;
  } else if (activePosIndex >= activePages.length) {
    editorPagesMeta.push(newMeta);
    editorCurrentPageIdx = getActivePages().length - 1;
  } else {
    const targetPageObj = activePages.at(activePosIndex);
    const realIndex = editorPagesMeta.indexOf(targetPageObj);
    editorPagesMeta.splice(realIndex, 0, newMeta);
    editorCurrentPageIdx = activePosIndex;
  }

  recordHistory('Sisipkan halaman baru di posisi ' + (editorCurrentPageIdx + 1));
  await renderThumbnails();
  await renderEditorPage();
}

async function deletePageAt(activePosIndex) {
  const activePages = getActivePages();
  if (activePages.length <= 1) {
    editorStatus.textContent = 'Minimal harus menyisakan 1 halaman di dalam dokumen.';
    return;
  }
  const target = activePages.at(activePosIndex);
  if (!target) return;
  target.deleted = true;
  if (editorCurrentPageIdx >= getActivePages().length) {
    editorCurrentPageIdx = Math.max(0, getActivePages().length - 1);
  }
  recordHistory('Hapus halaman ' + (activePosIndex + 1));
  await renderThumbnails();
  await renderEditorPage();
}

async function renderThumbnails() {
  thumbnailList.innerHTML = '';
  const activePages = getActivePages();

  const topInsertBtn = document.createElement('button');
  topInsertBtn.className = 'thumb-insert-btn';
  topInsertBtn.textContent = (TRANSLATIONS[localStorage.getItem('pdfast_lang') || 'id']?.insertPageBtn || '+ Sisip Halaman');
  topInsertBtn.title = 'Sisipkan halaman baru di paling atas';
  topInsertBtn.addEventListener('click', () => insertBlankPageAt(0));
  thumbnailList.appendChild(topInsertBtn);

  for (let idx = 0; idx < activePages.length; idx++) {
    const meta = activePages.at(idx);
    const item = document.createElement('div');
    item.className = 'thumb-item' + (idx === editorCurrentPageIdx ? ' active' : '');

    const box = document.createElement('div');
    box.className = 'thumb-box';
    const tCanvas = document.createElement('canvas');
    box.appendChild(tCanvas);

    box.addEventListener('click', async () => {
      editorCurrentPageIdx = idx;
      selectedObjId = null;
      showInspector(null);
      updateActiveThumbnail();
      await renderEditorPage();
    });

    const footer = document.createElement('div');
    footer.className = 'thumb-footer';

    const numLabel = document.createElement('span');
    numLabel.className = 'thumb-num';
    numLabel.style.margin = '0';
    numLabel.textContent = (TRANSLATIONS[localStorage.getItem('pdfast_lang') || 'id']?.pagePrefix || 'Hal ') + (idx + 1);

    const delBtn = document.createElement('button');
    delBtn.className = 'thumb-del-btn';
    delBtn.textContent = (TRANSLATIONS[localStorage.getItem('pdfast_lang') || 'id']?.delPageBtn || '🗑 Hapus');
    delBtn.title = 'Hapus halaman ' + (idx + 1);
    delBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      deletePageAt(idx);
    });

    footer.appendChild(numLabel);
    footer.appendChild(delBtn);

    item.appendChild(box);
    item.appendChild(footer);
    thumbnailList.appendChild(item);

    const belowInsertBtn = document.createElement('button');
    belowInsertBtn.className = 'thumb-insert-btn';
    belowInsertBtn.textContent = (TRANSLATIONS[localStorage.getItem('pdfast_lang') || 'id']?.insertPageBtn || '+ Sisip Halaman');
    belowInsertBtn.title = 'Sisipkan halaman baru setelah halaman ' + (idx + 1);
    belowInsertBtn.addEventListener('click', () => insertBlankPageAt(idx + 1));
    thumbnailList.appendChild(belowInsertBtn);

    if (meta.isBlank) {
      tCanvas.width = 120;
      tCanvas.height = 170;
      const tCtx = tCanvas.getContext('2d');
      tCtx.fillStyle = '#ffffff';
      tCtx.fillRect(0, 0, 120, 170);
    } else {
      const page = await editorPdfJs.getPage(meta.origIndex + 1);
      const rot = (page.rotate + meta.rotation) % 360;
      const vp = page.getViewport({ scale: 0.22, rotation: rot });
      tCanvas.width = Math.floor(vp.width);
      tCanvas.height = Math.floor(vp.height);
      await page.render({ canvasContext: tCanvas.getContext('2d'), viewport: vp }).promise;
    }
  }
}

function updateActiveThumbnail() {
  const items = thumbnailList.querySelectorAll('.thumb-item');
  items.forEach((el, i) => el.classList.toggle('active', i === editorCurrentPageIdx));
}

function startTransform(e, obj, type) {
  e.stopPropagation();
  e.preventDefault();
  const el = overlayLayer.querySelector(`[data-obj-id="${obj.id}"]`);
  if (!el) return;

  const startX = e.clientX;
  const startY = e.clientY;
  const startLeft = obj.x;
  const startTop = obj.y;
  const startW = obj.w || el.offsetWidth || 160;
  const startH = obj.h || el.offsetHeight || 28;
  const startFontSize = obj.size || 14;
  const innerText = el.querySelector('.pdf-text-inner');

  const onMove = (mv) => {
    const dx = mv.clientX - startX;
    const dy = mv.clientY - startY;

    if (type === 'rot') {
      const rect = el.getBoundingClientRect();
      const cx = rect.left + rect.width / 2;
      const cy = rect.top + rect.height / 2;
      let deg = Math.atan2(mv.clientY - cy, mv.clientX - cx) * (180 / Math.PI) + 90;
      if (mv.shiftKey) deg = Math.round(deg / 15) * 15;
      obj.angle = Math.round(((deg % 360) + 360) % 360);
      if (obj.angle > 180) obj.angle -= 360;
      el.style.transform = `rotate(${obj.angle}deg)`;
    } else if (type === 'e' || type === 'w') {
      let nw = startW;
      let nx = startLeft;
      if (type === 'e') nw = startW + dx;
      if (type === 'w') {
        nw = startW - dx;
        nx = startLeft + dx;
      }
      nw = Math.max(40, nw);
      obj.x = Math.max(0, nx);
      obj.w = nw;
      el.style.left = obj.x + 'px';
      el.style.width = obj.w + 'px';
      if (obj.type === 'text') obj.isMultiLine = true;
    } else if (type === 'n' || type === 's') {
      let nh = startH;
      let ny = startTop;
      if (type === 's') nh = startH + dy;
      if (type === 'n') {
        nh = startH - dy;
        ny = startTop + dy;
      }
      nh = Math.max(22, nh);
      obj.y = Math.max(0, ny);
      obj.h = nh;
      el.style.top = obj.y + 'px';
      el.style.height = obj.h + 'px';
    } else {
      let nw = startW;
      let nx = startLeft;
      let ny = startTop;

      if (type === 'se' || type === 'ne') nw = startW + dx;
      if (type === 'sw' || type === 'nw') {
        nw = startW - dx;
        nx = startLeft + dx;
      }
      if (type === 'nw' || type === 'ne') ny = startTop + dy;

      nw = Math.max(36, nw);
      const scale = nw / Math.max(1, startW);
      obj.x = Math.max(0, nx);
      obj.y = Math.max(0, ny);
      obj.w = nw;

      el.style.left = obj.x + 'px';
      el.style.top = obj.y + 'px';
      el.style.width = obj.w + 'px';

      if (obj.type === 'text') {
        obj.size = Math.max(6, Math.min(140, Math.round(startFontSize * scale * 10) / 10));
        if (innerText) innerText.style.fontSize = obj.size + 'px';
      } else {
        obj.h = obj.aspect ? nw / obj.aspect : Math.max(16, startH * scale);
        el.style.height = obj.h + 'px';
      }
    }
    showInspector(obj);
  };

  const onUp = () => {
    window.removeEventListener('mousemove', onMove);
    window.removeEventListener('mouseup', onUp);
    recordHistory(`Transform ${type} pada objek`);
  };

  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp);
}

async function renderEditorPage() {
  const activePages = getActivePages();
  if (activePages.length === 0) return;
  if (editorCurrentPageIdx >= activePages.length) editorCurrentPageIdx = activePages.length - 1;

  const pageMeta = activePages.at(editorCurrentPageIdx);
  detectedTextLayer.innerHTML = '';

  if (pageMeta.isBlank) {
    pdfRenderCanvas.width = Math.floor(595 * editorRenderScale);
    pdfRenderCanvas.height = Math.floor(842 * editorRenderScale);
    const ctx = pdfRenderCanvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, pdfRenderCanvas.width, pdfRenderCanvas.height);
    renderOverlayObjects();
    return;
  }

  const pdfPage = await editorPdfJs.getPage(pageMeta.origIndex + 1);
  const baseRot = (pdfPage.rotate + pageMeta.rotation) % 360;
  const viewport = pdfPage.getViewport({ scale: editorRenderScale, rotation: baseRot });

  pdfRenderCanvas.width = Math.floor(viewport.width);
  pdfRenderCanvas.height = Math.floor(viewport.height);
  const ctx = pdfRenderCanvas.getContext('2d');
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, pdfRenderCanvas.width, pdfRenderCanvas.height);

  await pdfPage.render({ canvasContext: ctx, viewport: viewport }).promise;

  const textContent = await pdfPage.getTextContent();
  const styles = textContent.styles || {};
  const rowMap = {};

  const escapeHtml = (str) => str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

  textContent.items.forEach(item => {
    if (!item.str || !item.str.trim()) return;
    const tx = pdfjsLib.Util.transform(viewport.transform, item.transform);
    const originX = tx.at(4);
    const originY = tx.at(5);
    const fontH = Math.max(8, Math.hypot(tx.at(0), tx.at(1)) || Math.hypot(tx.at(2), tx.at(3)) || 11);
    const spanLen = (item.width || item.str.length * 4.8) * editorRenderScale;

    let fullFontName = item.fontName || '';
    let internalFontObj = null;
    try {
      if (pdfPage.commonObjs && pdfPage.commonObjs.has(item.fontName)) {
        internalFontObj = pdfPage.commonObjs.get(item.fontName);
        if (internalFontObj && internalFontObj.name) fullFontName = internalFontObj.name;
      }
    } catch (_) {}

    const styleObj = styles[item.fontName] || {};
    const fam = ((styleObj.fontFamily || '') + ' ' + fullFontName + ' ' + (internalFontObj?.fallbackName || '')).toLowerCase();

    let detectedFont = 'Helvetica';
    if (/serif|times|georgia|garamond|cambria|roman/.test(fam)) {
      detectedFont = 'TimesRoman';
    } else if (/mono|courier|consolas|code/.test(fam)) {
      detectedFont = 'Courier';
    }

    const hasMatrixSkew = Math.abs(item.transform.at(2)) > 0.05;
    const isBold = Boolean(internalFontObj?.bold) || /bold|black|heavy|bd|700|demi|semibold/.test(fam);
    const isItalic = Boolean(internalFontObj?.italic) || hasMatrixSkew || /italic|oblique|slant|it\b|mt-it/.test(fam);

    let bx = originX, by = originY - fontH * 0.86, bw = spanLen, bh = fontH * 1.18;
    let lineKey = Math.round(originY / 5) * 5;

    if (baseRot === 90) {
      bx = originX - fontH * 0.25;
      by = originY;
      bw = fontH * 1.18;
      bh = spanLen;
      lineKey = Math.round(originX / 6) * 6;
    } else if (baseRot === 270) {
      bx = originX - fontH * 0.9;
      by = originY - spanLen;
      bw = fontH * 1.18;
      bh = spanLen;
      lineKey = Math.round(originX / 6) * 6;
    } else if (baseRot === 180) {
      bx = originX - spanLen;
      by = originY - fontH * 0.2;
      bw = spanLen;
      bh = fontH * 1.18;
      lineKey = Math.round(originY / 5) * 5;
    }

    if (!rowMap[lineKey]) rowMap[lineKey] = [];
    rowMap[lineKey].push({
      x: bx, y: by, w: bw, h: bh,
      fontSize: Math.round(fontH * 10) / 10,
      text: item.str,
      font: detectedFont,
      bold: isBold,
      italic: isItalic,
      rot: baseRot
    });
  });

  const sampleInkAndBgColor = (bx, by, bw, bh) => {
    try {
      const sx = Math.max(0, Math.floor(bx));
      const sy = Math.max(0, Math.floor(by));
      const sw = Math.min(pdfRenderCanvas.width - sx, Math.ceil(bw));
      const sh = Math.min(pdfRenderCanvas.height - sy, Math.ceil(bh));
      if (sw <= 2 || sh <= 2) return { ink: '#222222', bg: '#ffffff' };

      const imgData = ctx.getImageData(sx, sy, sw, sh).data;
      const darkPixels = [];
      let bgR = 255, bgG = 255, bgB = 255;

      for (let p = 0; p < imgData.length; p += 8) {
        const r = imgData[p];
        const g = imgData[p + 1];
        const b = imgData[p + 2];
        const lum = 0.299 * r + 0.587 * g + 0.114 * b;
        if (lum < 190) darkPixels.push({ r, g, b, lum });
        else if (lum > 240) { bgR = r; bgG = g; bgB = b; }
      }

      let inkHex = '#222222';
      if (darkPixels.length > 0) {
        darkPixels.sort((a, b) => a.lum - b.lum);
        const target = darkPixels.at(Math.floor(darkPixels.length * 0.35));
        inkHex = '#' + [target.r, target.g, target.b].map(v => v.toString(16).padStart(2, '0')).join('');
      }
      const bgHex = '#' + [bgR, bgG, bgB].map(v => v.toString(16).padStart(2, '0')).join('');
      return { ink: inkHex, bg: bgHex };
    } catch (_) {
      return { ink: '#222222', bg: '#ffffff' };
    }
  };

  const segments = [];
  Object.keys(rowMap).forEach(lineKey => {
    const items = rowMap[lineKey].sort((a, b) => {
      if (baseRot === 90) return a.y - b.y;
      if (baseRot === 270) return b.y - a.y;
      if (baseRot === 180) return b.x - a.x;
      return a.x - b.x;
    });

    let currentSeg = null;
    const makeSpanHtml = (it, addSpace) => {
      const prefix = addSpace ? ' ' : '';
      const fw = it.bold ? '700' : '400';
      const fs = it.italic ? 'italic' : 'normal';
      return prefix + '<span style="font-weight:' + fw + ';font-style:' + fs + ';">' + escapeHtml(it.text.trim()) + '</span>';
    };

    items.forEach(it => {
      if (!currentSeg) {
        currentSeg = {
          minX: it.x, maxX: it.x + it.w,
          minY: it.y, maxY: it.y + it.h,
          fontSize: it.fontSize, text: it.text.trim(),
          html: makeSpanHtml(it, false),
          font: it.font, bold: it.bold, italic: it.italic, rot: it.rot
        };
      } else {
        let gap = 0;
        if (baseRot === 90) gap = it.y - currentSeg.maxY;
        else if (baseRot === 270) gap = currentSeg.minY - (it.y + it.h);
        else if (baseRot === 180) gap = currentSeg.minX - (it.x + it.w);
        else gap = it.x - currentSeg.maxX;

        if (gap > 12) {
          segments.push(currentSeg);
          currentSeg = {
            minX: it.x, maxX: it.x + it.w,
            minY: it.y, maxY: it.y + it.h,
            fontSize: it.fontSize, text: it.text.trim(),
            html: makeSpanHtml(it, false),
            font: it.font, bold: it.bold, italic: it.italic, rot: it.rot
          };
        } else {
          const needSpace = gap > 1.4 && !currentSeg.text.endsWith('—') && !currentSeg.text.endsWith('-');
          currentSeg.minX = Math.min(currentSeg.minX, it.x);
          currentSeg.maxX = Math.max(currentSeg.maxX, it.x + it.w);
          currentSeg.minY = Math.min(currentSeg.minY, it.y);
          currentSeg.maxY = Math.max(currentSeg.maxY, it.y + it.h);
          currentSeg.text += (needSpace ? ' ' : '') + it.text.trim();
          currentSeg.html += makeSpanHtml(it, needSpace);
          if (it.text.trim().length > 2) {
            currentSeg.bold = currentSeg.bold || it.bold;
            currentSeg.italic = currentSeg.italic || it.italic;
          }
        }
      }
    });
    if (currentSeg) segments.push(currentSeg);
  });

  const sortedSegs = [...segments].sort((a, b) => {
    if (baseRot === 90) return b.maxX - a.maxX;
    if (baseRot === 270) return a.minX - b.minX;
    return a.minY - b.minY;
  });

  const paraBlocks = [];
  sortedSegs.forEach(seg => {
    const matchPara = paraBlocks.find(p => {
      if (Math.abs(p.fontSize - seg.fontSize) > 1.8) return false;
      if (p.rot !== seg.rot) return false;

      const prevWidth = p.maxX - p.minX;
      const currWidth = seg.maxX - seg.minX;
      const isShortTableCell = prevWidth < 135 || currWidth < 120;

      if (baseRot === 90) {
        const sameStartY = Math.abs(p.minY - seg.minY) < 20;
        const lineGap = p.minX - seg.maxX;
        return !isShortTableCell && sameStartY && lineGap > -2 && lineGap < seg.fontSize * 0.75 && (p.maxY - p.minY) > 140;
      } else if (baseRot === 270) {
        const sameStartY = Math.abs(p.maxY - seg.maxY) < 20;
        const lineGap = seg.minX - p.maxX;
        return !isShortTableCell && sameStartY && lineGap > -2 && lineGap < seg.fontSize * 0.75 && (p.maxY - p.minY) > 140;
      } else {
        const sameStartX = Math.abs(p.minX - seg.minX) < 20;
        const lineGap = seg.minY - p.maxY;
        return !isShortTableCell && sameStartX && lineGap > -2 && lineGap < seg.fontSize * 0.75 && (p.maxX - p.minX) > 140;
      }
    });

    if (matchPara) {
      matchPara.minX = Math.min(matchPara.minX, seg.minX);
      matchPara.maxX = Math.max(matchPara.maxX, seg.maxX);
      matchPara.minY = Math.min(matchPara.minY, seg.minY);
      matchPara.maxY = Math.max(matchPara.maxY, seg.maxY);
      matchPara.text += ' ' + seg.text;
      matchPara.html += ' ' + seg.html;
      matchPara.lineCount += 1;
      matchPara.boldChars += seg.bold ? seg.text.length : 0;
      matchPara.italicChars += seg.italic ? seg.text.length : 0;
      matchPara.totalChars += seg.text.length;
      matchPara.bold = (matchPara.boldChars / Math.max(1, matchPara.totalChars)) > 0.5;
      matchPara.italic = (matchPara.italicChars / Math.max(1, matchPara.totalChars)) > 0.45;
    } else {
      paraBlocks.push({
        minX: seg.minX, maxX: seg.maxX,
        minY: seg.minY, maxY: seg.maxY,
        fontSize: seg.fontSize,
        text: seg.text,
        html: seg.html,
        font: seg.font,
        bold: seg.bold,
        italic: seg.italic,
        rot: seg.rot,
        lineCount: 1,
        boldChars: seg.bold ? seg.text.length : 0,
        italicChars: seg.italic ? seg.text.length : 0,
        totalChars: seg.text.length
      });
    }
  });

  paraBlocks.forEach(blk => {
    const totalW = Math.max(16, blk.maxX - blk.minX);
    const totalH = Math.max(16, blk.maxY - blk.minY);
    const hotspot = document.createElement('div');
    hotspot.className = 'pdf-text-hotspot';
    hotspot.style.left = Math.max(0, blk.minX - 1) + 'px';
    hotspot.style.top = Math.max(0, blk.minY - 1) + 'px';
    hotspot.style.width = (totalW + 2) + 'px';
    hotspot.style.height = (totalH + 2) + 'px';
    hotspot.title = 'Klik untuk mengedit paragraf: ' + blk.text.substring(0, 40);
    hotspot.addEventListener('mousedown', (e) => {
      e.stopPropagation();
      const sampled = sampleInkAndBgColor(blk.minX, blk.minY, totalW, totalH);
      const txtId = 'txt_' + Date.now();
      pageMeta.objects.push({
        id: txtId,
        type: 'text',
        x: Math.max(0, blk.minX),
        y: Math.max(0, blk.minY),
        w: totalW + 8,
        boxW: totalW + 2,
        boxH: totalH + 2,
        angle: 0,
        isMultiLine: blk.lineCount > 1,
        text: blk.text,
        html: blk.html,
        origText: blk.text,
        font: blk.font,
        size: blk.fontSize,
        color: sampled.ink,
        bold: blk.bold,
        italic: blk.italic,
        underline: false,
        textRot: blk.rot,
        autoFocusInline: true
      });
      selectEditorObject(txtId);
    });
    detectedTextLayer.appendChild(hotspot);
  });

  renderOverlayObjects();
}

function renderOverlayObjects() {
  overlayLayer.innerHTML = '';
  const pageMeta = getActivePages().at(editorCurrentPageIdx);
  if (!pageMeta) return;

  pageMeta.objects.forEach(obj => {
    const el = document.createElement('div');
    el.dataset.objId = obj.id;
    el.className = 'pdf-obj' + (obj.id === selectedObjId ? ' selected' : '');
    el.style.left = obj.x + 'px';
    el.style.top = obj.y + 'px';
    el.style.transform = `rotate(${obj.angle || 0}deg)`;

    const handles = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w', 'rot'];
    handles.forEach(h => {
      const handle = document.createElement('div');
      handle.className = `obj-handle handle-${h}`;
      handle.addEventListener('mousedown', (e) => startTransform(e, obj, h));
      el.appendChild(handle);
    });

    if (obj.type === 'text') {
      el.classList.add('pdf-obj-text-wrap');
      if (obj.w) el.style.width = obj.w + 'px';

      const grip = document.createElement('span');
      grip.className = 'pdf-move-grip';
      grip.title = 'Seret untuk memindahkan';
      grip.textContent = '⠿';

      const inner = document.createElement('div');
      inner.className = 'pdf-text-inner';
      inner.contentEditable = 'true';
      inner.spellcheck = false;
      inner.style.fontSize = obj.size + 'px';
      inner.style.lineHeight = obj.isMultiLine ? '1.13' : '1.1';
      inner.style.color = obj.color;
      inner.style.fontWeight = obj.bold ? '700' : '400';
      inner.style.fontStyle = obj.italic ? 'italic' : 'normal';
      inner.style.textDecoration = obj.underline ? 'underline' : 'none';
      inner.style.fontFamily =
        obj.font === 'TimesRoman'
          ? 'Times New Roman, Times, serif'
          : obj.font === 'Courier'
            ? 'Courier New, Courier, monospace'
            : 'Calibri, Arial, Helvetica, sans-serif';

      if (obj.html) inner.innerHTML = obj.html;
      else inner.textContent = obj.text;

      const focusAndSelectAll = (selectAll) => {
        inner.focus();
        const range = document.createRange();
        range.selectNodeContents(inner);
        if (!selectAll) range.collapse(false);
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(range);
      };

      inner.addEventListener('mousedown', (e) => {
        e.stopPropagation();
        if (selectedObjId !== obj.id) {
          selectedObjId = obj.id;
          lastActiveObjId = obj.id;
          overlayLayer.querySelectorAll('.pdf-obj').forEach((n) => {
            n.classList.toggle('selected', n.dataset.objId === obj.id);
          });
          showInspector(obj);
        }
      });

      inner.addEventListener('dblclick', (e) => {
        e.stopPropagation();
        selectedObjId = obj.id;
        showInspector(obj);
        focusAndSelectAll(true);
      });

      inner.addEventListener('input', () => {
        obj.text = inner.innerText;
        obj.html = inner.innerHTML;
      });

      inner.addEventListener('blur', () => {
        const curPage = getActivePages().at(editorCurrentPageIdx);
        if (!curPage) return;
        if (obj.origText !== undefined && obj.text.trim() === obj.origText.trim()) {
          curPage.objects = curPage.objects.filter(o => o.id !== obj.id);
          if (selectedObjId === obj.id) {
            selectedObjId = null;
            showInspector(null);
          }
          renderOverlayObjects();
          return;
        }
        if (obj.lastCommittedText !== obj.text) {
          obj.lastCommittedText = obj.text;
          recordHistory('Edit teks: "' + obj.text.substring(0, 18) + '"');
        }
      });

      const startDragText = (e) => {
        e.stopPropagation();
        e.preventDefault();
        selectedObjId = obj.id;
        lastActiveObjId = obj.id;
        overlayLayer.querySelectorAll('.pdf-obj').forEach((n) => {
          n.classList.toggle('selected', n.dataset.objId === obj.id);
        });
        showInspector(obj);

        const sx = e.clientX;
        const sy = e.clientY;
        const ox = obj.x;
        const oy = obj.y;
        let moved = false;

        const onMove = (mv) => {
          const dx = mv.clientX - sx;
          const dy = mv.clientY - sy;
          if (Math.abs(dx) > 2 || Math.abs(dy) > 2) moved = true;
          obj.x = Math.max(0, ox + dx);
          obj.y = Math.max(0, oy + dy);
          el.style.left = obj.x + 'px';
          el.style.top = obj.y + 'px';
        };
        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          if (moved) recordHistory('Geser posisi teks');
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      };

      grip.addEventListener('mousedown', startDragText);
      el.addEventListener('mousedown', (e) => {
        if (e.target === el) startDragText(e);
      });

      el.append(grip, inner);

      if (obj.autoFocusInline) {
        delete obj.autoFocusInline;
        setTimeout(() => focusAndSelectAll(true), 25);
      }

      overlayLayer.appendChild(el);
      return;
    } else if (obj.type === 'image') {
      el.style.width = obj.w + 'px';
      const img = document.createElement('img');
      img.src = obj.dataUrl;
      el.appendChild(img);
    }

    el.addEventListener('mousedown', (e) => {
      e.stopPropagation();
      if (selectedObjId !== obj.id) {
        selectedObjId = obj.id;
        lastActiveObjId = obj.id;
        overlayLayer.querySelectorAll('.pdf-obj').forEach(node => {
          node.classList.toggle('selected', node.dataset.objId === obj.id);
        });
        showInspector(obj);
      }

      const startX = e.clientX;
      const startY = e.clientY;
      const origX = obj.x;
      const origY = obj.y;
      let moved = false;

      const onMove = (mv) => {
        const dx = mv.clientX - startX;
        const dy = mv.clientY - startY;
        if (Math.abs(dx) > 2 || Math.abs(dy) > 2) moved = true;
        obj.x = Math.max(0, origX + dx);
        obj.y = Math.max(0, origY + dy);
        el.style.left = obj.x + 'px';
        el.style.top = obj.y + 'px';
      };
      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        if (moved) recordHistory('Geser posisi objek');
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    });

    overlayLayer.appendChild(el);
  });
}

detectedTextLayer.addEventListener('mousedown', () => {
  selectedObjId = null;
  showInspector(null);
  renderOverlayObjects();
});

function showInspector(obj) {
  if (!obj) {
    inspectorEmpty.classList.remove('hidden');
    inspectorProps.classList.add('hidden');
    return;
  }
  inspectorEmpty.classList.add('hidden');
  inspectorProps.classList.remove('hidden');
  const isText = obj.type === 'text';
  propTextBox.style.display = 'none';
  propFontRow.style.display = isText ? 'grid' : 'none';
  propStyleBtns.style.display = isText ? 'flex' : 'none';
  propColorBox.style.display = isText ? 'block' : 'none';
  propSizeBox.classList.toggle('hidden', isText);
  if (isText) {
    propTextInput.value = obj.text;
    propFontSelect.value = obj.font || 'Helvetica';
    propSizeInput.value = obj.size;
    propColorInput.value = obj.color;
    propBoldBtn.classList.toggle('active', !!obj.bold);
    propItalicBtn.classList.toggle('active', !!obj.italic);
    propUnderlineBtn.classList.toggle('active', !!obj.underline);
  } else {
    propWidthInput.value = obj.w;
  }
}

function selectEditorObject(id) {
  selectedObjId = id;
  lastActiveObjId = id;
  const pageMeta = getActivePages().at(editorCurrentPageIdx);
  const obj = pageMeta ? pageMeta.objects.find(o => o.id === id) : null;
  showInspector(obj);
  renderOverlayObjects();
}

function applyStyleToSelectionOrWhole(obj, command, value, fallbackPropToggle) {
  if (!obj || obj.type !== 'text') return;
  obj.origText = undefined;
  const wrapEl = overlayLayer.querySelector('[data-obj-id="' + obj.id + '"]');
  const activeEl = wrapEl ? wrapEl.querySelector('.pdf-text-inner') : null;
  const sel = window.getSelection();
  const hasPartialSelection = (
    activeEl &&
    sel &&
    sel.rangeCount > 0 &&
    !sel.isCollapsed &&
    activeEl.contains(sel.anchorNode) &&
    sel.toString().trim().length < activeEl.innerText.trim().length
  );

  if (hasPartialSelection) {
    const selectedTextStr = sel.toString();
    document.execCommand('styleWithCSS', false, true);
    document.execCommand(command, false, value);
    activeEl.querySelectorAll('span, font').forEach(node => {
      if (!node.style.fontFamily && command !== 'fontName') {
        node.style.fontFamily = 'inherit';
      }
      if (!node.style.fontSize && command !== 'fontSize') {
        node.style.fontSize = 'inherit';
      }
    });
    obj.html = activeEl.innerHTML;
    obj.text = activeEl.innerText;
    recordHistory('Format sebagian teks: "' + selectedTextStr.substring(0, 15) + '"');
  } else {
    fallbackPropToggle();
    obj.html = '';
    renderOverlayObjects();
    recordHistory('Ubah gaya seluruh baris teks');
  }
}

function getSelectedObj() {
  const pageMeta = getActivePages().at(editorCurrentPageIdx);
  return pageMeta ? pageMeta.objects.find(o => o.id === selectedObjId) : null;
}

propTextInput.addEventListener('input', () => {
  const obj = getSelectedObj();
  if (obj && obj.type === 'text') {
    obj.text = propTextInput.value;
    renderOverlayObjects();
  }
});

propTextInput.addEventListener('change', () => {
  const obj = getSelectedObj();
  if (obj && obj.type === 'text') recordHistory('Ubah teks: "' + obj.text.substring(0, 18) + '"');
});

propFontSelect.addEventListener('change', () => {
  const obj = getSelectedObj();
  const fontCss = propFontSelect.value === 'TimesRoman' ? 'Times New Roman' : (propFontSelect.value === 'Courier' ? 'Courier New' : 'Arial');
  applyStyleToSelectionOrWhole(obj, 'fontName', fontCss, () => { obj.font = propFontSelect.value; });
});

propSizeInput.addEventListener('change', () => {
  const obj = getSelectedObj();
  const newSize = parseInt(propSizeInput.value, 10) || 12;
  applyStyleToSelectionOrWhole(obj, 'fontSize', '3', () => { obj.size = newSize; });
  const wrapEl = obj ? overlayLayer.querySelector('[data-obj-id="' + obj.id + '"]') : null;
  const activeEl = wrapEl ? wrapEl.querySelector('.pdf-text-inner') : null;
  if (activeEl && obj.html) {
    activeEl.querySelectorAll('span[style*="font-size"], font[size]').forEach(sp => {
      sp.removeAttribute('size');
      sp.style.fontSize = newSize + 'px';
    });
    obj.html = activeEl.innerHTML;
  }
});

propBoldBtn.addEventListener('click', () => {
  const obj = getSelectedObj();
  applyStyleToSelectionOrWhole(obj, 'bold', null, () => {
    obj.bold = !obj.bold;
    propBoldBtn.classList.toggle('active', obj.bold);
  });
});

propItalicBtn.addEventListener('click', () => {
  const obj = getSelectedObj();
  applyStyleToSelectionOrWhole(obj, 'italic', null, () => {
    obj.italic = !obj.italic;
    propItalicBtn.classList.toggle('active', obj.italic);
  });
});

propUnderlineBtn.addEventListener('click', () => {
  const obj = getSelectedObj();
  applyStyleToSelectionOrWhole(obj, 'underline', null, () => {
    obj.underline = !obj.underline;
    propUnderlineBtn.classList.toggle('active', obj.underline);
  });
});

propColorInput.addEventListener('change', () => {
  const obj = getSelectedObj();
  const col = propColorInput.value;
  applyStyleToSelectionOrWhole(obj, 'foreColor', col, () => { obj.color = col; });
});

document.querySelectorAll('.swatch').forEach(btn => {
  btn.addEventListener('mousedown', (e) => e.preventDefault());
  btn.addEventListener('click', () => {
    const obj = getSelectedObj();
    const col = btn.dataset.color;
    propColorInput.value = col;
    applyStyleToSelectionOrWhole(obj, 'foreColor', col, () => { obj.color = col; });
  });
});

[propBoldBtn, propItalicBtn, propUnderlineBtn].forEach(b => {
  b.addEventListener('mousedown', (e) => e.preventDefault());
});

propWidthInput.addEventListener('change', () => {
  const obj = getSelectedObj();
  if (obj && obj.type !== 'text') {
    const newW = parseInt(propWidthInput.value, 10) || 100;
    if (obj.type === 'image' && obj.aspect) obj.h = Math.round(newW / obj.aspect);
    obj.w = newW;
    renderOverlayObjects();
    recordHistory('Ubah lebar objek (' + newW + 'px)');
  }
});

function deleteSelectedEditorObject() {
  const pageMeta = getActivePages().at(editorCurrentPageIdx);
  if (!pageMeta || !selectedObjId) {
    editorStatus.textContent = 'Pilih objek terlebih dahulu untuk menghapusnya.';
    return;
  }
  pageMeta.objects = pageMeta.objects.filter(o => o.id !== selectedObjId);
  selectedObjId = null;
  showInspector(null);
  renderOverlayObjects();
  recordHistory('Hapus objek dari halaman');
}

const leftSidebarEl = document.querySelector('.studio-sidebar-left');
const rightSidebarEl = document.querySelector('.studio-sidebar-right');
const toggleLeftBtn = document.getElementById('toggleLeftSidebarBtn');
const toggleRightBtn = document.getElementById('toggleRightSidebarBtn');

if (toggleLeftBtn && leftSidebarEl) {
  toggleLeftBtn.addEventListener('click', () => {
    const isHidden = leftSidebarEl.classList.toggle('sidebar-collapsed');
    const dL = TRANSLATIONS[localStorage.getItem('pdfast_lang') || 'id'] || TRANSLATIONS.id;
    toggleLeftBtn.textContent = isHidden ? dL.panelLeftShow : dL.panelLeftHide;
  });
}

if (toggleRightBtn && rightSidebarEl) {
  toggleRightBtn.addEventListener('click', () => {
    const isHidden = rightSidebarEl.classList.toggle('sidebar-collapsed');
    const dR = TRANSLATIONS[localStorage.getItem('pdfast_lang') || 'id'] || TRANSLATIONS.id;
    toggleRightBtn.textContent = isHidden ? dR.panelRightShow : dR.panelRightHide;
  });
}

document.getElementById('zoomInBtn').addEventListener('click', async () => {
  if (editorRenderScale < 2.2) {
    editorRenderScale = Math.round((editorRenderScale + 0.15) * 100) / 100;
    zoomLabel.textContent = Math.round((editorRenderScale / 1.25) * 100) + '%';
    await renderEditorPage();
  }
});

document.getElementById('zoomOutBtn').addEventListener('click', async () => {
  if (editorRenderScale > 0.65) {
    editorRenderScale = Math.round((editorRenderScale - 0.15) * 100) / 100;
    zoomLabel.textContent = Math.round((editorRenderScale / 1.25) * 100) + '%';
    await renderEditorPage();
  }
});

document.getElementById('toolRotateBtn').addEventListener('click', async () => {
  const pageMeta = getActivePages().at(editorCurrentPageIdx);
  if (pageMeta) {
    pageMeta.rotation = (pageMeta.rotation + 90) % 360;
    recordHistory('Putar halaman 90°');
    await renderThumbnails();
    await renderEditorPage();
  }
});

document.getElementById('addBlankPageBtn').addEventListener('click', async () => {
  editorPagesMeta.push({ origIndex: -1, isBlank: true, rotation: 0, deleted: false, objects: [] });
  editorCurrentPageIdx = getActivePages().length - 1;
  recordHistory('Tambah halaman kosong');
  await renderThumbnails();
  await renderEditorPage();
});

document.getElementById('toolAddTextBtn').addEventListener('click', () => {
  const pageMeta = getActivePages().at(editorCurrentPageIdx);
  if (!pageMeta) return;
  const id = 'obj_' + Date.now();
  pageMeta.objects.push({
    id,
    type: 'text',
    x: 90,
    y: 110,
    w: 160,
    angle: 0,
    text: 'Teks Baru',
    font: 'Helvetica',
    size: 15,
    color: '#000000',
    bold: false,
    italic: false,
    underline: false
  });
  recordHistory('Tambah kotak teks baru');
  selectEditorObject(id);
});

const editorImgInput = document.getElementById('editorImgInput');
document.getElementById('toolAddImgBtn').addEventListener('click', () => editorImgInput.click());
editorImgInput.addEventListener('change', (e) => {
  const f = e.target.files.item(0);
  if (!f) return;
  const reader = new FileReader();
  reader.onload = () => {
    const img = new Image();
    img.onload = () => {
      const pageMeta = getActivePages().at(editorCurrentPageIdx);
      const id = 'obj_' + Date.now();
      const aspect = img.width / img.height;
      const initW = 160;
      pageMeta.objects.push({
        id,
        type: 'image',
        x: 110,
        y: 130,
        w: initW,
        h: Math.round(initW / aspect),
        aspect,
        angle: 0,
        dataUrl: reader.result
      });
      recordHistory('Sisipkan foto: ' + f.name.substring(0, 15));
      selectEditorObject(id);
    };
    img.src = reader.result;
  };
  reader.readAsDataURL(f);
  editorImgInput.value = '';
});

const SIGN_HISTORY_KEY = 'pdfast_sign_history_v1';
const STAMP_HISTORY_KEY = 'pdfast_stamp_history_v1';
const MAX_ASSET_HISTORY = 12;

function loadAssetHistory(storageKey) {
  try {
    const raw = localStorage.getItem(storageKey);
    const parsed = raw ? JSON.parse(raw) : [];
    return Array.isArray(parsed) ? parsed.filter(u => typeof u === 'string' && u.startsWith('data:image/png')) : [];
  } catch (_) {
    return [];
  }
}

function saveAssetHistory(storageKey, list) {
  try {
    localStorage.setItem(storageKey, JSON.stringify(list.slice(0, MAX_ASSET_HISTORY)));
  } catch (_) {}
}

function pushAssetHistory(storageKey, dataUrl) {
  if (!dataUrl || !dataUrl.startsWith('data:image/png')) return;
  const list = loadAssetHistory(storageKey).filter(item => item !== dataUrl);
  list.unshift(dataUrl);
  saveAssetHistory(storageKey, list);
}

function isPngFile(file) {
  if (!file) return false;
  return file.type === 'image/png' || /\.png$/i.test(file.name || '');
}

function readPngDataUrl(file) {
  return new Promise((resolve, reject) => {
    if (!isPngFile(file)) {
      reject(new Error('Hanya file PNG (.png) yang diperbolehkan.'));
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const res = String(reader.result || '');
      if (!res.startsWith('data:image/png')) {
        reject(new Error('File bukan PNG yang valid.'));
        return;
      }
      resolve(res);
    };
    reader.onerror = () => reject(new Error('Gagal membaca file PNG.'));
    reader.readAsDataURL(file);
  });
}

function insertOverlayPngObject(dataUrl, opts = {}) {
  const pageMeta = getActivePages().at(editorCurrentPageIdx);
  if (!pageMeta) return;
  const img = new Image();
  img.onload = () => {
    const id = 'obj_' + Date.now();
    const aspect = (img.width || 180) / Math.max(1, img.height || 60);
    const w = opts.w || 170;
    pageMeta.objects.push({
      id,
      type: 'image',
      x: opts.x ?? 140,
      y: opts.y ?? 200,
      w,
      h: Math.round(w / aspect),
      aspect,
      angle: 0,
      dataUrl
    });
    recordHistory(opts.historyLabel || 'Tambahkan PNG');
    selectEditorObject(id);
  };
  img.src = dataUrl;
}

function renderAssetHistoryGrid(containerEl, storageKey, onPick, onAfterChange) {
  if (!containerEl) return;
  const items = loadAssetHistory(storageKey);
  containerEl.innerHTML = '';

  if (items.length === 0) {
    const empty = document.createElement('span');
    empty.className = 'history-none';
    empty.textContent = 'Belum ada riwayat tersimpan.';
    containerEl.appendChild(empty);
    return;
  }

  items.forEach((dataUrl, idx) => {
    const tile = document.createElement('div');
    tile.className = 'history-item';
    tile.title = 'Klik untuk menempelkan';

    const img = document.createElement('img');
    img.src = dataUrl;
    img.alt = 'Riwayat ' + (idx + 1);

    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'history-item-del';
    delBtn.textContent = '×';
    delBtn.title = 'Hapus dari riwayat';
    delBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      const next = loadAssetHistory(storageKey).filter((_, i) => i !== idx);
      saveAssetHistory(storageKey, next);
      renderAssetHistoryGrid(containerEl, storageKey, onPick, onAfterChange);
      if (onAfterChange) onAfterChange();
    });

    tile.addEventListener('click', () => onPick(dataUrl));
    tile.append(img, delBtn);
    containerEl.appendChild(tile);
  });
}

// --- TTD (Gambar Canvas + Upload PNG + History) ---
const signModal = document.getElementById('signModal');
const signPadCanvas = document.getElementById('signPadCanvas');
const signCtx = signPadCanvas.getContext('2d');
const signTabDraw = document.getElementById('signTabDraw');
const signTabUpload = document.getElementById('signTabUpload');
const signDrawPanel = document.getElementById('signDrawPanel');
const signUploadPanel = document.getElementById('signUploadPanel');
const signPngInput = document.getElementById('signPngInput');
const signUploadPreview = document.getElementById('signUploadPreview');
const signHistoryGrid = document.getElementById('signHistoryGrid');
const clearSignBtn = document.getElementById('clearSignBtn');

let isSigning = false;
let hasDrawnSign = false;
let signMode = 'draw';
let uploadedSignPng = null;

signCtx.strokeStyle = '#0f172a';
signCtx.lineWidth = 2.6;
signCtx.lineCap = 'round';

function setSignTab(mode) {
  signMode = mode;
  const isDraw = mode === 'draw';
  signTabDraw.classList.toggle('active', isDraw);
  signTabUpload.classList.toggle('active', !isDraw);
  signDrawPanel.classList.toggle('hidden', !isDraw);
  signUploadPanel.classList.toggle('hidden', isDraw);
  clearSignBtn.classList.toggle('hidden', !isDraw);
}

function refreshSignHistory() {
  renderAssetHistoryGrid(signHistoryGrid, SIGN_HISTORY_KEY, (dataUrl) => {
    signModal.classList.add('hidden');
    insertOverlayPngObject(dataUrl, { x: 140, y: 260, w: 180, historyLabel: 'Tempel TTD dari riwayat' });
  });
}

signPadCanvas.addEventListener('mousedown', (e) => {
  isSigning = true;
  hasDrawnSign = true;
  const rect = signPadCanvas.getBoundingClientRect();
  const scaleX = signPadCanvas.width / Math.max(1, rect.width);
  const scaleY = signPadCanvas.height / Math.max(1, rect.height);
  signCtx.beginPath();
  signCtx.moveTo((e.clientX - rect.left) * scaleX, (e.clientY - rect.top) * scaleY);
});
signPadCanvas.addEventListener('mousemove', (e) => {
  if (!isSigning) return;
  const rect = signPadCanvas.getBoundingClientRect();
  const scaleX = signPadCanvas.width / Math.max(1, rect.width);
  const scaleY = signPadCanvas.height / Math.max(1, rect.height);
  signCtx.lineTo((e.clientX - rect.left) * scaleX, (e.clientY - rect.top) * scaleY);
  signCtx.stroke();
});
window.addEventListener('mouseup', () => { isSigning = false; });

signTabDraw.addEventListener('click', () => setSignTab('draw'));
signTabUpload.addEventListener('click', () => setSignTab('upload'));

signPngInput.addEventListener('change', async (e) => {
  const file = e.target.files && e.target.files[0];
  if (!file) return;
  try {
    uploadedSignPng = await readPngDataUrl(file);
    signUploadPreview.src = uploadedSignPng;
    signUploadPreview.classList.remove('hidden');
  } catch (err) {
    uploadedSignPng = null;
    signUploadPreview.classList.add('hidden');
    editorStatus.textContent = err.message;
  }
  signPngInput.value = '';
});

document.getElementById('toolSignBtn').addEventListener('click', () => {
  signCtx.clearRect(0, 0, signPadCanvas.width, signPadCanvas.height);
  hasDrawnSign = false;
  uploadedSignPng = null;
  signUploadPreview.src = '';
  signUploadPreview.classList.add('hidden');
  setSignTab('draw');
  refreshSignHistory();
  signModal.classList.remove('hidden');
});

clearSignBtn.addEventListener('click', () => {
  signCtx.clearRect(0, 0, signPadCanvas.width, signPadCanvas.height);
  hasDrawnSign = false;
});
document.getElementById('clearSignHistoryBtn').addEventListener('click', () => {
  saveAssetHistory(SIGN_HISTORY_KEY, []);
  refreshSignHistory();
});
document.getElementById('cancelSignBtn').addEventListener('click', () => signModal.classList.add('hidden'));

document.getElementById('applySignBtn').addEventListener('click', () => {
  let dataUrl = null;
  if (signMode === 'upload') {
    if (!uploadedSignPng) {
      editorStatus.textContent = 'Pilih file PNG tanda tangan terlebih dahulu.';
      return;
    }
    dataUrl = uploadedSignPng;
  } else {
    if (!hasDrawnSign) {
      editorStatus.textContent = 'Goreskan tanda tangan atau pilih tab Upload PNG.';
      return;
    }
    dataUrl = signPadCanvas.toDataURL('image/png');
  }

  pushAssetHistory(SIGN_HISTORY_KEY, dataUrl);
  signModal.classList.add('hidden');
  insertOverlayPngObject(dataUrl, {
    x: 140,
    y: 260,
    w: 180,
    historyLabel: signMode === 'upload' ? 'Upload TTD PNG' : 'Tambahkan TTD'
  });
});

// --- STEMPEL (Hanya Upload PNG + History) ---
const stampModal = document.getElementById('stampModal');
const stampPngInput = document.getElementById('stampPngInput');
const stampUploadPreview = document.getElementById('stampUploadPreview');
const stampHistoryGrid = document.getElementById('stampHistoryGrid');
let uploadedStampPng = null;

function refreshStampHistory() {
  renderAssetHistoryGrid(stampHistoryGrid, STAMP_HISTORY_KEY, (dataUrl) => {
    stampModal.classList.add('hidden');
    insertOverlayPngObject(dataUrl, { x: 160, y: 180, w: 150, historyLabel: 'Tempel stempel PNG dari riwayat' });
  });
}

stampPngInput.addEventListener('change', async (e) => {
  const file = e.target.files && e.target.files[0];
  if (!file) return;
  try {
    uploadedStampPng = await readPngDataUrl(file);
    stampUploadPreview.src = uploadedStampPng;
    stampUploadPreview.classList.remove('hidden');
  } catch (err) {
    uploadedStampPng = null;
    stampUploadPreview.classList.add('hidden');
    editorStatus.textContent = err.message;
  }
  stampPngInput.value = '';
});

document.getElementById('toolStampBtn').addEventListener('click', () => {
  uploadedStampPng = null;
  stampUploadPreview.src = '';
  stampUploadPreview.classList.add('hidden');
  refreshStampHistory();
  stampModal.classList.remove('hidden');
});

document.getElementById('clearStampHistoryBtn').addEventListener('click', () => {
  saveAssetHistory(STAMP_HISTORY_KEY, []);
  refreshStampHistory();
});
document.getElementById('cancelStampBtn').addEventListener('click', () => stampModal.classList.add('hidden'));

document.getElementById('applyStampBtn').addEventListener('click', () => {
  if (!uploadedStampPng) {
    editorStatus.textContent = 'Stempel hanya mendukung upload file PNG (.png).';
    return;
  }
  pushAssetHistory(STAMP_HISTORY_KEY, uploadedStampPng);
  stampModal.classList.add('hidden');
  insertOverlayPngObject(uploadedStampPng, {
    x: 160,
    y: 180,
    w: 150,
    historyLabel: 'Upload stempel PNG'
  });
});
document.getElementById('saveEditedPdfBtn').addEventListener('click', async () => {
  editorStatus.textContent = 'Sedang menyimpan perubahan ke PDF...';
  const paperChoice = document.getElementById('editorPaperSize').value;
  try {
    const srcDoc = await PDFDocument.load(editorPdfBytes);
    const outDoc = await PDFDocument.create();
    const fonts = {
      Helvetica: await outDoc.embedFont(StandardFonts.Helvetica),
      HelveticaBold: await outDoc.embedFont(StandardFonts.HelveticaBold),
      HelveticaItalic: await outDoc.embedFont(StandardFonts.HelveticaOblique),
      TimesRoman: await outDoc.embedFont(StandardFonts.TimesRoman),
      TimesRomanBold: await outDoc.embedFont(StandardFonts.TimesRomanBold),
      Courier: await outDoc.embedFont(StandardFonts.Courier),
      CourierBold: await outDoc.embedFont(StandardFonts.CourierBold)
    };
    const activePages = getActivePages();
    for (let i = 0; i < activePages.length; i++) {
      const meta = activePages.at(i);
      let workingPage = null;
      if (meta.isBlank) {
        workingPage = outDoc.addPage(PageSizes.A4);
        outDoc.removePage(outDoc.getPageCount() - 1);
      } else {
        const copiedList = await outDoc.copyPages(srcDoc, [meta.origIndex]);
        workingPage = copiedList.at(0);
        const currentRot = workingPage.getRotation().angle;
        workingPage.setRotation(degrees((currentRot + meta.rotation) % 360));
      }
      const origSize = workingPage.getSize();
      const rotAngle = workingPage.getRotation().angle;
      const isRotated90 = (rotAngle % 180) !== 0;
      const visualW = isRotated90 ? origSize.height : origSize.width;
      const visualH = isRotated90 ? origSize.width : origSize.height;

      for (const obj of meta.objects) {
        const pdfX = obj.x / editorRenderScale;
        const pdfYTop = obj.y / editorRenderScale;
        if (obj.type === 'text') {
          const pdfFontSize = obj.size / editorRenderScale;
          const hex = obj.color.replace('#', '');
          const r = parseInt(hex.substring(0, 2), 16) / 255;
          const g = parseInt(hex.substring(2, 4), 16) / 255;
          const b = parseInt(hex.substring(4, 6), 16) / 255;
          const baseFontName = obj.font || 'Helvetica';
          const fontKey = obj.bold ? (baseFontName + 'Bold') : (obj.italic && baseFontName === 'Helvetica' ? 'HelveticaItalic' : baseFontName);
          const chosenFont = fonts[fontKey] || fonts.Helvetica;

          workingPage.drawText(obj.text, {
            x: pdfX,
            y: origSize.height - pdfYTop - pdfFontSize,
            size: pdfFontSize,
            font: chosenFont,
            color: rgb(r || 0, g || 0, b || 0),
            rotate: degrees(-(obj.angle || 0))
          });
          if (obj.underline) {
            const textW = chosenFont.widthOfTextAtSize(obj.text, pdfFontSize);
            workingPage.drawLine({
              start: { x: pdfX, y: origSize.height - pdfYTop - pdfFontSize - 2 },
              end: { x: pdfX + textW, y: origSize.height - pdfYTop - pdfFontSize - 2 },
              thickness: 1,
              color: rgb(r || 0, g || 0, b || 0)
            });
          }
        } else if (obj.type === 'image') {
          const pdfW = obj.w / editorRenderScale;
          const pdfH = obj.h / editorRenderScale;
          const base64 = obj.dataUrl.split(',').at(1);
          const bin = atob(base64);
          const bytes = new Uint8Array(bin.length);
          for (let k = 0; k < bin.length; k++) bytes[k] = bin.charCodeAt(k);
          const embeddedImg = obj.dataUrl.startsWith('data:image/jpeg')
            ? await outDoc.embedJpg(bytes)
            : await outDoc.embedPng(bytes);
          workingPage.drawImage(embeddedImg, {
            x: pdfX,
            y: origSize.height - pdfYTop - pdfH,
            width: pdfW,
            height: pdfH,
            rotate: degrees(-(obj.angle || 0))
          });
        }
      }

      if (paperChoice !== 'original') {
        let targetDim = [visualW, visualH];
        if (paperChoice === 'a4-portrait') targetDim = PageSizes.A4;
        else if (paperChoice === 'a4-landscape') targetDim = [PageSizes.A4.at(1), PageSizes.A4.at(0)];
        else if (paperChoice === 'letter') targetDim = PageSizes.Letter;
        else if (paperChoice === 'legal') targetDim = PageSizes.Legal;
        const targetW = targetDim.at(0);
        const targetH = targetDim.at(1);
        const embeddedEdited = await outDoc.embedPage(workingPage);
        const resizedPage = outDoc.addPage([targetW, targetH]);
        const scale = Math.min(targetW / visualW, targetH / visualH);
        const drawW = visualW * scale;
        const drawH = visualH * scale;
        resizedPage.drawPage(embeddedEdited, {
          x: (targetW - drawW) / 2,
          y: (targetH - drawH) / 2,
          width: drawW,
          height: drawH
        });
      } else {
        outDoc.addPage(workingPage);
      }
    }
    const savedBytes = await outDoc.save();
    const blob = new Blob([savedBytes], { type: 'application/pdf' });
    triggerDownload(blob, selectedFile.name.replace(/\.pdf$/i, '_edited.pdf'));
    editorStatus.textContent = 'Berhasil! File PDF hasil editan otomatis diunduh.';
  } catch (err) {
    console.error(err);
    editorStatus.textContent = 'Gagal menyimpan PDF: ' + err.message;
  }
});

async function convertPdfToWord(file) {
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const docChildren = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    const lineMap = {};
    textContent.items.forEach(item => {
      if (!item.str || !item.str.trim()) return;
      const y = Math.round(item.transform.at(5) / 5) * 5;
      if (!lineMap[y]) lineMap[y] = [];
      lineMap[y].push({ x: item.transform.at(4), text: item.str });
    });
    Object.keys(lineMap).sort((a, b) => Number(b) - Number(a)).forEach(y => {
      const text = lineMap[y].sort((a, b) => a.x - b.x).map(it => it.text).join(' ');
      docChildren.push(new docx.Paragraph({
        children: [new docx.TextRun({ text: text, size: 22, font: 'Times New Roman' })],
        spacing: { after: 100 }
      }));
    });
    if (i < pdf.numPages) {
      docChildren.push(new docx.Paragraph({ children: [new docx.PageBreak()] }));
    }
  }
  const doc = new docx.Document({ sections: [{ children: docChildren }] });
  const blob = await docx.Packer.toBlob(doc);
  triggerDownload(blob, file.name.replace(/\.pdf$/i, '.docx'));
}

async function convertPdfToExcel(file) {
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const allRows = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    const lineMap = {};
    textContent.items.forEach(item => {
      if (!item.str || !item.str.trim()) return;
      const y = Math.round(item.transform.at(5) / 5) * 5;
      if (!lineMap[y]) lineMap[y] = [];
      lineMap[y].push({ x: item.transform.at(4), text: item.str.trim() });
    });
    Object.keys(lineMap).sort((a, b) => Number(b) - Number(a)).forEach(y => {
      const cells = lineMap[y].sort((a, b) => a.x - b.x).map(it => it.text);
      allRows.push(cells);
    });
  }
  const worksheet = XLSX.utils.aoa_to_sheet(allRows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Halaman 1');
  XLSX.writeFile(workbook, file.name.replace(/\.pdf$/i, '.xlsx'));
}

async function convertWordToPdf(file) {
  if (!file.name.toLowerCase().endsWith('.docx')) throw new Error('Format file harus .docx');
  const arrayBuffer = await file.arrayBuffer();
  const result = await mammoth.convertToHtml({ arrayBuffer });
  const wrapper = document.createElement('div');
  wrapper.style.cssText = 'position:fixed;top:0;left:0;width:794px;padding:36px 42px;background:#fff;color:#000;font-family:Calibri,Arial,sans-serif;font-size:10.5pt;line-height:1.4;z-index:-9999;';
  const styleEl = document.createElement('style');
  styleEl.textContent = '.docx-render table{width:100%;border-collapse:collapse;margin:8px 0;}.docx-render td,.docx-render th{border:1px solid #000;padding:5px 8px;vertical-align:top;}';
  const contentDiv = document.createElement('div');
  contentDiv.className = 'docx-render';
  contentDiv.innerHTML = result.value || '(Dokumen kosong)';
  wrapper.appendChild(styleEl);
  wrapper.appendChild(contentDiv);
  document.body.appendChild(wrapper);
  try {
    await new Promise(r => setTimeout(r, 150));
    const canvas = await html2canvas(wrapper, { scale: 2, useCORS: true, backgroundColor: '#ffffff', width: 794, windowWidth: 794 });
    const imgData = canvas.toDataURL('image/jpeg', 0.98);
    const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
    const pdfW = pdf.internal.pageSize.getWidth();
    const pdfH = pdf.internal.pageSize.getHeight();
    const imgH = (canvas.height * pdfW) / canvas.width;
    let hLeft = imgH;
    let pos = 0;
    pdf.addImage(imgData, 'JPEG', 0, pos, pdfW, imgH);
    hLeft -= pdfH;
    while (hLeft > 2) {
      pos = hLeft - imgH;
      pdf.addPage();
      pdf.addImage(imgData, 'JPEG', 0, pos, pdfW, imgH);
      hLeft -= pdfH;
    }
    pdf.save(file.name.replace(/\.docx$/i, '.pdf'));
  } finally {
    document.body.removeChild(wrapper);
  }
}

async function convertExcelToPdf(file) {
  const arrayBuffer = await file.arrayBuffer();
  const workbook = XLSX.read(arrayBuffer, { type: 'array' });
  const firstSheetName = workbook.SheetNames.at(0);
  const firstSheet = workbook.Sheets[firstSheetName];
  const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });
  let maxActiveCol = 1;
  rows.forEach(r => {
    for (let c = r.length - 1; c >= 0; c--) {
      if (String(r[c]).trim() !== '') {
        if (c + 1 > maxActiveCol) maxActiveCol = c + 1;
        break;
      }
    }
  });
  const wrapper = document.createElement('div');
  wrapper.style.cssText = 'position:fixed;top:0;left:0;background:#fff;padding:24px;z-index:-9999;display:inline-block;';
  const styleEl = document.createElement('style');
  styleEl.textContent = '.xl-t{border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:10pt;}.xl-t td{padding:5px 10px;white-space:nowrap;}.xl-b{border:1px solid #000;}';
  const table = document.createElement('table');
  table.className = 'xl-t';
  rows.forEach(row => {
    const tr = document.createElement('tr');
    for (let c = 0; c < maxActiveCol; c++) {
      const td = document.createElement('td');
      const val = String(row[c] ?? '').trim();
      td.textContent = val;
      if (val !== '') td.className = 'xl-b';
      tr.appendChild(td);
    }
    table.appendChild(tr);
  });
  wrapper.appendChild(styleEl);
  wrapper.appendChild(table);
  document.body.appendChild(wrapper);
  try {
    await new Promise(r => setTimeout(r, 120));
    const fullW = Math.max(wrapper.scrollWidth, 650);
    const canvas = await html2canvas(wrapper, { scale: 2, backgroundColor: '#ffffff', width: fullW, windowWidth: fullW });
    const imgData = canvas.toDataURL('image/jpeg', 0.98);
    const isWide = fullW > 750;
    const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: isWide ? 'landscape' : 'portrait' });
    const margin = 12;
    const pdfW = pdf.internal.pageSize.getWidth() - margin * 2;
    const imgH = (canvas.height * pdfW) / canvas.width;
    pdf.addImage(imgData, 'JPEG', margin, 16, pdfW, imgH);
    pdf.save(file.name.replace(/\.xlsx?$/i, '.pdf'));
  } finally {
    document.body.removeChild(wrapper);
  }
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    try { document.body.removeChild(a); } catch (_) {}
    try { URL.revokeObjectURL(url); } catch (_) {}
  }, 4000);
}

// =========================================================
// MULTI-BAHASA (INDONESIA, ENGLISH, CHINA, TAIWAN)
// =========================================================
const langSwitcher = document.getElementById('langSwitcher');

function applyAppLanguage(lang) {
  const dict = TRANSLATIONS[lang] || TRANSLATIONS.id;
  localStorage.setItem('pdfast_lang', lang);
  if (langSwitcher) langSwitcher.value = lang;
  const setText = (sel, val) => { const el = document.querySelector(sel); if (el && val) el.textContent = val; };
  setText('#offlineBadge', dict.badge);
  setText('.hero h1', dict.heroTitle);
  setText('.hero p', dict.heroSub);
  document.querySelectorAll('.card').forEach(card => {
    const item = dict.cards[card.dataset.mode];
    if (item) {
      const h3 = card.querySelector('h3');
      const p = card.querySelector('p');
      if (h3) h3.textContent = item.title;
      if (p) p.textContent = item.desc;
    }
  });
  setText('#backBtn', dict.backAll);
  setText('#selectFileBtn', dict.selectFile);
  setText('#dropZone p', dict.dropHint);
  setText('#mergeOptions h4', dict.mergeOrder);
  setText('#addMoreMergeBtn', dict.addMorePdf);
  setText('label[for="splitModeSelect"]', dict.splitMode);
  setText('label[for="pageRangeInput"]', dict.pageRangeLabel);
  setText('label[for="compressLevelSelect"]', dict.compressLevel);
  setText('label[for="pageSizeSelect"]', dict.paperTarget);
  setText('#convertBtn', dict.processBtn);
  setText('#editorBackBtn', dict.backHome);
  setText('#saveEditedPdfBtn', dict.savePdf);
  setText('#toolDetectTextBtn span:last-child', dict.toolEditText);
  setText('#toolAddTextBtn span:last-child', dict.toolAddText);
  setText('#toolAddImgBtn span:last-child', dict.toolAddImage);
  setText('#toolSignBtn span:last-child', dict.toolSign);
  setText('#toolStampBtn span:last-child', dict.toolStamp);
  const edPaper = document.getElementById('editorPaperSize');
  if (edPaper && edPaper.options.length >= 5) {
    edPaper.options.item(0).textContent = dict.paperOrig;
    edPaper.options.item(1).textContent = dict.paperA4P;
    edPaper.options.item(2).textContent = dict.paperA4L;
    edPaper.options.item(3).textContent = dict.paperLetter;
    edPaper.options.item(4).textContent = dict.paperLegal;
  }
  const leftSb = document.querySelector('.studio-sidebar-left');
  const rightSb = document.querySelector('.studio-sidebar-right');
  setText('#toggleLeftSidebarBtn', leftSb && leftSb.classList.contains('sidebar-collapsed') ? dict.panelLeftShow : dict.panelLeftHide);
  setText('#toggleRightSidebarBtn', rightSb && rightSb.classList.contains('sidebar-collapsed') ? dict.panelRightShow : dict.panelRightHide);
  setText('#undoBtn', dict.undoBtn);
  setText('#redoBtn', dict.redoBtn);
  setText('#toolRotateBtn', dict.rotateBtn);
  setText('#editorStatus', dict.footerHint);
  setText('.sidebar-top-bar span', dict.pagesTitle);
  setText('#inspectorEmpty h4', dict.editPdfTitle);
  setText('#inspectorEmpty .info-banner span:last-child', dict.editPdfHint);
  setText('#inspectorProps h4', dict.textStylesTitle);
  setText('#propFontRow .prop-group:first-child label', dict.fontLabel);
  setText('#propFontRow .prop-group:last-child label', dict.sizeLabel);
  setText('#propColorBox label', dict.colorLabel);
  setText('#propSizeBox label', dict.widthLabel);
  setText('.history-header span:first-child', dict.historyTitle);
  setText('.history-empty', dict.historyEmpty);
  document.querySelectorAll('.thumb-insert-btn').forEach(b => { b.textContent = dict.insertPageBtn; });
  document.querySelectorAll('.thumb-num').forEach((n, i) => { n.textContent = dict.pagePrefix + (i + 1); });
  document.querySelectorAll('.thumb-del-btn').forEach(b => { b.textContent = dict.delPageBtn; });
}

if (langSwitcher) {
  langSwitcher.addEventListener('change', (e) => {
    applyAppLanguage(e.target.value);
  });
}

const savedLang = localStorage.getItem('pdfast_lang') || 'id';
applyAppLanguage(savedLang);

// =========================================================
initSplitStudioEvents();

function syncLangSwitcherVisibility() {
  const ls = document.getElementById('langSwitcher');
  const tv = document.getElementById('toolsView');
  if (!ls || !tv) return;
  const isHomeVisible = !tv.classList.contains('hidden');
  ls.style.display = isHomeVisible ? 'inline-block' : 'none';
}

const homeObserver = new MutationObserver(syncLangSwitcherVisibility);
const toolsEl = document.getElementById('toolsView');
if (toolsEl) {
  homeObserver.observe(toolsEl, { attributes: true, attributeFilter: ['class'] });
}
syncLangSwitcherVisibility();

// === HANDLER STRICT MANUAL DOWNLOAD (HANYA SAAT TOMBOL MERAH DIKLIK) ===
(function initStrictManualCompress() {
  const levelSelect  = document.getElementById('compressLevelSelect');
  const radioCards   = Array.from(document.querySelectorAll('#compressLevelCards .compress-level-card'));
  const actionBtn    = document.getElementById('compressActionBtn');
  const fileInputEl  = document.getElementById('fileInput');
  const resizePanel  = document.getElementById('resizeOptions');
  const backBtn      = document.getElementById('backBtn');
  const toolsView    = document.getElementById('toolsView');
  const beforeImg    = document.getElementById('compressBeforeImg');
  const beforeEmpty  = document.getElementById('compressBeforeEmpty');
  const beforeSizeEl = document.getElementById('compressBeforeSize');
  const beforeNameEl = document.getElementById('compressBeforeName');
  const beforeMetaEl = document.getElementById('compressBeforeMeta');
  const afterImg     = document.getElementById('compressAfterImg');
  const afterEmpty   = document.getElementById('compressAfterEmpty');
  const afterBadgeEl = document.getElementById('compressAfterBadge');
  const afterSizeEl  = document.getElementById('compressAfterSize');

  const EST_RATIO = { extreme: 0.32, medium: 0.56, low: 0.80 };

  function syncStudioState() {
    const open = !!(resizePanel && !resizePanel.classList.contains('hidden'));
    const hasFile = !!selectedFile;
    document.body.classList.toggle('pdfast-studio-active', open && hasFile);
    document.body.classList.toggle('pdfast-studio-ready', open && hasFile);
  }

  function showEstimatedPreview() {
    if (!selectedFile) return;
    const lvl = levelSelect?.value || 'medium';
    const ratio = EST_RATIO[lvl] || 0.56;
    const estBytes = Math.max(1024, Math.round(selectedFile.size * ratio));
    const pct = (((selectedFile.size - estBytes) / Math.max(1, selectedFile.size)) * 100).toFixed(0);

    if (afterBadgeEl) afterBadgeEl.textContent = '~' + formatKb(estBytes) + ' (-' + pct + '% Estimasi)';
    if (afterSizeEl) afterSizeEl.textContent = formatKb(estBytes) + ' (Estimasi)';
    if (actionBtn) {
      actionBtn.disabled = false;
      actionBtn.innerHTML = '<span>Compress & Download PDF</span><span class="compress-cta-arrow">↓</span>';
    }
  }

  // Saat kartu level diklik: hanya ubah pilihan & estimasi ukuran (TIDAK download)
  radioCards.forEach(card => {
    card.addEventListener('click', () => {
      const lvl = card.dataset.level || 'medium';
      if (levelSelect) levelSelect.value = lvl;
      radioCards.forEach(c => {
        const active = c === card;
        c.classList.toggle('is-active', active);
        const r = c.querySelector('input[type="radio"]');
        if (r) r.checked = active;
      });
      window.__pdfastReadyPdf = null;
      showEstimatedPreview();
    });
  });

  // Saat file dipilih: hanya tampilkan gambar Before & estimasi After (TIDAK download)
  fileInputEl?.addEventListener('change', () => {
    window.__pdfastReadyPdf = null;
    setTimeout(async () => {
      if (selectedFile && currentMode === 'resize-pdf') {
        syncStudioState();
        if (beforeSizeEl) beforeSizeEl.textContent = formatKb(selectedFile.size);
        if (beforeNameEl) beforeNameEl.textContent = selectedFile.name;
        if (beforeMetaEl) beforeMetaEl.textContent = formatKb(selectedFile.size) + ' (Asli)';
        showEstimatedPreview();
        try {
          const buf = await selectedFile.arrayBuffer();
          const bUrl = await renderPdfFirstPageDataUrl(buf, 0.85, 0.88);
          if (beforeImg && bUrl) {
            beforeImg.src = bUrl;
            beforeImg.style.display = 'block';
            beforeImg.classList.add('has-src');
            if (beforeEmpty) beforeEmpty.style.display = 'none';
          }
          if (afterImg && bUrl) {
            afterImg.src = bUrl;
            afterImg.style.display = 'block';
            afterImg.classList.add('has-src');
            if (afterEmpty) afterEmpty.style.display = 'none';
          }
        } catch (_) {}
      }
    }, 100);
  });

  // HANYA ketika tombol merah diklik: lakukan kompresi nyata & langsung unduh
  actionBtn?.addEventListener('click', async (e) => {
    e.preventDefault();
    e.stopImmediatePropagation();
    if (!selectedFile) return;

    actionBtn.disabled = true;
    actionBtn.innerHTML = '<span>Mengompres PDF...</span>';

    try {
      await resizeAndCompressPdf(selectedFile);
      const rec = window.__pdfastReadyPdf || compressedPreviewState;
      if (rec && rec.blob) {
        const pct = (((selectedFile.size - rec.blob.size) / Math.max(1, selectedFile.size)) * 100).toFixed(0);
        const sign = Number(pct) >= 0 ? '-' + pct + '%' : '+' + Math.abs(Number(pct)) + '%';
        if (afterBadgeEl) afterBadgeEl.textContent = formatKb(rec.blob.size) + ' (' + sign + ' Penghematan)';
        if (afterSizeEl) afterSizeEl.textContent = formatKb(rec.blob.size);
        triggerDownload(rec.blob, rec.filename);
        statusMsg.textContent = 'Selesai! File ' + rec.filename + ' terunduh.';
      }
    } finally {
      actionBtn.disabled = false;
      actionBtn.innerHTML = '<span>Download Hasil Kompres</span><span class="compress-cta-arrow">↓</span>';
    }
  }, true);

  backBtn?.addEventListener('click', () => {
    document.body.classList.remove('pdfast-studio-active', 'pdfast-studio-ready');
  });
  toolsView?.addEventListener('click', () => {
    document.body.classList.remove('pdfast-studio-active', 'pdfast-studio-ready');
  });
})();
