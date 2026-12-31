import * as pdfjsLib from 'pdfjs-dist';
import * as docx from 'docx';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import html2pdf from 'html2pdf.js';

// Muat worker PDF.js dari aset lokal ekstensi
pdfjsLib.GlobalWorkerOptions.workerSrc = chrome.runtime.getURL('assets/pdf.worker.min.mjs');

let currentMode = '';
let selectedFile = null;

const toolsView = document.getElementById('toolsView');
const workspaceView = document.getElementById('workspaceView');
const toolTitle = document.getElementById('toolTitle');
const toolDesc = document.getElementById('toolDesc');
const fileInput = document.getElementById('fileInput');
const dropZone = document.getElementById('dropZone');
const fileNameDisplay = document.getElementById('fileNameDisplay');
const convertBtn = document.getElementById('convertBtn');
const statusMsg = document.getElementById('statusMsg');

// Navigasi Kartu Fitur
document.querySelectorAll('.card').forEach(card => {
  card.addEventListener('click', () => {
    currentMode = card.dataset.mode;
    fileInput.accept = card.dataset.accept;
    toolTitle.textContent = card.querySelector('h3').textContent;
    toolDesc.textContent = card.querySelector('p').textContent;
    
    resetWorkspace();
    toolsView.classList.add('hidden');
    workspaceView.classList.remove('hidden');
  });
});

document.getElementById('backBtn').addEventListener('click', () => {
  workspaceView.classList.add('hidden');
  toolsView.classList.remove('hidden');
});

// Pemilih File & Drag-and-Drop
document.getElementById('selectFileBtn').addEventListener('click', () => fileInput.click());

fileInput.addEventListener('change', (e) => {
  if (e.target.files.length) handleFileSelect(e.target.files[0]);
});

dropZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropZone.classList.add('dragover');
});

dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));

dropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  dropZone.classList.remove('dragover');
  if (e.dataTransfer.files.length) handleFileSelect(e.dataTransfer.files[0]);
});

function handleFileSelect(file) {
  selectedFile = file;
  fileNameDisplay.textContent = `📄 ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
  convertBtn.classList.remove('hidden');
  statusMsg.textContent = '';
}

function resetWorkspace() {
  selectedFile = null;
  fileInput.value = '';
  fileNameDisplay.textContent = '';
  convertBtn.classList.add('hidden');
  statusMsg.textContent = '';
}

// Eksekusi Konversi
convertBtn.addEventListener('click', async () => {
  if (!selectedFile) return;
  convertBtn.disabled = true;
  statusMsg.textContent = '⏳ Sedang mengonversi di perangkat Anda...';

  try {
    if (currentMode === 'pdf-to-word') await convertPdfToWord(selectedFile);
    else if (currentMode === 'pdf-to-excel') await convertPdfToExcel(selectedFile);
    else if (currentMode === 'word-to-pdf') await convertWordToPdf(selectedFile);
    else if (currentMode === 'excel-to-pdf') await convertExcelToPdf(selectedFile);
    
    statusMsg.textContent = '✅ Berhasil! File otomatis diunduh.';
  } catch (err) {
    console.error(err);
    statusMsg.textContent = `❌ Terjadi kesalahan: ${err.message}`;
  } finally {
    convertBtn.disabled = false;
  }
});

// 1. PDF -> Word (.docx)
async function convertPdfToWord(file) {
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const paragraphs = [];

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    const lines = groupTextByLine(textContent.items);

    lines.forEach(line => {
      paragraphs.push(new docx.Paragraph({
        children: [new docx.TextRun(line.join(' '))],
        spacing: { after: 120 }
      }));
    });
  }

  const doc = new docx.Document({ sections: [{ children: paragraphs }] });
  const blob = await docx.Packer.toBlob(doc);
  triggerDownload(blob, file.name.replace(/\.pdf$/i, '.docx'));
}

// 2. PDF -> Excel (.xlsx)
async function convertPdfToExcel(file) {
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const allRows = new Array();

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    const structuredRows = extractStructuredRows(textContent.items);
    allRows.push(...structuredRows);
  }

  const worksheet = XLSX.utils.aoa_to_sheet(allRows);

  // Hitung lebar otomatis untuk setiap kolom (kecuali baris judul tunggal)
  const colWidths = new Array();
  allRows.forEach(row => {
    if (row.length <= 1) return;
    row.forEach((cell, colIdx) => {
      const len = String(cell || '').length + 4;
      if (!colWidths[colIdx] || len > colWidths[colIdx]) {
        colWidths[colIdx] = len;
      }
    });
  });
  worksheet['!cols'] = colWidths.map(w => ({ wch: w || 12 }));

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Halaman 1');
  XLSX.writeFile(workbook, file.name.replace(/\.pdf$/i, '.xlsx'));
}


// 3. Word (.docx) -> PDF
async function convertWordToPdf(file) {
  const arrayBuffer = await file.arrayBuffer();
  const result = await mammoth.convertToHtml({ arrayBuffer });
  const wrapper = document.createElement('div');
  wrapper.style.padding = '24px';
  wrapper.style.lineHeight = '1.6';
  wrapper.innerHTML = result.value;

  await html2pdf().set({
    margin: 10,
    filename: file.name.replace(/\.docx$/i, '.pdf'),
    html2canvas: { scale: 2 },
    jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
  }).from(wrapper).save();
}

// 4. Excel (.xlsx) -> PDF
async function convertExcelToPdf(file) {
  const arrayBuffer = await file.arrayBuffer();
  const workbook = XLSX.read(arrayBuffer, { type: 'array' });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  const htmlTable = XLSX.utils.sheet_to_html(firstSheet);

  const wrapper = document.createElement('div');
  wrapper.style.padding = '16px';
  wrapper.innerHTML = `<style>table{border-collapse:collapse;width:100%;font-size:11px;}td,th{border:1px solid #999;padding:5px;}</style>${htmlTable}`;

  await html2pdf().set({
    margin: 10,
    filename: file.name.replace(/\.xlsx?$/i, '.pdf'),
    html2canvas: { scale: 2 },
    jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' }
  }).from(wrapper).save();
}

// Helper: Mengelompokkan teks berdasarkan koordinat Y & mengurutkan X
function groupTextByLine(items) {
  const lineMap = {};
  items.forEach(item => {
    if (!item.str.trim()) return;
    const y = Math.round(item.transform[5] / 5) * 5; // Toleransi 5px per baris
    if (!lineMap[y]) lineMap[y] = [];
    lineMap[y].push({ x: item.transform[4], text: item.str });
  });

  return Object.keys(lineMap)
    .sort((a, b) => Number(b) - Number(a))
    .map(y => lineMap[y].sort((a, b) => a.x - b.x).map(item => item.text));
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}
