// Konfigurasi worker lokal untuk PDF.js
pdfjsLib.GlobalWorkerOptions.workerSrc = chrome.runtime.getURL('libs/pdf.worker.min.js');

document.getElementById('convertBtn').addEventListener('click', async () => {
  const fileInput = document.getElementById('fileInput');
  const mode = document.getElementById('mode').value;
  const status = document.getElementById('status');

  if (!fileInput.files.length) {
    status.textContent = 'Silakan pilih file terlebih dahulu.';
    return;
  }

  const file = fileInput.files[0];
  status.textContent = 'Sedang memproses...';

  try {
    if (mode === 'pdf-to-word') {
      await convertPdfToWord(file);
    } else if (mode === 'word-to-pdf') {
      await convertWordToPdf(file);
    } else if (mode === 'pdf-to-excel') {
      await convertPdfToExcel(file);
    } else if (mode === 'excel-to-pdf') {
      await convertExcelToPdf(file);
    }
    status.textContent = 'Selesai! File otomatis terunduh.';
  } catch (err) {
    console.error(err);
    status.textContent = 'Gagal mengonversi: ' + err.message;
  }
});

// 1. PDF ke Word (.docx)
async function convertPdfToWord(file) {
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const paragraphs = [];

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    const pageText = textContent.items.map(item => item.str).join(' ');
    
    paragraphs.push(new docx.Paragraph({
      children: [new docx.TextRun(pageText)],
    }));
  }

  const doc = new docx.Document({ sections: [{ children: paragraphs }] });
  const blob = await docx.Packer.toBlob(doc);
  downloadBlob(blob, file.name.replace(/\.pdf$/i, '.docx'));
}

// 2. Word (.docx) ke PDF
async function convertWordToPdf(file) {
  const arrayBuffer = await file.arrayBuffer();
  const result = await mammoth.convertToHtml({ arrayBuffer });
  
  const container = document.createElement('div');
  container.innerHTML = result.value;
  container.style.padding = '20px';

  await html2pdf().from(container).save(file.name.replace(/\.docx$/i, '.pdf'));
}

// 3. PDF ke Excel (.xlsx) - Ekstraksi baris sederhana
async function convertPdfToExcel(file) {
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const rows = [];

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    // Mengelompokkan teks berdasarkan koordinat Y (baris)
    const lineMap = {};
    textContent.items.forEach(item => {
      const y = Math.round(item.transform[5]);
      if (!lineMap[y]) lineMap[y] = [];
      lineMap[y].push(item.str);
    });
    Object.keys(lineMap).sort((a, b) => b - a).forEach(y => {
      rows.push(lineMap[y]);
    });
  }

  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Hasil PDF');
  XLSX.writeFile(workbook, file.name.replace(/\.pdf$/i, '.xlsx'));
}

// 4. Excel (.xlsx) ke PDF
async function convertExcelToPdf(file) {
  const arrayBuffer = await file.arrayBuffer();
  const workbook = XLSX.read(arrayBuffer, { type: 'array' });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  const htmlTable = XLSX.utils.sheet_to_html(firstSheet);

  const container = document.createElement('div');
  container.innerHTML = htmlTable;
  await html2pdf().from(container).save(file.name.replace(/\.xlsx$/i, '.pdf'));
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}
