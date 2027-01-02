import * as pdfjsLib from 'pdfjs-dist';
import { Document, Packer, Paragraph, TextRun, AlignmentType } from 'docx';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import html2pdf from 'html2pdf.js';

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function runOfficeConversion(mode, file, passedStatusEl) {
  const statusEl = passedStatusEl || document.getElementById('statusText') || document.getElementById('status') || { textContent: '' };
  const baseName = file.name.replace(/\.[^.]+$/, '');

  if (mode === 'pdf-to-word') {
    statusEl.textContent = 'Membaca struktur halaman & kolom PDF...';
    const buf = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
    const docChildren = [];

    for (let i = 1; i <= pdf.numPages; i++) {
      statusEl.textContent = 'Mengonversi halaman ' + i + ' dari ' + pdf.numPages + ' ke Word...';
      const page = await pdf.getPage(i);
      const vp = page.getViewport({ scale: 1.0 });
      const midX = vp.width * 0.48;
      const tc = await page.getTextContent();

      const topItems = [], leftItems = [], rightItems = [];
      tc.items.forEach(it => {
        if (!it.str || !it.str.trim()) return;
        const x = it.transform[4];
        const y = it.transform[5];
        const sz = Math.round(Math.hypot(it.transform[2], it.transform[3]) || 11);
        const w = it.width || (it.str.length * 5);
        const entry = { x, y, sz, str: it.str };

        if (y > vp.height * 0.72 && x < midX && (x + w) > midX * 1.15) {
          topItems.push(entry);
        } else if (x < midX) {
          leftItems.push(entry);
        } else {
          rightItems.push(entry);
        }
      });

      const buildParas = (list) => {
        const rows = {};
        list.forEach(it => {
          const k = Math.round(it.y / 4) * 4;
          (rows[k] = rows[k] || []).push(it);
        });
        const ys = Object.keys(rows).map(Number).sort((a, b) => b - a);
        const paras = [];
        let curTxt = '', curSz = 11, prevY = null;

        ys.forEach(y => {
          const line = rows[y].sort((a, b) => a.x - b.x).map(o => o.str).join(' ').replace(/\s+/g, ' ').trim();
          const lineSz = rows[y][0]?.sz || 11;
          if (!line) return;

          if (prevY !== null && (prevY - y) < lineSz * 1.65 && Math.abs(lineSz - curSz) <= 1) {
            curTxt += (curTxt.endsWith('-') ? '' : ' ') + line;
          } else {
            if (curTxt) paras.push({ txt: curTxt, sz: curSz });
            curTxt = line;
            curSz = lineSz;
          }
          prevY = y;
        });
        if (curTxt) paras.push({ txt: curTxt, sz: curSz });

        return paras.map(p => new Paragraph({
          alignment: p.sz >= 13 ? AlignmentType.CENTER : AlignmentType.JUSTIFIED,
          spacing: { after: 120, line: 260 },
          children: [new TextRun({
            text: p.txt,
            font: 'Times New Roman',
            size: Math.max(18, Math.min(36, p.sz * 2)),
            bold: p.sz >= 13
          })]
        }));
      };

      docChildren.push(...buildParas(topItems), ...buildParas(leftItems), ...buildParas(rightItems));
    }

    const doc = new Document({
      sections: [{
        properties: { page: { margin: { top: 720, bottom: 720, left: 720, right: 720 } } },
        children: docChildren.length ? docChildren : [new Paragraph('Tidak ada teks yang ditemukan.')]
      }]
    });
    const blob = await Packer.toBlob(doc);
    triggerDownload(blob, baseName + '_editable.docx');
    statusEl.textContent = 'Selesai! Dokumen Word (.docx) berhasil diunduh.';
    return;
  }

  if (mode === 'pdf-to-excel') {
    statusEl.textContent = 'Mengekstrak seluruh kolom, tabel & karakter ke Excel...';
    const buf = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
    const wb = XLSX.utils.book_new();

    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const tc = await page.getTextContent({ normalizeWhitespace: false });
      const items = [];
      tc.items.forEach(it => {
        if (!it.str || !it.str.trim()) return;
        items.push({ x: it.transform[4], y: it.transform[5], str: it.str.trim() });
      });

      const xs = items.map(it => Math.round(it.x)).sort((a, b) => a - b);
      const anchors = [];
      xs.forEach(x => {
        if (anchors.length === 0 || (x - anchors[anchors.length - 1]) > 18) {
          anchors.push(x);
        }
      });

      const rowMap = {};
      items.forEach(it => {
        const k = Math.round(it.y / 4) * 4;
        (rowMap[k] = rowMap[k] || []).push(it);
      });

      const ys = Object.keys(rowMap).map(Number).sort((a, b) => b - a);
      const aoa = [];
      const colLens = new Array(Math.max(1, anchors.length)).fill(12);

      ys.forEach(y => {
        const rItems = rowMap[y].sort((a, b) => a.x - b.x);
        const cells = new Array(Math.max(1, anchors.length)).fill('');

        rItems.forEach(it => {
          let best = 0, minD = Infinity;
          anchors.forEach((ax, idx) => {
            const d = Math.abs(it.x - ax);
            if (d < minD) { minD = d; best = idx; }
          });
          cells[best] = cells[best] ? (cells[best] + ' ' + it.str) : it.str;

          const vLen = Array.from(cells[best]).reduce((acc, ch) => {
            return acc + (/[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]/.test(ch) ? 2.3 : 1.2);
          }, 0);
          if (vLen + 4 > colLens[best]) {
            colLens[best] = Math.min(70, Math.ceil(vLen + 4));
          }
        });
        aoa.push(cells);
      });

      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = colLens.map(w => ({ wch: w }));
      XLSX.utils.book_append_sheet(wb, ws, 'Halaman_' + i);
    }

    const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    triggerDownload(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), baseName + '_tables.xlsx');
    statusEl.textContent = 'Selesai! File Excel (.xlsx) berhasil diunduh.';
    return;
  }

  if (mode === 'word-to-pdf') {
    statusEl.textContent = 'Merender tata letak & tabel Word ke PDF...';
    const buf = await file.arrayBuffer();
    const res = await mammoth.convertToHtml({ arrayBuffer: buf });

    const backdrop = document.createElement('div');
    backdrop.style.cssText = 'position:fixed;inset:0;background:#ffffff;z-index:99999;overflow:auto;display:flex;justify-content:center;padding:20px;';

    const container = document.createElement('div');
    container.style.cssText = 'width:740px;background:#ffffff;color:#000000;font-family:"Times New Roman",Arial,sans-serif;font-size:12pt;line-height:1.45;';
    container.innerHTML = `<style>
      table { width: 100%; border-collapse: collapse; margin: 10px 0; }
      th, td { border: 1px solid #333333; padding: 6px 8px; text-align: left; color: #000000; background: #ffffff; }
      p { margin: 0 0 8px 0; color: #000000; }
      img { max-width: 100%; height: auto; }
    </style>` + res.value;

    backdrop.appendChild(container);
    document.body.appendChild(backdrop);

    await new Promise(r => setTimeout(r, 120));

    try {
      await html2pdf().set({
        margin: 10,
        filename: baseName + '.pdf',
        image: { type: 'png', quality: 1.0 },
        html2canvas: { scale: 2, backgroundColor: '#ffffff', useCORS: true, logging: false },
        jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
      }).from(container).save();
      statusEl.textContent = 'Selesai! Dokumen Word berhasil dikonversi ke PDF.';
    } finally {
      backdrop.remove();
    }
    return;
  }

  if (mode === 'excel-to-pdf') {
    statusEl.textContent = 'Merender tabel & kolom Excel ke PDF...';
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });

    const backdrop = document.createElement('div');
    backdrop.style.cssText = 'position:fixed;inset:0;background:#ffffff;z-index:99999;overflow:auto;display:flex;justify-content:center;padding:20px;';

    const container = document.createElement('div');
    container.style.cssText = 'width:1020px;background:#ffffff;color:#000000;font-family:Calibri,Arial,"Microsoft YaHei",sans-serif;font-size:10pt;';

    let allTablesHtml = `<style>
      h3 { margin: 12px 0 6px 0; font-size: 12pt; color: #0f172a; }
      table { width: 100%; border-collapse: collapse; margin-bottom: 16px; background: #ffffff; }
      th, td { border: 1px solid #475569; padding: 5px 8px; white-space: nowrap; text-align: left; color: #000000; background: #ffffff; }
      tr:first-child td, tr:first-child th { background: #f1f5f9 !important; font-weight: bold; }
    </style>`;

    wb.SheetNames.forEach(sheetName => {
      const ws = wb.Sheets[sheetName];
      const tableHtml = XLSX.utils.sheet_to_html(ws, { editable: false });
      allTablesHtml += '<h3>' + sheetName + '</h3>' + tableHtml;
    });

    container.innerHTML = allTablesHtml;
    backdrop.appendChild(container);
    document.body.appendChild(backdrop);

    await new Promise(r => setTimeout(r, 120));

    try {
      await html2pdf().set({
        margin: 8,
        filename: baseName + '.pdf',
        image: { type: 'png', quality: 1.0 },
        html2canvas: { scale: 2, backgroundColor: '#ffffff', logging: false },
        jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' }
      }).from(container).save();
      statusEl.textContent = 'Selesai! Lembar kerja Excel berhasil dikonversi ke PDF.';
    } finally {
      backdrop.remove();
    }
  }
}
