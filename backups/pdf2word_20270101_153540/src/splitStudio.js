import * as pdfjsLib from 'pdfjs-dist';
import { PDFDocument } from 'pdf-lib';
import JSZip from 'jszip';

let srcBytes = null;
let srcName = 'dokumen.pdf';
let totalPages = 0;
let activeTab = 'pages';
let rangeSubMode = 'custom';
let selectedSet = new Set();
let ranges = new Array();
const thumbCache = new Map();

function triggerSave(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function formatRange(nums) {
  if (nums.length === 0) return '';
  const res = new Array();
  let s = nums.at(0), p = s;
  for (let i = 1; i < nums.length; i++) {
    const c = nums.at(i);
    if (c === p + 1) p = c;
    else { res.push(s === p ? String(s) : s + '-' + p); s = p = c; }
  }
  res.push(s === p ? String(s) : s + '-' + p);
  return res.join(', ');
}

function getRanges() {
  if (rangeSubMode === 'custom') return ranges;
  const stepInp = document.getElementById('fixedStepInput');
  const step = Math.max(1, parseInt(stepInp ? stepInp.value : '1', 10) || 1);
  const out = new Array();
  for (let s = 1; s <= totalPages; s += step) {
    out.push({ from: s, to: Math.min(totalPages, s + step - 1) });
  }
  return out;
}

function makeThumbFrame(pageNum) {
  const frame = document.createElement('div');
  frame.className = 'split-thumb-frame';
  const img = document.createElement('img');
  img.style.cssText = 'max-width:100%;max-height:100%;display:block;';
  if (thumbCache.has(pageNum)) img.src = thumbCache.get(pageNum);
  frame.appendChild(img);
  return frame;
}

function renderRangeGrid() {
  const grid = document.getElementById('splitPagesGrid');
  grid.className = 'range-preview-wrap';
  grid.innerHTML = '';

  const activeRanges = getRanges();
  activeRanges.forEach((rng, idx) => {
    const box = document.createElement('div');
    box.className = 'range-group-box';

    const title = document.createElement('div');
    title.className = 'range-group-title';
    title.textContent = 'Range ' + (idx + 1);

    const frame = document.createElement('div');
    frame.className = 'range-dashed-frame';

    const c1 = document.createElement('div');
    c1.className = 'range-mini-card';
    c1.appendChild(makeThumbFrame(rng.from));
    const n1 = document.createElement('span');
    n1.className = 'split-page-num';
    n1.textContent = String(rng.from);
    c1.appendChild(n1);
    frame.appendChild(c1);

    if (rng.to > rng.from) {
      if (rng.to - rng.from > 1) {
        const dots = document.createElement('span');
        dots.className = 'range-dots';
        dots.textContent = '•••';
        frame.appendChild(dots);
      }
      const c2 = document.createElement('div');
      c2.className = 'range-mini-card';
      c2.appendChild(makeThumbFrame(rng.to));
      const n2 = document.createElement('span');
      n2.className = 'split-page-num';
      n2.textContent = String(rng.to);
      c2.appendChild(n2);
      frame.appendChild(c2);
    }

    box.append(title, frame);
    grid.appendChild(box);
  });

  const fixSum = document.getElementById('fixedRangeSummary');
  if (fixSum && rangeSubMode === 'fixed') {
    const step = Math.max(1, parseInt(document.getElementById('fixedStepInput').value, 10) || 1);
    fixSum.textContent = 'Dokumen (' + totalPages + ' halaman) dibagi per ' + step + ' halaman menjadi ' + activeRanges.length + ' file PDF.';
  }
}

function renderPagesGrid() {
  const grid = document.getElementById('splitPagesGrid');
  grid.className = 'split-pages-grid';
  grid.innerHTML = '';

  for (let p = 1; p <= totalPages; p++) {
    const card = document.createElement('div');
    card.className = 'split-page-card' + (selectedSet.has(p) ? ' selected' : '');
    card.dataset.page = String(p);

    const badge = document.createElement('div');
    badge.className = 'split-check-badge';
    badge.textContent = '✓';

    const num = document.createElement('span');
    num.className = 'split-page-num';
    num.textContent = String(p);

    card.append(badge, makeThumbFrame(p), num);
    card.onclick = () => {
      if (selectedSet.has(p)) selectedSet.delete(p);
      else selectedSet.add(p);
      document.getElementById('btnExtractAllPages').classList.toggle('active', selectedSet.size === totalPages);
      document.getElementById('btnSelectCustomPages').classList.toggle('active', selectedSet.size !== totalPages);
      updateSplitState();
    };
    grid.appendChild(card);
  }
}

function updateSplitState() {
  if (activeTab === 'range') {
    renderRangeGrid();
    return;
  }
  const sorted = Array.from(selectedSet).sort((a, b) => a - b);
  document.getElementById('splitVisualRangeInput').value = formatRange(sorted);

  document.querySelectorAll('#splitPagesGrid .split-page-card').forEach(c => {
    c.classList.toggle('selected', selectedSet.has(parseInt(c.dataset.page, 10)));
  });

  const info = document.getElementById('splitSummaryText');
  const merge = document.getElementById('splitMergeSelectedChk').checked;
  if (sorted.length === 0) info.textContent = 'Pilih minimal 1 halaman pada pratinjau.';
  else if (merge) info.textContent = sorted.length + ' halaman akan digabung menjadi 1 file PDF.';
  else info.textContent = sorted.length + ' halaman akan dipisah menjadi ' + sorted.length + ' file PDF (.ZIP).';
}

function renderRangeInputs() {
  const wrap = document.getElementById('splitRangesContainer');
  wrap.innerHTML = '';
  ranges.forEach((r, idx) => {
    const card = document.createElement('div');
    card.className = 'split-range-card';

    const head = document.createElement('div');
    head.className = 'split-range-card-head';
    head.innerHTML = '<span>Range ' + (idx + 1) + '</span>';

    if (ranges.length > 1) {
      const del = document.createElement('button');
      del.textContent = '✕';
      del.style.cssText = 'border:none;background:none;color:#dc2626;font-weight:800;cursor:pointer;';
      del.onclick = () => { ranges.splice(idx, 1); renderRangeInputs(); updateSplitState(); };
      head.appendChild(del);
    }

    const row = document.createElement('div');
    row.className = 'split-range-inputs';

    const fLbl = document.createElement('span');
    fLbl.textContent = 'from'; fLbl.style.fontSize = '12px';
    const fInp = document.createElement('input');
    fInp.type = 'number'; fInp.min = '1'; fInp.max = String(totalPages); fInp.value = String(r.from);

    const tLbl = document.createElement('span');
    tLbl.textContent = 'to'; tLbl.style.fontSize = '12px';
    const tInp = document.createElement('input');
    tInp.type = 'number'; tInp.min = '1'; tInp.max = String(totalPages); tInp.value = String(r.to);

    fInp.oninput = () => {
      r.from = Math.max(1, Math.min(totalPages, parseInt(fInp.value, 10) || 1));
      if (r.to < r.from) { r.to = r.from; tInp.value = String(r.to); }
      updateSplitState();
    };
    tInp.oninput = () => {
      r.to = Math.max(r.from, Math.min(totalPages, parseInt(tInp.value, 10) || r.from));
      updateSplitState();
    };

    row.append(fLbl, fInp, tLbl, tInp);
    card.append(head, row);
    wrap.appendChild(card);
  });
}

function bindSplitControls() {
  document.getElementById('splitStudioBackBtn').onclick = () => {
    document.getElementById('splitStudioView').classList.add('hidden');
    document.getElementById('mainNavbar').classList.remove('hidden');
    document.getElementById('mainContainer').classList.remove('hidden');
document.getElementById('toolsView').classList.remove('hidden');
};
document.getElementById('btnExtractAllPages').onclick = () => {
selectedSet = new Set();
for (let p = 1; p <= totalPages; p++) selectedSet.add(p);
document.getElementById('btnExtractAllPages').classList.add('active');
document.getElementById('btnSelectCustomPages').classList.remove('active');
updateSplitState();
};
document.getElementById('btnSelectCustomPages').onclick = () => {
selectedSet.clear();
document.getElementById('btnSelectCustomPages').classList.add('active');
document.getElementById('btnExtractAllPages').classList.remove('active');
updateSplitState();
};
document.getElementById('splitVisualRangeInput').oninput = (e) => {
const next = new Set();
e.target.value.split(',').forEach(part => {
const t = part.trim();
if (!t) return;
if (t.includes('-')) {
const b = t.split('-');
const s = Math.max(1, parseInt(b.at(0), 10) || 0);
const end = Math.min(totalPages, parseInt(b.at(1), 10) || 0);
for (let k = s; k <= end; k++) if (k > 0) next.add(k);
} else {
const n = parseInt(t, 10);
if (n >= 1 && n <= totalPages) next.add(n);
}
});
selectedSet = next;
document.getElementById('btnExtractAllPages').classList.toggle('active', selectedSet.size === totalPages);
document.getElementById('btnSelectCustomPages').classList.toggle('active', selectedSet.size !== totalPages);
document.querySelectorAll('#splitPagesGrid .split-page-card').forEach(c => {
c.classList.toggle('selected', selectedSet.has(parseInt(c.dataset.page, 10)));
});
};
document.getElementById('splitMergeSelectedChk').onchange = updateSplitState;
document.getElementById('splitTabPagesBtn').onclick = () => {
activeTab = 'pages';
document.getElementById('splitTabPagesBtn').classList.add('active');
document.getElementById('splitTabRangeBtn').classList.remove('active');
document.getElementById('splitPagesControls').classList.remove('hidden');
document.getElementById('splitRangeControls').classList.add('hidden');
renderPagesGrid();
updateSplitState();
};
document.getElementById('splitTabRangeBtn').onclick = () => {
activeTab = 'range';
document.getElementById('splitTabRangeBtn').classList.add('active');
document.getElementById('splitTabPagesBtn').classList.remove('active');
document.getElementById('splitRangeControls').classList.remove('hidden');
document.getElementById('splitPagesControls').classList.add('hidden');
renderRangeInputs();
updateSplitState();
};
const btnCustom = document.getElementById('btnRangeModeCustom');
const btnFixed = document.getElementById('btnRangeModeFixed');
if (btnCustom && btnFixed) {
btnCustom.onclick = () => {
rangeSubMode = 'custom';
btnCustom.classList.add('active');
btnFixed.classList.remove('active');
document.getElementById('customRangePanel').classList.remove('hidden');
document.getElementById('fixedRangePanel').classList.add('hidden');
updateSplitState();
};
btnFixed.onclick = () => {
rangeSubMode = 'fixed';
btnFixed.classList.add('active');
btnCustom.classList.remove('active');
document.getElementById('fixedRangePanel').classList.remove('hidden');
document.getElementById('customRangePanel').classList.add('hidden');
updateSplitState();
};
}
const fixedInp = document.getElementById('fixedStepInput');
if (fixedInp) fixedInp.oninput = updateSplitState;
document.getElementById('btnAddSplitRange').onclick = () => {
const last = ranges.at(-1);
const nextS = last ? Math.min(totalPages, last.to + 1) : 1;
ranges.push({ from: nextS, to: totalPages });
renderRangeInputs();
updateSplitState();
};
document.getElementById('executeSplitStudioBtn').onclick = async () => {
const btn = document.getElementById('executeSplitStudioBtn');
const st = document.getElementById('splitStudioStatus');
btn.disabled = true;
st.style.display = 'block'; st.textContent = 'Memproses pemisahan PDF...';
try {
const srcDoc = await PDFDocument.load(srcBytes);
const base = srcName.replace(/.pdf$/i, '');
if (activeTab === 'pages') {
const sorted = Array.from(selectedSet).sort((a, b) => a - b);
if (sorted.length === 0) throw new Error('Pilih minimal 1 halaman.');
if (document.getElementById('splitMergeSelectedChk').checked || sorted.length === 1) {
const out = await PDFDocument.create();
const pages = await out.copyPages(srcDoc, sorted.map(n => n - 1));
pages.forEach(pg => out.addPage(pg));
triggerSave(new Blob([await out.save()], { type: 'application/pdf' }), base + '_pilihan.pdf');
} else {
const zip = new JSZip();
for (const n of sorted) {
const single = await PDFDocument.create();
const pg = await single.copyPages(srcDoc, new Array(n - 1));
single.addPage(pg.at(0));
zip.file(base + 'hal' + n + '.pdf', await single.save());
}
triggerSave(await zip.generateAsync({ type: 'blob' }), base + '_terpisah.zip');
}
} else {
const activeRanges = getRanges();
if (document.getElementById('splitMergeRangesChk').checked || activeRanges.length === 1) {
const out = await PDFDocument.create();
for (const r of activeRanges) {
const idxs = new Array();
for (let p = r.from; p <= r.to; p++) idxs.push(p - 1);
const pages = await out.copyPages(srcDoc, idxs);
pages.forEach(pg => out.addPage(pg));
}
triggerSave(new Blob([await out.save()], { type: 'application/pdf' }), base + '_range.pdf');
} else {
const zip = new JSZip();
for (let i = 0; i < activeRanges.length; i++) {
const r = activeRanges.at(i);
const doc = await PDFDocument.create();
const idxs = new Array();
for (let p = r.from; p <= r.to; p++) idxs.push(p - 1);
const pages = await doc.copyPages(srcDoc, idxs);
pages.forEach(pg => doc.addPage(pg));
zip.file(base + 'range' + (i + 1) + '.pdf', await doc.save());
}
triggerSave(await zip.generateAsync({ type: 'blob' }), base + '_ranges.zip');
}
}
st.textContent = 'Selesai! File otomatis diunduh.';
} catch (err) {
st.style.display = 'block'; st.textContent = 'Gagal: ' + err.message;
} finally {
btn.disabled = false;
}
};
}
export async function openSplitStudio(file) {
srcBytes = await file.arrayBuffer();
srcName = file.name;
const pdfJs = await pdfjsLib.getDocument({ data: srcBytes.slice(0) }).promise;
totalPages = pdfJs.numPages;
document.getElementById('splitDocTitle').textContent = srcName + ' (' + totalPages + ' halaman)';
selectedSet = new Set();
for (let p = 1; p <= totalPages; p++) selectedSet.add(p);
ranges = new Array({ from: 1, to: totalPages });
activeTab = 'pages';
rangeSubMode = 'custom';
thumbCache.clear();
document.getElementById('splitTabPagesBtn').classList.add('active');
document.getElementById('splitTabRangeBtn').classList.remove('active');
document.getElementById('splitPagesControls').classList.remove('hidden');
document.getElementById('splitRangeControls').classList.add('hidden');
document.getElementById('btnExtractAllPages').classList.add('active');
document.getElementById('btnSelectCustomPages').classList.remove('active');
document.getElementById('splitMergeSelectedChk').checked = false;
const initSt = document.getElementById('splitStudioStatus'); if (initSt) { initSt.textContent = ''; initSt.style.display = 'none'; }
document.getElementById('mainNavbar').classList.add('hidden');
document.getElementById('mainContainer').classList.add('hidden');
document.getElementById('workspaceView').classList.add('hidden');
document.getElementById('splitStudioView').classList.remove('hidden');
bindSplitControls();
for (let p = 1; p <= totalPages; p++) {
const page = await pdfJs.getPage(p);
const vp = page.getViewport({ scale: 0.35 });
const canvas = document.createElement('canvas');
canvas.width = Math.floor(vp.width);
canvas.height = Math.floor(vp.height);
const ctx = canvas.getContext('2d');
ctx.fillStyle = '#ffffff';
ctx.fillRect(0, 0, canvas.width, canvas.height);
await page.render({ canvasContext: ctx, viewport: vp }).promise;
thumbCache.set(p, canvas.toDataURL('image/jpeg', 0.82));
}
renderPagesGrid();
updateSplitState();
renderRangeInputs();
}
export function initSplitStudioEvents() {
bindSplitControls();
}