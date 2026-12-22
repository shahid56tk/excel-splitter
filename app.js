/**
 * Excel Splitter – app.js
 * Client-side only. Uses SheetJS (xlsx), JSZip, FileSaver.js via CDN.
 */

/* ── DOM References ─────────────────────────────────────── */
const dropZone        = document.getElementById('drop-zone');
const fileInput       = document.getElementById('file-input');
const dzIcon          = document.getElementById('dz-icon');
const dzLabel         = document.getElementById('dz-label');
const dzHint          = document.getElementById('dz-hint');
const dzFilename      = document.getElementById('dz-filename');

const sheetWrapper    = document.getElementById('sheet-selector-wrapper');
const sheetSelect     = document.getElementById('sheet-select');

const colSelect       = document.getElementById('col-select');
const splitBtn        = document.getElementById('split-btn');
const splitBtnText    = document.getElementById('split-btn-text');
const splitSpinner    = document.getElementById('split-spinner');

const progressCard    = document.getElementById('progress-card');
const progressFill    = document.getElementById('progress-fill');
const progressPct     = document.getElementById('progress-pct');
const progressStage   = document.getElementById('progress-stage');
const statusArea      = document.getElementById('status-area');

const resultsCard     = document.getElementById('results-card');
const statRows        = document.getElementById('stat-rows');
const statFiles       = document.getElementById('stat-files');
const statSize        = document.getElementById('stat-size');
const statTime        = document.getElementById('stat-time');
const downloadBtn     = document.getElementById('download-btn');
const resetBtn        = document.getElementById('reset-btn');

const globalAlert     = document.getElementById('global-alert');
const globalAlertMsg  = document.getElementById('global-alert-msg');

/* ── State ──────────────────────────────────────────────── */
let workbook       = null;   // XLSX workbook object
let currentFile    = null;   // File object
let zipBlob        = null;   // Generated ZIP blob
let isProcessing   = false;

/* ═══════════════════════════════════════════════════════════
   FILE INPUT & DRAG-DROP
   ═══════════════════════════════════════════════════════════ */

dropZone.addEventListener('click', () => { if (!isProcessing) fileInput.click(); });
dropZone.addEventListener('keydown', e => { if ((e.key === 'Enter' || e.key === ' ') && !isProcessing) fileInput.click(); });

dropZone.addEventListener('dragover', e => {
  e.preventDefault();
  if (!isProcessing) dropZone.classList.add('drag-over');
});
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', e => {
  e.preventDefault();
  dropZone.classList.remove('drag-over');
  if (isProcessing) return;
  const file = e.dataTransfer.files[0];
  if (file) handleFileSelected(file);
});

fileInput.addEventListener('change', () => {
  if (fileInput.files[0]) handleFileSelected(fileInput.files[0]);
});

function handleFileSelected(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (!['xlsx', 'xls'].includes(ext)) {
    showAlert('Please upload a valid Excel file (.xlsx or .xls).', 'error');
    return;
  }
  hideAlert();
  resetResults();
  currentFile = file;
  readWorkbook(file);
}

/* ── Read workbook via SheetJS ─────────────────────────── */
function readWorkbook(file) {
  setDropZoneLoading(true);

  const reader = new FileReader();
  reader.onload = e => {
    try {
      const data = new Uint8Array(e.target.result);
      // cellDates  → keep date cells as JS Date objects (preserves 'd' type)
      // cellNF     → keep number-format strings (z property on each cell)
      // cellStyles → keep style index (s property) so formats survive round-trip
      workbook = XLSX.read(data, { type: 'array', cellDates: true, cellNF: true, cellStyles: true });

      if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
        throw new Error('The workbook contains no sheets.');
      }

      // Populate sheet selector
      populateSheetSelector();
      // Load first sheet's headers
      loadSheetHeaders();

      setDropZoneSuccess(file.name);
    } catch (err) {
      setDropZoneIdle();
      workbook = null;
      currentFile = null;
      showAlert('Could not read the file. It may be corrupted or not a valid Excel file. (' + err.message + ')', 'error');
    }
  };
  reader.onerror = () => {
    setDropZoneIdle();
    showAlert('Failed to read the file. Please try again.', 'error');
  };
  reader.readAsArrayBuffer(file);
}

/* ── Sheet Selector ─────────────────────────────────────── */
function populateSheetSelector() {
  sheetSelect.innerHTML = '';
  workbook.SheetNames.forEach(name => {
    const opt = document.createElement('option');
    opt.value = name;
    opt.textContent = name;
    sheetSelect.appendChild(opt);
  });

  if (workbook.SheetNames.length > 1) {
    sheetWrapper.classList.add('visible');
  } else {
    sheetWrapper.classList.remove('visible');
  }
}

sheetSelect.addEventListener('change', loadSheetHeaders);

function loadSheetHeaders() {
  if (!workbook) return;
  const sheetName = sheetSelect.value || workbook.SheetNames[0];
  const ws = workbook.Sheets[sheetName];

  // Read header row directly from cell objects (preserves all types/formats)
  const ref = ws['!ref'];
  if (!ref) {
    colSelect.innerHTML = '<option value="" disabled selected>— Select a column —</option>';
    colSelect.disabled = true;
    updateSplitBtn();
    return;
  }

  const range = XLSX.utils.decode_range(ref);
  const headerRowIdx = range.s.r;
  const headers = [];

  for (let c = range.s.c; c <= range.e.c; c++) {
    const addr = XLSX.utils.encode_cell({ r: headerRowIdx, c });
    const cell = ws[addr];
    // Use formatted text (w) if available, else raw value (v), else empty
    const label = cell ? (cell.w !== undefined ? cell.w : String(cell.v ?? '')) : '';
    headers.push({ label, colIdx: c - range.s.c });
  }

  colSelect.innerHTML = '<option value="" disabled selected>— Select a column —</option>';
  if (headers.length === 0) {
    colSelect.disabled = true;
    updateSplitBtn();
    return;
  }

  headers.forEach(({ label, colIdx }) => {
    const opt = document.createElement('option');
    opt.value = colIdx;
    opt.dataset.name = label;
    opt.textContent = label || `Column ${colIdx + 1}`;
    colSelect.appendChild(opt);
  });
  colSelect.disabled = false;
  updateSplitBtn();
}

colSelect.addEventListener('change', updateSplitBtn);

function updateSplitBtn() {
  const ready = workbook !== null && colSelect.value !== '';
  splitBtn.disabled = !ready;
}

/* ═══════════════════════════════════════════════════════════
   SPLIT PROCESSING
   ═══════════════════════════════════════════════════════════ */

splitBtn.addEventListener('click', startSplit);

async function startSplit() {
  // Guards
  if (!currentFile) { showAlert('No file selected.', 'error'); return; }
  if (colSelect.value === '') { showAlert('Please select a column to split by.', 'error'); return; }
  if (isProcessing) return;

  isProcessing = true;
  zipBlob = null;

  // UI state
  hideAlert();
  resetResults();
  setSplitBtnLoading(true);
  showProgressCard();
  clearStatus();

  const colIndex  = parseInt(colSelect.value, 10);      // 0-based offset from sheet start
  const colName   = colSelect.options[colSelect.selectedIndex].dataset.name;
  const sheetName = sheetSelect.value || workbook.SheetNames[0];

  const startTime = performance.now();

  try {
    // ── Stage 1: Get sheet range ──────────────────────────
    logStatus('📂 Reading worksheet…', 'info');
    setProgress(5, 'Reading worksheet…');
    await yieldControl();

    const ws = workbook.Sheets[sheetName];
    if (!ws || !ws['!ref']) throw new Error('The selected sheet is empty or has no usable range.');

    const range     = XLSX.utils.decode_range(ws['!ref']);
    const firstRow  = range.s.r;          // header row index
    const lastRow   = range.e.r;
    const firstCol  = range.s.c;
    const lastCol   = range.e.c;
    const totalRows = lastRow - firstRow;  // excludes header

    if (totalRows < 1) throw new Error('The sheet has no data rows (only a header row or is empty).');

    // Absolute column index in the sheet (colIndex is offset from firstCol)
    const splitCol = firstCol + colIndex;

    setProgress(15, 'Grouping rows…');
    await yieldControl();

    // ── Stage 2: Group by row index (no data copy yet) ────
    // groups maps: trimmedGroupKey → [sheetRowIndex, ...]
    logStatus('🔍 Grouping rows by column: ' + colName, 'info');

    const groups = new Map();   // preserves insertion order
    let totalDataRows = 0;

    const CHUNK = 3000;
    for (let r = firstRow + 1; r <= lastRow; r++) {
      // Check if row is entirely empty
      let hasData = false;
      for (let c = firstCol; c <= lastCol; c++) {
        if (ws[XLSX.utils.encode_cell({ r, c })] !== undefined) { hasData = true; break; }
      }
      if (!hasData) continue;
      totalDataRows++;

      // Get the grouping cell's display value
      const groupCell = ws[XLSX.utils.encode_cell({ r, c: splitCol })];
      let key = 'Unknown';
      if (groupCell !== undefined && groupCell.v !== null && groupCell.v !== undefined) {
        // Use the human-readable formatted text (w) when available, else stringify the raw value
        const raw = groupCell.w !== undefined ? String(groupCell.w) : String(groupCell.v);
        const trimmed = raw.trim();
        if (trimmed !== '') key = trimmed;
      }

      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(r);

      // Yield every CHUNK rows so the UI stays responsive
      if ((r - firstRow) % CHUNK === 0) {
        const done = r - firstRow;
        setProgress(
          15 + Math.round((done / totalRows) * 35),
          `Grouping rows… (${done.toLocaleString()} / ${totalRows.toLocaleString()})`
        );
        await yieldControl();
      }
    }

    if (totalDataRows === 0) throw new Error('The sheet contains no data rows (all rows are empty).');

    const groupKeys = [...groups.keys()];
    logStatus(`✅ ${totalDataRows.toLocaleString()} rows → ${groupKeys.length} group(s).`, 'success');
    setProgress(50, 'Building Excel files…');
    await yieldControl();

    // ── Stage 3: Build one .xlsx per group ───────────────
    // KEY FIX: copy raw cell objects instead of converting through JSON.
    // This preserves: t (type), v (value), w (formatted text), z (number format),
    //                 f (formula), s (style index), l (hyperlink), c (comments).
    const zip = new JSZip();

    // Cache sheet metadata that every output file should inherit
    const sheetCols   = ws['!cols']   || null;   // column widths
    const sheetMerges = ws['!merges'] || null;   // merged cell regions (header)

    for (let gi = 0; gi < groupKeys.length; gi++) {
      const key     = groupKeys[gi];
      const rowIdxs = groups.get(key);           // source row indices in ws

      // Output row 0 = header, rows 1..n = data rows for this group
      const newWs   = {};
      const newRange = {
        s: { r: 0, c: 0 },
        e: { r: rowIdxs.length, c: lastCol - firstCol }
      };

      // --- Copy header row (row firstRow in source → row 0 in output) ---
      for (let c = firstCol; c <= lastCol; c++) {
        const src = XLSX.utils.encode_cell({ r: firstRow, c });
        const dst = XLSX.utils.encode_cell({ r: 0, c: c - firstCol });
        if (ws[src]) newWs[dst] = { ...ws[src] };   // shallow-clone preserves all props
      }

      // --- Copy each data row ---
      rowIdxs.forEach((srcRow, dstRowOffset) => {
        for (let c = firstCol; c <= lastCol; c++) {
          const src = XLSX.utils.encode_cell({ r: srcRow, c });
          const dst = XLSX.utils.encode_cell({ r: dstRowOffset + 1, c: c - firstCol });
          if (ws[src]) newWs[dst] = { ...ws[src] };
        }
      });

      newWs['!ref'] = XLSX.utils.encode_range(newRange);
      if (sheetCols)   newWs['!cols']   = sheetCols;
      // Only carry over merges that fall within the header row
      if (sheetMerges) {
        newWs['!merges'] = sheetMerges.filter(m => m.s.r === 0 && m.e.r === 0)
          .map(m => ({
            s: { r: m.s.r, c: m.s.c - firstCol },
            e: { r: m.e.r, c: m.e.c - firstCol }
          }));
      }

      const newWb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(newWb, newWs, 'Data');

      // Write with cellDates so Date objects are written back as proper date cells
      const xlsxBuffer = XLSX.write(newWb, { bookType: 'xlsx', type: 'array', cellDates: true });

      const safeName = sanitizeFilename(key);
      zip.file(safeName + '.xlsx', xlsxBuffer);

      const pct = 50 + Math.round(((gi + 1) / groupKeys.length) * 35);
      setProgress(pct, `Building files… (${gi + 1} / ${groupKeys.length})`);
      if (gi % 5 === 0) await yieldControl();
    }

    logStatus(`📦 Compressing ${groupKeys.length} file(s) into ZIP…`, 'info');
    setProgress(88, 'Compressing ZIP…');
    await yieldControl();

    // ── Stage 4: Generate ZIP ─────────────────────────────
    const zipName = sanitizeFilename(colName).replace(/\s+/g, '_') + '_Split_Files.zip';
    zipBlob = await zip.generateAsync(
      { type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } },
      metadata => {
        const pct = 88 + Math.round(metadata.percent * 0.10);
        setProgress(Math.min(pct, 98), `Compressing… ${Math.round(metadata.percent)}%`);
      }
    );

    setProgress(100, 'Done!');
    const elapsed = ((performance.now() - startTime) / 1000).toFixed(2);

    logStatus(`✅ ZIP ready! ${groupKeys.length} files, ${formatBytes(zipBlob.size)}, processed in ${elapsed}s.`, 'success');
    showResults(totalDataRows, groupKeys.length, zipBlob.size, elapsed, zipName);

  } catch (err) {
    logStatus('❌ Error: ' + err.message, 'error');
    showAlert(err.message, 'error');
    setProgress(0, '');
  } finally {
    isProcessing = false;
    setSplitBtnLoading(false);
  }
}

/* ═══════════════════════════════════════════════════════════
   DOWNLOAD
   ═══════════════════════════════════════════════════════════ */

downloadBtn.addEventListener('click', () => {
  if (!zipBlob) return;
  const colName = colSelect.options[colSelect.selectedIndex]?.dataset?.name || 'Split';
  const zipName = sanitizeFilename(colName).replace(/\s+/g, '_') + '_Split_Files.zip';
  saveAs(zipBlob, zipName);
});

resetBtn.addEventListener('click', resetAll);

/* ═══════════════════════════════════════════════════════════
   UTILITIES
   ═══════════════════════════════════════════════════════════ */

/** Yield control back to the browser event loop. */
function yieldControl() {
  return new Promise(resolve => setTimeout(resolve, 0));
}

/** Sanitize a string for use as a filename. */
function sanitizeFilename(str) {
  return str
    .replace(/[\\/:*?"<>|]/g, '_')   // replace invalid chars
    .replace(/\s+/g, '_')             // spaces → underscores
    .replace(/_{2,}/g, '_')           // collapse multiple underscores
    .replace(/^_+|_+$/g, '')          // trim leading/trailing underscores
    .substring(0, 200)                // cap length
    || 'Unknown';
}

/** Format bytes to human-readable string. */
function formatBytes(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / (1024 * 1024)).toFixed(2) + ' MB';
}

/* ── Progress helpers ───────────────────────────────────── */
function setProgress(pct, stage) {
  progressFill.style.width  = pct + '%';
  progressPct.textContent   = pct + '%';
  if (stage !== undefined) progressStage.textContent = stage;
}

function showProgressCard() {
  progressCard.classList.add('visible');
}

function hideProgressCard() {
  progressCard.classList.remove('visible');
}

/* ── Status log ─────────────────────────────────────────── */
function logStatus(msg, type = '') {
  const now = new Date();
  const ts  = now.toTimeString().slice(0, 8);
  const line = document.createElement('div');
  line.className = 'status-line' + (type ? ' ' + type : '');
  line.innerHTML = `<span class="ts">${ts}</span><span>${escapeHtml(msg)}</span>`;
  statusArea.appendChild(line);
  statusArea.scrollTop = statusArea.scrollHeight;
}

function clearStatus() {
  statusArea.innerHTML = '';
}

function escapeHtml(str) {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/* ── Alert helpers ──────────────────────────────────────── */
function showAlert(msg, type = 'error') {
  const icons = { error: '⚠️', warn: '💡', success: '✅' };
  document.getElementById('global-alert-icon').textContent = icons[type] || '⚠️';
  globalAlertMsg.textContent = msg;
  globalAlert.className = `alert alert-${type} visible`;
}

function hideAlert() {
  globalAlert.classList.remove('visible');
}

/* ── Drop zone states ───────────────────────────────────── */
function setDropZoneLoading(on) {
  if (on) {
    dzIcon.textContent  = '⏳';
    dzLabel.innerHTML   = 'Reading file…';
    dzHint.textContent  = 'Please wait';
  }
}

function setDropZoneSuccess(filename) {
  dropZone.classList.add('has-file');
  dzIcon.textContent     = '✅';
  dzLabel.innerHTML      = '<strong>File loaded successfully</strong>';
  dzHint.textContent     = 'Drop or click to replace';
  dzFilename.textContent = filename;
}

function setDropZoneIdle() {
  dropZone.classList.remove('has-file');
  dzIcon.textContent  = '📊';
  dzLabel.innerHTML   = '<strong>Drop your Excel file here</strong> or click to browse';
  dzHint.textContent  = 'Supports .xlsx and .xls files';
  dzFilename.textContent = '';
}

/* ── Split button states ────────────────────────────────── */
function setSplitBtnLoading(on) {
  splitBtnText.textContent = on ? 'Processing…' : 'Split Now';
  splitSpinner.style.display = on ? 'inline-block' : 'none';
  splitBtn.disabled = on;
}

/* ── Results panel ──────────────────────────────────────── */
function showResults(rows, files, size, elapsed, zipName) {
  statRows.textContent  = rows.toLocaleString();
  statFiles.textContent = files.toLocaleString();
  statSize.textContent  = formatBytes(size);
  statTime.textContent  = elapsed + 's';
  downloadBtn.textContent = `⬇ Download ZIP`;
  downloadBtn.dataset.zipname = zipName;
  resultsCard.classList.add('visible');
}

function resetResults() {
  resultsCard.classList.remove('visible');
  zipBlob = null;
}

/* ── Full reset ─────────────────────────────────────────── */
function resetAll() {
  // File
  workbook    = null;
  currentFile = null;
  zipBlob     = null;
  fileInput.value = '';

  // Drop zone
  setDropZoneIdle();

  // Selects
  sheetSelect.innerHTML = '';
  sheetWrapper.classList.remove('visible');
  colSelect.innerHTML   = '<option value="" disabled selected>— Upload a file first —</option>';
  colSelect.disabled    = true;

  // Buttons
  splitBtn.disabled  = true;
  setSplitBtnLoading(false);

  // Progress & results
  setProgress(0, '');
  hideProgressCard();
  clearStatus();
  resetResults();
  hideAlert();
}
