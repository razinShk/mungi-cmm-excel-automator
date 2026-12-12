import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import JSZip from 'jszip';

import { parseCmmPdf } from './pdfParser.js';
import { groupPdfsIntoBundles } from './bundler.js';
import { parseExcelTemplate, selectBestTemplateSheet } from './templateParser.js';
import {
  buildReportRowsForBundle,
  generateSingleBundleExcel,
  generateUniversalExcel,
  generateSeparateExcelsZip
} from './excelBuilder.js';
import { buildMinMaxFormulas, cleanNumber, isObservationPass } from './tolerance.js';
import {
  saveWorkspace,
  loadWorkspace,
  clearWorkspace,
  addHistoryBatch,
  loadHistoryBatches,
  deleteHistoryBatch
} from './storage.js';
import { analyzeDrawingImage, matchAndSortRowsByDrawing } from './drawingAnalyzer.js';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

// Application State
const state = {
  parsedPdfs: [],       // Array of parsed PDF docs
  uploadedPdfs: [],     // Array of { fileName, url, partNumber, pieceNumber, isCmm }
  selectedPdfName: '',
  templateSheets: [],   // Array of parsed template sheets from uploaded .xlsx files
  templateImages: [],   // Array of { sourceFile, name, mimeType, url }
  diagramImage: null,   // { name, url } uploaded in preview section
  templateFileNames: [],
  bundles: [],
  selectedBundleKey: '',
  activeTab: 'upload',
  historyBatches: []
};

// DOM Elements
const pdfDropzone = document.getElementById('pdf-dropzone');
const tplDropzone = document.getElementById('tpl-dropzone');
const pdfFileInput = document.getElementById('pdf-file-input');
const folderFileInput = document.getElementById('folder-file-input');
const tplFileInput = document.getElementById('tpl-file-input');
const pdfCountStatus = document.getElementById('pdf-count-status');
const tplCountStatus = document.getElementById('tpl-count-status');

const progressPanel = document.getElementById('progress-panel');
const progressLabel = document.getElementById('progress-label');
const progressPct = document.getElementById('progress-pct');
const parseProgress = document.getElementById('parse-progress');
const liveAnnouncer = document.getElementById('live-announcer');

const errorPanel = document.getElementById('error-panel');
const errorMessage = document.getElementById('error-message');
const emptyState = document.getElementById('empty-state');
const resultsSection = document.getElementById('results-section');

const multiBundlePrompt = document.getElementById('multi-bundle-prompt');
const bundleQuestionHeading = document.getElementById('bundle-question-heading');
const bundleQuestionSub = document.getElementById('bundle-question-sub');
const downloadUniversalBtn = document.getElementById('download-universal-btn');
const downloadSeparateZipBtn = document.getElementById('download-separate-zip-btn');

const singleBundleBar = document.getElementById('single-bundle-bar');
const singleReadyHeading = document.getElementById('single-ready-heading');
const singleReadySub = document.getElementById('single-ready-sub');
const downloadSingleBtn = document.getElementById('download-single-btn');

const ledgerSummaryText = document.getElementById('ledger-summary-text');
const bundlesTbody = document.getElementById('bundles-tbody');
const bundleSelect = document.getElementById('bundle-select');
const previewHeading = document.getElementById('preview-heading');
const previewSub = document.getElementById('preview-sub');
const previewThead = document.getElementById('preview-thead');
const previewTbody = document.getElementById('preview-tbody');
const previewTable = document.getElementById('preview-table');
const pinColsBtn = document.getElementById('pin-cols-btn');

const clearAllBtn = document.getElementById('clear-all-btn');
const installPwaBtn = document.getElementById('install-pwa-btn');

const excelImagesSection = document.getElementById('excel-images-section');
const excelImagesCount = document.getElementById('excel-images-count');
const excelImagesGrid = document.getElementById('excel-images-grid');
const imageLightbox = document.getElementById('image-lightbox');
const lightboxTitle = document.getElementById('lightbox-title');
const lightboxImg = document.getElementById('lightbox-img');
const lightboxCloseBtn = document.getElementById('lightbox-close-btn');

const pdfViewerSection = document.getElementById('pdf-viewer-section');
const pdfViewerCount = document.getElementById('pdf-viewer-count');
const pdfViewerList = document.getElementById('pdf-viewer-list');
const pdfViewerActiveName = document.getElementById('pdf-viewer-active-name');
const pdfViewerOpenLink = document.getElementById('pdf-viewer-open-link');
const pdfViewerFrame = document.getElementById('pdf-viewer-frame');

const diagramImageInput = document.getElementById('diagram-image-input');
const diagramUploadStatus = document.getElementById('diagram-upload-status');
const analyzeDrawingBtn = document.getElementById('analyze-drawing-btn');
const aiSortToggleBtn = document.getElementById('ai-sort-toggle-btn');
const resetRowOrderBtn = document.getElementById('reset-row-order-btn');
const aiSortSummary = document.getElementById('ai-sort-summary');
const aiSortTitle = document.getElementById('ai-sort-title');
const aiSortCloseBtn = document.getElementById('ai-sort-close-btn');
const aiSortExtracted = document.getElementById('ai-sort-extracted');
const aiSortTbody = document.getElementById('ai-sort-tbody');
const diagramRefPanel = document.getElementById('diagram-reference-panel');
const diagramRefName = document.getElementById('diagram-ref-name');
const diagramRefBody = document.getElementById('diagram-ref-body');
const diagramRefImg = document.getElementById('diagram-ref-img');
const diagramDragHeader = document.getElementById('diagram-drag-header');
const diagramDockLeftBtn = document.getElementById('diagram-dock-left-btn');
const diagramDockRightBtn = document.getElementById('diagram-dock-right-btn');
const diagramZoomOutBtn = document.getElementById('diagram-zoom-out-btn');
const diagramZoomInBtn = document.getElementById('diagram-zoom-in-btn');
const diagramZoomLabel = document.getElementById('diagram-zoom-label');
const diagramRotateBtn = document.getElementById('diagram-rotate-btn');
const diagramZoomBtn = document.getElementById('diagram-zoom-btn');
const diagramMinBtn = document.getElementById('diagram-min-btn');
const diagramClearBtn = document.getElementById('diagram-clear-btn');

const appNav = document.getElementById('app-nav');
const navImagesBadge = document.getElementById('nav-images-badge');
const navPdfsBadge = document.getElementById('nav-pdfs-badge');
const navHistoryBadge = document.getElementById('nav-history-badge');
const historySection = document.getElementById('history-section');
const historyCount = document.getElementById('history-count');
const historyList = document.getElementById('history-list');
const introRow = document.querySelector('.intro-row');
const uploadGrid = document.querySelector('.upload-grid');
const bundlesLedgerHeader = resultsSection.querySelector('.ledger-header');
const bundlesTableWrap = document.getElementById('bundles-table').closest('.table-wrapper');
const previewHeader = resultsSection.querySelector('.preview-header');
const previewTableWrap = document.querySelector('.preview-table-wrapper');

function announce(msg) {
  liveAnnouncer.textContent = msg;
}

function showError(msg) {
  if (!msg) {
    errorPanel.hidden = true;
    errorMessage.textContent = '';
    return;
  }
  errorMessage.textContent = msg;
  errorPanel.hidden = false;
}

function setProgress(visible, current = 0, total = 100, label = 'Reading files...') {
  if (!visible) {
    progressPanel.hidden = true;
    return;
  }
  progressPanel.hidden = false;
  const pct = total > 0 ? Math.round((current / total) * 100) : 0;
  progressLabel.textContent = label;
  progressPct.textContent = `${ pct }%`;
  parseProgress.max = Math.max(total, 1);
  parseProgress.value = current;
}

/**
 * Unpacks uploaded FileList/Files: extracts .pdf and .xlsx directly AND unpacks any .zip bundles!
 */
async function collectEntriesFromFiles(fileList) {
  const pdfEntries = [];
  const xlsxEntries = [];

  for (const file of Array.from(fileList)) {
    const lower = file.name.toLowerCase();
    // Ignore temporary lock files like ~$U171... or .DS_Store
    if (file.name.startsWith('~$') || file.name.startsWith('.~') || file.name === '.DS_Store') {
      continue;
    }
    if (lower.endsWith('.pdf')) {
      const buf = new Uint8Array(await file.arrayBuffer());
      pdfEntries.push({ name: file.name, bytes: buf });
    } else if (lower.endsWith('.xlsx')) {
      const ab = await file.arrayBuffer();
      xlsxEntries.push({ name: file.name, arrayBuffer: ab });
    } else if (lower.endsWith('.zip')) {
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const entries = Object.values(zip.files).filter((zf) => !zf.dir);
      for (const zf of entries) {
        const baseName = zf.name.split('/').pop() || zf.name;
        if (baseName.startsWith('._') || baseName.startsWith('~$')) continue;
        if (baseName.toLowerCase().endsWith('.pdf')) {
          const bytes = await zf.async('uint8array');
          pdfEntries.push({ name: baseName, bytes });
        } else if (baseName.toLowerCase().endsWith('.xlsx')) {
          const ab = await zf.async('arraybuffer');
          xlsxEntries.push({ name: baseName, arrayBuffer: ab });
        }
      }
    }
  }

  return { pdfEntries, xlsxEntries };
}

async function handleIncomingFiles(fileList, isTemplateSlotOnly = false) {
  if (!fileList || fileList.length === 0) return;
  showError('');

  try {
    setProgress(true, 0, 100, 'Preparing uploaded files...');
    const { pdfEntries, xlsxEntries } = await collectEntriesFromFiles(fileList);

    if (isTemplateSlotOnly && xlsxEntries.length === 0) {
      setProgress(false);
      showError('Please select a valid .xlsx Excel template file.');
      return;
    }

    if (!isTemplateSlotOnly && pdfEntries.length === 0 && xlsxEntries.length === 0) {
      setProgress(false);
      showError('No CMM .pdf or .xlsx files were found in your selection.');
      return;
    }

    const errors = [];

    // Parse any .xlsx templates
    for (const xe of xlsxEntries) {
      try {
        const parsedTpl = await parseExcelTemplate(xe.arrayBuffer, xe.name);
        // Replace if same filename already loaded
        state.templateFileNames = state.templateFileNames.filter((n) => n !== xe.name);
        state.templateFileNames.push(xe.name);
        for (const sh of parsedTpl.sheets) {
          sh.sourceFile = xe.name;
          state.templateSheets = state.templateSheets.filter(
            (existing) => !(existing.sourceFile === xe.name && existing.sheetName === sh.sheetName)
          );
          state.templateSheets.push(sh);
        }
        // Revoke old image URLs from this file and store newly extracted images
        for (const oldImg of state.templateImages.filter((img) => img.sourceFile === xe.name)) {
          URL.revokeObjectURL(oldImg.url);
        }
        state.templateImages = state.templateImages.filter((img) => img.sourceFile !== xe.name);
        for (const img of parsedTpl.images || []) {
          const blob = new Blob([img.bytes], { type: img.mimeType });
          state.templateImages.push({
            sourceFile: xe.name,
            name: img.name,
            mimeType: img.mimeType,
            blob,
            url: URL.createObjectURL(blob)
          });
        }
      } catch (err) {
        errors.push(`Template ${ xe.name }: ${ err.message }`);
      }
    }

    // Parse any CMM PDFs
    const totalPdfs = pdfEntries.length;
    for (let i = 0; i < totalPdfs; i++) {
      const pe = pdfEntries[i];
      setProgress(true, i + 1, totalPdfs, `Extracting CMM PDF ${ i + 1 } of ${ totalPdfs }: ${ pe.name }`);
      try {
        const pdfBlob = new Blob([pe.bytes], { type: 'application/pdf' });
        const pdfUrl = URL.createObjectURL(pdfBlob);
        for (const oldPdf of state.uploadedPdfs.filter((p) => p.fileName === pe.name)) {
          URL.revokeObjectURL(oldPdf.url);
        }
        state.uploadedPdfs = state.uploadedPdfs.filter((p) => p.fileName !== pe.name);

        const parsed = await parseCmmPdf(pe.bytes, pe.name, pdfjsLib);
        const isCmm = parsed.observations.length > 0;
        state.uploadedPdfs.push({
          fileName: pe.name,
          blob: pdfBlob,
          url: pdfUrl,
          partNumber: parsed.partNumber || '',
          pieceNumber: parsed.pieceNumber || '',
          isCmm
        });
        if (!state.selectedPdfName) {
          state.selectedPdfName = pe.name;
        }

        if (!isCmm) {
          // Skip non-CMM drawing PDFs (like ballooning drawings in a folder upload) with a gentle note
          errors.push(`Skipped ${ pe.name } (no PolyWorks CMM observation table found).`);
          continue;
        }
        // Replace duplicate filename if re-uploaded
        state.parsedPdfs = state.parsedPdfs.filter((d) => d.fileName !== pe.name);
        state.parsedPdfs.push(parsed);
      } catch (err) {
        errors.push(`PDF ${ pe.name }: ${ err.message }`);
      }
    }

    setProgress(false);
    recomputeBundlesAndRender();
    persistWorkspace();
    const partsLabel = state.bundles.map((b) => b.partNumber).filter(Boolean).slice(0, 3).join(', ');
    await recordHistoryBatch(
      `${ pdfEntries.length > 0 ? `PDF Batch (${ pdfEntries.length })` : 'Excel Template' }${
        partsLabel ? ` — ${ partsLabel }` : ''
      }`
    );

    if (errors.length > 0) {
      showError(errors.join('  '));
    }
  } catch (err) {
    setProgress(false);
    showError(`Could not process files: ${ err.message }`);
  }
}

function recomputeBundlesAndRender() {
  state.bundles = groupPdfsIntoBundles(state.parsedPdfs);

  // Match optional template sheets to bundles by normalized partKey (auto-scoring multi-tab workbooks!)
  for (const bundle of state.bundles) {
    const candidates = state.templateSheets.filter(
      (sh) => sh.partKey && sh.partKey === bundle.partKey
    );
    if (candidates.length > 0) {
      bundle.matchedTemplate = selectBestTemplateSheet(bundle, candidates);
    } else if (state.bundles.length === 1 && state.templateSheets.length > 0) {
      bundle.matchedTemplate = selectBestTemplateSheet(bundle, state.templateSheets);
    } else {
      bundle.matchedTemplate = null;
    }
  }

  // Update file status labels
  if (state.parsedPdfs.length > 0) {
    pdfCountStatus.textContent = `${ state.parsedPdfs.length } CMM PDFs loaded across ${ state.bundles.length } part ${
      state.bundles.length === 1 ? 'bundle' : 'bundles'
    }`;
  } else {
    pdfCountStatus.textContent = 'No PDFs loaded yet';
  }

  if (state.templateSheets.length > 0) {
    tplCountStatus.textContent = `${ state.templateSheets.length } template ${
      state.templateSheets.length === 1 ? 'sheet' : 'sheets'
    } loaded (${ state.templateFileNames.join(', ') })`;
  } else {
    tplCountStatus.textContent = 'Mode: Generate full Excel from scratch';
  }

  clearAllBtn.hidden =
    state.parsedPdfs.length === 0 &&
    state.uploadedPdfs.length === 0 &&
    state.templateSheets.length === 0 &&
    state.templateImages.length === 0;

  renderExcelImages();
  renderPdfViewer();
  updateNavBadges();

  if (state.bundles.length === 0) {
    emptyState.hidden = state.templateImages.length > 0 || state.uploadedPdfs.length > 0;
    resultsSection.hidden = true;
    applyActiveTabVisibility();
    return;
  }

  emptyState.hidden = true;
  resultsSection.hidden = false;

  // Toggle Single-Part bar vs Multi-Bundle Choice Question Prompt!
  if (state.bundles.length > 1) {
    singleBundleBar.hidden = true;
    multiBundlePrompt.hidden = false;
    bundleQuestionHeading.textContent = `Detected ${ state.parsedPdfs.length } PDFs across ${ state.bundles.length } part bundles`;
    bundleQuestionSub.textContent = `Do you want separate Excel files for each bundle (${ state.bundles.length } .xlsx files), or one all-in-one universal Excel workbook with a master PIST summary and ${ state.bundles.length } tabs?`;
  } else {
    multiBundlePrompt.hidden = true;
    singleBundleBar.hidden = false;
    const b = state.bundles[0];
    singleReadyHeading.textContent = `${ b.partNumber } — ${ b.partName }`;
    singleReadySub.textContent = `${ b.pieceCount } pieces sorted 1 to ${ b.pieceCount }, ${ b.stats.totalParams } CMM parameters extracted, Average PIST ${ b.stats.avgPistPct.toFixed(2) }%.`;
  }

  const totalParamsAll = state.bundles.reduce((s, b) => s + b.stats.totalParams, 0);
  ledgerSummaryText.textContent = `${ state.bundles.length } ${
    state.bundles.length === 1 ? 'part' : 'parts'
  }, ${ state.parsedPdfs.length } PDFs, ${ totalParamsAll } CMM rows`;

  renderBundlesTable();

  if (!state.selectedBundleKey || !state.bundles.some((b) => b.partKey === state.selectedBundleKey)) {
    state.selectedBundleKey = state.bundles[0].partKey;
  }
  renderBundleSelectorAndPreview();
  applyActiveTabVisibility();

  announce(
    `Ready: ${ state.bundles.length } part ${
      state.bundles.length === 1 ? 'bundle' : 'bundles'
    } extracted from ${ state.parsedPdfs.length } PDFs.`
  );
}

function renderBundlesTable() {
  bundlesTbody.innerHTML = '';

  for (const bundle of state.bundles) {
    const tr = document.createElement('tr');

    const reportPreview = buildReportRowsForBundle(bundle);
    // Compute exact final row counts & average PIST including template manual rows if matched!
    const summaryMetrics = computeReportMetrics(reportPreview);

    const tdPart = document.createElement('td');
    tdPart.className = 'code-cell';
    tdPart.textContent = bundle.partNumber;

    const tdName = document.createElement('td');
    tdName.textContent = reportPreview.header.partName || bundle.partName;

    const tdPieces = document.createElement('td');
    tdPieces.className = 'code-cell';
    tdPieces.textContent = `${ bundle.pieceCount } PDFs (1 to ${ bundle.pieceCount })`;

    const tdMode = document.createElement('td');
    const modeBadge = document.createElement('span');
    modeBadge.className = bundle.matchedTemplate ? 'badge badge-pass' : 'badge badge-neutral';
    modeBadge.textContent = bundle.matchedTemplate
      ? `Template: ${ bundle.matchedTemplate.sheetName }`
      : 'Auto from PDF';
    tdMode.appendChild(modeBadge);

    const tdParams = document.createElement('td');
    tdParams.className = 'num-cell';
    tdParams.textContent = `${ summaryMetrics.totalRows } rows`;

    const tdPassFail = document.createElement('td');
    const pfBadge = document.createElement('span');
    pfBadge.className = summaryMetrics.failRows > 0 ? 'badge badge-fail' : 'badge badge-pass';
    pfBadge.textContent =
      summaryMetrics.failRows > 0
        ? `${ summaryMetrics.passRows } OK / ${ summaryMetrics.failRows } NOT OK`
        : `All ${ summaryMetrics.passRows } OK`;
    tdPassFail.appendChild(pfBadge);

    const tdPist = document.createElement('td');
    tdPist.className = 'num-cell';
    tdPist.textContent = `${ summaryMetrics.avgPist.toFixed(2) }%`;

    const tdActions = document.createElement('td');
    const actWrap = document.createElement('div');
    actWrap.className = 'row-actions';

    const previewBtn = document.createElement('button');
    previewBtn.type = 'button';
    previewBtn.className = 'btn btn-compact';
    previewBtn.textContent = 'Preview';
    previewBtn.addEventListener('click', () => {
      state.selectedBundleKey = bundle.partKey;
      bundleSelect.value = bundle.partKey;
      renderPreviewTable(bundle);
      document.getElementById('preview-heading').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    });

    const dlBtn = document.createElement('button');
    dlBtn.type = 'button';
    dlBtn.className = 'btn btn-compact btn-primary';
    dlBtn.textContent = 'Download .xlsx';
    dlBtn.addEventListener('click', () => downloadSingleBundle(bundle, dlBtn));

    actWrap.append(previewBtn, dlBtn);
    tdActions.appendChild(actWrap);

    tr.append(tdPart, tdName, tdPieces, tdMode, tdParams, tdPassFail, tdPist, tdActions);
    bundlesTbody.appendChild(tr);
  }
}

function computeReportMetrics(report) {
  const { obsColCount, rows } = report;
  const pieceTotals = new Array(obsColCount).fill(0);
  const piecePasses = new Array(obsColCount).fill(0);
  let passRows = 0;
  let failRows = 0;

  for (const r of rows) {
    const specNum = cleanNumber(r.spec);
    const { maxValue, minValue } = buildMinMaxFormulas(1, specNum, r.tolParsed, r.isDeviationRow);
    const hasNumLimits = maxValue !== null && minValue !== null && !r.isAttributeRow;

    let rowOk = true;
    for (let k = 0; k < obsColCount; k++) {
      const v = r.values[k];
      if (v === '' || v === null || v === undefined) continue;
      pieceTotals[k]++;
      const ok = hasNumLimits
        ? isObservationPass(v, minValue, maxValue)
        : String(v).trim().toUpperCase() !== 'NOT OK';
      if (ok) piecePasses[k]++;
      else rowOk = false;
    }
    if (rowOk) passRows++;
    else failRows++;
  }

  const activePists = [];
  for (let k = 0; k < obsColCount; k++) {
    if (pieceTotals[k] > 0) {
      activePists.push((piecePasses[k] / pieceTotals[k]) * 100);
    }
  }
  const avgPist =
    activePists.length > 0
      ? activePists.reduce((s, v) => s + v, 0) / activePists.length
      : 100;

  return {
    totalRows: rows.length,
    passRows,
    failRows,
    avgPist
  };
}

function renderBundleSelectorAndPreview() {
  bundleSelect.innerHTML = '';
  for (const b of state.bundles) {
    const opt = document.createElement('option');
    opt.value = b.partKey;
    opt.textContent = `${ b.partNumber } (${ b.pieceCount } PDFs)`;
    if (b.partKey === state.selectedBundleKey) opt.selected = true;
    bundleSelect.appendChild(opt);
  }
  const current = state.bundles.find((b) => b.partKey === state.selectedBundleKey) || state.bundles[0];
  if (current) renderPreviewTable(current);
}

function renderPreviewTable(bundle) {
  const report = buildReportRowsForBundle(bundle);
  const metrics = computeReportMetrics(report);

  previewHeading.textContent = `Inspection sheet preview: ${ report.header.partNumber }`;
  previewSub.textContent = `${ report.header.partName } — ${ report.rows.length } rows, Average PIST ${ metrics.avgPist.toFixed(2) }% (${
    bundle.matchedTemplate ? 'Merged with uploaded Excel template' : 'Generated directly from CMM PDFs'
  })`;

  resetRowOrderBtn.hidden = !Array.isArray(bundle.rowOrder);
  aiSortToggleBtn.hidden = !bundle.lastAiSort;
  if (bundle.lastAiSort) {
    aiSortToggleBtn.textContent = aiSortSummary.hidden ? 'Show AI Summary' : 'Hide AI Summary';
  }

  previewThead.innerHTML = '';
  const headTr = document.createElement('tr');
  const cols = [
    { label: 'Order', cls: 'col-order' },
    { label: 'Sr.', cls: 'col-sr' },
    { label: 'Balloon', cls: 'col-balloon' },
    { label: 'Nominal', cls: 'col-nominal' },
    { label: 'Parameter', cls: '' },
    { label: 'Tolerance', cls: '' },
    { label: 'Inst.', cls: '' }
  ];
  for (let k = 0; k < report.obsColCount; k++) cols.push({ label: `Obs ${ k + 1 }`, cls: '' });
  cols.push({ label: 'Remark', cls: '' }, { label: 'Max', cls: '' }, { label: 'Min', cls: '' });

  for (const c of cols) {
    const th = document.createElement('th');
    th.scope = 'col';
    if (c.cls) th.className = c.cls;
    th.textContent = c.label;
    headTr.appendChild(th);
  }
  previewThead.appendChild(headTr);

  previewTbody.innerHTML = '';
  let dragSourceIdx = null;
  for (let rowIdx = 0; rowIdx < report.rows.length; rowIdx++) {
    const r = report.rows[rowIdx];
    const tr = document.createElement('tr');
    tr.draggable = true;
    tr.dataset.rowIdx = String(rowIdx);

    tr.addEventListener('dragstart', (e) => {
      dragSourceIdx = rowIdx;
      tr.classList.add('is-dragging');
      if (e.dataTransfer) {
        e.dataTransfer.effectAllowed = 'move';
        e.dataTransfer.setData('text/plain', String(rowIdx));
      }
    });
    tr.addEventListener('dragover', (e) => {
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
      if (dragSourceIdx !== null && dragSourceIdx !== rowIdx) {
        tr.classList.add('is-drag-over');
      }
    });
    tr.addEventListener('dragleave', () => {
      tr.classList.remove('is-drag-over');
    });
    tr.addEventListener('drop', (e) => {
      e.preventDefault();
      tr.classList.remove('is-drag-over');
      if (dragSourceIdx !== null && dragSourceIdx !== rowIdx) {
        reorderBundleRow(bundle, dragSourceIdx, rowIdx, report.rows.length);
      }
      dragSourceIdx = null;
    });
    tr.addEventListener('dragend', () => {
      tr.classList.remove('is-dragging');
      dragSourceIdx = null;
    });
    const specNum = cleanNumber(r.spec);
    const { maxValue, minValue } = buildMinMaxFormulas(1, specNum, r.tolParsed, r.isDeviationRow);
    const hasNumLimits = maxValue !== null && minValue !== null && !r.isAttributeRow;

    const formatNum3 = (v) => {
      if (v === null || v === undefined || v === '') return '';
      if (typeof v === 'number' && Number.isFinite(v)) return v.toFixed(3);
      return String(v);
    };

    const addCell = (val, cls = '') => {
      const td = document.createElement('td');
      if (cls) td.className = cls;
      td.textContent = val === null || val === undefined ? '' : String(val);
      tr.appendChild(td);
      return td;
    };

    const orderTd = document.createElement('td');
    orderTd.className = 'row-order-cell col-order';
    const dragHandle = document.createElement('span');
    dragHandle.className = 'row-drag-handle';
    dragHandle.textContent = '⋮⋮';
    dragHandle.title = 'Drag row to reorder';
    orderTd.appendChild(dragHandle);
    const upBtn = document.createElement('button');
    upBtn.type = 'button';
    upBtn.className = 'btn btn-compact row-move-btn';
    upBtn.textContent = '↑';
    upBtn.title = 'Move row up';
    upBtn.disabled = rowIdx === 0;
    upBtn.addEventListener('click', () => moveBundleRow(bundle, rowIdx, -1, report.rows.length));

    const downBtn = document.createElement('button');
    downBtn.type = 'button';
    downBtn.className = 'btn btn-compact row-move-btn';
    downBtn.textContent = '↓';
    downBtn.title = 'Move row down';
    downBtn.disabled = rowIdx === report.rows.length - 1;
    downBtn.addEventListener('click', () => moveBundleRow(bundle, rowIdx, 1, report.rows.length));

    orderTd.appendChild(upBtn);
    orderTd.appendChild(downBtn);
    tr.appendChild(orderTd);

    const origIdx = r._origIdx !== undefined ? r._origIdx : rowIdx;
    const makeEditable = (td, field, obsIdx = null) => {
      td.contentEditable = 'true';
      td.classList.add('editable-cell');
      td.title = 'Click to edit';
      td.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          td.blur();
        }
      });
      td.addEventListener('blur', () => {
        const raw = td.textContent.trim();
        const prev =
          obsIdx !== null
            ? formatNum3(r.values[obsIdx])
            : field === 'spec'
              ? formatNum3(r.spec)
              : field === 'tolerance'
                ? String(r.tolDisplay ?? '')
                : String(r[field] ?? '');
        if (raw === prev.trim()) return;
        if (!bundle.rowEdits) bundle.rowEdits = {};
        if (!bundle.rowEdits[origIdx]) bundle.rowEdits[origIdx] = {};
        if (obsIdx !== null) {
          const vals = Array.isArray(bundle.rowEdits[origIdx].values)
            ? [...bundle.rowEdits[origIdx].values]
            : [...r.values];
          const num = cleanNumber(raw);
          vals[obsIdx] = num !== null && raw !== '' ? num : raw;
          bundle.rowEdits[origIdx].values = vals;
        } else if (field === 'spec') {
          const num = cleanNumber(raw);
          bundle.rowEdits[origIdx].spec = num !== null && raw !== '' ? num : raw;
        } else {
          bundle.rowEdits[origIdx][field] = raw;
        }
        renderPreviewTable(bundle);
        renderBundlesTable();
        persistWorkspace();
      });
    };

    addCell(r.srNo, 'num-cell col-sr');
    makeEditable(addCell(r.balloonNo, 'code-cell col-balloon'), 'balloonNo');
    makeEditable(addCell(formatNum3(r.spec), 'num-cell col-nominal'), 'spec');
    makeEditable(addCell(r.parameter), 'parameter');
    makeEditable(addCell(r.tolDisplay, 'code-cell'), 'tolerance');
    makeEditable(addCell(r.instrument), 'instrument');

    let allPass = true;
    let anyVal = false;
    for (let k = 0; k < report.obsColCount; k++) {
      const v = r.values[k];
      const td = addCell(formatNum3(v), 'num-cell');
      makeEditable(td, 'values', k);
      if (v !== '' && v !== null && v !== undefined) {
        anyVal = true;
        const ok = hasNumLimits
          ? isObservationPass(v, minValue, maxValue)
          : String(v).trim().toUpperCase() !== 'NOT OK';
        if (!ok) {
          allPass = false;
          td.classList.add('cell-out-tol');
        }
      }
    }

    const remTd = document.createElement('td');
    if (anyVal) {
      const badge = document.createElement('span');
      badge.className = allPass ? 'badge badge-pass' : 'badge badge-fail';
      badge.textContent = allPass ? 'OK' : 'NOT OK';
      remTd.appendChild(badge);
    }
    tr.appendChild(remTd);

    addCell(hasNumLimits ? formatNum3(maxValue) : 'OK', 'num-cell');
    addCell(hasNumLimits ? formatNum3(minValue) : 'OK', 'num-cell');

    previewTbody.appendChild(tr);
  }
}

function triggerBrowserDownload(bytes, fileName, mimeType) {
  const blob = new Blob([bytes], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

async function attachDiagramToBundle(bundle) {
  if (!state.diagramImage?.blob) return;
  try {
    bundle.diagramImageBytes = new Uint8Array(await state.diagramImage.blob.arrayBuffer());
    const mime = state.diagramImage.blob.type || '';
    bundle.diagramImageExt = /jpe?g/i.test(mime) ? 'jpeg' : 'png';
  } catch {
    // Non-fatal
  }
}

async function downloadSingleBundle(bundle, btnEl) {
  const orig = btnEl.textContent;
  try {
    btnEl.disabled = true;
    btnEl.textContent = 'Building .xlsx...';
    await attachDiagramToBundle(bundle);
    const bytes = await generateSingleBundleExcel(bundle);
    const outName = `U171- Layout Report - ${ bundle.partNumber }.xlsx`;
    triggerBrowserDownload(
      bytes,
      outName,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    announce(`Downloaded ${ outName }`);
  } catch (err) {
    showError(`Failed to generate Excel: ${ err.message }`);
  } finally {
    btnEl.disabled = false;
    btnEl.textContent = orig;
  }
}

// Event Listeners
pdfFileInput.addEventListener('change', async (e) => {
  await handleIncomingFiles(e.target.files, false);
  pdfFileInput.value = '';
});

folderFileInput.addEventListener('change', async (e) => {
  await handleIncomingFiles(e.target.files, false);
  folderFileInput.value = '';
});

tplFileInput.addEventListener('change', async (e) => {
  await handleIncomingFiles(e.target.files, true);
  tplFileInput.value = '';
});

function wireDropzone(el, isTemplateOnly) {
  ['dragenter', 'dragover'].forEach((evtName) => {
    el.addEventListener(evtName, (e) => {
      e.preventDefault();
      el.classList.add('is-dragover');
    });
  });
  ['dragleave', 'drop'].forEach((evtName) => {
    el.addEventListener(evtName, (e) => {
      e.preventDefault();
      el.classList.remove('is-dragover');
    });
  });
  el.addEventListener('drop', async (e) => {
    if (e.dataTransfer?.files?.length) {
      await handleIncomingFiles(e.dataTransfer.files, isTemplateOnly);
    }
  });
}

wireDropzone(pdfDropzone, false);
wireDropzone(tplDropzone, true);

bundleSelect.addEventListener('change', () => {
  state.selectedBundleKey = bundleSelect.value;
  const found = state.bundles.find((b) => b.partKey === state.selectedBundleKey);
  if (found) renderPreviewTable(found);
});

downloadSingleBtn.addEventListener('click', () => {
  if (state.bundles[0]) {
    downloadSingleBundle(state.bundles[0], downloadSingleBtn);
  }
});

downloadUniversalBtn.addEventListener('click', async () => {
  if (!state.bundles.length) return;
  const orig = downloadUniversalBtn.textContent;
  try {
    downloadUniversalBtn.disabled = true;
    downloadUniversalBtn.textContent = 'Building universal Excel...';
    const bytes = await generateUniversalExcel(state.bundles);
    const today = new Date().toISOString().slice(0, 10);
    const outName = `U171- Universal Layout & PIST Report (${ state.bundles.length } Parts) - ${ today }.xlsx`;
    triggerBrowserDownload(
      bytes,
      outName,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    announce(`Downloaded universal Excel workbook with ${ state.bundles.length } parts.`);
  } catch (err) {
    showError(`Failed to build universal Excel: ${ err.message }`);
  } finally {
    downloadUniversalBtn.disabled = false;
    downloadUniversalBtn.textContent = orig;
  }
});

downloadSeparateZipBtn.addEventListener('click', async () => {
  if (!state.bundles.length) return;
  const orig = downloadSeparateZipBtn.textContent;
  try {
    downloadSeparateZipBtn.disabled = true;
    downloadSeparateZipBtn.textContent = 'Packaging separate Excels...';
    const zipBytes = await generateSeparateExcelsZip(state.bundles);
    const today = new Date().toISOString().slice(0, 10);
    const outName = `U171- Layout Reports Bundle (${ state.bundles.length } Parts) - ${ today }.zip`;
    triggerBrowserDownload(zipBytes, outName, 'application/zip');
    announce(`Downloaded zip archive containing ${ state.bundles.length } Excel files.`);
  } catch (err) {
    showError(`Failed to build zip archive: ${ err.message }`);
  } finally {
    downloadSeparateZipBtn.disabled = false;
    downloadSeparateZipBtn.textContent = orig;
  }
});

clearAllBtn.addEventListener('click', async () => {
  const hasWork =
    state.uploadedPdfs.length > 0 ||
    state.templateFileNames.length > 0 ||
    Boolean(state.diagramImage);
  if (hasWork) {
    const partsLabel = state.bundles.map((b) => b.partNumber).filter(Boolean).slice(0, 3).join(', ');
    await recordHistoryBatch(
      `Saved before clear${ partsLabel ? ` — ${ partsLabel }` : '' }`
    );
  }
  for (const img of state.templateImages) URL.revokeObjectURL(img.url);
  for (const pdf of state.uploadedPdfs) URL.revokeObjectURL(pdf.url);
  if (state.diagramImage) URL.revokeObjectURL(state.diagramImage.url);
  state.parsedPdfs = [];
  state.uploadedPdfs = [];
  state.selectedPdfName = '';
  state.templateSheets = [];
  state.templateImages = [];
  state.diagramImage = null;
  state.templateFileNames = [];
  state.bundles = [];
  state.selectedBundleKey = '';
  renderDiagramReference();
  showError('');
  recomputeBundlesAndRender();
  clearWorkspace();
  announce('Saved to history and cleared all loaded files.');
});

function updateNavBadges() {
  if (state.templateImages.length > 0) {
    navImagesBadge.textContent = String(state.templateImages.length);
    navImagesBadge.hidden = false;
  } else {
    navImagesBadge.hidden = true;
  }
  if (state.uploadedPdfs.length > 0) {
    navPdfsBadge.textContent = String(state.uploadedPdfs.length);
    navPdfsBadge.hidden = false;
  } else {
    navPdfsBadge.hidden = true;
  }
  if (state.historyBatches.length > 0) {
    navHistoryBadge.textContent = String(state.historyBatches.length);
    navHistoryBadge.hidden = false;
  } else {
    navHistoryBadge.hidden = true;
  }
}

function setActiveTab(tab) {
  state.activeTab = tab;
  for (const btn of appNav.querySelectorAll('.nav-tab')) {
    btn.classList.toggle('is-active', btn.dataset.tab === tab);
  }
  applyActiveTabVisibility();
}

function applyActiveTabVisibility() {
  const tab = state.activeTab;
  const hasBundles = state.bundles.length > 0;

  introRow.hidden = tab !== 'upload';
  uploadGrid.hidden = tab !== 'upload';
  emptyState.hidden = tab !== 'upload' || hasBundles;

  resultsSection.hidden = !(hasBundles && (tab === 'upload' || tab === 'preview'));
  if (hasBundles) {
    const showBundles = tab === 'upload';
    const showPreview = tab === 'preview';
    multiBundlePrompt.hidden = !showBundles || state.bundles.length <= 1;
    singleBundleBar.hidden = !showBundles || state.bundles.length !== 1;
    if (bundlesLedgerHeader) bundlesLedgerHeader.hidden = !showBundles;
    if (bundlesTableWrap) bundlesTableWrap.hidden = !showBundles;
    if (previewHeader) previewHeader.hidden = !showPreview;
    if (previewTableWrap) previewTableWrap.hidden = !showPreview;
  }

  excelImagesSection.hidden = tab !== 'images' || state.templateImages.length === 0;
  pdfViewerSection.hidden = tab !== 'pdfs' || state.uploadedPdfs.length === 0;
  historySection.hidden = tab !== 'history';
}

appNav.addEventListener('click', (e) => {
  const btn = e.target.closest('.nav-tab');
  if (!btn || !btn.dataset.tab) return;
  setActiveTab(btn.dataset.tab);
});

function moveBundleRow(bundle, index, delta, totalRows) {
  const target = index + delta;
  if (target < 0 || target >= totalRows) return;
  if (!Array.isArray(bundle.rowOrder) || bundle.rowOrder.length !== totalRows) {
    bundle.rowOrder = Array.from({ length: totalRows }, (_, i) => i);
  }
  const tmp = bundle.rowOrder[index];
  bundle.rowOrder[index] = bundle.rowOrder[target];
  bundle.rowOrder[target] = tmp;
  renderPreviewTable(bundle);
  persistWorkspace();
}

function reorderBundleRow(bundle, fromIdx, toIdx, totalRows) {
  if (fromIdx === toIdx || fromIdx < 0 || toIdx < 0 || fromIdx >= totalRows || toIdx >= totalRows) {
    return;
  }
  if (!Array.isArray(bundle.rowOrder) || bundle.rowOrder.length !== totalRows) {
    bundle.rowOrder = Array.from({ length: totalRows }, (_, i) => i);
  }
  const [moved] = bundle.rowOrder.splice(fromIdx, 1);
  bundle.rowOrder.splice(toIdx, 0, moved);
  renderPreviewTable(bundle);
  persistWorkspace();
}

previewTable.classList.add('pin-key-cols');

pinColsBtn.addEventListener('click', () => {
  const pinned = previewTable.classList.toggle('pin-key-cols');
  pinColsBtn.classList.toggle('is-pinned', pinned);
  pinColsBtn.textContent = pinned ? '📌 Columns Pinned' : 'Pin Sr/Balloon/Nominal';
});

resetRowOrderBtn.addEventListener('click', () => {
  const current = state.bundles.find((b) => b.partKey === state.selectedBundleKey) || state.bundles[0];
  if (!current) return;
  delete current.rowOrder;
  delete current.aiExtraRows;
  delete current.lastAiSort;
  aiSortSummary.hidden = true;
  renderPreviewTable(current);
  renderBundlesTable();
  persistWorkspace();
  announce('Reset row order to default.');
});

async function pdfFirstPageToPngBlob(file) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data: bytes }).promise;
  const page = await pdf.getPage(1);
  const viewport = page.getViewport({ scale: 2.0 });
  const canvas = document.createElement('canvas');
  canvas.width = viewport.width;
  canvas.height = viewport.height;
  const ctx = canvas.getContext('2d');
  await page.render({ canvasContext: ctx, viewport }).promise;
  return await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
}

diagramImageInput.addEventListener('change', async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  if (state.diagramImage) URL.revokeObjectURL(state.diagramImage.url);

  let imageBlob = file;
  if (file.type === 'application/pdf' || /\.pdf$/i.test(file.name)) {
    try {
      imageBlob = await pdfFirstPageToPngBlob(file);
    } catch (err) {
      showError(`Could not render PDF diagram: ${ err.message }`);
      diagramImageInput.value = '';
      return;
    }
  }

  state.diagramImage = {
    name: file.name,
    blob: imageBlob,
    url: URL.createObjectURL(imageBlob),
    rotation: 0,
    zoom: 1,
    panX: 0,
    panY: 0
  };
  diagramImageInput.value = '';
  renderDiagramReference();
  persistWorkspace();
  announce(`Loaded diagram ${ file.name }.`);
});

analyzeDrawingBtn.addEventListener('click', async () => {
  if (!state.diagramImage?.blob) {
    showError('Please upload a diagram image first.');
    return;
  }
  const current = state.bundles.find((b) => b.partKey === state.selectedBundleKey) || state.bundles[0];
  if (!current) {
    showError('Please upload CMM PDFs first.');
    return;
  }

  const origText = analyzeDrawingBtn.textContent;
  analyzeDrawingBtn.disabled = true;
  analyzeDrawingBtn.textContent = 'Analyzing drawing…';
  showError('');

  try {
    const { header, items } = await analyzeDrawingImage(state.diagramImage.blob);
    if (header && Object.keys(header).length > 0) {
      current.aiHeader = header;
    }
    const report = buildReportRowsForBundle(current);
    const { matchedCount, addedCount, totalItems, extractedItems, changes } = matchAndSortRowsByDrawing(
      current,
      report.rows,
      items,
      report.obsColCount
    );
    current.lastAiSort = { matchedCount, addedCount, totalItems, extractedItems, changes };
    renderAiSortSummary(matchedCount, totalItems, extractedItems, changes);
    renderPreviewTable(current);
    renderBundlesTable();
    persistWorkspace();
    announce(`AI matched ${ matchedCount } rows from ${ totalItems } drawing balloons and sorted by balloon number.`);
  } catch (err) {
    showError(`AI Drawing Analysis failed: ${ err.message }`);
  } finally {
    analyzeDrawingBtn.disabled = false;
    analyzeDrawingBtn.textContent = origText;
  }
});

aiSortCloseBtn.addEventListener('click', () => {
  aiSortSummary.hidden = true;
  aiSortToggleBtn.textContent = 'Show AI Summary';
});

aiSortToggleBtn.addEventListener('click', () => {
  const current = state.bundles.find((b) => b.partKey === state.selectedBundleKey) || state.bundles[0];
  if (!current?.lastAiSort) return;
  if (aiSortSummary.hidden) {
    const { matchedCount, totalItems, extractedItems, changes } = current.lastAiSort;
    renderAiSortSummary(matchedCount, totalItems, extractedItems, changes);
    aiSortToggleBtn.textContent = 'Hide AI Summary';
  } else {
    aiSortSummary.hidden = true;
    aiSortToggleBtn.textContent = 'Show AI Summary';
  }
});

function renderAiSortSummary(matchedCount, totalItems, extractedItems, changes) {
  aiSortTitle.textContent = `AI Drawing Sort: ${ matchedCount } rows matched from ${ totalItems } balloons`;
  aiSortExtracted.innerHTML = '';
  for (const item of extractedItems) {
    const chip = document.createElement('span');
    chip.className = 'ai-balloon-chip num';
    chip.textContent = `#${ item.balloon } → ${ item.nominal }`;
    aiSortExtracted.appendChild(chip);
  }

  aiSortTbody.innerHTML = '';
  for (const ch of changes) {
    const tr = document.createElement('tr');
    const cells = [ch.oldPos, ch.newPos, ch.balloon, ch.parameter, ch.nominal, ch.status];
    cells.forEach((val, idx) => {
      const td = document.createElement('td');
      if (idx === 0 || idx === 1 || idx === 2 || idx === 4) td.className = 'num-cell';
      if (idx === 5) {
        const badge = document.createElement('span');
        badge.className = `badge ${ ch.status === 'Unmatched' ? 'badge-neutral' : 'badge-ok' }`;
        badge.textContent = val;
        td.appendChild(badge);
      } else {
        td.textContent = val === null || val === undefined ? '' : String(val);
      }
      tr.appendChild(td);
    });
    aiSortTbody.appendChild(tr);
  }
  aiSortSummary.hidden = false;
}

diagramRotateBtn.addEventListener('click', () => {
  if (!state.diagramImage) return;
  state.diagramImage.rotation = (state.diagramImage.rotation + 90) % 360;
  renderDiagramReference();
});

diagramZoomInBtn.addEventListener('click', () => {
  if (!state.diagramImage) return;
  state.diagramImage.zoom = Math.min(3, +(state.diagramImage.zoom + 0.25).toFixed(2));
  renderDiagramReference();
});

diagramZoomOutBtn.addEventListener('click', () => {
  if (!state.diagramImage) return;
  state.diagramImage.zoom = Math.max(0.5, +(state.diagramImage.zoom - 0.25).toFixed(2));
  if (state.diagramImage.zoom <= 1) {
    state.diagramImage.panX = 0;
    state.diagramImage.panY = 0;
  }
  renderDiagramReference();
});

// Pan inside the zoomed image by dragging #diagram-ref-body
let isPanningDiagram = false;
let panStartX = 0;
let panStartY = 0;

diagramRefBody.addEventListener('mousedown', (e) => {
  if (!state.diagramImage) return;
  e.preventDefault();
  isPanningDiagram = true;
  panStartX = e.clientX - (state.diagramImage.panX || 0);
  panStartY = e.clientY - (state.diagramImage.panY || 0);
  diagramRefBody.classList.add('is-panning');
});

window.addEventListener('mousemove', (e) => {
  if (!isPanningDiagram || !state.diagramImage) return;
  state.diagramImage.panX = e.clientX - panStartX;
  state.diagramImage.panY = e.clientY - panStartY;
  renderDiagramReference();
});

window.addEventListener('mouseup', () => {
  if (isPanningDiagram) {
    isPanningDiagram = false;
    diagramRefBody.classList.remove('is-panning');
  }
});

// Trackpad two-finger pinch-to-zoom (fires wheel event with ctrlKey: true)
diagramRefBody.addEventListener(
  'wheel',
  (e) => {
    if (!state.diagramImage) return;
    if (e.ctrlKey || e.metaKey) {
      e.preventDefault();
      const step = -e.deltaY * 0.01;
      const nextZoom = Math.min(4, Math.max(0.5, +(state.diagramImage.zoom + step).toFixed(2)));
      state.diagramImage.zoom = nextZoom;
      if (nextZoom <= 1) {
        state.diagramImage.panX = 0;
        state.diagramImage.panY = 0;
      }
      renderDiagramReference();
    }
  },
  { passive: false }
);

diagramDockLeftBtn.addEventListener('click', () => {
  diagramRefPanel.style.left = '16px';
  diagramRefPanel.style.right = 'auto';
  diagramRefPanel.style.top = '96px';
});

diagramDockRightBtn.addEventListener('click', () => {
  diagramRefPanel.style.left = 'auto';
  diagramRefPanel.style.right = '16px';
  diagramRefPanel.style.top = '96px';
});

// Drag floating diagram window by its header
let isDraggingDiagram = false;
let dragOffsetX = 0;
let dragOffsetY = 0;

diagramDragHeader.addEventListener('mousedown', (e) => {
  if (e.target.closest('button')) return;
  isDraggingDiagram = true;
  const rect = diagramRefPanel.getBoundingClientRect();
  dragOffsetX = e.clientX - rect.left;
  dragOffsetY = e.clientY - rect.top;
  diagramRefPanel.style.right = 'auto';
  diagramRefPanel.style.left = `${ rect.left }px`;
  diagramRefPanel.style.top = `${ rect.top }px`;
});

window.addEventListener('mousemove', (e) => {
  if (!isDraggingDiagram) return;
  const maxX = Math.max(0, window.innerWidth - 120);
  const maxY = Math.max(0, window.innerHeight - 60);
  const nextX = Math.min(maxX, Math.max(0, e.clientX - dragOffsetX));
  const nextY = Math.min(maxY, Math.max(0, e.clientY - dragOffsetY));
  diagramRefPanel.style.left = `${ nextX }px`;
  diagramRefPanel.style.top = `${ nextY }px`;
});

window.addEventListener('mouseup', () => {
  isDraggingDiagram = false;
});

diagramZoomBtn.addEventListener('click', () => {
  if (!state.diagramImage) return;
  lightboxTitle.textContent = state.diagramImage.name;
  lightboxImg.src = state.diagramImage.url;
  lightboxImg.alt = state.diagramImage.name;
  lightboxImg.style.transform = `rotate(${ state.diagramImage.rotation }deg)`;
  imageLightbox.showModal();
});

diagramMinBtn.addEventListener('click', () => {
  if (!state.diagramImage) return;
  state.diagramImage.minimized = !state.diagramImage.minimized;
  renderDiagramReference();
});

diagramClearBtn.addEventListener('click', () => {
  if (state.diagramImage) URL.revokeObjectURL(state.diagramImage.url);
  state.diagramImage = null;
  renderDiagramReference();
});

function renderDiagramReference() {
  if (!state.diagramImage) {
    diagramRefPanel.hidden = true;
    analyzeDrawingBtn.hidden = true;
    if (diagramUploadStatus) diagramUploadStatus.textContent = 'Optional — no diagram loaded';
    diagramRefImg.src = '';
    diagramRefImg.style.transform = '';
    return;
  }
  diagramRefPanel.hidden = false;
  analyzeDrawingBtn.hidden = false;
  if (diagramUploadStatus) diagramUploadStatus.textContent = `Loaded: ${ state.diagramImage.name }`;
  const isMin = Boolean(state.diagramImage.minimized);
  diagramRefPanel.classList.toggle('is-minimized', isMin);
  diagramMinBtn.textContent = isMin ? '▢' : '_';
  diagramMinBtn.title = isMin ? 'Restore window' : 'Minimize window';
  diagramRefName.textContent = `Diagram: ${ state.diagramImage.name }`;
  diagramRefImg.src = state.diagramImage.url;
  diagramZoomLabel.textContent = `${ Math.round(state.diagramImage.zoom * 100) }%`;
  const panX = state.diagramImage.panX || 0;
  const panY = state.diagramImage.panY || 0;
  diagramRefImg.style.transform = `translate(${ panX }px, ${ panY }px) scale(${ state.diagramImage.zoom }) rotate(${ state.diagramImage.rotation }deg)`;
}

function renderExcelImages() {
  if (state.templateImages.length === 0) {
    excelImagesSection.hidden = true;
    excelImagesGrid.innerHTML = '';
    return;
  }
  excelImagesSection.hidden = false;
  excelImagesCount.textContent = `${ state.templateImages.length } ${
    state.templateImages.length === 1 ? 'image' : 'images'
  }`;
  excelImagesGrid.innerHTML = '';

  for (const img of state.templateImages) {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'excel-image-card';
    card.title = `Preview ${ img.name }`;

    const thumb = document.createElement('img');
    thumb.src = img.url;
    thumb.alt = img.name;
    thumb.loading = 'lazy';

    const meta = document.createElement('div');
    meta.className = 'excel-image-meta';
    const nameEl = document.createElement('span');
    nameEl.className = 'excel-image-name num';
    nameEl.textContent = img.name;
    const srcEl = document.createElement('span');
    srcEl.className = 'excel-image-source';
    srcEl.textContent = img.sourceFile;

    meta.appendChild(nameEl);
    meta.appendChild(srcEl);
    card.appendChild(thumb);
    card.appendChild(meta);

    card.addEventListener('click', () => {
      lightboxTitle.textContent = `${ img.name } — ${ img.sourceFile }`;
      lightboxImg.src = img.url;
      lightboxImg.alt = img.name;
      imageLightbox.showModal();
    });

    excelImagesGrid.appendChild(card);
  }
}

lightboxCloseBtn.addEventListener('click', () => {
  imageLightbox.close();
});

imageLightbox.addEventListener('click', (e) => {
  if (e.target === imageLightbox) {
    imageLightbox.close();
  }
});

function renderPdfViewer() {
  if (state.uploadedPdfs.length === 0) {
    pdfViewerSection.hidden = true;
    pdfViewerList.innerHTML = '';
    pdfViewerFrame.src = 'about:blank';
    pdfViewerActiveName.textContent = 'No PDF selected';
    pdfViewerOpenLink.hidden = true;
    return;
  }

  pdfViewerSection.hidden = false;
  pdfViewerCount.textContent = `${ state.uploadedPdfs.length } ${
    state.uploadedPdfs.length === 1 ? 'PDF' : 'PDFs'
  }`;

  if (!state.uploadedPdfs.some((p) => p.fileName === state.selectedPdfName)) {
    state.selectedPdfName = state.uploadedPdfs[0].fileName;
  }

  pdfViewerList.innerHTML = '';
  for (const pdf of state.uploadedPdfs) {
    const isActive = pdf.fileName === state.selectedPdfName;
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.role = 'tab';
    btn.ariaSelected = String(isActive);
    btn.className = `pdf-list-item${ isActive ? ' is-active' : '' }`;

    const title = document.createElement('span');
    title.className = 'pdf-item-name num';
    title.textContent = pdf.fileName;

    const sub = document.createElement('span');
    sub.className = 'pdf-item-meta';
    sub.textContent = pdf.isCmm
      ? `${ pdf.partNumber || 'CMM' }${ pdf.pieceNumber ? ` · Piece ${ pdf.pieceNumber }` : '' }`
      : 'Drawing / non-CMM PDF';

    btn.appendChild(title);
    btn.appendChild(sub);

    btn.addEventListener('click', () => {
      state.selectedPdfName = pdf.fileName;
      renderPdfViewer();
    });

    pdfViewerList.appendChild(btn);

    if (isActive) {
      if (pdfViewerFrame.getAttribute('src') !== pdf.url) {
        pdfViewerFrame.src = pdf.url;
      }
      pdfViewerActiveName.textContent = pdf.fileName;
      pdfViewerOpenLink.href = pdf.url;
      pdfViewerOpenLink.hidden = false;
    }
  }
}

// Persist & Restore Workspace in IndexedDB (localhost)
function persistWorkspace() {
  const bundleCustomizations = {};
  for (const b of state.bundles) {
    if (b.rowOrder || b.rowEdits || b.aiExtraRows || b.aiHeader) {
      bundleCustomizations[b.partKey] = {
        rowOrder: b.rowOrder || null,
        rowEdits: b.rowEdits || null,
        aiExtraRows: b.aiExtraRows || null,
        aiHeader: b.aiHeader || null,
        lastAiSort: b.lastAiSort || null
      };
    }
  }
  saveWorkspace({
    parsedPdfs: state.parsedPdfs,
    uploadedPdfs: state.uploadedPdfs.map(({ fileName, blob, partNumber, pieceNumber, isCmm }) => ({
      fileName,
      blob,
      partNumber,
      pieceNumber,
      isCmm
    })),
    templateSheets: state.templateSheets,
    templateFileNames: state.templateFileNames,
    templateImages: state.templateImages.map(({ sourceFile, name, mimeType, blob }) => ({
      sourceFile,
      name,
      mimeType,
      blob
    })),
    diagramImage: state.diagramImage
      ? {
          name: state.diagramImage.name,
          blob: state.diagramImage.blob,
          rotation: state.diagramImage.rotation,
          zoom: state.diagramImage.zoom
        }
      : null,
    bundleCustomizations,
    selectedBundleKey: state.selectedBundleKey,
    selectedPdfName: state.selectedPdfName,
    activeTab: state.activeTab
  });
}

async function recordHistoryBatch(label) {
  const bundleCustomizations = {};
  for (const b of state.bundles) {
    if (b.rowOrder || b.rowEdits || b.aiExtraRows || b.aiHeader) {
      bundleCustomizations[b.partKey] = {
        rowOrder: b.rowOrder || null,
        rowEdits: b.rowEdits || null,
        aiExtraRows: b.aiExtraRows || null,
        aiHeader: b.aiHeader || null,
        lastAiSort: b.lastAiSort || null
      };
    }
  }
  const batch = {
    id: `batch-${ Date.now() }-${ Math.random().toString(36).slice(2, 7) }`,
    timestamp: Date.now(),
    label: label || 'Upload Batch',
    pdfCount: state.uploadedPdfs.length,
    xlsxCount: state.templateFileNames.length,
    imageCount: state.templateImages.length + (state.diagramImage ? 1 : 0),
    snapshot: {
      parsedPdfs: state.parsedPdfs,
      uploadedPdfs: state.uploadedPdfs.map(({ fileName, blob, partNumber, pieceNumber, isCmm }) => ({
        fileName,
        blob,
        partNumber,
        pieceNumber,
        isCmm
      })),
      templateSheets: state.templateSheets,
      templateFileNames: state.templateFileNames,
      templateImages: state.templateImages.map(({ sourceFile, name, mimeType, blob }) => ({
        sourceFile,
        name,
        mimeType,
        blob
      })),
      diagramImage: state.diagramImage
        ? {
            name: state.diagramImage.name,
            blob: state.diagramImage.blob,
            rotation: state.diagramImage.rotation,
            zoom: state.diagramImage.zoom
          }
        : null,
      bundleCustomizations
    }
  };
  await addHistoryBatch(batch);
  state.historyBatches = await loadHistoryBatches();
  renderHistoryList();
  updateNavBadges();
}

function renderHistoryList() {
  historyCount.textContent = `${ state.historyBatches.length } ${
    state.historyBatches.length === 1 ? 'batch' : 'batches'
  }`;
  historyList.innerHTML = '';

  if (state.historyBatches.length === 0) {
    const empty = document.createElement('p');
    empty.className = 'preview-note';
    empty.textContent = 'No upload batches recorded yet. Upload PDFs, Excel templates, or images to build your history.';
    historyList.appendChild(empty);
    return;
  }

  for (const batch of state.historyBatches) {
    const card = document.createElement('div');
    card.className = 'history-card';

    const info = document.createElement('div');
    info.className = 'history-info';

    const title = document.createElement('div');
    title.className = 'history-title';
    title.textContent = batch.label;

    const meta = document.createElement('div');
    meta.className = 'history-meta num';
    const dt = new Date(batch.timestamp).toLocaleString();
    meta.textContent = `${ dt } · ${ batch.pdfCount } PDFs · ${ batch.xlsxCount } Excel · ${ batch.imageCount } Images`;

    info.appendChild(title);
    info.appendChild(meta);

    const actions = document.createElement('div');
    actions.className = 'history-actions';

    const loadBtn = document.createElement('button');
    loadBtn.type = 'button';
    loadBtn.className = 'btn btn-compact btn-primary';
    loadBtn.textContent = 'Load batch';
    loadBtn.addEventListener('click', () => {
      applySnapshotToState(batch.snapshot);
      persistWorkspace();
      setActiveTab('preview');
      announce(`Loaded batch ${ batch.label }.`);
    });

    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'btn btn-compact';
    delBtn.textContent = 'Delete';
    delBtn.addEventListener('click', async () => {
      await deleteHistoryBatch(batch.id);
      state.historyBatches = await loadHistoryBatches();
      renderHistoryList();
      updateNavBadges();
    });

    actions.appendChild(loadBtn);
    actions.appendChild(delBtn);
    card.appendChild(info);
    card.appendChild(actions);
    historyList.appendChild(card);
  }
}

function applySnapshotToState(saved) {
  for (const img of state.templateImages) URL.revokeObjectURL(img.url);
  for (const pdf of state.uploadedPdfs) URL.revokeObjectURL(pdf.url);
  if (state.diagramImage) URL.revokeObjectURL(state.diagramImage.url);

  state.parsedPdfs = Array.isArray(saved.parsedPdfs) ? saved.parsedPdfs : [];
  state.templateSheets = Array.isArray(saved.templateSheets) ? saved.templateSheets : [];
  state.templateFileNames = Array.isArray(saved.templateFileNames) ? saved.templateFileNames : [];
  state.selectedBundleKey = saved.selectedBundleKey || '';
  state.selectedPdfName = saved.selectedPdfName || '';

  state.uploadedPdfs = (saved.uploadedPdfs || [])
    .filter((p) => p.blob)
    .map((p) => ({
      ...p,
      url: URL.createObjectURL(p.blob)
    }));

  state.templateImages = (saved.templateImages || [])
    .filter((img) => img.blob)
    .map((img) => ({
      ...img,
      url: URL.createObjectURL(img.blob)
    }));

  if (saved.diagramImage && saved.diagramImage.blob) {
    state.diagramImage = {
      name: saved.diagramImage.name,
      blob: saved.diagramImage.blob,
      url: URL.createObjectURL(saved.diagramImage.blob),
      rotation: saved.diagramImage.rotation || 0,
      zoom: saved.diagramImage.zoom || 1,
      panX: 0,
      panY: 0,
      minimized: false
    };
  } else {
    state.diagramImage = null;
  }

  recomputeBundlesAndRender();

  if (saved.bundleCustomizations) {
    for (const b of state.bundles) {
      const cust = saved.bundleCustomizations[b.partKey];
      if (cust) {
        if (cust.rowOrder) b.rowOrder = cust.rowOrder;
        if (cust.rowEdits) b.rowEdits = cust.rowEdits;
        if (cust.aiExtraRows) b.aiExtraRows = cust.aiExtraRows;
        if (cust.aiHeader) b.aiHeader = cust.aiHeader;
        if (cust.lastAiSort) b.lastAiSort = cust.lastAiSort;
      }
    }
    if (state.bundles.length > 0) {
      renderBundlesTable();
      renderBundleSelectorAndPreview();
    }
  }

  renderDiagramReference();
}

async function restoreWorkspace() {
  state.historyBatches = await loadHistoryBatches();
  renderHistoryList();

  const saved = await loadWorkspace();
  if (!saved) {
    updateNavBadges();
    return;
  }

  state.activeTab = saved.activeTab || 'upload';
  applySnapshotToState(saved);
  setActiveTab(state.activeTab);
}

restoreWorkspace();

// PWA Service Worker & Install Prompt for Phone / Desktop Home Screen
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  });
}

let deferredInstallPrompt = null;
window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  deferredInstallPrompt = e;
  installPwaBtn.hidden = false;
});

installPwaBtn.addEventListener('click', async () => {
  if (!deferredInstallPrompt) return;
  deferredInstallPrompt.prompt();
  await deferredInstallPrompt.userChoice;
  deferredInstallPrompt = null;
  installPwaBtn.hidden = true;
});
