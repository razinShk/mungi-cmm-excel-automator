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

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

// Application State
const state = {
  parsedPdfs: [],       // Array of parsed PDF docs
  uploadedPdfs: [],     // Array of { fileName, url, partNumber, pieceNumber, isCmm }
  selectedPdfName: '',
  templateSheets: [],   // Array of parsed template sheets from uploaded .xlsx files
  templateImages: [],   // Array of { sourceFile, name, mimeType, url }
  templateFileNames: [],
  bundles: [],
  selectedBundleKey: ''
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

  if (state.bundles.length === 0) {
    emptyState.hidden = state.templateImages.length > 0 || state.uploadedPdfs.length > 0;
    resultsSection.hidden = true;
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

  previewThead.innerHTML = '';
  const headTr = document.createElement('tr');
  const cols = ['Sr.', 'Balloon', 'Parameter', 'Nominal', 'Tolerance', 'Inst.'];
  for (let k = 0; k < report.obsColCount; k++) cols.push(`Obs ${ k + 1 }`);
  cols.push('Remark', 'Max', 'Min');

  for (const c of cols) {
    const th = document.createElement('th');
    th.scope = 'col';
    th.textContent = c;
    headTr.appendChild(th);
  }
  previewThead.appendChild(headTr);

  previewTbody.innerHTML = '';
  for (const r of report.rows) {
    const tr = document.createElement('tr');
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

    addCell(r.srNo, 'num-cell');
    addCell(r.balloonNo, 'code-cell');
    addCell(r.parameter);
    addCell(formatNum3(r.spec), 'num-cell');
    addCell(r.tolDisplay, 'code-cell');
    addCell(r.instrument);

    let allPass = true;
    let anyVal = false;
    for (let k = 0; k < report.obsColCount; k++) {
      const v = r.values[k];
      const td = addCell(formatNum3(v), 'num-cell');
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

async function downloadSingleBundle(bundle, btnEl) {
  const orig = btnEl.textContent;
  try {
    btnEl.disabled = true;
    btnEl.textContent = 'Building .xlsx...';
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

clearAllBtn.addEventListener('click', () => {
  for (const img of state.templateImages) URL.revokeObjectURL(img.url);
  for (const pdf of state.uploadedPdfs) URL.revokeObjectURL(pdf.url);
  state.parsedPdfs = [];
  state.uploadedPdfs = [];
  state.selectedPdfName = '';
  state.templateSheets = [];
  state.templateImages = [];
  state.templateFileNames = [];
  state.bundles = [];
  state.selectedBundleKey = '';
  showError('');
  recomputeBundlesAndRender();
  announce('Cleared all loaded files.');
});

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
