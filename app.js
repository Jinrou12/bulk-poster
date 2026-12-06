/**
 * Bulk Poster Generator Engine — Audited & Hardened Version
 * Canvas editor with Excel Merge Fields, Auto-Fit Khmer Wrapping,
 * Real Photo Frames, Undo/Redo History, Snap Guides & Multi-Format Export
 */

(function () {
  'use strict';

  // ──────────────────────────────────────────────────────────────────────────
  // Canonical Font Constants (synced 1:1 with index.html <option value>)
  // ──────────────────────────────────────────────────────────────────────────
  const FONT_MOUL = "'Moul', 'Khmer OS Muol Light', 'Khmer OS Muol', 'Kh Muol', 'MoolBoran', serif";
  const FONT_BATTAMBANG = "'Battambang', 'Khmer OS Battambang', 'Kh Battambang', sans-serif";

  // ──────────────────────────────────────────────────────────────────────────
  // Global Application State (mutated via central helpers)
  // ──────────────────────────────────────────────────────────────────────────
  const state = {
    canvas: null,
    ctx: null,
    bgImage: null,
    isCustomTemplate: false,
    hasCustomExcel: false,
    hasExportedOnce: false,

    templateWidth: 1200,
    templateHeight: 630,
    zoomLevel: 1.0,

    mode: 'template',        // 'template' | 'preview'
    currentRecordIndex: 0,

    ticketFilter: 'all',     // 'all' | 'selected' | 'single' | 'multiple'
    modalTabFilter: 'all',   // 'all' | 'selected' | 'single' | 'multiple'
    modalSearchQuery: '',

    elements: [],            // All canvas elements
    selectedElementId: null,

    excelHeaders: [],
    excelRows: [],
    selectedRowIndices: null, // Set<number> | null

    photoLibrary: {},        // { [normalizedKey]: { name, dataUrl } }

    cancelExport: false,
    isExportRunning: false,
    pendingExportFilteredOnly: false,
    pendingExportRows: [],
    pendingExportZipName: 'Posters_Export.zip',

    exportFilenamePreset: 'index_name', // 'name_only' | 'index_name' | 'name_ticket' | 'custom'
    exportFilenameCustomPattern: 'poster_{{ Index }}_{{ Name }}',
    exportFormat: 'png',                // 'png' | 'jpeg' | 'pdf_a4'
    exportPackageMode: 'zip',           // 'zip' | 'individual'
    pdfPerPage: 1,                      // 1 | 2 | 4 | 6 | 8 | 9 | 10
    pdfOrientation: 'auto',             // 'auto' | 'portrait' | 'landscape'
    pdfMarginMm: 8,
    pdfGapMm: 4,
    pdfCutMarks: true,

    activeSnapGuides: { v: null, h: null },

    dragState: {
      isDragging: false,
      isResizing: false,
      resizePos: 'se',
      hasMoved: false,
      startX: 0,
      startY: 0,
      elementStartX: 0,
      elementStartY: 0,
      elementStartW: 0,
      elementStartH: 0
    },

    history: {
      undoStack: [],
      redoStack: [],
      max: 40
    }
  };

  // In-memory decoded HTMLImageElement cache for photo frames (key = dataUrl or URL)
  const photoImageCache = new Map();
  let rawExcelRows = [];

  // ──────────────────────────────────────────────────────────────────────────
  // DOM References
  // ──────────────────────────────────────────────────────────────────────────
  const dom = {
    canvas:                    document.getElementById('posterCanvas'),
    canvasWrapper:             document.getElementById('canvasWrapper'),
    canvasViewport:            document.getElementById('canvasViewport'),
    canvasOverlay:             document.getElementById('canvasOverlay'),

    sidebarLeft:               document.querySelector('.sidebar-left'),
    sidebarRight:              document.querySelector('.sidebar-right'),
    btnToggleLeftSidebar:      document.getElementById('btnToggleLeftSidebar'),
    btnToggleRightSidebar:     document.getElementById('btnToggleRightSidebar'),
    mobileDrawerBackdrop:      document.getElementById('mobileDrawerBackdrop'),
    toastContainer:            document.getElementById('toastContainer'),

    stepWizard:                document.getElementById('stepWizard'),
    btnUndo:                   document.getElementById('btnUndo'),
    btnRedo:                   document.getElementById('btnRedo'),
    btnOpenHelpModal:          document.getElementById('btnOpenHelpModal'),
    helpModal:                 document.getElementById('helpModal'),
    btnCloseHelpModal:         document.getElementById('btnCloseHelpModal'),
    btnCloseHelpModal2:        document.getElementById('btnCloseHelpModal2'),

    templateUploadInput:       document.getElementById('templateUploadInput'),
    excelUploadInput:          document.getElementById('excelUploadInput'),
    btnOpenTemplatesModal:     document.getElementById('btnOpenTemplatesModal'),
    btnClearState:             document.getElementById('btnClearState'),
    btnBatchExport:            document.getElementById('btnBatchExport'),

    btnAddText:                document.getElementById('btnAddText'),
    btnAddPhotoFrame:          document.getElementById('btnAddPhotoFrame'),
    btnAddQrCode:              document.getElementById('btnAddQrCode'),
    btnAddShape:               document.getElementById('btnAddShape'),
    mergeFieldsContainer:      document.getElementById('mergeFieldsContainer'),
    excelStatusBadge:          document.getElementById('excelStatusBadge'),
    layersList:                document.getElementById('layersList'),

    btnPrevRecord:             document.getElementById('btnPrevRecord'),
    btnNextRecord:             document.getElementById('btnNextRecord'),
    btnGroupDuplicateNames:    document.getElementById('btnGroupDuplicateNames'),
    filterTicketType:          document.getElementById('filterTicketType'),
    filteredCountBadge:        document.getElementById('filteredCountBadge'),
    recordDropdown:            document.getElementById('recordDropdown'),
    modeTemplateBtn:           document.getElementById('modeTemplateBtn'),
    modePreviewBtn:            document.getElementById('modePreviewBtn'),
    modeGridBtn:               document.getElementById('modeGridBtn'),
    gridPreviewPanel:          document.getElementById('gridPreviewPanel'),
    gridPreviewCountText:      document.getElementById('gridPreviewCountText'),
    btnGridBackToEdit:         document.getElementById('btnGridBackToEdit'),
    gridPreviewSearchInput:    document.getElementById('gridPreviewSearchInput'),
    btnClearGridSearch:        document.getElementById('btnClearGridSearch'),
    gridSizeGroup:             document.getElementById('gridSizeGroup'),
    btnGridExportNow:          document.getElementById('btnGridExportNow'),
    gridPreviewScroller:       document.getElementById('gridPreviewScroller'),
    gridPreviewCards:          document.getElementById('gridPreviewCards'),
    gridQuickEditModal:        document.getElementById('gridQuickEditModal'),
    gridQuickEditTitle:        document.getElementById('gridQuickEditTitle'),
    btnCloseGridQuickEdit:     document.getElementById('btnCloseGridQuickEdit'),
    gridQuickEditCanvas:       document.getElementById('gridQuickEditCanvas'),
    gridQuickEditFields:       document.getElementById('gridQuickEditFields'),
    btnCancelGridQuickEdit:    document.getElementById('btnCancelGridQuickEdit'),
    btnSaveGridQuickEdit:      document.getElementById('btnSaveGridQuickEdit'),
    btnZoomIn:                 document.getElementById('btnZoomIn'),
    btnZoomOut:                document.getElementById('btnZoomOut'),
    btnResetZoom:              document.getElementById('btnResetZoom'),
    zoomLevelDisplay:          document.getElementById('zoomLevel'),

    elementProperties:         document.getElementById('elementProperties'),
    noSelectionText:           document.getElementById('noSelectionText'),
    textPropsSection:          document.getElementById('textPropsSection'),
    photoPropsSection:         document.getElementById('photoPropsSection'),
    qrPropsSection:            document.getElementById('qrPropsSection'),
    shapePropsSection:         document.getElementById('shapePropsSection'),
    textGroup:                 document.getElementById('textGroup'),
    propText:                  document.getElementById('propText'),
    propFontFamily:            document.getElementById('propFontFamily'),
    propFontSize:              document.getElementById('propFontSize'),
    propAlign:                 document.getElementById('propAlign'),
    propFontWeight:            document.getElementById('propFontWeight'),
    propLineHeight:            document.getElementById('propLineHeight'),
    propAutoFit:               document.getElementById('propAutoFit'),
    propUseKhmerDigits:        document.getElementById('propUseKhmerDigits'),
    propColor:                 document.getElementById('propColor'),
    propColorText:             document.getElementById('propColorText'),
    propStrokeColor:           document.getElementById('propStrokeColor'),
    propStrokeColorText:       document.getElementById('propStrokeColorText'),
    propStrokeWidth:           document.getElementById('propStrokeWidth'),
    propShadowBlur:            document.getElementById('propShadowBlur'),

    photoSingleUploadInput:    document.getElementById('photoSingleUploadInput'),
    btnClearStaticPhoto:       document.getElementById('btnClearStaticPhoto'),
    propPhotoColumn:           document.getElementById('propPhotoColumn'),
    photoBatchUploadInput:     document.getElementById('photoBatchUploadInput'),
    photoLibraryCountBadge:    document.getElementById('photoLibraryCountBadge'),
    btnClearPhotoLibrary:      document.getElementById('btnClearPhotoLibrary'),
    propPhotoShape:            document.getElementById('propPhotoShape'),
    propPhotoFit:              document.getElementById('propPhotoFit'),
    propPhotoBorderColor:      document.getElementById('propPhotoBorderColor'),
    propPhotoBorderColorText:  document.getElementById('propPhotoBorderColorText'),
    propPhotoBorderWidth:      document.getElementById('propPhotoBorderWidth'),
    propPhotoHideEmpty:        document.getElementById('propPhotoHideEmpty'),

    propQrText:                document.getElementById('propQrText'),
    propQrFgColor:             document.getElementById('propQrFgColor'),
    propQrFgColorText:         document.getElementById('propQrFgColorText'),
    propQrBgColor:             document.getElementById('propQrBgColor'),
    propQrBgColorText:         document.getElementById('propQrBgColorText'),
    propQrPadding:             document.getElementById('propQrPadding'),
    propQrEcLevel:             document.getElementById('propQrEcLevel'),
    propQrTransparentBg:       document.getElementById('propQrTransparentBg'),

    propShapeType:             document.getElementById('propShapeType'),
    propShapeRadius:           document.getElementById('propShapeRadius'),
    propShapeFillColor:        document.getElementById('propShapeFillColor'),
    propShapeFillColorText:    document.getElementById('propShapeFillColorText'),
    propShapeStrokeColor:      document.getElementById('propShapeStrokeColor'),
    propShapeStrokeColorText:  document.getElementById('propShapeStrokeColorText'),
    propShapeOpacity:          document.getElementById('propShapeOpacity'),
    propShapeStrokeWidth:      document.getElementById('propShapeStrokeWidth'),

    propX:                     document.getElementById('propX'),
    propY:                     document.getElementById('propY'),
    propW:                     document.getElementById('propW'),
    propH:                     document.getElementById('propH'),
    btnBringForward:           document.getElementById('btnBringForward'),
    btnSendBackward:           document.getElementById('btnSendBackward'),
    btnDuplicateElement:       document.getElementById('btnDuplicateElement'),
    btnCenterH:                document.getElementById('btnCenterH'),
    btnDeleteElement:          document.getElementById('btnDeleteElement'),

    dataModal:                 document.getElementById('dataModal'),
    btnViewDataModal:          document.getElementById('btnViewDataModal'),
    btnCloseDataModal:         document.getElementById('btnCloseDataModal'),
    btnCloseDataModal2:        document.getElementById('btnCloseDataModal2'),
    btnAddDataRow:             document.getElementById('btnAddDataRow'),
    btnAddDataColumn:          document.getElementById('btnAddDataColumn'),
    btnToggleQuickPaste:       document.getElementById('btnToggleQuickPaste'),
    quickPastePanel:           document.getElementById('quickPastePanel'),
    btnCloseQuickPaste:        document.getElementById('btnCloseQuickPaste'),
    quickPasteTextarea:        document.getElementById('quickPasteTextarea'),
    qpFirstRowHeader:          document.getElementById('qpFirstRowHeader'),
    qpImportMode:              document.getElementById('qpImportMode'),
    btnApplyQuickPaste:        document.getElementById('btnApplyQuickPaste'),
    excelTableContainer:       document.getElementById('excelTableContainer'),
    modalCountAll:             document.getElementById('modalCountAll'),
    modalCountSelected:        document.getElementById('modalCountSelected'),
    modalCountSingle:          document.getElementById('modalCountSingle'),
    modalCountMultiple:        document.getElementById('modalCountMultiple'),
    sideCountAll:              document.getElementById('sideCountAll'),
    sideCountSelected:         document.getElementById('sideCountSelected'),
    sideCountSingle:           document.getElementById('sideCountSingle'),
    sideCountMultiple:         document.getElementById('sideCountMultiple'),
    modalSearchInput:          document.getElementById('modalSearchInput'),
    btnExportFilteredZip:      document.getElementById('btnExportFilteredZip'),
    exportFilenamePreset:      document.getElementById('exportFilenamePreset'),
    exportFilenameCustomPattern: document.getElementById('exportFilenameCustomPattern'),

    exportModal:               document.getElementById('exportModal'),
    exportModalTitle:          document.getElementById('exportModalTitle'),
    btnCloseExportModal:       document.getElementById('btnCloseExportModal'),
    exportConfigStep:          document.getElementById('exportConfigStep'),
    exportProgressStep:        document.getElementById('exportProgressStep'),
    exportSummaryCount:        document.getElementById('exportSummaryCount'),
    exportSummaryScope:        document.getElementById('exportSummaryScope'),
    exportFilenamePresetModal: document.getElementById('exportFilenamePresetModal'),
    exportCustomPatternWrap:   document.getElementById('exportCustomPatternWrap'),
    exportFilenameCustomPatternModal: document.getElementById('exportFilenameCustomPatternModal'),
    exportFilenamePreview:     document.getElementById('exportFilenamePreview'),
    exportFormatSelect:        document.getElementById('exportFormatSelect'),
    exportPackageGroup:        document.getElementById('exportPackageGroup'),
    exportPackageSelect:       document.getElementById('exportPackageSelect'),
    exportPdfOptions:          document.getElementById('exportPdfOptions'),
    exportPdfPerPage:          document.getElementById('exportPdfPerPage'),
    exportPdfOrientation:      document.getElementById('exportPdfOrientation'),
    exportPdfMargin:           document.getElementById('exportPdfMargin'),
    exportPdfGap:              document.getElementById('exportPdfGap'),
    exportPdfCutMarks:         document.getElementById('exportPdfCutMarks'),
    btnCancelExportConfig:     document.getElementById('btnCancelExportConfig'),
    btnConfirmExport:          document.getElementById('btnConfirmExport'),
    btnSendToAutoPoster:       document.getElementById('btnSendToAutoPoster'),
    exportStatusText:          document.getElementById('exportStatusText'),
    exportProgressBar:         document.getElementById('exportProgressBar'),
    btnCancelExport:           document.getElementById('btnCancelExport'),

    templatesModal:            document.getElementById('templatesModal'),
    btnCloseTemplatesModal:    document.getElementById('btnCloseTemplatesModal'),
    btnCloseTemplatesModal2:   document.getElementById('btnCloseTemplatesModal2'),
    tplModalTabs:              document.getElementById('tplModalTabs'),
    tplTabStarters:            document.getElementById('tplTabStarters'),
    tplTabProjects:            document.getElementById('tplTabProjects'),
    tplTabBlank:               document.getElementById('tplTabBlank'),
    starterTemplatesGrid:      document.getElementById('starterTemplatesGrid'),
    savedProjectsCount:        document.getElementById('savedProjectsCount'),
    saveProjectNameInput:      document.getElementById('saveProjectNameInput'),
    btnSaveCurrentProject:     document.getElementById('btnSaveCurrentProject'),
    savedProjectsGrid:         document.getElementById('savedProjectsGrid'),
    blankPresetsGrid:          document.getElementById('blankPresetsGrid'),
    blankWidthInput:           document.getElementById('blankWidthInput'),
    blankHeightInput:          document.getElementById('blankHeightInput'),
    blankBgColorInput:         document.getElementById('blankBgColorInput'),
    blankBgColorText:          document.getElementById('blankBgColorText'),
    btnCreateBlankCanvas:      document.getElementById('btnCreateBlankCanvas'),
    btnExportProjectJson:      document.getElementById('btnExportProjectJson'),
    importProjectJsonInput:    document.getElementById('importProjectJsonInput'),

    btnOpenGeminiPdfHelper:    document.getElementById('btnOpenGeminiPdfHelper'),
    geminiPdfHelperModal:      document.getElementById('geminiPdfHelperModal'),
    btnCloseGeminiHelper:      document.getElementById('btnCloseGeminiHelper'),
    btnCancelGeminiHelper:     document.getElementById('btnCancelGeminiHelper'),
    geminiPdfThumbWrap:        document.getElementById('geminiPdfThumbWrap'),
    geminiPdfThumbImg:         document.getElementById('geminiPdfThumbImg'),
    geminiPdfPageBadge:        document.getElementById('geminiPdfPageBadge'),
    geminiHelperReasonTitle:   document.getElementById('geminiHelperReasonTitle'),
    geminiHelperReasonDesc:    document.getElementById('geminiHelperReasonDesc'),
    geminiStep2Hint:           document.getElementById('geminiStep2Hint'),
    btnCopyAndOpenGemini:      document.getElementById('btnCopyAndOpenGemini'),
    btnCopyGeminiPromptOnly:   document.getElementById('btnCopyGeminiPromptOnly'),
    geminiPromptTextarea:      document.getElementById('geminiPromptTextarea'),
    btnPasteFromClipboardGemini: document.getElementById('btnPasteFromClipboardGemini'),
    geminiResultTextarea:      document.getElementById('geminiResultTextarea'),
    geminiParsePreview:        document.getElementById('geminiParsePreview'),
    geminiFirstRowHeader:      document.getElementById('geminiFirstRowHeader'),
    geminiAutoGroupOption:     document.getElementById('geminiAutoGroupOption'),
    geminiImportMode:          document.getElementById('geminiImportMode'),
    btnApplyGeminiResult:      document.getElementById('btnApplyGeminiResult'),
    btnSwitchGeminiToDriveOcr: document.getElementById('btnSwitchGeminiToDriveOcr'),

    btnOpenDriveOcrModal:      document.getElementById('btnOpenDriveOcrModal'),
    driveOcrBtnLabel:          document.getElementById('driveOcrBtnLabel'),
    driveOcrModal:             document.getElementById('driveOcrModal'),
    btnCloseDriveOcrModal:     document.getElementById('btnCloseDriveOcrModal'),
    btnCloseDriveOcrModal2:    document.getElementById('btnCloseDriveOcrModal2'),
    driveOcrStatusBar:         document.getElementById('driveOcrStatusBar'),
    driveOcrStatusDot:         document.getElementById('driveOcrStatusDot'),
    driveOcrStatusTitle:       document.getElementById('driveOcrStatusTitle'),
    driveOcrStatusDesc:        document.getElementById('driveOcrStatusDesc'),
    driveOcrUrlInput:          document.getElementById('driveOcrUrlInput'),
    btnTestSaveDriveOcr:       document.getElementById('btnTestSaveDriveOcr'),
    btnClearDriveOcr:          document.getElementById('btnClearDriveOcr'),
    driveOcrAutoToggle:        document.getElementById('driveOcrAutoToggle'),
    driveOcrTestFeedback:      document.getElementById('driveOcrTestFeedback'),
    btnCopyScriptOpenGas:      document.getElementById('btnCopyScriptOpenGas'),
    btnCopyScriptOnly:         document.getElementById('btnCopyScriptOnly'),
    driveOcrScriptCodePreview: document.getElementById('driveOcrScriptCodePreview'),

    driveOcrProgressModal:     document.getElementById('driveOcrProgressModal'),
    driveOcrProgressText:      document.getElementById('driveOcrProgressText'),
    driveOcrProgressBar:       document.getElementById('driveOcrProgressBar'),
    btnCancelDriveOcrRun:      document.getElementById('btnCancelDriveOcrRun')
  };

  // ──────────────────────────────────────────────────────────────────────────
  // Central State Mutator & Undo/Redo Engine (Single State Mutator Guard)
  // ──────────────────────────────────────────────────────────────────────────
  function createSnapshot() {
    return {
      elements: JSON.parse(JSON.stringify(state.elements)),
      selectedElementId: state.selectedElementId,
      excelHeaders: [...state.excelHeaders],
      excelRows: JSON.parse(JSON.stringify(state.excelRows)),
      selectedRowIndices: state.selectedRowIndices ? Array.from(state.selectedRowIndices) : null,
      currentRecordIndex: state.currentRecordIndex
    };
  }

  function pushUndoSnapshot() {
    state.history.undoStack.push(createSnapshot());
    if (state.history.undoStack.length > state.history.max) {
      state.history.undoStack.shift();
    }
    state.history.redoStack = [];
    updateHistoryButtons();
  }

  function applySnapshot(snap) {
    state.elements = JSON.parse(JSON.stringify(snap.elements || []));
    state.selectedElementId = snap.selectedElementId || null;
    state.excelHeaders = [...(snap.excelHeaders || [])];
    state.excelRows = JSON.parse(JSON.stringify(snap.excelRows || []));
    state.selectedRowIndices = snap.selectedRowIndices ? new Set(snap.selectedRowIndices) : null;
    state.currentRecordIndex = Math.min(snap.currentRecordIndex || 0, Math.max(0, state.excelRows.length - 1));

    updateMergeFieldsList();
    updatePhotoColumnOptions();
    updateInspectorForm();
    renderLayersList();
    renderExcelTableModal();
    updateRecordDropdown();
    updateStepWizard();
    updateHistoryButtons();
    renderCanvas();
    if (state.mode === 'grid') scheduleGridPreviewRefresh();
    scheduleSaveState();
  }

  function undo() {
    if (!state.history.undoStack.length) return;
    state.history.redoStack.push(createSnapshot());
    const prev = state.history.undoStack.pop();
    applySnapshot(prev);
    showToast('បានត្រឡប់ក្រោយ (Undo)', 'info', 1800);
  }

  function redo() {
    if (!state.history.redoStack.length) return;
    state.history.undoStack.push(createSnapshot());
    const next = state.history.redoStack.pop();
    applySnapshot(next);
    showToast('បានធ្វើឡើងវិញ (Redo)', 'info', 1800);
  }

  function updateHistoryButtons() {
    if (dom.btnUndo) dom.btnUndo.disabled = state.history.undoStack.length === 0;
    if (dom.btnRedo) dom.btnRedo.disabled = state.history.redoStack.length === 0;
  }

  function mutateState(mutatorFn, options = {}) {
    const {
      recordHistory = true,
      save = true,
      render = true,
      inspector = false,
      layers = false,
      dataUI = false,
      wizard = true
    } = options;

    if (recordHistory) pushUndoSnapshot();
    mutatorFn(state);

    if (dataUI) {
      updateMergeFieldsList();
      updatePhotoColumnOptions();
      renderExcelTableModal();
      updateRecordDropdown();
    }
    if (inspector) updateInspectorForm();
    if (layers) renderLayersList();
    if (wizard) updateStepWizard();
    if (render) renderCanvas();
    if ((render || dataUI) && state.mode === 'grid') scheduleGridPreviewRefresh();
    if (save) scheduleSaveState();
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Toast Notifications (Non-blocking feedback)
  // ──────────────────────────────────────────────────────────────────────────
  function showToast(message, type = 'info', duration = 3200) {
    if (!dom.toastContainer) return;
    const item = document.createElement('div');
    item.className = `toast-item toast-${type}`;
    item.textContent = message;
    dom.toastContainer.appendChild(item);

    setTimeout(() => {
      item.style.opacity = '0';
      item.style.transform = 'translateY(-4px)';
      item.style.transition = 'opacity 0.2s ease, transform 0.2s ease';
      setTimeout(() => item.remove(), 220);
    }, duration);
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Initialisation
  // ──────────────────────────────────────────────────────────────────────────
  async function init() {
    state.canvas = dom.canvas;
    state.ctx    = state.canvas.getContext('2d');

    // Enable UTF-8 encoding in qrcode-generator so Khmer text encodes cleanly
    if (window.qrcode && window.qrcode.stringToBytesFuncs && window.qrcode.stringToBytesFuncs['UTF-8']) {
      window.qrcode.stringToBytes = window.qrcode.stringToBytesFuncs['UTF-8'];
    }

    setupEventListeners();
    await loadSavedStateOrSample();
    updateHistoryButtons();
    updateStepWizard();

    // Initialize Google Drive Auto-OCR status badge & script preview
    updateDriveOcrUI();

    // Re-render canvas once web fonts finish loading so Khmer fonts show crisply immediately
    if (document.fonts && document.fonts.ready) {
      document.fonts.ready.then(() => renderCanvas());
    }
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Filename Preset UI Synchronization (module scope — accessible everywhere)
  // ──────────────────────────────────────────────────────────────────────────
  function syncFilenamePresetUI() {
    const preset = state.exportFilenamePreset || 'index_name';
    const pattern = state.exportFilenameCustomPattern || 'poster_{{ Index }}_{{ Name }}';

    if (dom.exportFilenamePreset) dom.exportFilenamePreset.value = preset;
    if (dom.exportFilenamePresetModal) dom.exportFilenamePresetModal.value = preset;

    if (dom.exportFilenameCustomPattern) {
      dom.exportFilenameCustomPattern.style.display = preset === 'custom' ? 'inline-block' : 'none';
      if (dom.exportFilenameCustomPattern.value !== pattern) {
        dom.exportFilenameCustomPattern.value = pattern;
      }
    }
    if (dom.exportCustomPatternWrap) {
      dom.exportCustomPatternWrap.classList.toggle('hidden', preset !== 'custom');
    }
    if (dom.exportFilenameCustomPatternModal && dom.exportFilenameCustomPatternModal.value !== pattern) {
      dom.exportFilenameCustomPatternModal.value = pattern;
    }
    if (dom.exportFormatSelect) {
      dom.exportFormatSelect.value = state.exportFormat || 'png';
    }
    if (dom.exportPackageSelect) {
      dom.exportPackageSelect.value = state.exportPackageMode || 'zip';
    }
    const isPdf = state.exportFormat === 'pdf_a4';
    if (dom.exportPdfOptions) {
      dom.exportPdfOptions.classList.toggle('hidden', !isPdf);
    }
    if (dom.exportPackageGroup) {
      dom.exportPackageGroup.classList.toggle('hidden', isPdf || (state.pendingExportRows && state.pendingExportRows.length <= 1));
    }
    if (dom.exportPdfPerPage)     dom.exportPdfPerPage.value     = String(state.pdfPerPage || 1);
    if (dom.exportPdfOrientation) dom.exportPdfOrientation.value = state.pdfOrientation || 'auto';
    if (dom.exportPdfMargin)      dom.exportPdfMargin.value      = state.pdfMarginMm ?? 8;
    if (dom.exportPdfGap)         dom.exportPdfGap.value         = state.pdfGapMm ?? 4;
    if (dom.exportPdfCutMarks)    dom.exportPdfCutMarks.checked  = state.pdfCutMarks !== false;

    updateExportFilenamePreview();
  }

  function updateExportFilenamePreview() {
    if (!dom.exportFilenamePreview) return;
    if (state.exportFormat === 'pdf_a4') {
      const count = (state.pendingExportRows && state.pendingExportRows.length) || state.excelRows.length || 1;
      const perPage = state.pdfPerPage || 1;
      const pages = Math.max(1, Math.ceil(count / perPage));
      dom.exportFilenamePreview.textContent = `Posters_A4_Print_${count}cards_${pages}p.pdf`;
      return;
    }
    const sampleRow = state.pendingExportRows[0] || state.excelRows[state.currentRecordIndex] || state.excelRows[0] || null;
    if (!sampleRow) {
      const ext = state.exportFormat === 'jpeg' ? 'jpg' : 'png';
      dom.exportFilenamePreview.textContent = `poster_template.${ext}`;
      return;
    }
    dom.exportFilenamePreview.textContent = generateExportFilename(sampleRow, 0, state.excelHeaders, state.exportFormat);
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Step Wizard Dynamic Status & Click Shortcuts
  // ──────────────────────────────────────────────────────────────────────────
  function updateStepWizard() {
    if (!dom.stepWizard) return;
    const items = dom.stepWizard.querySelectorAll('.step-item');
    const s1Done = state.isCustomTemplate;
    const s2Done = state.hasCustomExcel && state.excelRows.length > 0;
    const s3Done = state.elements.length > 0 && (s1Done || s2Done);
    const s4Done = state.hasExportedOnce;

    let activeStep = 1;
    if (!s1Done) activeStep = 1;
    else if (!s2Done) activeStep = 2;
    else if (!s4Done) activeStep = 3;
    else activeStep = 4;

    items.forEach(item => {
      const stepNum = parseInt(item.getAttribute('data-step'), 10);
      item.classList.remove('active', 'completed');
      if (
        (stepNum === 1 && s1Done) ||
        (stepNum === 2 && s2Done) ||
        (stepNum === 3 && s3Done && activeStep > 3) ||
        (stepNum === 4 && s4Done)
      ) {
        item.classList.add('completed');
      }
      if (stepNum === activeStep) {
        item.classList.add('active');
      }
    });
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Mobile Responsive Drawers
  // ──────────────────────────────────────────────────────────────────────────
  function closeMobileDrawers() {
    if (dom.sidebarLeft) dom.sidebarLeft.classList.remove('drawer-open');
    if (dom.sidebarRight) dom.sidebarRight.classList.remove('drawer-open');
    if (dom.mobileDrawerBackdrop) dom.mobileDrawerBackdrop.classList.add('hidden');
  }

  function toggleMobileDrawer(side) {
    const target = side === 'left' ? dom.sidebarLeft : dom.sidebarRight;
    const other  = side === 'left' ? dom.sidebarRight : dom.sidebarLeft;
    if (!target) return;
    const willOpen = !target.classList.contains('drawer-open');
    if (other) other.classList.remove('drawer-open');
    target.classList.toggle('drawer-open', willOpen);
    if (dom.mobileDrawerBackdrop) {
      dom.mobileDrawerBackdrop.classList.toggle('hidden', !willOpen);
    }
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Event Listeners
  // ──────────────────────────────────────────────────────────────────────────
  function setupEventListeners() {
    // Uploads & Sample / Reset
    dom.templateUploadInput.addEventListener('change', handleTemplateUpload);
    dom.excelUploadInput.addEventListener('change', handleExcelUpload);

    if (dom.btnOpenTemplatesModal) {
      dom.btnOpenTemplatesModal.addEventListener('click', () => openTemplatesModal('starters'));
    }
    if (dom.btnCloseTemplatesModal)  dom.btnCloseTemplatesModal.addEventListener('click',  () => dom.templatesModal.classList.add('hidden'));
    if (dom.btnCloseTemplatesModal2) dom.btnCloseTemplatesModal2.addEventListener('click', () => dom.templatesModal.classList.add('hidden'));

    if (dom.tplModalTabs) {
      dom.tplModalTabs.querySelectorAll('[data-tpl-tab]').forEach(btn => {
        btn.addEventListener('click', () => switchTemplatesTab(btn.getAttribute('data-tpl-tab')));
      });
    }
    if (dom.btnSaveCurrentProject) {
      dom.btnSaveCurrentProject.addEventListener('click', handleSaveCurrentProject);
    }
    if (dom.btnExportProjectJson) {
      dom.btnExportProjectJson.addEventListener('click', handleExportProjectJson);
    }
    if (dom.importProjectJsonInput) {
      dom.importProjectJsonInput.addEventListener('change', handleImportProjectJson);
    }
    if (dom.blankPresetsGrid) {
      dom.blankPresetsGrid.querySelectorAll('.blank-preset-btn').forEach(btn => {
        btn.addEventListener('click', () => {
          dom.blankPresetsGrid.querySelectorAll('.blank-preset-btn').forEach(b => b.classList.remove('active'));
          btn.classList.add('active');
          if (dom.blankWidthInput)  dom.blankWidthInput.value  = btn.getAttribute('data-w');
          if (dom.blankHeightInput) dom.blankHeightInput.value = btn.getAttribute('data-h');
        });
      });
    }
    if (dom.blankBgColorInput && dom.blankBgColorText) {
      dom.blankBgColorInput.addEventListener('input', e => { dom.blankBgColorText.value = e.target.value; });
      dom.blankBgColorText.addEventListener('input', e => {
        if (/^#[0-9a-fA-F]{6}$/.test(e.target.value)) dom.blankBgColorInput.value = e.target.value;
      });
    }
    if (dom.btnCreateBlankCanvas) {
      dom.btnCreateBlankCanvas.addEventListener('click', handleCreateBlankCanvas);
    }

    if (dom.btnClearState) {
      dom.btnClearState.addEventListener('click', async () => {
        if (confirm('តើអ្នកប្រាកដជាចង់សម្អាតទិន្នន័យដែលបានរក្សាទុក (Reset Workspace) ទាំងអស់មែនទេ?')) {
          await clearDBState();
          state.history.undoStack = [];
          state.history.redoStack = [];
          state.photoLibrary = {};
          photoImageCache.clear();
          state.isCustomTemplate = false;
          state.hasCustomExcel = false;
          state.hasExportedOnce = false;
          loadSampleData();
          updateHistoryButtons();
          showToast('សម្អាតទិន្នន័យ និង Reset មកទម្រង់ដើមរួចរាល់!', 'success');
        }
      });
    }

    // Fixed Event-Parameter Bug: never pass MouseEvent directly into openExportModal!
    dom.btnBatchExport.addEventListener('click', () => openExportModal(false));

    // Undo / Redo buttons
    if (dom.btnUndo) dom.btnUndo.addEventListener('click', undo);
    if (dom.btnRedo) dom.btnRedo.addEventListener('click', redo);

    // Help modal
    if (dom.btnOpenHelpModal) {
      dom.btnOpenHelpModal.addEventListener('click', () => {
        dom.helpModal.classList.remove('hidden');
        if (window.lucide) lucide.createIcons();
      });
    }
    if (dom.btnCloseHelpModal)  dom.btnCloseHelpModal.addEventListener('click',  () => dom.helpModal.classList.add('hidden'));
    if (dom.btnCloseHelpModal2) dom.btnCloseHelpModal2.addEventListener('click', () => dom.helpModal.classList.add('hidden'));

    // Step Wizard interactive shortcuts
    if (dom.stepWizard) {
      dom.stepWizard.querySelectorAll('.step-item').forEach(btn => {
        btn.addEventListener('click', () => {
          const step = parseInt(btn.getAttribute('data-step'), 10);
          if (step === 1) dom.templateUploadInput.click();
          else if (step === 2) dom.excelUploadInput.click();
          else if (step === 3) {
            setMode('template');
            showToast('ជំហានទី ៣៖ ចុចលើអក្សរ ឬរូបលើ Poster ដើម្បីអូសតម្រូវទីតាំង', 'info');
          } else if (step === 4) {
            openExportModal(false);
          }
        });
      });
    }

    // Mobile Drawer toggles
    if (dom.btnToggleLeftSidebar)  dom.btnToggleLeftSidebar.addEventListener('click',  () => toggleMobileDrawer('left'));
    if (dom.btnToggleRightSidebar) dom.btnToggleRightSidebar.addEventListener('click', () => toggleMobileDrawer('right'));
    if (dom.mobileDrawerBackdrop)  dom.mobileDrawerBackdrop.addEventListener('click',  closeMobileDrawers);

    // Elements creation
    dom.btnAddText.addEventListener('click', () => {
      addTextElement('អត្ថបទថ្មី');
      closeMobileDrawers();
    });
    dom.btnAddPhotoFrame.addEventListener('click', () => {
      addPhotoFrameElement();
      closeMobileDrawers();
    });
    if (dom.btnAddQrCode) {
      dom.btnAddQrCode.addEventListener('click', () => {
        addQrCodeElement();
        closeMobileDrawers();
      });
    }
    if (dom.btnAddShape) {
      dom.btnAddShape.addEventListener('click', () => {
        addShapeElement();
        closeMobileDrawers();
      });
    }

    // Mode & Record Navigation
    dom.modeTemplateBtn.addEventListener('click', () => setMode('template'));
    dom.modePreviewBtn.addEventListener('click',  () => setMode('preview'));
    if (dom.modeGridBtn) {
      dom.modeGridBtn.addEventListener('click', () => setMode('grid'));
    }
    if (dom.btnGridBackToEdit) {
      dom.btnGridBackToEdit.addEventListener('click', () => setMode('template'));
    }
    if (dom.btnGridExportNow) {
      dom.btnGridExportNow.addEventListener('click', () => openExportModal(false));
    }
    if (dom.gridPreviewSearchInput) {
      dom.gridPreviewSearchInput.addEventListener('input', () => {
        const hasQ = dom.gridPreviewSearchInput.value.trim().length > 0;
        if (dom.btnClearGridSearch) dom.btnClearGridSearch.classList.toggle('hidden', !hasQ);
        if (state.mode === 'grid') renderGridPreview();
      });
    }
    if (dom.btnClearGridSearch && dom.gridPreviewSearchInput) {
      dom.btnClearGridSearch.addEventListener('click', () => {
        dom.gridPreviewSearchInput.value = '';
        dom.btnClearGridSearch.classList.add('hidden');
        if (state.mode === 'grid') renderGridPreview();
        dom.gridPreviewSearchInput.focus();
      });
    }
    if (dom.gridSizeGroup) {
      const savedGridSize = (() => { try { return localStorage.getItem('bpg-grid-size') || 'md'; } catch (_) { return 'md'; } })();
      applyGridCardSize(savedGridSize);
      dom.gridSizeGroup.querySelectorAll('[data-grid-size]').forEach(btn => {
        btn.addEventListener('click', () => {
          const sz = btn.getAttribute('data-grid-size') || 'md';
          applyGridCardSize(sz);
          try { localStorage.setItem('bpg-grid-size', sz); } catch (_) {}
        });
      });
    }
    if (dom.btnCloseGridQuickEdit)  dom.btnCloseGridQuickEdit.addEventListener('click',  closeGridQuickEditModal);
    if (dom.btnCancelGridQuickEdit) dom.btnCancelGridQuickEdit.addEventListener('click', closeGridQuickEditModal);
    if (dom.btnSaveGridQuickEdit)   dom.btnSaveGridQuickEdit.addEventListener('click',   saveGridQuickEditModal);
    if (dom.gridQuickEditModal) {
      dom.gridQuickEditModal.addEventListener('mousedown', e => {
        if (e.target === dom.gridQuickEditModal) closeGridQuickEditModal();
      });
    }
    dom.btnPrevRecord.addEventListener('click',   () => navigateRecord(-1));
    dom.btnNextRecord.addEventListener('click',   () => navigateRecord(1));

    if (dom.btnGroupDuplicateNames) {
      dom.btnGroupDuplicateNames.addEventListener('click', () => {
        if (!state.excelRows.length) {
          showToast('សូម Upload ឯកសារ Excel ជាមុនសិន!', 'warning');
          return;
        }
        const countBefore = state.excelRows.length;
        mutateState(() => {
          state.excelRows = groupDuplicateRecords(state.excelRows, state.excelHeaders);
          state.selectedRowIndices = new Set(state.excelRows.map((_, i) => i));
          state.currentRecordIndex = 0;
        }, { recordHistory: true, dataUI: true, render: true, save: true });

        const countAfter = state.excelRows.length;
        if (countAfter === countBefore) {
          showToast(`គ្មានឈ្មោះស្ទួនសម្រាប់បង្រួមទេ (${countAfter} ឈ្មោះផ្សេងគ្នាទាំងអស់)`, 'info', 3000);
        } else {
          dom.excelStatusBadge.textContent = `${countAfter} Records (Grouped)`;
          showToast(`បង្រួមឈ្មោះដូចគ្នាបានជោគជ័យ (ពី ${countBefore} មកនៅ ${countAfter} Records)`, 'success');
        }
      });
    }

    dom.recordDropdown.addEventListener('change', e => {
      if (e.target.value === 'template') {
        setMode('template');
      } else {
        state.currentRecordIndex = parseInt(e.target.value, 10);
        setMode('preview');
      }
    });

    // Zoom controls + Ctrl+Wheel smooth zoom
    dom.btnZoomIn.addEventListener('click',    () => changeZoom(0.1));
    dom.btnZoomOut.addEventListener('click',   () => changeZoom(-0.1));
    dom.btnResetZoom.addEventListener('click', fitZoomToScreen);

    dom.canvasViewport.addEventListener('wheel', e => {
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault();
        const delta = e.deltaY < 0 ? 0.1 : -0.1;
        changeZoom(delta);
      }
    }, { passive: false });

    // Inspector inputs — debounce history snapshot per edit burst
    let formHistoryPending = false;
    function onInspectorEdit(isDiscreteChange = false) {
      if (!formHistoryPending || isDiscreteChange) {
        pushUndoSnapshot();
        formHistoryPending = !isDiscreteChange;
        if (formHistoryPending) {
          setTimeout(() => { formHistoryPending = false; }, 650);
        }
      }
      onFormChange();
    }

    [
      dom.propText, dom.propFontSize, dom.propLineHeight,
      dom.propStrokeWidth, dom.propShadowBlur,
      dom.propX, dom.propY, dom.propW, dom.propH,
      dom.propPhotoBorderWidth,
      dom.propQrText, dom.propQrPadding,
      dom.propShapeRadius, dom.propShapeOpacity, dom.propShapeStrokeWidth
    ].forEach(el => {
      if (!el) return;
      el.addEventListener('input', () => onInspectorEdit(false));
    });

    [
      dom.propFontFamily, dom.propAlign, dom.propFontWeight,
      dom.propAutoFit, dom.propUseKhmerDigits,
      dom.propPhotoColumn, dom.propPhotoShape, dom.propPhotoFit, dom.propPhotoHideEmpty,
      dom.propQrEcLevel, dom.propQrTransparentBg,
      dom.propShapeType
    ].forEach(el => {
      if (!el) return;
      el.addEventListener('change', () => onInspectorEdit(true));
    });

    function bindColorPair(picker, textInput) {
      if (!picker || !textInput) return;
      picker.addEventListener('input', e => {
        textInput.value = e.target.value;
        onInspectorEdit(false);
      });
      textInput.addEventListener('input', e => {
        if (/^#[0-9a-fA-F]{6}$/.test(e.target.value)) {
          picker.value = e.target.value;
          onInspectorEdit(false);
        }
      });
    }
    bindColorPair(dom.propColor,            dom.propColorText);
    bindColorPair(dom.propStrokeColor,      dom.propStrokeColorText);
    bindColorPair(dom.propPhotoBorderColor, dom.propPhotoBorderColorText);
    bindColorPair(dom.propQrFgColor,        dom.propQrFgColorText);
    bindColorPair(dom.propQrBgColor,        dom.propQrBgColorText);
    bindColorPair(dom.propShapeFillColor,   dom.propShapeFillColorText);
    bindColorPair(dom.propShapeStrokeColor, dom.propShapeStrokeColorText);

    // Photo Frame uploads
    if (dom.photoSingleUploadInput) {
      dom.photoSingleUploadInput.addEventListener('change', handleSinglePhotoUpload);
    }
    if (dom.btnClearStaticPhoto) {
      dom.btnClearStaticPhoto.addEventListener('click', () => {
        const el = getActiveElement();
        if (!el || el.type !== 'photoFrame') return;
        mutateState(() => {
          el.staticImageSrc = '';
        }, { recordHistory: true, render: true, save: true });
        showToast('បានដករូបភាពចេញពី Photo Frame', 'info');
      });
    }
    if (dom.photoBatchUploadInput) {
      dom.photoBatchUploadInput.addEventListener('change', handleBatchPhotosUpload);
    }
    if (dom.btnClearPhotoLibrary) {
      dom.btnClearPhotoLibrary.addEventListener('click', () => {
        if (!confirm('សម្អាតរូបភាពទាំងអស់ចេញពី Photo Library មែនទេ?')) return;
        state.photoLibrary = {};
        updatePhotoLibraryUI();
        renderCanvas();
        scheduleSaveState();
        showToast('បានសម្អាត Photo Library រួចរាល់', 'info');
      });
    }

    // Element actions
    dom.btnBringForward.addEventListener('click',     () => moveLayer(1));
    dom.btnSendBackward.addEventListener('click',     () => moveLayer(-1));
    if (dom.btnDuplicateElement) dom.btnDuplicateElement.addEventListener('click', duplicateSelectedElement);
    if (dom.btnCenterH) dom.btnCenterH.addEventListener('click', centerSelectedElementH);
    dom.btnDeleteElement.addEventListener('click',    deleteSelectedElement);

    // Data Modal
    dom.btnViewDataModal.addEventListener('click',  () => {
      renderExcelTableModal();
      dom.dataModal.classList.remove('hidden');
      closeMobileDrawers();
    });
    dom.btnCloseDataModal.addEventListener('click',  () => dom.dataModal.classList.add('hidden'));
    dom.btnCloseDataModal2.addEventListener('click', () => dom.dataModal.classList.add('hidden'));

    if (dom.btnAddDataRow) {
      dom.btnAddDataRow.addEventListener('click', addInlineDataRow);
    }
    if (dom.btnAddDataColumn) {
      dom.btnAddDataColumn.addEventListener('click', addInlineDataColumn);
    }
    if (dom.btnToggleQuickPaste && dom.quickPastePanel) {
      dom.btnToggleQuickPaste.addEventListener('click', () => {
        dom.quickPastePanel.classList.toggle('hidden');
        if (!dom.quickPastePanel.classList.contains('hidden') && dom.quickPasteTextarea) {
          dom.quickPasteTextarea.focus();
        }
        if (window.lucide) lucide.createIcons();
      });
    }
    if (dom.btnCloseQuickPaste && dom.quickPastePanel) {
      dom.btnCloseQuickPaste.addEventListener('click', () => dom.quickPastePanel.classList.add('hidden'));
    }
    if (dom.btnApplyQuickPaste) {
      dom.btnApplyQuickPaste.addEventListener('click', handleApplyQuickPaste);
    }

    // 1-Click Gemini Web PDF Helper Modal handlers (Zero API Key)
    if (dom.btnOpenGeminiPdfHelper) {
      dom.btnOpenGeminiPdfHelper.addEventListener('click', () => openGeminiPdfHelperModal({ reason: 'manual' }));
    }
    if (dom.btnCloseGeminiHelper) {
      dom.btnCloseGeminiHelper.addEventListener('click', closeGeminiPdfHelperModal);
    }
    if (dom.btnCancelGeminiHelper) {
      dom.btnCancelGeminiHelper.addEventListener('click', closeGeminiPdfHelperModal);
    }
    if (dom.geminiPdfHelperModal) {
      dom.geminiPdfHelperModal.addEventListener('mousedown', e => {
        if (e.target === dom.geminiPdfHelperModal) closeGeminiPdfHelperModal();
      });
    }
    if (dom.btnCopyAndOpenGemini) {
      dom.btnCopyAndOpenGemini.addEventListener('click', handleCopyAndOpenGemini);
    }
    if (dom.btnCopyGeminiPromptOnly) {
      dom.btnCopyGeminiPromptOnly.addEventListener('click', handleCopyGeminiPromptOnly);
    }
    if (dom.btnPasteFromClipboardGemini) {
      dom.btnPasteFromClipboardGemini.addEventListener('click', handlePasteFromClipboardGemini);
    }
    if (dom.geminiResultTextarea) {
      dom.geminiResultTextarea.addEventListener('input', updateGeminiLivePreview);
    }
    if (dom.geminiFirstRowHeader) {
      dom.geminiFirstRowHeader.addEventListener('change', updateGeminiLivePreview);
    }
    if (dom.btnApplyGeminiResult) {
      dom.btnApplyGeminiResult.addEventListener('click', handleApplyGeminiResult);
    }
    if (dom.btnSwitchGeminiToDriveOcr) {
      dom.btnSwitchGeminiToDriveOcr.addEventListener('click', () => {
        closeGeminiPdfHelperModal();
        openDriveOcrModal();
      });
    }

    // Google Drive Khmer Auto-OCR Modal handlers (Zero API Key)
    if (dom.btnOpenDriveOcrModal) {
      dom.btnOpenDriveOcrModal.addEventListener('click', openDriveOcrModal);
    }
    if (dom.btnCloseDriveOcrModal) {
      dom.btnCloseDriveOcrModal.addEventListener('click', closeDriveOcrModal);
    }
    if (dom.btnCloseDriveOcrModal2) {
      dom.btnCloseDriveOcrModal2.addEventListener('click', closeDriveOcrModal);
    }
    if (dom.driveOcrModal) {
      dom.driveOcrModal.addEventListener('mousedown', e => {
        if (e.target === dom.driveOcrModal) closeDriveOcrModal();
      });
    }
    if (dom.btnTestSaveDriveOcr) {
      dom.btnTestSaveDriveOcr.addEventListener('click', handleTestAndSaveDriveOcr);
    }
    if (dom.btnClearDriveOcr) {
      dom.btnClearDriveOcr.addEventListener('click', handleClearDriveOcr);
    }
    if (dom.driveOcrAutoToggle) {
      dom.driveOcrAutoToggle.addEventListener('change', () => {
        const cfg = getDriveOcrConfig();
        if (cfg.url) {
          saveDriveOcrConfig(cfg.url, dom.driveOcrAutoToggle.checked);
          showToast(
            dom.driveOcrAutoToggle.checked
              ? 'បានបើកដំណើរការ Auto PDF OCR ស្វ័យប្រវត្តិ!'
              : 'បានផ្អាក Auto PDF OCR ស្វ័យប្រវត្តិ (អាចចុចស្កេនដោយដៃបាន)',
            'info',
            2600
          );
        }
      });
    }
    if (dom.btnCopyScriptOpenGas) {
      dom.btnCopyScriptOpenGas.addEventListener('click', handleCopyScriptOpenGas);
    }
    if (dom.btnCopyScriptOnly) {
      dom.btnCopyScriptOnly.addEventListener('click', handleCopyScriptOnly);
    }
    if (dom.btnCancelDriveOcrRun) {
      dom.btnCancelDriveOcrRun.addEventListener('click', () => {
        driveOcrCancelRequested = true;
        if (dom.driveOcrProgressText) {
          dom.driveOcrProgressText.textContent = 'កំពុងបោះបង់ការស្កេន…';
        }
      });
    }

    // Export Modal handlers
    if (dom.btnCloseExportModal) {
      dom.btnCloseExportModal.addEventListener('click', () => {
        if (state.isExportRunning) {
          state.cancelExport = true;
        }
        dom.exportModal.classList.add('hidden');
      });
    }
    if (dom.btnCancelExportConfig) {
      dom.btnCancelExportConfig.addEventListener('click', () => dom.exportModal.classList.add('hidden'));
    }
    if (dom.btnConfirmExport) {
      dom.btnConfirmExport.addEventListener('click', runBatchExport);
    }
    if (dom.btnSendToAutoPoster) {
      dom.btnSendToAutoPoster.addEventListener('click', sendPostersToAutoPoster);
    }
    dom.btnCancelExport.addEventListener('click', () => {
      state.cancelExport = true;
      dom.exportModal.classList.add('hidden');
    });

    // Backdrop click to close modals cleanly
    [dom.dataModal, dom.helpModal, dom.exportModal, dom.templatesModal].forEach(modalEl => {
      if (!modalEl) return;
      modalEl.addEventListener('mousedown', e => {
        if (e.target === modalEl) {
          if (modalEl === dom.exportModal && state.isExportRunning) return;
          modalEl.classList.add('hidden');
        }
      });
    });

    // Sidebar Filter Buttons
    document.querySelectorAll('.btn-side-filter').forEach(btn => {
      btn.addEventListener('click', e => {
        const filterType = e.currentTarget.getAttribute('data-filter') || 'all';
        setTicketFilter(filterType);
      });
    });

    // Toolbar Filter Dropdown
    if (dom.filterTicketType) {
      dom.filterTicketType.addEventListener('change', e => {
        setTicketFilter(e.target.value);
      });
    }

    // Modal Search Input
    if (dom.modalSearchInput) {
      dom.modalSearchInput.addEventListener('input', e => {
        state.modalSearchQuery = e.target.value;
        renderExcelTableModal();
      });
    }

    // Modal Export Filtered Posters
    if (dom.btnExportFilteredZip) {
      dom.btnExportFilteredZip.addEventListener('click', () => {
        dom.dataModal.classList.add('hidden');
        openExportModal(true);
      });
    }

    // Modal Filter Tabs (strictly scoped to Data Modal so Templates Modal tabs never conflict)
    document.querySelectorAll('#dataModal .filter-tab').forEach(tab => {
      tab.addEventListener('click', e => {
        const filterType = e.currentTarget.getAttribute('data-filter') || 'all';
        setTicketFilter(filterType);
      });
    });

    // Sync filename presets & export options across Data Modal & Export Modal
    function handlePresetChange(val) {
      state.exportFilenamePreset = val;
      syncFilenamePresetUI();
      scheduleSaveState();
    }
    function handleCustomPatternInput(val) {
      state.exportFilenameCustomPattern = val;
      syncFilenamePresetUI();
      scheduleSaveState();
    }

    if (dom.exportFilenamePreset) {
      dom.exportFilenamePreset.addEventListener('change', e => handlePresetChange(e.target.value));
    }
    if (dom.exportFilenamePresetModal) {
      dom.exportFilenamePresetModal.addEventListener('change', e => handlePresetChange(e.target.value));
    }
    if (dom.exportFilenameCustomPattern) {
      dom.exportFilenameCustomPattern.addEventListener('input', e => handleCustomPatternInput(e.target.value));
    }
    if (dom.exportFilenameCustomPatternModal) {
      dom.exportFilenameCustomPatternModal.addEventListener('input', e => handleCustomPatternInput(e.target.value));
    }
    if (dom.exportFormatSelect) {
      dom.exportFormatSelect.addEventListener('change', e => {
        state.exportFormat = e.target.value;
        syncFilenamePresetUI();
        scheduleSaveState();
      });
    }
    if (dom.exportPackageSelect) {
      dom.exportPackageSelect.addEventListener('change', e => {
        state.exportPackageMode = e.target.value;
        scheduleSaveState();
      });
    }
    if (dom.exportPdfPerPage) {
      dom.exportPdfPerPage.addEventListener('change', e => {
        state.pdfPerPage = parseInt(e.target.value, 10) || 1;
        updateExportFilenamePreview();
        scheduleSaveState();
      });
    }
    if (dom.exportPdfOrientation) {
      dom.exportPdfOrientation.addEventListener('change', e => {
        state.pdfOrientation = e.target.value || 'auto';
        scheduleSaveState();
      });
    }
    if (dom.exportPdfMargin) {
      dom.exportPdfMargin.addEventListener('input', e => {
        state.pdfMarginMm = Math.max(0, Math.min(25, parseFloat(e.target.value) || 0));
        scheduleSaveState();
      });
    }
    if (dom.exportPdfGap) {
      dom.exportPdfGap.addEventListener('input', e => {
        state.pdfGapMm = Math.max(0, Math.min(20, parseFloat(e.target.value) || 0));
        scheduleSaveState();
      });
    }
    if (dom.exportPdfCutMarks) {
      dom.exportPdfCutMarks.addEventListener('change', e => {
        state.pdfCutMarks = e.target.checked;
        scheduleSaveState();
      });
    }

    // Deselect on empty canvas click
    dom.canvasViewport.addEventListener('mousedown', e => {
      if (e.target === dom.canvasViewport || e.target === dom.canvasWrapper || e.target === dom.canvas) {
        if (state.selectedElementId !== null) {
          state.selectedElementId = null;
          updateInspectorForm();
          renderLayersList();
          renderOverlay();
        }
      }
    });

    // Global Keyboard Shortcuts
    document.addEventListener('keydown', handleGlobalKeydown);
  }

  function handleGlobalKeydown(e) {
    const tag = (e.target && e.target.tagName) ? e.target.tagName.toUpperCase() : '';
    const isTyping = tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (e.target && e.target.isContentEditable);

    // Escape closes modals / drawers / selection
    if (e.key === 'Escape') {
      if (dom.gridQuickEditModal && !dom.gridQuickEditModal.classList.contains('hidden')) {
        closeGridQuickEditModal();
        return;
      }
      if (dom.driveOcrProgressModal && !dom.driveOcrProgressModal.classList.contains('hidden')) {
        driveOcrCancelRequested = true;
        return;
      }
      if (dom.driveOcrModal && !dom.driveOcrModal.classList.contains('hidden')) {
        closeDriveOcrModal();
        return;
      }
      const pdfPicker = document.getElementById('pdfPagePickerModal');
      if (pdfPicker) {
        if (typeof pdfPicker._cleanup === 'function') pdfPicker._cleanup();
        pdfPicker.remove();
        return;
      }
      if (dom.geminiPdfHelperModal && !dom.geminiPdfHelperModal.classList.contains('hidden')) {
        closeGeminiPdfHelperModal();
        return;
      }
      const hp = document.getElementById('headerPickerModal');
      if (hp) { hp.remove(); return; }
      if (dom.templatesModal && !dom.templatesModal.classList.contains('hidden')) { dom.templatesModal.classList.add('hidden'); return; }
      if (dom.helpModal && !dom.helpModal.classList.contains('hidden')) { dom.helpModal.classList.add('hidden'); return; }
      if (dom.exportModal && !dom.exportModal.classList.contains('hidden') && !state.isExportRunning) { dom.exportModal.classList.add('hidden'); return; }
      if (dom.dataModal && !dom.dataModal.classList.contains('hidden')) { dom.dataModal.classList.add('hidden'); return; }
      closeMobileDrawers();
      if (state.selectedElementId) {
        state.selectedElementId = null;
        updateInspectorForm();
        renderLayersList();
        renderOverlay();
      }
      return;
    }

    if (isTyping) return;

    const isMod = e.ctrlKey || e.metaKey;

    if (isMod && e.key.toLowerCase() === 'z' && !e.shiftKey) {
      e.preventDefault();
      undo();
      return;
    }
    if (isMod && (e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey))) {
      e.preventDefault();
      redo();
      return;
    }
    if (isMod && e.key.toLowerCase() === 'd') {
      if (state.selectedElementId) {
        e.preventDefault();
        duplicateSelectedElement();
      }
      return;
    }

    const activeEl = getActiveElement();
    if (!activeEl) return;

    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      deleteSelectedElement();
      return;
    }

    const step = e.shiftKey ? 10 : 1;
    let dx = 0, dy = 0;
    if (e.key === 'ArrowLeft')  dx = -step;
    if (e.key === 'ArrowRight') dx = step;
    if (e.key === 'ArrowUp')    dy = -step;
    if (e.key === 'ArrowDown')  dy = step;

    if (dx !== 0 || dy !== 0) {
      e.preventDefault();
      mutateState(() => {
        activeEl.x = Math.round(activeEl.x + dx);
        activeEl.y = Math.round(activeEl.y + dy);
      }, { recordHistory: true, inspector: true, render: true, save: true, wizard: false });
    }
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Storage Persistence Engine (IndexedDB + localStorage Fallback)
  // ──────────────────────────────────────────────────────────────────────────
  const DB_NAME = 'BulkPosterDB';
  const DB_VERSION = 2;
  const STORE_NAME = 'poster_state';
  const PROJECTS_STORE = 'saved_projects';

  function openDB() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) {
        reject(new Error('IndexedDB not supported'));
        return;
      }
      const req = window.indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = e => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME);
        }
        if (!db.objectStoreNames.contains(PROJECTS_STORE)) {
          db.createObjectStore(PROJECTS_STORE, { keyPath: 'id' });
        }
      };
      req.onsuccess = e => resolve(e.target.result);
      req.onerror = e => reject(e.target.error);
    });
  }

  async function listSavedProjects() {
    try {
      const db = await openDB();
      return new Promise(resolve => {
        const tx = db.transaction(PROJECTS_STORE, 'readonly');
        const req = tx.objectStore(PROJECTS_STORE).getAll();
        req.onsuccess = e => {
          const list = (e.target.result || []).sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
          resolve(list);
        };
        req.onerror = () => resolve([]);
      });
    } catch (err) {
      try {
        const raw = localStorage.getItem('bulk_poster_projects');
        return raw ? JSON.parse(raw) : [];
      } catch (_) { return []; }
    }
  }

  async function saveProjectRecord(projRecord) {
    try {
      const db = await openDB();
      return new Promise((resolve, reject) => {
        const tx = db.transaction(PROJECTS_STORE, 'readwrite');
        const req = tx.objectStore(PROJECTS_STORE).put(projRecord);
        req.onsuccess = () => resolve(true);
        req.onerror = e => reject(e.target.error);
      });
    } catch (err) {
      const list = await listSavedProjects();
      const idx = list.findIndex(p => p.id === projRecord.id);
      if (idx >= 0) list[idx] = projRecord; else list.unshift(projRecord);
      localStorage.setItem('bulk_poster_projects', JSON.stringify(list));
      return true;
    }
  }

  async function deleteProjectRecord(projId) {
    try {
      const db = await openDB();
      return new Promise(resolve => {
        const tx = db.transaction(PROJECTS_STORE, 'readwrite');
        const req = tx.objectStore(PROJECTS_STORE).delete(projId);
        req.onsuccess = () => resolve(true);
        req.onerror = () => resolve(false);
      });
    } catch (err) {
      const list = (await listSavedProjects()).filter(p => p.id !== projId);
      localStorage.setItem('bulk_poster_projects', JSON.stringify(list));
      return true;
    }
  }

  function buildWorkspacePayload() {
    return {
      bgImageSrc: getImageDataURL(state.bgImage),
      isCustomTemplate: state.isCustomTemplate,
      hasCustomExcel: state.hasCustomExcel,
      hasExportedOnce: state.hasExportedOnce,
      templateWidth: state.templateWidth,
      templateHeight: state.templateHeight,
      elements: JSON.parse(JSON.stringify(state.elements)),
      excelHeaders: [...state.excelHeaders],
      excelRows: JSON.parse(JSON.stringify(state.excelRows)),
      selectedRowIndices: state.selectedRowIndices ? Array.from(state.selectedRowIndices) : null,
      photoLibrary: state.photoLibrary,
      ticketFilter: state.ticketFilter,
      mode: state.mode,
      currentRecordIndex: state.currentRecordIndex,
      exportFilenamePreset: state.exportFilenamePreset,
      exportFilenameCustomPattern: state.exportFilenameCustomPattern,
      exportFormat: state.exportFormat,
      exportPackageMode: state.exportPackageMode,
      pdfPerPage: state.pdfPerPage,
      pdfOrientation: state.pdfOrientation,
      pdfMarginMm: state.pdfMarginMm,
      pdfGapMm: state.pdfGapMm,
      pdfCutMarks: state.pdfCutMarks,
      timestamp: Date.now()
    };
  }

  async function saveStateToDB(data) {
    try {
      const db = await openDB();
      return new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        const store = tx.objectStore(STORE_NAME);
        const req = store.put(data, 'current_workspace');
        req.onsuccess = () => resolve(true);
        req.onerror = e => reject(e.target.error);
      });
    } catch (err) {
      console.warn('[Storage] Fallback to localStorage:', err);
      try {
        localStorage.setItem('bulk_poster_saved_state', JSON.stringify(data));
      } catch (e) {
        console.error('[Storage] LocalStorage quota exceeded:', e);
      }
    }
  }

  async function loadStateFromDB() {
    try {
      const db = await openDB();
      return new Promise(resolve => {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const store = tx.objectStore(STORE_NAME);
        const req = store.get('current_workspace');
        req.onsuccess = e => resolve(e.target.result || null);
        req.onerror = () => resolve(null);
      });
    } catch (err) {
      console.warn('[Storage] Reading fallback from localStorage:', err);
      try {
        const json = localStorage.getItem('bulk_poster_saved_state');
        return json ? JSON.parse(json) : null;
      } catch (e) {
        return null;
      }
    }
  }

  async function clearDBState() {
    try {
      const db = await openDB();
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete('current_workspace');
    } catch (e) {}
    try {
      localStorage.removeItem('bulk_poster_saved_state');
    } catch (e) {}
  }

  function getImageDataURL(img) {
    if (!img) return null;
    if (img.src && img.src.startsWith('data:image/')) {
      return img.src;
    }
    try {
      const c = document.createElement('canvas');
      c.width = img.naturalWidth || img.width || 1200;
      c.height = img.naturalHeight || img.height || 630;
      const ctx = c.getContext('2d');
      ctx.drawImage(img, 0, 0);
      return c.toDataURL('image/png');
    } catch (e) {
      console.warn('[Storage] Could not serialize image:', e);
      return null;
    }
  }

  let saveTimer = null;
  function scheduleSaveState() {
    if (saveTimer) clearTimeout(saveTimer);
    saveTimer = setTimeout(async () => {
      try {
        await saveStateToDB(buildWorkspacePayload());
      } catch (err) {
        console.error('[Storage] Save state failed:', err);
      }
    }, 300);
  }

  function normalizeElementDefaults(el) {
    if (el.type === 'text') {
      el.fontFamily = matchFontOption(el.fontFamily);
      if (el.autoFit === undefined) el.autoFit = true;
      if (el.useKhmerDigits === undefined) el.useKhmerDigits = false;
      if (!el.fontWeight) el.fontWeight = 'normal';
      if (!el.lineHeight) el.lineHeight = 1.35;
      if (!el.width) el.width = 400;
      if (!el.height) el.height = 60;
    } else if (el.type === 'photoFrame') {
      if (!el.shape) el.shape = 'circle';
      if (!el.fit) el.fit = 'cover';
      if (!el.borderColor) el.borderColor = '#d97706';
      if (el.borderWidth === undefined) el.borderWidth = 4;
      if (el.hideWhenEmpty === undefined) el.hideWhenEmpty = true;
      if (!el.photoColumn) el.photoColumn = '';
      if (!el.staticImageSrc) el.staticImageSrc = '';
    } else if (el.type === 'qrCode') {
      if (el.text === undefined) el.text = 'https://example.com';
      if (!el.fgColor) el.fgColor = '#1c1917';
      if (!el.bgColor) el.bgColor = '#ffffff';
      if (el.transparentBg === undefined) el.transparentBg = false;
      if (el.padding === undefined) el.padding = 8;
      if (!el.ecLevel) el.ecLevel = 'M';
      if (!el.width) el.width = 140;
      if (!el.height) el.height = el.width;
    } else if (el.type === 'shape') {
      if (!el.shapeType) el.shapeType = 'rounded';
      if (!el.fillColor) el.fillColor = '#b45309';
      if (!el.strokeColor) el.strokeColor = '#78281f';
      if (el.strokeWidth === undefined) el.strokeWidth = 0;
      if (el.opacity === undefined) el.opacity = 100;
      if (el.borderRadius === undefined) el.borderRadius = 18;
      if (!el.width) el.width = 280;
      if (!el.height) el.height = 64;
    }
    return el;
  }

  function applyWorkspacePayload(saved) {
    state.templateWidth  = saved.templateWidth || 1200;
    state.templateHeight = saved.templateHeight || 630;
    state.isCustomTemplate = !!saved.isCustomTemplate;
    state.hasCustomExcel   = !!saved.hasCustomExcel;
    state.hasExportedOnce  = !!saved.hasExportedOnce;
    state.elements       = (saved.elements || []).map(normalizeElementDefaults);
    state.selectedElementId = null;
    state.excelHeaders   = saved.excelHeaders || [];
    state.excelRows      = saved.excelRows || [];
    state.photoLibrary   = saved.photoLibrary || {};

    if (Array.isArray(saved.selectedRowIndices)) {
      const valid = saved.selectedRowIndices.filter(idx => idx >= 0 && idx < state.excelRows.length);
      state.selectedRowIndices = new Set(valid);
    } else {
      state.selectedRowIndices = state.excelRows.length ? new Set(state.excelRows.map((_, i) => i)) : null;
    }

    state.ticketFilter                = saved.ticketFilter || 'all';
    state.modalTabFilter              = state.ticketFilter;
    state.modalSearchQuery            = '';
    if (dom.modalSearchInput) dom.modalSearchInput.value = '';
    state.mode                        = saved.mode || 'template';
    state.currentRecordIndex          = Math.min(saved.currentRecordIndex || 0, Math.max(0, state.excelRows.length - 1));
    state.exportFilenamePreset        = saved.exportFilenamePreset || 'index_name';
    state.exportFilenameCustomPattern = saved.exportFilenameCustomPattern || 'poster_{{ Index }}_{{ Name }}';
    state.exportFormat                = saved.exportFormat || 'png';
    state.exportPackageMode           = saved.exportPackageMode || 'zip';
    state.pdfPerPage                  = saved.pdfPerPage || 1;
    state.pdfOrientation              = saved.pdfOrientation || 'auto';
    state.pdfMarginMm                 = saved.pdfMarginMm !== undefined ? saved.pdfMarginMm : 8;
    state.pdfGapMm                    = saved.pdfGapMm !== undefined ? saved.pdfGapMm : 4;
    state.pdfCutMarks                 = saved.pdfCutMarks !== false;

    resizeCanvas(state.templateWidth, state.templateHeight);

    if (saved.bgImageSrc) {
      const img = new Image();
      img.onload = () => {
        state.bgImage = img;
        finishStateRestoration();
      };
      img.onerror = () => {
        state.bgImage = null;
        finishStateRestoration();
      };
      img.src = saved.bgImageSrc;
    } else {
      state.bgImage = null;
      finishStateRestoration();
    }
  }

  async function loadSavedStateOrSample() {
    const saved = await loadStateFromDB();
    if (saved && (saved.bgImageSrc || (saved.elements && saved.elements.length > 0) || (saved.excelRows && saved.excelRows.length > 0))) {
      try {
        applyWorkspacePayload(saved);
        return true;
      } catch (e) {
        console.error('[Storage] Restore failed, loading sample:', e);
      }
    }

    loadSampleData();
    return false;
  }

  function syncFilterControlsUI() {
    const filterType = state.ticketFilter || 'all';
    if (dom.filterTicketType) dom.filterTicketType.value = filterType;
    document.querySelectorAll('.btn-side-filter').forEach(btn => {
      btn.classList.toggle('active', btn.getAttribute('data-filter') === filterType);
    });
    document.querySelectorAll('#dataModal .filter-tab').forEach(tab => {
      tab.classList.toggle('active', tab.getAttribute('data-filter') === filterType);
    });
  }

  function finishStateRestoration() {
    if (state.excelRows.length > 0) {
      dom.excelStatusBadge.textContent = `${state.excelRows.length} Records (Restored)`;
      dom.excelStatusBadge.classList.add('active');
    } else {
      dom.excelStatusBadge.textContent = 'No Excel Uploaded';
      dom.excelStatusBadge.classList.remove('active');
    }

    syncFilterControlsUI();
    syncFilenamePresetUI();
    updatePhotoLibraryUI();
    updatePhotoColumnOptions();
    updateMergeFieldsList();
    renderExcelTableModal();
    updateRecordDropdown();
    renderLayersList();
    updateInspectorForm();
    setMode(state.mode);
    updateStepWizard();
    fitZoomToScreen();
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Sample Template
  // ──────────────────────────────────────────────────────────────────────────
  function loadSampleData() {
    state.elements = [];
    state.selectedElementId = null;
    state.ticketFilter = 'all';
    state.modalTabFilter = 'all';
    state.modalSearchQuery = '';
    if (dom.modalSearchInput) dom.modalSearchInput.value = '';
    state.currentRecordIndex = 0;

    const sc = document.createElement('canvas');
    sc.width  = 1200;
    sc.height = 630;
    const s = sc.getContext('2d');

    const bg = s.createLinearGradient(0, 0, 1200, 630);
    bg.addColorStop(0,   '#fdfbf7');
    bg.addColorStop(0.5, '#f4ece1');
    bg.addColorStop(1,   '#e8d7c1');
    s.fillStyle = bg;
    s.fillRect(0, 0, 1200, 630);

    s.strokeStyle = '#a17937'; s.lineWidth = 14;
    s.strokeRect(20, 20, 1160, 590);
    s.strokeStyle = '#d97706'; s.lineWidth = 4;
    s.strokeRect(32, 32, 1136, 566);

    s.font      = "38px 'Moul', serif";
    s.fillStyle = '#6b4712';
    s.textAlign = 'center';
    s.fillText('បុណ្យសឡាកភត្ត (ចាប់ឆ្នោត)', 600, 95);

    s.font      = "32px 'Moul', serif";
    s.fillStyle = '#8d5b18';
    s.fillText('វត្តខេមររំសី (បឹងសាឡាង)', 600, 155);

    s.fillStyle   = 'rgba(255,255,255,0.75)';
    s.strokeStyle = '#a17937'; s.lineWidth = 3;
    roundRect(s, 450, 228, 650, 75, 30, true, true);

    s.font      = "26px 'Moul', serif";
    s.fillStyle = '#5b360f';
    s.textAlign = 'right';
    s.fillText('នាមម្ចាស់ឆ្នោតលេខ', 1080, 215);

    s.textAlign = 'center';
    s.font      = "24px 'Moul', serif";
    s.fillText('ឆ្នោតលេខ', 250, 520);

    s.font      = "bold 22px 'Battambang', sans-serif";
    s.fillStyle = '#4a3111';
    s.fillText('កម្មវិធីប្រពៃណីធ្វើ', 800, 410);
    s.font      = "18px 'Battambang', sans-serif";
    s.fillText('ថ្ងៃសៅរ៍ ៨រោច ខែស្រាពណ៍ ឆ្នាំរោង អដ្ឋស័ក ព.ស. ២៥៧០', 800, 450);
    s.fillText('ត្រូវនឹងថ្ងៃទី០៥ ខែកញ្ញា ឆ្នាំ២០២៦', 800, 485);

    const img = new Image();
    img.onload = () => {
      state.bgImage        = img;
      state.templateWidth  = 1200;
      state.templateHeight = 630;
      resizeCanvas(1200, 630);

      const t = Date.now();
      state.elements = [
        {
          id: `el_${t}_1`, type: 'text',
          text: '{{ គោត្តនាម-នាម }}',
          x: 775, y: 266, width: 600, height: 64,
          fontFamily: FONT_MOUL, fontSize: 30, fontWeight: 'normal', lineHeight: 1.35,
          autoFit: true, useKhmerDigits: false,
          color: '#5b360f', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0,
          align: 'center'
        },
        {
          id: `el_${t}_2`, type: 'text',
          text: '{{ ល.រ }}',
          x: 250, y: 568, width: 250, height: 52,
          fontFamily: FONT_MOUL, fontSize: 36, fontWeight: 'normal', lineHeight: 1.35,
          autoFit: true, useKhmerDigits: true,
          color: '#d97706', strokeColor: '#ffffff', strokeWidth: 2, shadowBlur: 4,
          align: 'center'
        },
        {
          id: `el_${t}_3`, type: 'photoFrame',
          x: 250, y: 310, width: 180, height: 180,
          shape: 'circle', fit: 'cover',
          borderColor: '#d97706', borderWidth: 4,
          hideWhenEmpty: true, photoColumn: '', staticImageSrc: ''
        }
      ];

      state.excelHeaders = ['ល.រ', 'គោត្តនាម-នាម', 'លេខទូរស័ព្ទ', 'ព្រះសង្ឃ'];
      state.excelRows = [
        { 'ល.រ': '៦៩ - ៨៨',  'គោត្តនាម-នាម': 'ឯកឧត្តម ខែក សំអុន លោកជំទាវ ស៊ី វណ្ណថា', 'លេខទូរស័ព្ទ': '012832823', 'ព្រះសង្ឃ': '២០ អង្គ' },
        { 'ល.រ': '២៩ - ៣០',  'គោត្តនាម-នាម': 'ឧបាសិកា ចាន់ សុខេង',                   'លេខទូរស័ព្ទ': '089883685', 'ព្រះសង្ឃ': '២ អង្គ' },
        { 'ល.រ': '៥៥ - ៥៦',  'គោត្តនាម-នាម': 'លោកស្រី សុខ ស៊ីណាត',                   'លេខទូរស័ព្ទ': '011416069', 'ព្រះសង្ឃ': '២ អង្គ' },
        { 'ល.រ': '៦៣ - ៦៤',  'គោត្តនាម-នាម': 'ឧបាសក វ័រ គង់ ឧបាសិកា ឌី សុខ',          'លេខទូរស័ព្ទ': '070586505', 'ព្រះសង្ឃ': '២ អង្គ' },
        { 'ល.រ': '១',         'គោត្តនាម-នាម': 'ឧបាសក អ៊ុន សុផា',                       'លេខទូរស័ព្ទ': '0962216763', 'ព្រះសង្ឃ': '១ អង្គ' },
        { 'ល.រ': '២',         'គោត្តនាម-នាម': 'លោក បូរ និង ស៊ី រ៉ាត',                  'លេខទូរស័ព្ទ': '0964733670', 'ព្រះសង្ឃ': '១ អង្គ' },
        { 'ល.រ': '៣',         'គោត្តនាម-នាម': 'ឧបាសក សាន សន ឧបាសិកា ស៊ាន ក្រឹម',      'លេខទូរស័ព្ទ': '0964987762', 'ព្រះសង្ឃ': '១ អង្គ' },
        { 'ល.រ': '៤',         'គោត្តនាម-នាម': 'ឧបាសក ជា អន ឧបាសិកា ថេង កាក់',          'លេខទូរស័ព្ទ': '092767025', 'ព្រះសង្ឃ': '១ អង្គ' }
      ];
      state.selectedRowIndices = new Set(state.excelRows.map((_, i) => i));

      dom.excelStatusBadge.textContent = `${state.excelRows.length} Sample Records`;
      dom.excelStatusBadge.classList.add('active');

      syncFilterControlsUI();
      syncFilenamePresetUI();
      updatePhotoLibraryUI();
      updatePhotoColumnOptions();
      updateMergeFieldsList();
      renderExcelTableModal();
      updateRecordDropdown();
      renderLayersList();
      updateInspectorForm();
      setMode('template');
      updateStepWizard();
      fitZoomToScreen();
    };
    img.src = sc.toDataURL('image/png');
  }

  function roundRect(ctx, x, y, w, h, r, fill, stroke) {
    const radius = Math.min(r, w / 2, h / 2);
    ctx.beginPath();
    ctx.moveTo(x + radius, y);
    ctx.arcTo(x + w, y,     x + w, y + h, radius);
    ctx.arcTo(x + w, y + h, x,     y + h, radius);
    ctx.arcTo(x,     y + h, x,     y,     radius);
    ctx.arcTo(x,     y,     x + w, y,     radius);
    ctx.closePath();
    if (fill)   ctx.fill();
    if (stroke) ctx.stroke();
  }

  // ──────────────────────────────────────────────────────────────────────────
  // PDF.js Engine (Zero-API Client-Side PDF Template + PDF Table Import)
  // ──────────────────────────────────────────────────────────────────────────
  const PDFJS_WORKER_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  const PDFJS_CMAP_URL   = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/cmaps/';

  function isPdfFile(file) {
    if (!file) return false;
    return file.type === 'application/pdf' || /\.pdf$/i.test(file.name || '');
  }

  function ensurePdfJsReady() {
    if (!window.pdfjsLib) {
      showToast('មិនអាចផ្ទុក PDF.js បានទេ (សូមពិនិត្យការភ្ជាប់អ៊ីនធឺណិត រួច Reload ទំព័រ)', 'error', 5000);
      return null;
    }
    if (!window.pdfjsLib.GlobalWorkerOptions.workerSrc) {
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_URL;
    }
    return window.pdfjsLib;
  }

  async function loadPdfDocumentFromFile(file) {
    const pdfjs = ensurePdfJsReady();
    if (!pdfjs) return null;
    const arrayBuffer = await file.arrayBuffer();
    const loadingTask = pdfjs.getDocument({
      data: new Uint8Array(arrayBuffer),
      cMapUrl: PDFJS_CMAP_URL,
      cMapPacked: true
    });
    return await loadingTask.promise;
  }

  async function renderPdfPageToDataUrl(pdf, pageNum, targetMaxDim = 2200, maxScale = 3, mimeType = 'image/png', quality = 0.92) {
    const page = await pdf.getPage(pageNum);
    const vp1 = page.getViewport({ scale: 1 });
    const baseLong = Math.max(vp1.width, vp1.height, 1);
    const desiredScale = Math.min(maxScale, Math.max(0.5, targetMaxDim / baseLong));
    const safeScale = Math.min(desiredScale, 3200 / baseLong);
    const viewport = page.getViewport({ scale: safeScale });

    const canvas = document.createElement('canvas');
    canvas.width  = Math.max(1, Math.round(viewport.width));
    canvas.height = Math.max(1, Math.round(viewport.height));
    const ctx = canvas.getContext('2d');
    // Paint crisp white paper backdrop so transparent PDF backgrounds never turn black
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({ canvasContext: ctx, viewport }).promise;
    const dataUrl = mimeType === 'image/jpeg'
      ? canvas.toDataURL('image/jpeg', quality)
      : canvas.toDataURL('image/png');
    return { dataUrl, width: canvas.width, height: canvas.height };
  }

  function applyUploadedTemplateImage(img, labelPrefix = 'បាន Upload Template') {
    const w = img.naturalWidth  || 1200;
    const h = img.naturalHeight || 630;
    mutateState(() => {
      state.bgImage          = img;
      state.isCustomTemplate = true;
      state.templateWidth    = w;
      state.templateHeight   = h;
    }, { recordHistory: false, dataUI: false, render: false, save: true, wizard: true });

    resizeCanvas(state.templateWidth, state.templateHeight);
    renderCanvas();
    fitZoomToScreen();
    if (labelPrefix) showToast(`${labelPrefix} (${w}×${h}px)`, 'success');
  }

  async function handlePdfTemplateUpload(file) {
    showToast(`កំពុងអានឯកសារ PDF Template "${file.name}"…`, 'info', 2500);
    let pdf = null;
    try {
      pdf = await loadPdfDocumentFromFile(file);
      if (!pdf) return;

      if (pdf.numPages === 1) {
        const rendered = await renderPdfPageToDataUrl(pdf, 1, 2200, 3);
        const img = new Image();
        img.onload = () => {
          applyUploadedTemplateImage(img, 'បាន Upload PDF Template');
        };
        img.src = rendered.dataUrl;
        try { pdf.destroy(); } catch (_) {}
      } else {
        showPdfPagePickerModal(pdf, file.name);
      }
    } catch (err) {
      console.error('[PDF Template]', err);
      if (pdf) { try { pdf.destroy(); } catch (_) {} }
      showToast('មិនអាចអានឯកសារ PDF Template បានទេ៖ ' + (err.message || err), 'error', 4500);
    }
  }

  function showPdfPagePickerModal(pdf, fileName) {
    const existing = document.getElementById('pdfPagePickerModal');
    if (existing) {
      if (typeof existing._cleanup === 'function') existing._cleanup();
      existing.remove();
    }

    const totalPages = pdf.numPages;
    const initialCount = Math.min(totalPages, 24);
    let destroyed = false;
    const cleanup = () => {
      if (!destroyed) {
        destroyed = true;
        try { pdf.destroy(); } catch (_) {}
      }
    };

    const modal = document.createElement('div');
    modal.id = 'pdfPagePickerModal';
    modal.className = 'modal-overlay';
    modal._cleanup = cleanup;

    modal.innerHTML = `
      <div class="modal-card modal-large" id="pdfPagePickerCard">
        <div class="modal-header">
          <h2><i data-lucide="file-image"></i> ជ្រើសរើសទំព័រ PDF ធ្វើជាផ្ទៃ Poster (${totalPages} ទំព័រ)</h2>
          <button type="button" class="modal-close" id="pdfPickerClose">&times;</button>
        </div>
        <div class="modal-body">
          <div class="pdf-picker-toolbar">
            <span class="pdf-picker-meta">📄 <strong>${escapeHtml(fileName)}</strong> — ចុចលើទំព័រណាមួយដើម្បីប្រើជា Template</span>
            <label class="pdf-picker-quality">
              <span>គុណភាពរូប៖</span>
              <select id="pdfTemplateQualitySelect" class="naming-bar-select">
                <option value="1800">ស្ដង់ដារ (2x — លឿន)</option>
                <option value="2400" selected>ច្បាស់ខ្លាំង (High DPI — ណែនាំ)</option>
                <option value="3000">Ultra HD (ព្រីនធំ)</option>
              </select>
            </label>
          </div>
          <div class="pdf-pages-grid" id="pdfPagesGrid"></div>
          ${totalPages > initialCount ? `
            <div class="pdf-picker-more">
              <button type="button" class="btn btn-secondary btn-compact" id="btnLoadMorePdfPages">
                បង្ហាញទំព័រផ្សេងទៀត (${initialCount} / ${totalPages})
              </button>
            </div>` : ''}
        </div>
        <div class="modal-footer">
          <button type="button" class="btn btn-secondary" id="pdfPickerCancel">បោះបង់</button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    if (window.lucide) lucide.createIcons();

    const grid = modal.querySelector('#pdfPagesGrid');
    const qualitySelect = modal.querySelector('#pdfTemplateQualitySelect');
    let renderedUpTo = 0;

    const closeModal = () => {
      cleanup();
      modal.remove();
    };

    modal.addEventListener('mousedown', e => {
      if (e.target === modal) closeModal();
    });
    modal.querySelector('#pdfPickerClose').addEventListener('click', closeModal);
    modal.querySelector('#pdfPickerCancel').addEventListener('click', closeModal);

    async function selectPageAsTemplate(pageNum) {
      if (destroyed) return;
      const targetDim = parseInt(qualitySelect ? qualitySelect.value : '2400', 10) || 2400;
      const card = grid.querySelector(`[data-pdf-page="${pageNum}"]`);
      if (card) card.classList.add('is-loading');
      showToast(`កំពុងបំប្លែងទំព័រទី ${pageNum} ជា Template ច្បាស់…`, 'info', 2500);
      try {
        const rendered = await renderPdfPageToDataUrl(pdf, pageNum, targetDim, 3.2);
        const img = new Image();
        img.onload = () => {
          applyUploadedTemplateImage(img, `បាន Upload PDF ទំព័រទី ${pageNum} ជា Template`);
          closeModal();
        };
        img.src = rendered.dataUrl;
      } catch (err) {
        if (card) card.classList.remove('is-loading');
        showToast('មិនអាច Render ទំព័រ PDF បានទេ៖ ' + err.message, 'error', 4000);
      }
    }

    async function renderBatch(fromPage, toPage) {
      for (let p = fromPage; p <= toPage; p++) {
        if (destroyed) return;
        const card = document.createElement('button');
        card.type = 'button';
        card.className = 'pdf-page-card';
        card.setAttribute('data-pdf-page', String(p));
        card.innerHTML = `
          <div class="pdf-page-thumb"><span class="pdf-thumb-loading">ទំព័រ ${p}…</span></div>
          <div class="pdf-page-label">ទំព័រទី ${p}</div>
        `;
        card.addEventListener('click', () => selectPageAsTemplate(p));
        grid.appendChild(card);

        try {
          const thumb = await renderPdfPageToDataUrl(pdf, p, 320, 1.2);
          if (destroyed) return;
          const thumbWrap = card.querySelector('.pdf-page-thumb');
          if (thumbWrap) {
            thumbWrap.innerHTML = `<img src="${thumb.dataUrl}" alt="Page ${p}" />`;
          }
        } catch (err) {
          const thumbWrap = card.querySelector('.pdf-page-thumb');
          if (thumbWrap) thumbWrap.textContent = `ទំព័រ ${p}`;
        }
      }
      renderedUpTo = toPage;
      const moreBtn = modal.querySelector('#btnLoadMorePdfPages');
      if (moreBtn) {
        if (renderedUpTo >= totalPages) {
          moreBtn.parentElement.remove();
        } else {
          moreBtn.textContent = `បង្ហាញទំព័រផ្សេងទៀត (${renderedUpTo} / ${totalPages})`;
        }
      }
    }

    const moreBtn = modal.querySelector('#btnLoadMorePdfPages');
    if (moreBtn) {
      moreBtn.addEventListener('click', () => {
        const nextEnd = Math.min(totalPages, renderedUpTo + 24);
        renderBatch(renderedUpTo + 1, nextEnd);
      });
    }

    renderBatch(1, initialCount);
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Upload Handlers (Template, Excel/CSV/PDF, Static Photo, Batch Photo Library)
  // ──────────────────────────────────────────────────────────────────────────
  function handleTemplateUpload(e) {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;

    if (isPdfFile(file)) {
      handlePdfTemplateUpload(file);
      return;
    }

    const reader = new FileReader();
    reader.onload = ev => {
      const img = new Image();
      img.onload = () => {
        applyUploadedTemplateImage(img, 'បាន Upload Template');
      };
      img.src = ev.target.result;
    };
    reader.readAsDataURL(file);
  }

  function compressImageDataUrl(file, maxDim = 1400) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Read failed'));
      reader.onload = ev => {
        const img = new Image();
        img.onerror = () => resolve(ev.target.result);
        img.onload = () => {
          const w = img.naturalWidth || img.width;
          const h = img.naturalHeight || img.height;
          if (w <= maxDim && h <= maxDim) {
            resolve(ev.target.result);
            return;
          }
          const scale = maxDim / Math.max(w, h);
          const c = document.createElement('canvas');
          c.width = Math.round(w * scale);
          c.height = Math.round(h * scale);
          const ctx = c.getContext('2d');
          ctx.drawImage(img, 0, 0, c.width, c.height);
          const mime = file.type === 'image/png' ? 'image/png' : 'image/jpeg';
          resolve(c.toDataURL(mime, 0.9));
        };
        img.src = ev.target.result;
      };
      reader.readAsDataURL(file);
    });
  }

  async function handleSinglePhotoUpload(e) {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    const el = getActiveElement();
    if (!el || el.type !== 'photoFrame') return;

    try {
      const dataUrl = await compressImageDataUrl(file, 1400);
      mutateState(() => {
        el.staticImageSrc = dataUrl;
      }, { recordHistory: true, render: false, save: true });
      ensureImageLoaded(dataUrl, () => renderCanvas());
      showToast(`បានដាក់រូប "${file.name}" ចូល Photo Frame`, 'success');
    } catch (err) {
      showToast('មិនអាចអានរូបភាពបានទេ', 'error');
    }
  }

  function normalizePhotoLookupKey(raw) {
    if (!raw) return '';
    const stripped = String(raw).replace(/\.[^/.]+$/, '');
    return toLatinDigits(normalizeName(stripped)).toLowerCase().replace(/\s+/g, ' ').trim();
  }

  async function handleBatchPhotosUpload(e) {
    const files = Array.from(e.target.files || []);
    e.target.value = '';
    if (!files.length) return;

    let added = 0;
    for (const file of files) {
      if (!file.type.startsWith('image/')) continue;
      try {
        const dataUrl = await compressImageDataUrl(file, 1000);
        const key = normalizePhotoLookupKey(file.name);
        if (key) {
          state.photoLibrary[key] = { name: file.name, dataUrl };
          ensureImageLoaded(dataUrl, () => renderCanvas());
          added++;
        }
      } catch (err) {
        console.warn('[PhotoLibrary] Failed to load:', file.name, err);
      }
    }

    updatePhotoLibraryUI();
    renderCanvas();
    scheduleSaveState();
    showToast(`បានបញ្ចូលរូបភាព ${added} រូប ចូល Photo Library រួចរាល់`, 'success');
  }

  function updatePhotoLibraryUI() {
    const count = Object.keys(state.photoLibrary || {}).length;
    if (dom.photoLibraryCountBadge) {
      dom.photoLibraryCountBadge.textContent = `${count} រូបក្នុងបណ្ណាល័យ`;
      dom.photoLibraryCountBadge.classList.toggle('active', count > 0);
    }
    if (dom.btnClearPhotoLibrary) {
      dom.btnClearPhotoLibrary.classList.toggle('hidden', count === 0);
    }
  }

  function updatePhotoColumnOptions() {
    if (!dom.propPhotoColumn) return;
    const prevVal = dom.propPhotoColumn.value;
    dom.propPhotoColumn.innerHTML = '<option value="">— មិនភ្ជាប់ (ប្រើរូបថេរខាងលើ) —</option>';
    state.excelHeaders.forEach(h => {
      const opt = document.createElement('option');
      opt.value = h;
      opt.textContent = `Column: ${h}`;
      dom.propPhotoColumn.appendChild(opt);
    });
    const el = getActiveElement();
    if (el && el.type === 'photoFrame') {
      dom.propPhotoColumn.value = el.photoColumn || '';
    } else if (prevVal) {
      dom.propPhotoColumn.value = prevVal;
    }
  }

  function ensureImageLoaded(src, onLoaded) {
    if (!src) return null;
    const cached = photoImageCache.get(src);
    if (cached) {
      if (cached.complete && cached.naturalWidth > 0) return cached;
      if (onLoaded && cached._callbacks) cached._callbacks.push(onLoaded);
      return null;
    }

    const img = new Image();
    img._callbacks = onLoaded ? [onLoaded] : [];
    if (/^https?:\/\//i.test(src)) {
      img.crossOrigin = 'anonymous';
    }
    img.onload = () => {
      const cbs = img._callbacks || [];
      img._callbacks = [];
      cbs.forEach(fn => { try { fn(img); } catch (_) {} });
    };
    img.onerror = () => {
      img._failed = true;
      const cbs = img._callbacks || [];
      img._callbacks = [];
      cbs.forEach(fn => { try { fn(null); } catch (_) {} });
    };
    photoImageCache.set(src, img);
    img.src = src;
    return null;
  }

  function preloadImageAsync(src) {
    return new Promise(resolve => {
      if (!src) { resolve(null); return; }
      const existing = photoImageCache.get(src);
      if (existing) {
        if (existing.complete && existing.naturalWidth > 0) { resolve(existing); return; }
        if (existing._failed) { resolve(null); return; }
        existing._callbacks = existing._callbacks || [];
        existing._callbacks.push(resolve);
        return;
      }
      ensureImageLoaded(src, resolve);
    });
  }

  function resolvePhotoSrcForElement(el, row) {
    if (!el || el.type !== 'photoFrame') return null;

    if (el.photoColumn && row) {
      const rawVal = String(row[el.photoColumn] ?? '').trim();
      if (rawVal) {
        if (/^(https?:\/\/|data:image\/)/i.test(rawVal)) {
          return rawVal;
        }
        const key = normalizePhotoLookupKey(rawVal);
        if (key && state.photoLibrary[key]) {
          return state.photoLibrary[key].dataUrl;
        }
        // Also try unpadded integer match (e.g. "001" vs "1")
        const numOnly = key.replace(/^0+(\d+)$/, '$1');
        if (numOnly && state.photoLibrary[numOnly]) {
          return state.photoLibrary[numOnly].dataUrl;
        }
        const padded3 = /^\d+$/.test(numOnly) ? numOnly.padStart(3, '0') : '';
        if (padded3 && state.photoLibrary[padded3]) {
          return state.photoLibrary[padded3].dataUrl;
        }
      }
    }

    if (el.staticImageSrc) return el.staticImageSrc;
    return null;
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Excel / CSV / PDF Data Import & Header Picker (Theme-Safe Light & Dark Mode)
  // ──────────────────────────────────────────────────────────────────────────
  function isStandalonePageNumberLine(text) {
    const t = String(text || '').trim();
    if (!t) return true;
    return /^(?:page|ទំព័រ)\s*[0-9០-៩]+(?:\s*(?:of|\/|នៃ)\s*[0-9០-៩]+)?$/i.test(t)
        || /^[-–—]\s*[0-9០-៩]{1,4}\s*[-–—]$/.test(t);
  }

  function detectPdfTextQuality(rows, totalNonSpaceChars) {
    if (totalNonSpaceChars < 20 || !rows.length) {
      return { isScanned: true, hasEncodingIssues: false };
    }
    const sample = rows.slice(0, 60).map(r => r.join(' ')).join('\n');
    const replacementCount = (sample.match(/\uFFFD/g) || []).length;
    const puaCount         = (sample.match(/[\uE000-\uF8FF]/g) || []).length;
    const orphanCoengCount = (sample.match(/\u17D2(?:\s|$)/g) || []).length;
    const orphanVowelCount = (sample.match(/(?:^|\s)[\u17B6-\u17D3]/g) || []).length;
    // Detect Limon / ABC legacy Khmer encoding patterns (symbols mixed inside Latin letters)
    const legacyPatterns   = (sample.match(/[a-zA-Z][<>¨úøñ¤¶§µ¿][a-zA-Z]/g) || []).length;

    const hasEncodingIssues = (
      replacementCount >= 2 ||
      puaCount >= 3 ||
      orphanCoengCount >= 3 ||
      orphanVowelCount >= 5 ||
      legacyPatterns >= 4
    );
    return { isScanned: false, hasEncodingIssues };
  }

  async function extractPdfTableData(pdf) {
    const pageCount = pdf.numPages;
    const rawPageRows = []; // { pageNum, pageWidth, cells: [{ x, xEnd, xNorm, text }] }
    let totalNonSpaceChars = 0;

    for (let pageNum = 1; pageNum <= pageCount; pageNum++) {
      const page = await pdf.getPage(pageNum);
      const vp = page.getViewport({ scale: 1 });
      const pageWidth = Math.max(vp.width || 595, 1);
      const tc = await page.getTextContent();

      const items = [];
      for (const it of (tc.items || [])) {
        if (!it || typeof it.str !== 'string') continue;
        const cleanStr = it.str.normalize('NFC').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
        if (!cleanStr.trim()) continue;
        const tx = it.transform || [1, 0, 0, 1, 0, 0];
        const x = tx[4];
        const y = tx[5];
        const h = Math.max(6, Math.hypot(tx[2], tx[3]) || Math.abs(it.height) || 10);
        const w = Math.max(0, it.width || 0);
        totalNonSpaceChars += cleanStr.replace(/\s+/g, '').length;
        items.push({ str: cleanStr, x, y, h, w, xEnd: x + w });
      }

      if (!items.length) continue;

      // Adaptive font height for row/column tolerances
      const heights = items.map(i => i.h).sort((a, b) => a - b);
      const medianH = heights[Math.floor(heights.length / 2)] || 10;
      const yTol    = Math.max(3, medianH * 0.45);
      const colGap  = Math.max(7, medianH * 0.85);
      const joinTol = Math.max(1.5, medianH * 0.16);

      // Group items into visual rows (top-to-bottom: higher Y first)
      items.sort((a, b) => (b.y - a.y) || (a.x - b.x));
      const visualRows = [];
      for (const item of items) {
        let bestRow = null;
        let bestDiff = Infinity;
        for (const r of visualRows) {
          const diff = Math.abs(r.y - item.y);
          if (diff <= yTol && diff < bestDiff) {
            bestDiff = diff;
            bestRow = r;
          }
        }
        if (bestRow) {
          bestRow.items.push(item);
          bestRow.y = (bestRow.y * (bestRow.items.length - 1) + item.y) / bestRow.items.length;
        } else {
          visualRows.push({ y: item.y, items: [item] });
        }
      }
      visualRows.sort((a, b) => b.y - a.y);

      // Merge horizontally adjacent spans within each row into cells
      for (const vRow of visualRows) {
        vRow.items.sort((a, b) => a.x - b.x);
        const cells = [];
        for (const it of vRow.items) {
          if (!cells.length) {
            cells.push({ x: it.x, xEnd: it.xEnd, text: it.str });
            continue;
          }
          const prev = cells[cells.length - 1];
          const gap = it.x - prev.xEnd;
          if (gap <= colGap) {
            const curText = it.str;
            const prevText = prev.text;
            const startsWithKhmerMark = /^[\u17B4-\u17DD\u17C6-\u17D3]/.test(curText);
            const endsWithCoeng = /\u17D2$/.test(prevText);
            if (gap <= joinTol || startsWithKhmerMark || endsWithCoeng || prevText.endsWith(' ') || curText.startsWith(' ')) {
              prev.text += curText;
            } else {
              prev.text += ' ' + curText;
            }
            prev.xEnd = Math.max(prev.xEnd, it.xEnd);
          } else {
            cells.push({ x: it.x, xEnd: it.xEnd, text: it.str });
          }
        }

        const cleanedCells = cells
          .map(c => ({ x: c.x, xEnd: c.xEnd, xNorm: c.x / pageWidth, text: c.text.replace(/\s{2,}/g, ' ').trim() }))
          .filter(c => c.text.length > 0);

        if (!cleanedCells.length) continue;
        if (cleanedCells.length === 1 && isStandalonePageNumberLine(cleanedCells[0].text)) continue;

        rawPageRows.push({ pageNum, pageWidth, cells: cleanedCells });
      }
    }

    if (!rawPageRows.length) {
      return { rows: [], pageCount, totalNonSpaceChars, isScanned: true, hasEncodingIssues: false };
    }

    // Build canonical X-column anchors across multi-column rows
    const anchorSamples = [];
    rawPageRows.forEach(r => {
      if (r.cells.length >= 2) {
        r.cells.forEach(c => anchorSamples.push(c.xNorm));
      }
    });
    anchorSamples.sort((a, b) => a - b);

    const clusters = [];
    const clusterTol = 0.028; // ~2.8% of page width
    for (const xNorm of anchorSamples) {
      const last = clusters[clusters.length - 1];
      if (last && (xNorm - last.mean) <= clusterTol) {
        last.sum += xNorm;
        last.count += 1;
        last.mean = last.sum / last.count;
      } else {
        clusters.push({ sum: xNorm, count: 1, mean: xNorm });
      }
    }

    // Keep significant anchors if we have many noisy clusters
    let colAnchors = clusters.map(c => c.mean);
    if (colAnchors.length > 12) {
      const minHits = Math.max(2, Math.floor(rawPageRows.length * 0.08));
      const strong = clusters.filter(c => c.count >= minHits).map(c => c.mean);
      if (strong.length >= 2) colAnchors = strong;
    }

    let matrix = [];
    if (colAnchors.length >= 2) {
      const numCols = colAnchors.length;
      const mappedRows = rawPageRows.map(r => {
        const arr = new Array(numCols).fill('');
        if (r.cells.length === 1) {
          // Single-cell banner/title line → place in column 0 so Header Picker can preview/skip it
          arr[0] = r.cells[0].text;
          return { pageNum: r.pageNum, arr };
        }
        for (const c of r.cells) {
          let bestIdx = 0;
          let bestDist = Infinity;
          for (let i = 0; i < numCols; i++) {
            const d = Math.abs(c.xNorm - colAnchors[i]);
            if (d < bestDist) { bestDist = d; bestIdx = i; }
          }
          if (!arr[bestIdx]) {
            arr[bestIdx] = c.text;
          } else if (bestIdx + 1 < numCols && !arr[bestIdx + 1] && c.xNorm >= colAnchors[bestIdx]) {
            arr[bestIdx + 1] = c.text;
          } else {
            arr[bestIdx] = `${arr[bestIdx]} ${c.text}`;
          }
        }
        return { pageNum: r.pageNum, arr };
      });

      // Deduplicate repeated table header rows on pages 2+
      let firstHeaderSig = '';
      for (let i = 0; i < Math.min(mappedRows.length, 6); i++) {
        const nonEmpty = mappedRows[i].arr.filter(Boolean).length;
        if (nonEmpty >= 2) {
          firstHeaderSig = mappedRows[i].arr.map(v => v.trim()).join('|');
          break;
        }
      }
      const deduped = mappedRows.filter((item, idx) => {
        if (idx > 0 && item.pageNum > 1 && firstHeaderSig) {
          const sig = item.arr.map(v => v.trim()).join('|');
          if (sig === firstHeaderSig) return false;
        }
        return true;
      });

      // Drop completely empty columns
      const nonEmptyCols = [];
      for (let c = 0; c < numCols; c++) {
        if (deduped.some(item => item.arr[c] && item.arr[c].trim())) {
          nonEmptyCols.push(c);
        }
      }
      matrix = deduped.map(item => nonEmptyCols.map(c => item.arr[c] || ''));
    } else {
      // Single-column PDF list: detect numbered lines like "1. សុខ សាន្ត" or "១. ចាន់ ដារ៉ា"
      const lines = rawPageRows.map(r => r.cells.map(c => c.text).join(' ').trim()).filter(Boolean);
      const numberedRe = /^([0-9០-៩]{1,5})\s*[.\)\-:៖]\s+(.+)$/;
      const numberedHits = lines.filter(l => numberedRe.test(l)).length;
      if (lines.length >= 2 && numberedHits >= Math.ceil(lines.length * 0.6)) {
        matrix = lines.map(l => {
          const m = l.match(numberedRe);
          return m ? [m[1].trim(), m[2].trim()] : ['', l];
        });
      } else {
        matrix = lines.map(l => [l]);
      }
    }

    const quality = detectPdfTextQuality(matrix, totalNonSpaceChars);
    return {
      rows: matrix,
      pageCount,
      totalNonSpaceChars,
      isScanned: quality.isScanned,
      hasEncodingIssues: quality.hasEncodingIssues
    };
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Google Drive Khmer Auto-OCR Bridge (Official Google Apps Script, Zero API Key)
  // ──────────────────────────────────────────────────────────────────────────
  const DRIVE_OCR_URL_KEY  = 'bpg-drive-ocr-url';
  const DRIVE_OCR_AUTO_KEY = 'bpg-drive-ocr-auto';
  const DRIVE_OCR_MAX_PAGES = 15;
  let lastUploadedPdfFile = null;
  let driveOcrCancelRequested = false;

  const GOOGLE_APPS_SCRIPT_OCR_CODE = `/**
 * Bulk Poster Generator — Free Google Drive Khmer OCR Auto-Bridge (Zero API Key)
 * វិធីដំឡើង៖ 1) Paste ចូល script.google.com  2) Services (+) -> Drive API -> Add
 *           3) Deploy -> New deployment -> Web app -> Who has access: Anyone -> Copy URL
 */
function doGet(e) {
  var driveReady = (typeof Drive !== 'undefined') &&
    Drive.Files &&
    (typeof Drive.Files.create === 'function' || typeof Drive.Files.insert === 'function');

  return jsonResponse({
    ok: true,
    service: 'bulk-poster-khmer-ocr',
    version: '1.0.0',
    driveReady: driveReady,
    driveApiVersion: driveReady ? (typeof Drive.Files.create === 'function' ? 'v3' : 'v2') : 'none'
  });
}

function doPost(e) {
  var tempFileId = null;
  try {
    if (typeof Drive === 'undefined' || !Drive.Files) {
      return jsonResponse({
        ok: false,
        error: 'មិនទាន់បានបើក Drive API ទេ! សូមចូល Google Apps Script -> Services (+) -> Drive API -> Add រួច Deploy ម្ដងទៀត។'
      });
    }

    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '';
    if (!rawBody) return jsonResponse({ ok: false, error: 'គ្មានទិន្នន័យបញ្ជូនមកទេ។' });

    var payload = JSON.parse(rawBody);
    var base64Data = payload.base64 || '';
    var mimeType = payload.mimeType || 'image/jpeg';
    var fileName = payload.fileName || 'page_ocr.jpg';
    var ocrLang = payload.ocrLanguage || 'km';
    if (!base64Data) return jsonResponse({ ok: false, error: 'គ្មានទិន្នន័យរូបភាពទេ។' });

    var commaIdx = base64Data.indexOf(',');
    if (commaIdx !== -1 && base64Data.indexOf('data:') === 0) {
      base64Data = base64Data.substring(commaIdx + 1);
    }

    var bytes = Utilities.base64Decode(base64Data);
    var blob = Utilities.newBlob(bytes, mimeType, fileName);

    var created = null;
    if (typeof Drive.Files.create === 'function') {
      created = Drive.Files.create(
        { name: 'bpg_ocr_temp_' + new Date().getTime(), mimeType: 'application/vnd.google-apps.document' },
        blob,
        { ocrLanguage: ocrLang }
      );
    } else if (typeof Drive.Files.insert === 'function') {
      created = Drive.Files.insert(
        { title: 'bpg_ocr_temp_' + new Date().getTime(), mimeType: 'application/vnd.google-apps.document' },
        blob,
        { ocr: true, ocrLanguage: ocrLang }
      );
    } else {
      return jsonResponse({ ok: false, error: 'សូមបើក Drive API ក្នុង Services (+)។' });
    }

    tempFileId = created && created.id ? created.id : null;
    if (!tempFileId) return jsonResponse({ ok: false, error: 'Google Drive មិនអាចបង្កើតឯកសារ OCR បានទេ។' });

    var doc = DocumentApp.openById(tempFileId);
    var body = doc.getBody();
    var tableRows = [];
    var textLines = [];

    var numChildren = body.getNumChildren();
    for (var i = 0; i < numChildren; i++) {
      var child = body.getChild(i);
      var type = child.getType();
      if (type === DocumentApp.ElementType.TABLE) {
        var table = child.asTable();
        for (var r = 0; r < table.getNumRows(); r++) {
          var tr = table.getRow(r);
          var rowVals = [];
          for (var c = 0; c < tr.getNumCells(); c++) {
            rowVals.push(tr.getCell(c).getText().replace(/\\s+/g, ' ').trim());
          }
          if (rowVals.some(function (v) { return v.length > 0; })) tableRows.push(rowVals);
        }
      } else if (type === DocumentApp.ElementType.PARAGRAPH) {
        pushCleanLines(textLines, child.asParagraph().getText());
      } else if (type === DocumentApp.ElementType.LIST_ITEM) {
        pushCleanLines(textLines, child.asListItem().getText());
      }
    }

    return jsonResponse({
      ok: true,
      engine: 'google-drive-ocr',
      tableRows: tableRows,
      textLines: textLines,
      fullText: body.getText() || ''
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: (err && err.message) ? err.message : String(err) });
  } finally {
    if (tempFileId) {
      try {
        if (typeof Drive !== 'undefined' && Drive.Files && typeof Drive.Files.remove === 'function') {
          Drive.Files.remove(tempFileId);
        } else if (typeof Drive !== 'undefined' && Drive.Files && typeof Drive.Files.delete === 'function') {
          Drive.Files.delete(tempFileId);
        } else {
          DriveApp.getFileById(tempFileId).setTrashed(true);
        }
      } catch (e2) {
        try { DriveApp.getFileById(tempFileId).setTrashed(true); } catch (_) {}
      }
    }
  }
}

function pushCleanLines(arr, rawText) {
  if (!rawText) return;
  var parts = String(rawText).split(/\\r?\\n/);
  for (var i = 0; i < parts.length; i++) {
    var line = parts[i].replace(/\\u00A0/g, ' ').trim();
    if (line.length > 0) arr.push(line);
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}`;

  function getDriveOcrConfig() {
    try {
      const url = (localStorage.getItem(DRIVE_OCR_URL_KEY) || '').trim();
      const autoRaw = localStorage.getItem(DRIVE_OCR_AUTO_KEY);
      const autoEnabled = autoRaw === null ? true : autoRaw === 'true';
      return { url, autoEnabled };
    } catch (_) {
      return { url: '', autoEnabled: true };
    }
  }

  function saveDriveOcrConfig(url, autoEnabled = true) {
    try {
      const cleanUrl = String(url || '').trim();
      if (cleanUrl) {
        localStorage.setItem(DRIVE_OCR_URL_KEY, cleanUrl);
        localStorage.setItem(DRIVE_OCR_AUTO_KEY, autoEnabled ? 'true' : 'false');
      } else {
        localStorage.removeItem(DRIVE_OCR_URL_KEY);
        localStorage.removeItem(DRIVE_OCR_AUTO_KEY);
      }
    } catch (_) {}
    updateDriveOcrUI();
  }

  function updateDriveOcrUI() {
    const cfg = getDriveOcrConfig();
    const isConnected = !!cfg.url;

    if (dom.btnOpenDriveOcrModal) {
      dom.btnOpenDriveOcrModal.classList.toggle('drive-ocr-connected', isConnected);
    }
    if (dom.driveOcrBtnLabel) {
      dom.driveOcrBtnLabel.textContent = isConnected
        ? (cfg.autoEnabled ? 'Auto OCR: ON' : 'Auto OCR: Ready')
        : 'Auto OCR';
    }
    if (dom.driveOcrUrlInput && dom.driveOcrUrlInput.value !== cfg.url) {
      dom.driveOcrUrlInput.value = cfg.url;
    }
    if (dom.driveOcrAutoToggle) {
      dom.driveOcrAutoToggle.checked = cfg.autoEnabled;
    }
    if (dom.btnClearDriveOcr) {
      dom.btnClearDriveOcr.classList.toggle('hidden', !isConnected);
    }
    if (dom.driveOcrStatusBar) {
      dom.driveOcrStatusBar.classList.toggle('is-connected', isConnected);
    }
    if (dom.driveOcrStatusTitle && dom.driveOcrStatusDesc) {
      if (isConnected) {
        dom.driveOcrStatusTitle.textContent = cfg.autoEnabled
          ? '✅ បានភ្ជាប់ Google Drive Khmer Auto-OCR រួចរាល់ (Auto: ON)'
          : '✅ បានភ្ជាប់ Google Drive Khmer OCR រួចរាល់ (Manual Mode)';
        dom.driveOcrStatusDesc.textContent = 'ពេលបង Import PDF ស្កេន ឬ PDF ខ្មែរខូចពី Excel/Word App នឹងស្កេនដោយ Google Drive OCR ផ្លូវការស្វ័យប្រវត្តិ ដោយមិនប្រើ Gemini API Key!';
      } else {
        dom.driveOcrStatusTitle.textContent = 'មិនទាន់បានភ្ជាប់ Google Drive OCR ទេ';
        dom.driveOcrStatusDesc.textContent = 'ដំឡើងតែម្ដងគត់ (២ នាទី) លើគណនី Google ផ្ទាល់ខ្លួន → ចាប់ពីពេលនោះ Upload PDF ខ្មែរណាក៏អានស្វ័យប្រវត្តិ ១០០% ដោយគ្មាន Gemini API Key!';
      }
    }
    if (dom.driveOcrScriptCodePreview && !dom.driveOcrScriptCodePreview.textContent) {
      dom.driveOcrScriptCodePreview.textContent = GOOGLE_APPS_SCRIPT_OCR_CODE;
    }
  }

  function openDriveOcrModal() {
    if (!dom.driveOcrModal) return;
    updateDriveOcrUI();
    if (dom.driveOcrTestFeedback) {
      dom.driveOcrTestFeedback.classList.add('hidden');
      dom.driveOcrTestFeedback.innerHTML = '';
    }
    dom.driveOcrModal.classList.remove('hidden');
    if (window.lucide) lucide.createIcons();
  }

  function closeDriveOcrModal() {
    if (dom.driveOcrModal) dom.driveOcrModal.classList.add('hidden');
  }

  function showDriveOcrFeedback(type, htmlMsg) {
    if (!dom.driveOcrTestFeedback) return;
    dom.driveOcrTestFeedback.className = `drive-ocr-feedback is-${type}`;
    dom.driveOcrTestFeedback.innerHTML = htmlMsg;
    dom.driveOcrTestFeedback.classList.remove('hidden');
  }

  async function handleCopyScriptOpenGas() {
    const copied = await copyTextToClipboard(GOOGLE_APPS_SCRIPT_OCR_CODE);
    window.open('https://script.google.com/home/start', '_blank', 'noopener');
    if (copied) {
      showToast('បាន Copy កូដ Google Apps Script & បើក script.google.com ហើយ! សូមចុច New project រួច Ctrl+V', 'success', 5500);
    } else {
      showToast('បានបើក script.google.com ហើយ — សូម Copy កូដពីប្រអប់ខាងក្រោម', 'warning', 4500);
    }
  }

  async function handleCopyScriptOnly() {
    const copied = await copyTextToClipboard(GOOGLE_APPS_SCRIPT_OCR_CODE);
    if (copied) {
      showToast('បាន Copy កូដ Google Apps Script ចូល Clipboard រួចរាល់!', 'success', 3000);
    } else {
      showToast('មិនអាច Copy ស្វ័យប្រវត្តិបានទេ សូមបើកឯកសារ google-apps-script-ocr.gs', 'warning', 3500);
    }
  }

  function handleClearDriveOcr() {
    saveDriveOcrConfig('', true);
    if (dom.driveOcrUrlInput) dom.driveOcrUrlInput.value = '';
    showDriveOcrFeedback('info', 'បានលុប URL និងផ្ដាច់ការភ្ជាប់ Google Drive Auto-OCR រួចរាល់។');
    showToast('បានលុបការភ្ជាប់ Google Drive Auto-OCR ហើយ', 'info', 2500);
  }

  async function handleTestAndSaveDriveOcr() {
    const rawUrl = dom.driveOcrUrlInput ? dom.driveOcrUrlInput.value.trim() : '';
    const autoEnabled = dom.driveOcrAutoToggle ? dom.driveOcrAutoToggle.checked : true;

    if (!rawUrl) {
      showDriveOcrFeedback('error', '❌ សូមបិទភ្ជាប់ Web App URL ពី Google Apps Script ជាមុនសិន។');
      return;
    }
    if (/\/edit(\?|$|#)/i.test(rawUrl)) {
      showDriveOcrFeedback('error', '❌ នេះជា Link កែកូដ (<code>/edit</code>) មិនមែន Web App URL ទេ! សូមចុច <strong>Deploy → New deployment → Web app</strong> ហើយ Copy Link ដែលចុះបញ្ចប់ដោយ <code>/exec</code>។');
      return;
    }
    if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec/i.test(rawUrl) && !/^https?:\/\/localhost[:/]/i.test(rawUrl) && !/^https?:\/\/127\.0\.0\.1[:/]/i.test(rawUrl)) {
      showDriveOcrFeedback('warn', '⚠️ URL នេះហាក់មិនមែនជា Link <code>https://script.google.com/macros/s/.../exec</code> ទេ — កំពុងសាកតេស្តការភ្ជាប់…');
    } else {
      showDriveOcrFeedback('info', '⏳ កំពុងតេស្តការភ្ជាប់ទៅ Google Apps Script របស់អ្នក…');
    }

    if (dom.btnTestSaveDriveOcr) dom.btnTestSaveDriveOcr.disabled = true;

    try {
      const res = await fetch(rawUrl, { method: 'GET', redirect: 'follow' });
      const text = await res.text();
      let data = null;
      try { data = JSON.parse(text); } catch (_) {}

      if (!data || !data.ok) {
        const isLoginHtml = /<html|accounts\.google\.com|ServiceLogin/i.test(text);
        if (isLoginHtml) {
          showDriveOcrFeedback(
            'error',
            '❌ Google ទាមទារឱ្យ Login — សូមចូល Apps Script → <strong>Deploy → Manage deployments → ✏️ កែ → Who has access: ជ្រើស "Anyone"</strong> រួចចុច Deploy ម្ដងទៀត!'
          );
        } else {
          showDriveOcrFeedback(
            'error',
            `❌ ការឆ្លើយតបមិនត្រឹមត្រូវ (HTTP ${res.status}) — សូមពិនិត្យថាបងបាន Paste កូដ <code>google-apps-script-ocr.gs</code> ពេញលេញ និង Deploy ត្រឹមត្រូវ។`
          );
        }
        return;
      }

      if (!data.driveReady) {
        showDriveOcrFeedback(
          'warn',
          '⚠️ ភ្ជាប់ Web App URL បានហើយ ប៉ុន្តែ<strong>ភ្លេចបើក Drive API</strong>! សូមចូល Apps Script → របារឆ្វេងចុច <strong>Services (+)</strong> → ជ្រើស <strong>Drive API</strong> → ចុច <strong>Add</strong> → រួចចុច <strong>Deploy → New deployment</strong> ម្ដងទៀត។'
        );
        return;
      }

      saveDriveOcrConfig(rawUrl, autoEnabled);

      let extraBtnHtml = '';
      if (lastUploadedPdfFile) {
        extraBtnHtml = ` <button type="button" class="btn btn-primary btn-compact" id="btnRescanLastPdfNow" style="margin-left:8px;">⚡ ស្កេន "${escapeHtml(lastUploadedPdfFile.name)}" ភ្លាម!</button>`;
      }
      showDriveOcrFeedback(
        'success',
        `✅ <strong>ភ្ជាប់ជោគជ័យ!</strong> Google Drive API (${escapeHtml(data.driveApiVersion || 'v3')}) ត្រៀមរួចរាល់ — ចាប់ពីពេលនេះ Import PDF ខ្មែរនឹងអានស្វ័យប្រវត្តិ ១០០%!${extraBtnHtml}`
      );
      showToast('ភ្ជាប់ Google Drive Khmer Auto-OCR ជោគជ័យ!', 'success', 4000);

      const rescanBtn = document.getElementById('btnRescanLastPdfNow');
      if (rescanBtn && lastUploadedPdfFile) {
        rescanBtn.addEventListener('click', () => {
          closeDriveOcrModal();
          runDriveOcrFromFile(lastUploadedPdfFile);
        });
      }
    } catch (err) {
      console.error('[Drive OCR Test]', err);
      showDriveOcrFeedback(
        'error',
        `❌ មិនអាចភ្ជាប់ទៅ URL នេះបានទេ (${escapeHtml(err.message || 'Network/CORS Error')}) — សូមពិនិត្យអ៊ីនធឺណិត និងពិនិត្យថាត្រង់ <strong>Who has access</strong> បានជ្រើស <strong>"Anyone"</strong> ហើយ!`
      );
    } finally {
      if (dom.btnTestSaveDriveOcr) dom.btnTestSaveDriveOcr.disabled = false;
    }
  }

  function cleanOcrBorderArtifacts(line) {
    return String(line || '')
      .normalize('NFC')
      .replace(/\u00A0/g, ' ')
      .replace(/^[\|\[\]¦│┃]+\s*/, '')
      .replace(/\s*[\|\[\]¦│┃]+$/, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function reconstructSequentialOcrTable(rawLines) {
    const cleaned = rawLines.map(cleanOcrBorderArtifacts).filter(Boolean);
    if (cleaned.length < 3) return null;

    const numberedRe = /^([0-9០-៩]{1,4})(?:\s*[.\)\-:៖]\s*|\s+)(.+)$/;
    const summaryStopRe = /^(?:សរុប|សរុបរួម|សរុបទាំងអស់|total|grand\s*total|subtotal|sum)(?:\s|:|៖|$)/i;
    const isKhmerNumStr = s => /[០-៩]/.test(s);

    // Collect every line that starts with a positive integer + text
    const candidates = [];
    for (let i = 0; i < cleaned.length; i++) {
      const m = cleaned[i].match(numberedRe);
      if (!m) continue;
      const rawNum = m[1].trim();
      const num = parseInt(toLatinDigits(rawNum), 10);
      const rest = m[2].trim();
      if (!Number.isFinite(num) || num <= 0 || num > 9999 || !rest) continue;
      candidates.push({
        idx: i,
        rawNum,
        num,
        rest,
        isKhmer: isKhmerNumStr(rawNum)
      });
    }

    if (candidates.length < 3) return null;

    // Determine dominant digit script among candidates with num >= 2 (avoids bias from repeated "1 ..." quantity cells)
    const gt1 = candidates.filter(c => c.num >= 2 && c.num <= 200);
    const khCount = gt1.filter(c => c.isKhmer).length;
    const latCount = gt1.length - khCount;
    const preferKhmerScript = khCount > 0 && khCount >= latCount;

    // Find best start candidate (prefer num === 1 with matching script & real text, followed by num === 2)
    let startCand = null;
    const ones = candidates.filter(c => c.num === 1);
    for (const c of ones) {
      const hasTwoAfter = candidates.some(x => x.idx > c.idx && x.num === 2 && (!preferKhmerScript || x.isKhmer === preferKhmerScript));
      if (!hasTwoAfter) continue;
      if (!startCand) {
        startCand = c;
      } else {
        const curMatch = c.isKhmer === preferKhmerScript && c.rest.length >= 3;
        const bestMatch = startCand.isKhmer === preferKhmerScript && startCand.rest.length >= 3;
        if (curMatch && !bestMatch) startCand = c;
      }
    }

    // Fallback: sequential list not starting at 1 (e.g. page 2 starting at 31)
    if (!startCand) {
      for (const c of candidates) {
        const hasNext1 = candidates.some(x => x.idx > c.idx && x.num === c.num + 1);
        const hasNext2 = candidates.some(x => x.idx > c.idx && x.num === c.num + 2);
        if (hasNext1 && hasNext2) {
          startCand = c;
          break;
        }
      }
    }
    if (!startCand) return null;

    const seqKhmer = startCand.isKhmer;

    // Build monotonically increasing sequence of record anchors
    const anchors = [startCand];
    let lastSeq = startCand.num;
    let stopLineIdx = cleaned.length;

    for (let i = startCand.idx + 1; i < cleaned.length; i++) {
      if (anchors.length >= 2 && summaryStopRe.test(cleaned[i])) {
        stopLineIdx = i;
        break;
      }

      const cand = candidates.find(c => c.idx === i);
      if (!cand) continue;

      const delta = cand.num - lastSeq;
      if (delta === 1) {
        // Guard against a quantity cell like "2 ត្រៃ" right before real Khmer row "២ ឧបាសិកា..."
        if (cand.isKhmer !== seqKhmer) {
          const betterSoon = candidates.some(x =>
            x.idx > i && x.idx <= i + 6 && x.num === lastSeq + 1 && x.isKhmer === seqKhmer
          );
          if (betterSoon) continue;
        }
        anchors.push(cand);
        lastSeq = cand.num;
      } else if (delta > 1 && delta <= 3 && cand.rest.length >= 3) {
        // Allow small OCR skip only if exact next number doesn't appear right after
        const exactSoon = candidates.some(x =>
          x.idx > i && x.idx <= i + 6 && x.num === lastSeq + 1
        );
        if (exactSoon) continue;
        if (cand.isKhmer !== seqKhmer && preferKhmerScript) continue;
        anchors.push(cand);
        lastSeq = cand.num;
      }
    }

    if (anchors.length < 3) return null;

    // Infer header labels from lines appearing before record #1
    const preLines = cleaned.slice(0, startCand.idx);
    let col1Header = seqKhmer ? 'ល.រ' : 'No';
    let col2Header = seqKhmer ? 'គោត្តនាម-នាម' : 'Name';

    for (const pl of preLines) {
      if (/^(?:ល\.?\s*រ|លេខរៀង|no\.?|#)$/i.test(pl)) {
        col1Header = pl;
      } else if (/^(?:គោត្តនាម[\s\-]*នាម|គោត្តនាម|ឈ្មោះ|full\s*name|name)$/i.test(pl)) {
        col2Header = pl;
      }
    }

    // Group trailing lines between anchor[k] and anchor[k+1] into wrapped name continuation vs extra items
    const statusOnlyRe = /^(?:yes|no|paid|unpaid|ok|x|✓|✔|បាទ|ចាស|រួច)$/i;
    const records = [];
    let hasAnyExtras = false;

    for (let k = 0; k < anchors.length; k++) {
      const cur = anchors[k];
      const nextIdx = (k + 1 < anchors.length) ? anchors[k + 1].idx : stopLineIdx;

      let fullName = cur.rest;
      const extras = [];
      let seenExtra = false;

      for (let j = cur.idx + 1; j < nextIdx; j++) {
        const sub = cleaned[j];
        if (!sub || summaryStopRe.test(sub)) break;

        const hasDigits = /[0-9០-៩]/.test(sub);
        const isPureTextContinuation = !seenExtra && !hasDigits && !statusOnlyRe.test(sub) && sub.length >= 2;
        if (isPureTextContinuation) {
          fullName = `${fullName} ${sub}`.replace(/\s+/g, ' ').trim();
        } else {
          seenExtra = true;
          extras.push(sub);
        }
      }

      const extraText = extras.join(' • ');
      if (extraText) hasAnyExtras = true;
      records.push({ num: cur.rawNum, name: fullName, extra: extraText });
    }

    const headerRow = hasAnyExtras
      ? [col1Header, col2Header, seqKhmer ? 'ព័ត៌មានបន្ថែម' : 'Details']
      : [col1Header, col2Header];

    const dataRows = records.map(r => (hasAnyExtras ? [r.num, r.name, r.extra] : [r.num, r.name]));
    return [headerRow, ...dataRows];
  }

  function normalizeDriveOcrPagesToMatrix(pageResults) {
    const allTableRows = [];
    const allTextLines = [];

    pageResults.forEach((p, pageIdx) => {
      if (Array.isArray(p.tableRows) && p.tableRows.length) {
        p.tableRows.forEach(r => {
          if (Array.isArray(r) && r.some(c => String(c || '').trim())) {
            allTableRows.push({ pageIdx, row: r.map(c => String(c || '').normalize('NFC').trim()) });
          }
        });
      }
      const lines = Array.isArray(p.textLines) && p.textLines.length
        ? p.textLines
        : String(p.fullText || '').split(/\r?\n/).map(s => s.trim()).filter(Boolean);
      lines.forEach(l => {
        const clean = String(l || '').normalize('NFC').replace(/\s+/g, ' ').trim();
        if (clean && !isStandalonePageNumberLine(clean)) {
          allTextLines.push({ pageIdx, line: clean });
        }
      });
    });

    // Prefer native Google Doc Tables if Google OCR recognized a multi-column table
    const multiColTableRows = allTableRows.filter(item => item.row.length >= 2);
    if (multiColTableRows.length >= 2) {
      const maxCols = Math.max(...allTableRows.map(item => item.row.length));
      const padded = allTableRows.map(item => {
        const arr = [...item.row];
        while (arr.length < maxCols) arr.push('');
        return { pageIdx: item.pageIdx, arr };
      });
      // Deduplicate repeated header on pages 2+
      const firstHeaderSig = padded[0] ? padded[0].arr.join('|') : '';
      const deduped = padded.filter((item, idx) => {
        if (idx > 0 && item.pageIdx > 0 && firstHeaderSig && item.arr.join('|') === firstHeaderSig) return false;
        return true;
      });
      return deduped.map(item => item.arr);
    }

    if (!allTextLines.length) return [];

    // Tab-separated lines
    const rawLines = allTextLines.map(x => x.line);
    const tabHits = rawLines.filter(l => l.includes('\t')).length;
    if (tabHits >= Math.max(2, Math.ceil(rawLines.length * 0.4))) {
      const splitRows = rawLines.map(l => l.split('\t').map(c => c.trim()));
      const maxCols = Math.max(...splitRows.map(r => r.length));
      return splitRows.map(r => { while (r.length < maxCols) r.push(''); return r; });
    }

    // Smart Sequential Numbered-Table Reconstructor (handles vertical OCR cells, wrapped names, pipe borders & totals)
    const reconstructed = reconstructSequentialOcrTable(rawLines);
    if (reconstructed && reconstructed.length >= 4) {
      return reconstructed;
    }

    // Fallback: simple numbered Cambodian / Latin rows (e.g. short 2-item list)
    const numberedRe = /^([0-9០-៩]{1,4})(?:\s*[.\)\-:៖]\s*|\s+)(.+)$/;
    const cleanedFallback = rawLines.map(cleanOcrBorderArtifacts).filter(Boolean);
    const numberedHits = cleanedFallback.filter(l => numberedRe.test(l)).length;
    if (cleanedFallback.length >= 2 && numberedHits >= Math.ceil(cleanedFallback.length * 0.35)) {
      return cleanedFallback.map(l => {
        const m = l.match(numberedRe);
        if (m) return [m[1].trim(), m[2].trim()];
        return ['', l];
      });
    }

    return cleanedFallback.map(l => [l]);
  }

  function showDriveOcrProgress(text, percent) {
    if (dom.driveOcrProgressModal) dom.driveOcrProgressModal.classList.remove('hidden');
    if (dom.driveOcrProgressText && text) dom.driveOcrProgressText.textContent = text;
    if (dom.driveOcrProgressBar && typeof percent === 'number') {
      dom.driveOcrProgressBar.style.width = `${Math.max(4, Math.min(100, Math.round(percent)))}%`;
    }
    if (window.lucide) lucide.createIcons();
  }

  function hideDriveOcrProgress() {
    if (dom.driveOcrProgressModal) dom.driveOcrProgressModal.classList.add('hidden');
  }

  async function runGoogleDriveOcrOnPdf(file, pdf, thumbDataUrl = '') {
    const cfg = getDriveOcrConfig();
    if (!cfg.url) {
      openDriveOcrModal();
      return { ok: false, reason: 'not_configured' };
    }

    driveOcrCancelRequested = false;
    const totalPages = pdf.numPages;
    const pagesToScan = Math.min(totalPages, DRIVE_OCR_MAX_PAGES);
    const pageResults = [];

    showDriveOcrProgress(`កំពុងរៀបចំស្កេន PDF (${pagesToScan} ទំព័រ) តាម Google Drive Khmer OCR…`, 8);

    try {
      for (let pageNum = 1; pageNum <= pagesToScan; pageNum++) {
        if (driveOcrCancelRequested) {
          hideDriveOcrProgress();
          showToast('បានបោះបង់ការស្កេន Google Drive Auto-OCR', 'info', 2500);
          return { ok: false, reason: 'cancelled' };
        }

        const renderPct = ((pageNum - 0.65) / pagesToScan) * 100;
        showDriveOcrProgress(
          `កំពុងបំប្លែងទំព័រទី ${pageNum} / ${pagesToScan} ជារូបភាពច្បាស់ High-DPI…`,
          renderPct
        );
        const rendered = await renderPdfPageToDataUrl(pdf, pageNum, 2000, 2.5, 'image/jpeg', 0.92);

        if (driveOcrCancelRequested) {
          hideDriveOcrProgress();
          showToast('បានបោះបង់ការស្កេន Google Drive Auto-OCR', 'info', 2500);
          return { ok: false, reason: 'cancelled' };
        }

        const ocrPct = ((pageNum - 0.25) / pagesToScan) * 100;
        showDriveOcrProgress(
          `⚡ កំពុងស្កេនអក្សរខ្មែរទំព័រទី ${pageNum} / ${pagesToScan} តាម Google Drive OCR…`,
          ocrPct
        );

        // Use text/plain to avoid CORS preflight OPTIONS on Google Apps Script Web Apps
        const res = await fetch(cfg.url, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({
            base64: rendered.dataUrl,
            mimeType: 'image/jpeg',
            fileName: `${file.name}_page_${pageNum}.jpg`,
            ocrLanguage: 'km'
          }),
          redirect: 'follow'
        });

        const rawResp = await res.text();
        let data = null;
        try { data = JSON.parse(rawResp); } catch (_) {}

        if (!data || !data.ok) {
          const errMsg = (data && data.error)
            ? data.error
            : `Google Apps Script ឆ្លើយតបមិនត្រឹមត្រូវ (HTTP ${res.status})`;
          throw new Error(errMsg);
        }

        pageResults.push(data);
        showDriveOcrProgress(
          `✅ ស្កេនទំព័រទី ${pageNum} / ${pagesToScan} រួចរាល់!`,
          (pageNum / pagesToScan) * 100
        );
      }

      hideDriveOcrProgress();
      const rows = normalizeDriveOcrPagesToMatrix(pageResults);
      if (!rows.length) {
        showToast('Google Drive OCR មិនអាចទាញអក្សរចេញពី PDF នេះបានទេ — សូមសាកប្រើ Gemini Web Helper', 'warning', 4500);
        return { ok: false, reason: 'empty' };
      }

      if (totalPages > DRIVE_OCR_MAX_PAGES) {
        showToast(`បានស្កេន ${DRIVE_OCR_MAX_PAGES} ទំព័រដំបូង (ក្នុងចំណោម ${totalPages} ទំព័រ)`, 'info', 4000);
      }

      rawExcelRows = rows;
      const autoRow = detectHeaderRow(rawExcelRows);
      showHeaderPickerModal(rawExcelRows, autoRow, {
        sourceType: 'pdf_drive_ocr',
        fileName: file.name,
        pageCount: totalPages,
        ocrPagesProcessed: pagesToScan,
        hasEncodingIssues: false,
        thumbDataUrl
      });
      showToast(`⚡ Google Drive Khmer OCR ស្កេនបាន ${rows.length} ជួរ ដោយស្វ័យប្រវត្តិ!`, 'success', 4000);
      return { ok: true, rows };
    } catch (err) {
      hideDriveOcrProgress();
      console.error('[Google Drive OCR]', err);
      showToast('Google Drive OCR មានបញ្ហា៖ ' + (err.message || err), 'error', 5500);
      return { ok: false, reason: 'error', error: err };
    }
  }

  async function runDriveOcrFromFile(file) {
    if (!file) return;
    let pdf = null;
    try {
      pdf = await loadPdfDocumentFromFile(file);
      if (!pdf) return;
      let thumbDataUrl = '';
      try {
        const thumb = await renderPdfPageToDataUrl(pdf, 1, 280, 1.0);
        thumbDataUrl = thumb.dataUrl;
      } catch (_) {}
      await runGoogleDriveOcrOnPdf(file, pdf, thumbDataUrl);
      try { pdf.destroy(); } catch (_) {}
    } catch (err) {
      if (pdf) { try { pdf.destroy(); } catch (_) {} }
      showToast('មិនអាចបើកឯកសារ PDF បានទេ៖ ' + (err.message || err), 'error', 4500);
    }
  }

  async function handlePdfDataUpload(file) {
    lastUploadedPdfFile = file;
    showToast(`កំពុងពិនិត្យឯកសារ PDF "${file.name}"…`, 'info', 2500);
    let pdf = null;
    try {
      pdf = await loadPdfDocumentFromFile(file);
      if (!pdf) return;

      const extracted = await extractPdfTableData(pdf);
      let thumbDataUrl = '';
      try {
        const thumb = await renderPdfPageToDataUrl(pdf, 1, 280, 1.0);
        thumbDataUrl = thumb.dataUrl;
      } catch (_) {}

      const ocrCfg = getDriveOcrConfig();
      const needsOcr = extracted.isScanned || extracted.hasEncodingIssues;

      // Full Automation: if Google Drive Auto-OCR is connected & enabled, auto-scan broken/scanned Khmer PDFs!
      if (needsOcr && ocrCfg.url && ocrCfg.autoEnabled) {
        const ocrRes = await runGoogleDriveOcrOnPdf(file, pdf, thumbDataUrl);
        try { pdf.destroy(); } catch (_) {}
        pdf = null;
        if (ocrRes && ocrRes.ok) return;
        if (ocrRes && ocrRes.reason === 'cancelled') return;
        // On OCR failure, fall back gracefully to Gemini Web Helper / Header Picker below
      } else {
        try { pdf.destroy(); } catch (_) {}
        pdf = null;
      }

      if (extracted.isScanned) {
        openGeminiPdfHelperModal({
          reason: 'scanned',
          fileName: file.name,
          pageCount: extracted.pageCount,
          thumbDataUrl
        });
        return;
      }

      rawExcelRows = extracted.rows;
      const autoRow = detectHeaderRow(rawExcelRows);
      showHeaderPickerModal(rawExcelRows, autoRow, {
        sourceType: 'pdf',
        fileName: file.name,
        pageCount: extracted.pageCount,
        hasEncodingIssues: extracted.hasEncodingIssues,
        thumbDataUrl
      });
    } catch (err) {
      console.error('[PDF Data Import]', err);
      if (pdf) { try { pdf.destroy(); } catch (_) {} }
      showToast('មានបញ្ហាក្នុងការអានឯកសារ PDF៖ ' + (err.message || err), 'error', 4500);
    }
  }

  function handleExcelUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    if (isPdfFile(file)) {
      e.target.value = '';
      handlePdfDataUpload(file);
      return;
    }

    const reader = new FileReader();
    reader.onload = ev => {
      try {
        const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];

        rawExcelRows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
        if (!rawExcelRows.length) {
          showToast('ឯកសារ Excel គ្មានទិន្នន័យទេ!', 'warning');
          return;
        }

        const autoRow = detectHeaderRow(rawExcelRows);
        showHeaderPickerModal(rawExcelRows, autoRow, { sourceType: 'excel', fileName: file.name });
      } catch (err) {
        showToast('មានបញ្ហាក្នុងការអាន Excel: ' + err.message, 'error', 4500);
        console.error(err);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = '';
  }

  function detectHeaderRow(rows) {
    let bestRow = 0;
    let bestScore = -1;
    for (let i = 0; i < Math.min(rows.length, 10); i++) {
      const row = rows[i];
      const score = row.filter(c => typeof c === 'string' && c.trim().length > 0).length;
      if (score > bestScore) { bestScore = score; bestRow = i; }
    }
    return bestRow;
  }

  function showHeaderPickerModal(rows, autoHeaderRow, meta = null) {
    const existing = document.getElementById('headerPickerModal');
    if (existing) existing.remove();

    const isPdfSource = meta && (meta.sourceType === 'pdf' || meta.sourceType === 'pdf_drive_ocr');
    const isDriveOcrSource = meta && meta.sourceType === 'pdf_drive_ocr';
    const preview = rows.slice(0, Math.min(rows.length, 8));
    const maxCols = Math.max(1, ...preview.map(r => r.length));

    let tableHtml = `<table class="data-table" style="min-width:600px">`;
    tableHtml += `<thead><tr><th style="width:82px">Row</th><th colspan="${maxCols}">ខ្លឹមសារទិន្នន័យ (Preview)</th></tr></thead><tbody>`;

    preview.forEach((row, i) => {
      const isAuto = i === autoHeaderRow;
      tableHtml += `
        <tr class="${isAuto ? 'picker-auto-row' : ''}" id="picker-row-${i}" style="cursor:pointer;">
          <td style="text-align:center;">
            <label style="cursor:pointer;display:flex;align-items:center;gap:6px;justify-content:center;">
              <input type="radio" name="headerRowPicker" value="${i}" ${isAuto ? 'checked' : ''}>
              <span style="font-size:0.75rem;color:var(--text-muted)">Row ${i + 1}</span>
            </label>
          </td>`;
      for (let c = 0; c < maxCols; c++) {
        const val = row[c] !== undefined ? String(row[c]) : '';
        tableHtml += `<td style="font-size:0.82rem;max-width:140px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="${escapeHtml(val)}">${escapeHtml(val) || '<span style="color:var(--text-subtle)">—</span>'}</td>`;
      }
      tableHtml += '</tr>';
    });
    tableHtml += '</tbody></table>';

    let pdfNoticeHtml = '';
    if (isPdfSource) {
      const ocrCfg = getDriveOcrConfig();
      const driveBtnLabel = ocrCfg.url ? '⚡ ស្កេនដោយ Auto OCR' : '⚡ ដំឡើង Auto OCR';
      if (isDriveOcrSource) {
        pdfNoticeHtml = `
          <div class="hp-pdf-banner hp-pdf-banner-success">
            <div class="hp-pdf-banner-text">⚡ <strong>អានស្វ័យប្រវត្តិជោគជ័យដោយ Google Drive Khmer OCR</strong> — <strong>${escapeHtml(meta.fileName || '')}</strong> (${meta.ocrPagesProcessed || meta.pageCount || 1} ទំព័រ • ${rows.length} ជួរ)។ បើតារាងស្មុគស្មាញច្រើនជួរឈរ អាចប្រើ Gemini Web បន្ថែមបាន។</div>
            <div class="hp-pdf-banner-actions">
              <button type="button" class="btn btn-secondary btn-compact" id="hpOpenGeminiHelper">
                <i data-lucide="sparkles"></i> ជួយរៀបតារាងតាម Gemini Web
              </button>
            </div>
          </div>`;
      } else {
        const warnClass = meta.hasEncodingIssues ? 'hp-pdf-banner hp-pdf-banner-warn' : 'hp-pdf-banner';
        const noticeText = meta.hasEncodingIssues
          ? `⚠️ រកឃើញសញ្ញាថាអក្សរខ្មែរក្នុង PDF <strong>${escapeHtml(meta.fileName || '')}</strong> ដាច់ជើង ឬខូចពី Excel/Word — សូមចុច <strong>Auto OCR (Google Drive)</strong> ឬ <strong>Gemini Web</strong> ដើម្បីអានអក្សរខ្មែរស្អាត ១០០%!`
          : `📄 អានបានពី PDF <strong>${escapeHtml(meta.fileName || '')}</strong> (${meta.pageCount || 1} ទំព័រ • ${rows.length} ជួរ) — បើអក្សរខ្មែរមិនស្អាត អាចប្រើ Auto OCR (Google Drive) ឬ Gemini Web បាន។`;
        pdfNoticeHtml = `
          <div class="${warnClass}">
            <div class="hp-pdf-banner-text">${noticeText}</div>
            <div class="hp-pdf-banner-actions">
              <button type="button" class="btn ${meta.hasEncodingIssues ? 'btn-primary' : 'btn-secondary'} btn-compact" id="hpRunDriveOcr">
                <i data-lucide="zap"></i> ${driveBtnLabel}
              </button>
              <button type="button" class="btn btn-secondary btn-compact" id="hpOpenGeminiHelper">
                <i data-lucide="sparkles"></i> Gemini Web
              </button>
            </div>
          </div>`;
      }
    }

    const modal = document.createElement('div');
    modal.id = 'headerPickerModal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-card modal-large">
        <div class="modal-header">
          <h2>${isDriveOcrSource ? '⚡ កំណត់ទម្រង់ទិន្នន័យពី Google Drive Khmer OCR' : (isPdfSource ? '📄 កំណត់ទម្រង់ទិន្នន័យ PDF (Header &amp; Data)' : '📊 កំណត់ទម្រង់ ឯកសារ Excel (Header &amp; Data)')}</h2>
          <button type="button" class="modal-close" id="hpClose">&times;</button>
        </div>
        <div class="modal-body">
          ${pdfNoticeHtml}
          <div class="hp-options-box">
            <h4 class="hp-options-title">សូមជ្រើសរើសប្រភេទ Header នៃឯកសារ${isPdfSource ? ' PDF' : ' Excel'} របស់អ្នក៖</h4>

            <label class="hp-option-row">
              <input type="radio" name="headerModeOption" value="no_header">
              <span><strong>📌 Row 1 ជាទិន្នន័យស្រាប់ (គ្មាន Header Row)</strong> — បង្កើត Column 1, Column 2... ស្វ័យប្រវត្តិ (រក្សា Row 1 ជាទិន្នន័យ)</span>
            </label>

            <label class="hp-option-row">
              <input type="radio" name="headerModeOption" value="has_header" checked>
              <span><strong>📋 ជ្រើសរើស Row ខាងក្រោមជា Header (ចំណងជើងជួរឈរ)</strong></span>
            </label>

            <label class="hp-group-box">
              <input type="checkbox" id="hpAutoGroupOption">
              <span><strong>🔀 បង្រួមឈ្មោះដូចគ្នាជា Poster តែមួយ (Opt-in)</strong> — ប្រើសម្រាប់បញ្ជីឆ្នោត/សំបុត្រដែលឈ្មោះ ១ មានលេខច្រើនជួរ (ឧ. 64 - 88)</span>
            </label>
          </div>

          <p class="hp-preview-caption">តារាងខាងក្រោមបង្ហាញទិន្នន័យ ៨ ជួរដំបូង (ចុចលើជួរណាមួយដើម្បីកំណត់ជា Header)៖</p>
          <div class="table-responsive">${tableHtml}</div>
        </div>
        <div class="modal-footer">
          <button type="button" class="btn btn-secondary" id="hpCancel">បោះបង់</button>
          <button type="button" class="btn btn-primary" id="hpApply">✔ បញ្ចូលទិន្នន័យ${isPdfSource ? ' PDF' : ' Excel'} (Apply)</button>
        </div>
      </div>`;

    document.body.appendChild(modal);
    if (window.lucide) lucide.createIcons();

    const driveOcrBtn = modal.querySelector('#hpRunDriveOcr');
    if (driveOcrBtn) {
      driveOcrBtn.addEventListener('click', () => {
        modal.remove();
        const cfg = getDriveOcrConfig();
        if (cfg.url && lastUploadedPdfFile) {
          runDriveOcrFromFile(lastUploadedPdfFile);
        } else {
          openDriveOcrModal();
        }
      });
    }

    const geminiBtn = modal.querySelector('#hpOpenGeminiHelper');
    if (geminiBtn) {
      geminiBtn.addEventListener('click', () => {
        modal.remove();
        openGeminiPdfHelperModal({
          reason: meta && meta.hasEncodingIssues ? 'encoding' : 'assist',
          fileName: meta ? meta.fileName : '',
          pageCount: meta ? meta.pageCount : 0,
          thumbDataUrl: meta ? meta.thumbDataUrl : ''
        });
      });
    }

    const modeRadios = modal.querySelectorAll('input[name=headerModeOption]');
    modeRadios.forEach(r => {
      r.addEventListener('change', () => {
        const isHasHeader = modal.querySelector('input[name=headerModeOption]:checked').value === 'has_header';
        const rowsContainer = modal.querySelector('.table-responsive');
        rowsContainer.style.opacity = isHasHeader ? '1' : '0.45';
        rowsContainer.style.pointerEvents = isHasHeader ? 'auto' : 'none';
      });
    });

    preview.forEach((_, i) => {
      const tr = document.getElementById(`picker-row-${i}`);
      if (!tr) return;
      tr.addEventListener('click', () => {
        const hasHeaderRadio = modal.querySelector('input[name=headerModeOption][value=has_header]');
        if (hasHeaderRadio) hasHeaderRadio.checked = true;
        const radio = tr.querySelector('input[type=radio]');
        if (radio) radio.checked = true;
        modal.querySelectorAll('tbody tr').forEach(r => r.classList.remove('picker-auto-row'));
        tr.classList.add('picker-auto-row');
      });
    });

    modal.addEventListener('mousedown', e => {
      if (e.target === modal) modal.remove();
    });
    document.getElementById('hpClose').addEventListener('click',  () => modal.remove());
    document.getElementById('hpCancel').addEventListener('click', () => modal.remove());
    document.getElementById('hpApply').addEventListener('click', () => {
      const headerMode = modal.querySelector('input[name=headerModeOption]:checked').value;
      const isAutoGroup = modal.querySelector('#hpAutoGroupOption') ? modal.querySelector('#hpAutoGroupOption').checked : false;
      if (headerMode === 'no_header') {
        applyExcelData(rawExcelRows, -1, isAutoGroup);
      } else {
        const selected = modal.querySelector('input[name=headerRowPicker]:checked');
        const hRow = selected ? parseInt(selected.value, 10) : autoHeaderRow;
        applyExcelData(rawExcelRows, hRow, isAutoGroup);
      }
      modal.remove();
    });
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Digit Helpers & Grouping Helpers
  // ──────────────────────────────────────────────────────────────────────────
  function toKhmerDigits(val) {
    if (val === null || val === undefined) return '';
    const khmerDigits = ['០', '១', '២', '៣', '៤', '៥', '៦', '៧', '៨', '៩'];
    return String(val).replace(/[0-9]/g, ch => khmerDigits[parseInt(ch, 10)]);
  }

  function toLatinDigits(val) {
    if (val === null || val === undefined) return '';
    const map = { '០':'0', '១':'1', '២':'2', '៣':'3', '៤':'4', '៥':'5', '៦':'6', '៧':'7', '៨':'8', '៩':'9' };
    return String(val).replace(/[០-៩]/g, ch => map[ch] || ch);
  }

  function formatTicketNumbers(ticketArr, preferKhmer = false) {
    if (!ticketArr || !ticketArr.length) return '';

    const cleanNums = new Set();
    const nonNumeric = [];

    ticketArr.forEach(tStr => {
      if (tStr === null || tStr === undefined) return;
      const latinStr = toLatinDigits(String(tStr));
      const parts = latinStr.split(/[,;\/\n]+/).map(s => s.trim()).filter(Boolean);

      parts.forEach(p => {
        const rangeMatch = p.match(/^(\d+)\s*[\-\u2013\u2014]\s*(\d+)$/);
        if (rangeMatch) {
          const startNum = parseInt(rangeMatch[1], 10);
          const endNum   = parseInt(rangeMatch[2], 10);
          const min = Math.min(startNum, endNum);
          const max = Math.max(startNum, endNum);
          if (max - min <= 5000) {
            for (let n = min; n <= max; n++) cleanNums.add(n);
          } else {
            nonNumeric.push(p);
          }
        } else if (/^\d+$/.test(p)) {
          cleanNums.add(parseInt(p, 10));
        } else {
          nonNumeric.push(p);
        }
      });
    });

    const fmt = n => (preferKhmer ? toKhmerDigits(n) : String(n));

    if (cleanNums.size === 0 && nonNumeric.length === 0) return '';
    if (cleanNums.size === 0) return nonNumeric.map(fmt).join(', ');

    const sortedNums = Array.from(cleanNums).sort((a, b) => a - b);
    const ranges = [];
    let start = sortedNums[0];
    let prev  = sortedNums[0];

    for (let i = 1; i < sortedNums.length; i++) {
      const curr = sortedNums[i];
      if (curr === prev + 1) {
        prev = curr;
      } else {
        ranges.push(start === prev ? fmt(start) : `${fmt(start)} - ${fmt(prev)}`);
        start = curr;
        prev  = curr;
      }
    }
    ranges.push(start === prev ? fmt(start) : `${fmt(start)} - ${fmt(prev)}`);

    if (nonNumeric.length > 0) {
      ranges.push(...nonNumeric.map(fmt));
    }
    return ranges.join(', ');
  }

  function normalizeName(name) {
    if (!name) return '';
    let s = String(name);
    if (s.normalize) s = s.normalize('NFC');
    s = s.replace(/[\u200B\u200C\u200D\uFEFF\u00AD\u034F\u2028\u2029\u202A-\u202E\u2060-\u2064\u2066-\u206F]/g, '');
    s = s.replace(/[\s\u00A0\u1680\u2000-\u200A\u3000]+/g, ' ');
    return s.trim();
  }

  function detectNameAndTicketHeaders(headers) {
    const list = (headers && headers.length) ? headers : state.excelHeaders;
    const nameHeader = list.find(h => /ឈ្មោះ|name|owner|ម្ចាស់|គោត្តនាម|បេក្ខភាព/i.test(h)) || list[1] || list[0];
    let ticketHeader = list.find(h => h !== nameHeader && /លេខ|ឆ្នោត|ស្លាក|រៀង|no|number|code|id|ល\.រ/i.test(h));
    if (!ticketHeader) {
      ticketHeader = list.find(h => h !== nameHeader) || (list[0] !== nameHeader ? list[0] : list[1]);
    }
    return { nameHeader, ticketHeader };
  }

  /** Group duplicate names safely without dropping empty-name rows or mangling digits */
  function groupDuplicateRecords(rows, headers) {
    if (!rows || !rows.length) return rows;

    const { nameHeader, ticketHeader } = detectNameAndTicketHeaders(headers);
    const groupedMap = new Map();

    // Detect if source ticket values predominantly use Khmer digits
    const hasKhmerTickets = rows.some(r => /[០-៩]/.test(String(r[ticketHeader] ?? '')));

    rows.forEach((row, idx) => {
      const rawName = normalizeName(row[nameHeader]);
      const key = rawName ? rawName.toLowerCase() : `__unnamed_row_${idx}`;
      const rawTicket = ticketHeader ? String(row[ticketHeader] ?? '').trim() : '';

      if (!groupedMap.has(key)) {
        groupedMap.set(key, {
          name: rawName,
          hasName: !!rawName,
          tickets: rawTicket ? [rawTicket] : [],
          rowCopy: { ...row }
        });
      } else {
        const item = groupedMap.get(key);
        if (rawTicket && !item.tickets.includes(rawTicket)) {
          item.tickets.push(rawTicket);
        }
        headers.forEach(h => {
          if (h !== nameHeader && h !== ticketHeader && row[h] !== '' && row[h] !== undefined && row[h] !== null) {
            const existingVal = String(item.rowCopy[h] ?? '').trim();
            const newVal = String(row[h]).trim();
            if (!existingVal) {
              item.rowCopy[h] = newVal;
            } else if (newVal && !existingVal.split(/,\s*/).includes(newVal)) {
              item.rowCopy[h] = existingVal + ', ' + newVal;
            }
          }
        });
      }
    });

    const result = [];
    groupedMap.forEach(item => {
      const row = { ...item.rowCopy };
      if (item.hasName) row[nameHeader] = item.name;
      if (ticketHeader && item.tickets.length > 0) {
        row[ticketHeader] = formatTicketNumbers(item.tickets, hasKhmerTickets);
      }
      result.push(row);
    });

    return result;
  }

  /** Build state.excelHeaders and state.excelRows preserving original formatting */
  function applyExcelData(rows, headerRowIndex, autoGroup = false) {
    let headers = [];
    let startDataRow = 0;

    if (headerRowIndex === -1) {
      const maxCols = Math.max(...rows.map(r => r.length));
      for (let c = 0; c < maxCols; c++) {
        headers.push(`Column ${c + 1}`);
      }
      startDataRow = 0;
    } else {
      const headerArr = rows[headerRowIndex] || [];
      const seenNames = new Map();
      headers = headerArr.map((h, i) => {
        let base = String(h).trim();
        if (!base || base.startsWith('__EMPTY')) base = 'Column ' + (i + 1);
        const count = seenNames.get(base) || 0;
        seenNames.set(base, count + 1);
        return count > 0 ? `${base}_${count + 1}` : base;
      });
      startDataRow = headerRowIndex + 1;
    }

    let dataRows = [];
    for (let r = startDataRow; r < rows.length; r++) {
      const arr = rows[r];
      if (!arr || arr.every(c => c === null || c === undefined || String(c).trim() === '')) continue;
      const obj = {};
      headers.forEach((h, i) => {
        const val = arr[i] !== undefined && arr[i] !== null ? String(arr[i]).trim() : '';
        obj[h] = val;
      });
      dataRows.push(obj);
    }

    if (autoGroup) {
      dataRows = groupDuplicateRecords(dataRows, headers);
    }

    if (!dataRows.length) {
      showToast('រកមិនឃើញទិន្នន័យ ក្នុងឯកសារ Excel ទេ!', 'warning');
      return;
    }

    mutateState(() => {
      const prevHeaders        = [...(state.excelHeaders || [])];
      state.excelHeaders       = headers;
      state.excelRows          = dataRows;
      state.hasCustomExcel     = true;
      state.currentRecordIndex = 0;
      // Reset selection, filters & search cleanly so old selection NEVER leaks into new Excel!
      state.selectedRowIndices = new Set(dataRows.map((_, i) => i));
      state.ticketFilter       = 'all';
      state.modalTabFilter     = 'all';
      state.modalSearchQuery   = '';
      if (dom.modalSearchInput) dom.modalSearchInput.value = '';

      autoMapPlaceholders(headers, prevHeaders);
    }, { recordHistory: true, dataUI: false, render: false, save: true, wizard: true });

    dom.excelStatusBadge.textContent = `${dataRows.length} Records`;
    dom.excelStatusBadge.classList.add('active');

    syncFilterControlsUI();
    updateMergeFieldsList();
    updatePhotoColumnOptions();
    updateInspectorForm();
    renderLayersList();
    renderExcelTableModal();
    updateRecordDropdown();
    setMode('preview');

    showToast(`Upload Excel ជោគជ័យ! បានបញ្ចូល ${dataRows.length} Records (${headers.length} ជួរឈរ)`, 'success', 4000);
  }

  /** Safe & Self-Healing placeholder mapper: remaps pure {{ old_header }} tags not found in new headers */
  function autoMapPlaceholders(headers, prevHeaders = []) {
    if (!headers || !headers.length) return;
    const { nameHeader, ticketHeader } = detectNameAndTicketHeaders(headers);
    const prevDet = (prevHeaders && prevHeaders.length)
      ? detectNameAndTicketHeaders(prevHeaders)
      : { nameHeader: null, ticketHeader: null };

    state.elements.forEach(el => {
      if (el.type !== 'text') return;
      const trimmed = (el.text || '').trim();
      const pureTag = trimmed.match(/^\{\{\s*([^}]+?)\s*\}\}$/);
      if (!pureTag) return; // NEVER overwrite custom text or mixed templates!

      const oldCol = pureTag[1].trim();
      if (headers.includes(oldCol)) return; // Already valid in new dataset!

      if (/ឈ្មោះ|គោត្តនាម|owner|name|ម្ចាស់|បេក្ខភាព/i.test(oldCol) && nameHeader) {
        el.text = `{{ ${nameHeader} }}`;
      } else if (/លេខ|ឆ្នោត|ស្លាក|រៀង|no|number|code|id|ល\.រ/i.test(oldCol) && ticketHeader) {
        el.text = `{{ ${ticketHeader} }}`;
      } else if (prevDet.nameHeader && oldCol === prevDet.nameHeader && nameHeader) {
        el.text = `{{ ${nameHeader} }}`;
      } else if (prevDet.ticketHeader && oldCol === prevDet.ticketHeader && ticketHeader) {
        el.text = `{{ ${ticketHeader} }}`;
      } else if (/^[0-9០-៩]{1,5}$/.test(oldCol) && ticketHeader) {
        // Self-heal corrupted numeric header tags (e.g. {{ ១ }} -> {{ ល.រ }})
        el.text = `{{ ${ticketHeader} }}`;
      } else if (prevHeaders && prevHeaders.includes(oldCol)) {
        const oldIdx = prevHeaders.indexOf(oldCol);
        if (oldIdx >= 0 && headers[oldIdx]) {
          el.text = `{{ ${headers[oldIdx]} }}`;
        }
      } else if (oldCol.length >= 6 && nameHeader) {
        // Self-heal corrupted long text header tags (e.g. {{ លោក អ៊ុន សែ... }} -> {{ គោត្តនាម-នាម }})
        el.text = `{{ ${nameHeader} }}`;
      }
    });
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Canvas & Zoom
  // ──────────────────────────────────────────────────────────────────────────
  function resizeCanvas(w, h) {
    state.canvas.width  = w;
    state.canvas.height = h;
    dom.canvasWrapper.style.width  = w + 'px';
    dom.canvasWrapper.style.height = h + 'px';
  }

  function changeZoom(delta) {
    state.zoomLevel = parseFloat(Math.max(0.15, Math.min(3.0, state.zoomLevel + delta)).toFixed(2));
    applyZoom();
  }

  function fitZoomToScreen() {
    const vw = Math.max(120, dom.canvasViewport.clientWidth  - 80);
    const vh = Math.max(120, dom.canvasViewport.clientHeight - 80);
    const sx = vw / state.templateWidth;
    const sy = vh / state.templateHeight;
    state.zoomLevel = parseFloat(Math.max(0.15, Math.min(sx, sy, 1.0)).toFixed(2));
    applyZoom();
  }

  function applyZoom() {
    const z  = state.zoomLevel;
    const sw = state.templateWidth  * z;
    const sh = state.templateHeight * z;
    const vw = dom.canvasViewport.clientWidth;
    const vh = dom.canvasViewport.clientHeight;
    const ml = Math.max(24, (vw - sw) / 2);
    const mt = Math.max(24, (vh - sh) / 2);
    dom.canvasWrapper.style.transform  = `scale(${z})`;
    dom.canvasWrapper.style.marginLeft = ml + 'px';
    dom.canvasWrapper.style.marginTop  = mt + 'px';
    dom.zoomLevelDisplay.textContent   = Math.round(z * 100) + '%';
    renderOverlay();
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Element Management
  // ──────────────────────────────────────────────────────────────────────────
  function addTextElement(defaultText) {
    const el = {
      id:             'el_' + Date.now() + '_' + Math.floor(Math.random() * 1000),
      type:           'text',
      text:           defaultText || 'អត្ថបទថ្មី',
      x:              Math.round(state.templateWidth  / 2),
      y:              Math.round(state.templateHeight / 2),
      width:          460,
      height:         70,
      fontFamily:     FONT_BATTAMBANG,
      fontSize:       36,
      fontWeight:     'normal',
      lineHeight:     1.35,
      autoFit:        true,
      useKhmerDigits: false,
      color:          '#5b360f',
      strokeColor:    '#ffffff',
      strokeWidth:    0,
      shadowBlur:     0,
      align:          'center'
    };
    mutateState(() => {
      state.elements.push(el);
      state.selectedElementId = el.id;
    }, { recordHistory: true, inspector: true, layers: true, render: true, save: true });
  }

  function addPhotoFrameElement() {
    const el = {
      id:             'el_' + Date.now() + '_' + Math.floor(Math.random() * 1000),
      type:           'photoFrame',
      x:              Math.round(state.templateWidth  / 2),
      y:              Math.round(state.templateHeight / 2),
      width:          180,
      height:         180,
      shape:          'circle',
      fit:            'cover',
      borderColor:    '#d97706',
      borderWidth:    4,
      hideWhenEmpty:  true,
      photoColumn:    '',
      staticImageSrc: ''
    };
    mutateState(() => {
      state.elements.push(el);
      state.selectedElementId = el.id;
    }, { recordHistory: true, inspector: true, layers: true, render: true, save: true });
  }

  function addQrCodeElement(defaultText) {
    const defaultCol = state.excelHeaders.length ? `{{ ${state.excelHeaders[0]} }}` : 'https://example.com';
    const el = {
      id:            'el_' + Date.now() + '_' + Math.floor(Math.random() * 1000),
      type:          'qrCode',
      text:          defaultText || defaultCol,
      x:             Math.round(state.templateWidth  / 2),
      y:             Math.round(state.templateHeight / 2),
      width:         150,
      height:        150,
      fgColor:       '#1c1917',
      bgColor:       '#ffffff',
      transparentBg: false,
      padding:       8,
      ecLevel:       'M'
    };
    mutateState(() => {
      state.elements.push(el);
      state.selectedElementId = el.id;
    }, { recordHistory: true, inspector: true, layers: true, render: true, save: true });
  }

  function addShapeElement() {
    const el = {
      id:           'el_' + Date.now() + '_' + Math.floor(Math.random() * 1000),
      type:         'shape',
      shapeType:    'rounded',
      x:            Math.round(state.templateWidth  / 2),
      y:            Math.round(state.templateHeight / 2),
      width:        320,
      height:       72,
      fillColor:    '#b45309',
      strokeColor:  '#78281f',
      strokeWidth:  0,
      opacity:      95,
      borderRadius: 18
    };
    mutateState(() => {
      state.elements.push(el);
      state.selectedElementId = el.id;
    }, { recordHistory: true, inspector: true, layers: true, render: true, save: true });
  }

  function selectElement(id) {
    state.selectedElementId = id;
    updateInspectorForm();
    renderLayersList();
    renderCanvas();
  }

  function duplicateSelectedElement() {
    const src = getActiveElement();
    if (!src) return;
    const copy = JSON.parse(JSON.stringify(src));
    copy.id = 'el_' + Date.now() + '_' + Math.floor(Math.random() * 1000);
    copy.x  = Math.min(state.templateWidth - 20, src.x + 24);
    copy.y  = Math.min(state.templateHeight - 20, src.y + 24);

    mutateState(() => {
      state.elements.push(copy);
      state.selectedElementId = copy.id;
    }, { recordHistory: true, inspector: true, layers: true, render: true, save: true });
    showToast('បានចម្លង Element រួចរាល់', 'info', 1600);
  }

  function centerSelectedElementH() {
    const el = getActiveElement();
    if (!el) return;
    mutateState(() => {
      el.x = Math.round(state.templateWidth / 2);
    }, { recordHistory: true, inspector: true, render: true, save: true, wizard: false });
  }

  function deleteSelectedElement() {
    if (!state.selectedElementId) return;
    mutateState(() => {
      state.elements = state.elements.filter(el => el.id !== state.selectedElementId);
      state.selectedElementId = null;
    }, { recordHistory: true, inspector: true, layers: true, render: true, save: true });
  }

  function moveLayer(dir) {
    if (!state.selectedElementId) return;
    const i = state.elements.findIndex(el => el.id === state.selectedElementId);
    if (i < 0) return;
    const j = i + dir;
    if (j >= 0 && j < state.elements.length) {
      mutateState(() => {
        [state.elements[i], state.elements[j]] = [state.elements[j], state.elements[i]];
      }, { recordHistory: true, layers: true, render: true, save: true, wizard: false });
    }
  }

  function getActiveElement() {
    return state.elements.find(el => el.id === state.selectedElementId) || null;
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Inspector (Right Sidebar — Strict Text vs Photo Frame Separation)
  // ──────────────────────────────────────────────────────────────────────────
  function matchFontOption(fontFamily) {
    if (!dom.propFontFamily) return fontFamily || FONT_BATTAMBANG;
    const options = Array.from(dom.propFontFamily.options);
    if (!fontFamily) return FONT_BATTAMBANG;

    // 1. Exact value match
    const exact = options.find(opt => opt.value === fontFamily);
    if (exact) return exact.value;

    // 2. Normalize primary font family token (handles legacy saved fonts cleanly)
    const primary = String(fontFamily).split(',')[0].replace(/['"]/g, '').trim().toLowerCase();
    const aliasMap = {
      'moul pali': 'moulpali',
      'odormeanchey': 'odor mean chey'
    };
    const normalizedPrimary = aliasMap[primary] || primary;

    const byPrimary = options.find(opt => {
      const optPrimary = opt.value.split(',')[0].replace(/['"]/g, '').trim().toLowerCase();
      return optPrimary === normalizedPrimary;
    });
    if (byPrimary) return byPrimary.value;

    return FONT_BATTAMBANG;
  }

  function updateInspectorForm() {
    const el = getActiveElement();
    if (!el) {
      dom.elementProperties.classList.add('hidden');
      dom.noSelectionText.classList.remove('hidden');
      return;
    }
    dom.noSelectionText.classList.add('hidden');
    dom.elementProperties.classList.remove('hidden');

    if (dom.textPropsSection)  dom.textPropsSection.classList.toggle('hidden',  el.type !== 'text');
    if (dom.photoPropsSection) dom.photoPropsSection.classList.toggle('hidden', el.type !== 'photoFrame');
    if (dom.qrPropsSection)    dom.qrPropsSection.classList.toggle('hidden',    el.type !== 'qrCode');
    if (dom.shapePropsSection) dom.shapePropsSection.classList.toggle('hidden', el.type !== 'shape');

    if (el.type === 'text') {
      dom.propText.value              = el.text || '';
      const matchedFont               = matchFontOption(el.fontFamily);
      el.fontFamily                   = matchedFont;
      dom.propFontFamily.value        = matchedFont;
      dom.propFontSize.value          = el.fontSize || 32;
      dom.propAlign.value             = el.align || 'center';
      if (dom.propFontWeight)     dom.propFontWeight.value       = el.fontWeight || 'normal';
      if (dom.propLineHeight)     dom.propLineHeight.value       = el.lineHeight || 1.35;
      if (dom.propAutoFit)        dom.propAutoFit.checked        = el.autoFit !== false;
      if (dom.propUseKhmerDigits) dom.propUseKhmerDigits.checked = !!el.useKhmerDigits;
      dom.propColor.value             = el.color || '#5b360f';
      dom.propColorText.value         = el.color || '#5b360f';
      dom.propStrokeColor.value       = el.strokeColor || '#ffffff';
      dom.propStrokeColorText.value   = el.strokeColor || '#ffffff';
      dom.propStrokeWidth.value       = el.strokeWidth || 0;
      dom.propShadowBlur.value        = el.shadowBlur || 0;
    } else if (el.type === 'photoFrame') {
      updatePhotoColumnOptions();
      updatePhotoLibraryUI();
      if (dom.propPhotoColumn)          dom.propPhotoColumn.value          = el.photoColumn || '';
      if (dom.propPhotoShape)           dom.propPhotoShape.value           = el.shape || 'circle';
      if (dom.propPhotoFit)             dom.propPhotoFit.value             = el.fit || 'cover';
      if (dom.propPhotoBorderColor)     dom.propPhotoBorderColor.value     = el.borderColor || '#d97706';
      if (dom.propPhotoBorderColorText) dom.propPhotoBorderColorText.value = el.borderColor || '#d97706';
      if (dom.propPhotoBorderWidth)     dom.propPhotoBorderWidth.value     = el.borderWidth !== undefined ? el.borderWidth : 4;
      if (dom.propPhotoHideEmpty)       dom.propPhotoHideEmpty.checked     = el.hideWhenEmpty !== false;
    } else if (el.type === 'qrCode') {
      if (dom.propQrText)          dom.propQrText.value            = el.text || '';
      if (dom.propQrFgColor)       dom.propQrFgColor.value         = el.fgColor || '#1c1917';
      if (dom.propQrFgColorText)   dom.propQrFgColorText.value     = el.fgColor || '#1c1917';
      if (dom.propQrBgColor)       dom.propQrBgColor.value         = el.bgColor || '#ffffff';
      if (dom.propQrBgColorText)   dom.propQrBgColorText.value     = el.bgColor || '#ffffff';
      if (dom.propQrPadding)       dom.propQrPadding.value         = el.padding !== undefined ? el.padding : 8;
      if (dom.propQrEcLevel)       dom.propQrEcLevel.value         = el.ecLevel || 'M';
      if (dom.propQrTransparentBg) dom.propQrTransparentBg.checked = !!el.transparentBg;
    } else if (el.type === 'shape') {
      if (dom.propShapeType)            dom.propShapeType.value            = el.shapeType || 'rounded';
      if (dom.propShapeRadius)          dom.propShapeRadius.value          = el.borderRadius !== undefined ? el.borderRadius : 18;
      if (dom.propShapeFillColor)       dom.propShapeFillColor.value       = el.fillColor || '#b45309';
      if (dom.propShapeFillColorText)   dom.propShapeFillColorText.value   = el.fillColor || '#b45309';
      if (dom.propShapeStrokeColor)     dom.propShapeStrokeColor.value     = el.strokeColor || '#78281f';
      if (dom.propShapeStrokeColorText) dom.propShapeStrokeColorText.value = el.strokeColor || '#78281f';
      if (dom.propShapeOpacity)         dom.propShapeOpacity.value         = el.opacity !== undefined ? el.opacity : 100;
      if (dom.propShapeStrokeWidth)     dom.propShapeStrokeWidth.value     = el.strokeWidth || 0;
    }

    dom.propX.value = Math.round(el.x);
    dom.propY.value = Math.round(el.y);
    if (dom.propW) dom.propW.value = Math.round(el.width || 200);
    if (dom.propH) dom.propH.value = Math.round(el.height || 60);
  }

  function onFormChange() {
    const el = getActiveElement();
    if (!el) return;

    if (el.type === 'text') {
      el.text           = dom.propText.value;
      if (dom.propFontFamily.value) el.fontFamily = dom.propFontFamily.value;
      el.fontSize       = Math.max(8, Math.min(250, parseInt(dom.propFontSize.value, 10) || 32));
      el.align          = dom.propAlign.value;
      if (dom.propFontWeight)     el.fontWeight     = dom.propFontWeight.value || 'normal';
      if (dom.propLineHeight)     el.lineHeight     = Math.max(0.8, Math.min(3, parseFloat(dom.propLineHeight.value) || 1.35));
      if (dom.propAutoFit)        el.autoFit        = dom.propAutoFit.checked;
      if (dom.propUseKhmerDigits) el.useKhmerDigits = dom.propUseKhmerDigits.checked;
      el.color          = dom.propColor.value;
      el.strokeColor    = dom.propStrokeColor.value;
      el.strokeWidth    = Math.max(0, parseInt(dom.propStrokeWidth.value, 10) || 0);
      el.shadowBlur     = Math.max(0, parseInt(dom.propShadowBlur.value,  10) || 0);
    } else if (el.type === 'photoFrame') {
      if (dom.propPhotoColumn)      el.photoColumn   = dom.propPhotoColumn.value;
      if (dom.propPhotoShape)       el.shape         = dom.propPhotoShape.value;
      if (dom.propPhotoFit)         el.fit           = dom.propPhotoFit.value;
      if (dom.propPhotoBorderColor) el.borderColor   = dom.propPhotoBorderColor.value;
      if (dom.propPhotoBorderWidth) el.borderWidth   = Math.max(0, parseInt(dom.propPhotoBorderWidth.value, 10) || 0);
      if (dom.propPhotoHideEmpty)   el.hideWhenEmpty = dom.propPhotoHideEmpty.checked;
    } else if (el.type === 'qrCode') {
      if (dom.propQrText)          el.text          = dom.propQrText.value;
      if (dom.propQrFgColor)       el.fgColor       = dom.propQrFgColor.value;
      if (dom.propQrBgColor)       el.bgColor       = dom.propQrBgColor.value;
      if (dom.propQrPadding)       el.padding       = Math.max(0, Math.min(40, parseInt(dom.propQrPadding.value, 10) || 0));
      if (dom.propQrEcLevel)       el.ecLevel       = dom.propQrEcLevel.value || 'M';
      if (dom.propQrTransparentBg) el.transparentBg = dom.propQrTransparentBg.checked;
    } else if (el.type === 'shape') {
      if (dom.propShapeType)        el.shapeType    = dom.propShapeType.value || 'rounded';
      if (dom.propShapeRadius)      el.borderRadius = Math.max(0, parseInt(dom.propShapeRadius.value, 10) || 0);
      if (dom.propShapeFillColor)   el.fillColor    = dom.propShapeFillColor.value;
      if (dom.propShapeStrokeColor) el.strokeColor  = dom.propShapeStrokeColor.value;
      if (dom.propShapeOpacity)     el.opacity      = Math.max(0, Math.min(100, parseInt(dom.propShapeOpacity.value, 10)));
      if (dom.propShapeStrokeWidth) el.strokeWidth  = Math.max(0, parseInt(dom.propShapeStrokeWidth.value, 10) || 0);
    }

    const nx = parseInt(dom.propX.value, 10);
    const ny = parseInt(dom.propY.value, 10);
    const nw = dom.propW ? parseInt(dom.propW.value, 10) : NaN;
    const nh = dom.propH ? parseInt(dom.propH.value, 10) : NaN;
    if (!isNaN(nx)) el.x = nx;
    if (!isNaN(ny)) el.y = ny;
    if (!isNaN(nw) && nw >= 20) el.width  = nw;
    if (!isNaN(nh) && nh >= 4)  el.height = nh;
    const isSquareLocked = (el.type === 'photoFrame' && el.shape === 'circle') || el.type === 'qrCode';
    if (isSquareLocked && !isNaN(nw) && nw >= 20 && el.width !== el.height) {
      if (document.activeElement === dom.propW) { el.height = el.width; if (dom.propH) dom.propH.value = el.height; }
      else if (document.activeElement === dom.propH) { el.width = el.height; if (dom.propW) dom.propW.value = el.width; }
    }

    renderLayersList();
    renderCanvas();
    scheduleSaveState();
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Layer List
  // ──────────────────────────────────────────────────────────────────────────
  function renderLayersList() {
    dom.layersList.innerHTML = '';
    if (!state.elements.length) {
      dom.layersList.innerHTML = '<p class="empty-hint">មិនទាន់មាន Element នៅលើ Poster ទេ។</p>';
      return;
    }
    // Render top-most layer first (intuitive Photoshop/Canva order)
    for (let idx = state.elements.length - 1; idx >= 0; idx--) {
      const el = state.elements[idx];
      const item = document.createElement('div');
      item.className = `layer-item ${el.id === state.selectedElementId ? 'active' : ''}`;
      let title = 'Layer';
      let icon  = 'layers';
      if (el.type === 'text') {
        title = (el.text || 'Text Layer').replace(/\s+/g, ' ');
        icon  = 'type';
      } else if (el.type === 'photoFrame') {
        title = el.photoColumn ? `Photo: {{ ${el.photoColumn} }}` : (el.staticImageSrc ? 'Photo (Uploaded)' : 'Photo Frame');
        icon  = 'image';
      } else if (el.type === 'qrCode') {
        title = `QR: ${(el.text || 'Code').replace(/\s+/g, ' ')}`;
        icon  = 'qr-code';
      } else if (el.type === 'shape') {
        title = `Shape (${el.shapeType || 'rounded'})`;
        icon  = 'shapes';
      }

      item.innerHTML = `
        <div class="layer-info">
          <i data-lucide="${icon}" style="width:14px;height:14px;"></i>
          <span>${escapeHtml(title.substring(0, 32))}</span>
        </div>`;

      item.addEventListener('click', () => selectElement(el.id));
      dom.layersList.appendChild(item);
    }
    if (window.lucide) lucide.createIcons();
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Merge Fields
  // ──────────────────────────────────────────────────────────────────────────
  function updateMergeFieldsList() {
    dom.mergeFieldsContainer.innerHTML = '';
    if (!state.excelHeaders.length) {
      dom.mergeFieldsContainer.innerHTML = '<p class="empty-hint">Upload Excel ដើម្បីរៀបចំ Merge Fields</p>';
      return;
    }
    state.excelHeaders.forEach(header => {
      const tag = document.createElement('div');
      tag.className = 'tag-field';
      tag.innerHTML = `<i data-lucide="plus" style="width:12px;height:12px;"></i> {{ ${escapeHtml(header)} }}`;
      tag.addEventListener('click', () => insertMergeField(header));
      dom.mergeFieldsContainer.appendChild(tag);
    });
    if (window.lucide) lucide.createIcons();
  }

  function insertMergeField(header) {
    const tag = `{{ ${header} }}`;
    const el  = getActiveElement();
    if (el && (el.type === 'text' || el.type === 'qrCode')) {
      mutateState(() => {
        el.text = el.text ? (el.type === 'qrCode' ? el.text + tag : el.text + ' ' + tag) : tag;
      }, { recordHistory: true, inspector: true, layers: true, render: true, save: true, wizard: false });
    } else {
      addTextElement(tag);
    }
  }

  function evaluateMerge(pattern, row, useKhmerDigits = false) {
    if (!pattern) return '';
    let result = pattern;
    if (row) {
      result = pattern.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (_, col) => {
        const v = row[col.trim()];
        return v !== undefined ? String(v) : `{{ ${col.trim()} }}`;
      });
    }
    return useKhmerDigits ? toKhmerDigits(result) : result;
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Record Navigation & Filtering
  // ──────────────────────────────────────────────────────────────────────────
  function buildPersonTicketCountsMap() {
    const countsMap = new Map();
    if (!state.excelRows || !state.excelRows.length) return countsMap;

    const { nameHeader, ticketHeader } = detectNameAndTicketHeaders(state.excelHeaders);

    state.excelRows.forEach(row => {
      const rawName = normalizeName(row[nameHeader]);
      if (!rawName) return;
      const key = rawName.toLowerCase();
      const val = ticketHeader ? String(row[ticketHeader] ?? '').trim() : '';
      const rowTickets = parseTicketCountFromValue(val);
      countsMap.set(key, (countsMap.get(key) || 0) + rowTickets);
    });

    return countsMap;
  }

  function parseTicketCountFromValue(val) {
    if (!val) return 1;
    const latin = toLatinDigits(val)
      .replace(/[\u200B-\u200D\uFEFF\u00AD]/g, '')
      .replace(/[\s\u00A0\u1680\u2000-\u200A\u3000]+/g, ' ')
      .trim();

    // Structured alphanumeric IDs like CERT-2026-001 or EMP-001 represent a single record, not a ticket range
    if (/^[a-zA-Z]+[\-_][a-zA-Z0-9\-_]+$/.test(latin)) return 1;

    const numbers = latin.match(/\d+/g);
    if (!numbers || numbers.length === 0) return 1;

    const hasRangeSymbol = /[\-\u2010-\u2015\u2212]|ដល់|\bto\b/i.test(latin);
    if (hasRangeSymbol && numbers.length >= 2) {
      const n1 = parseInt(numbers[0], 10);
      const n2 = parseInt(numbers[numbers.length - 1], 10);
      if (!isNaN(n1) && !isNaN(n2) && n2 > n1) {
        return (n2 - n1) + 1;
      }
    }
    if (numbers.length > 1) return numbers.length;
    return 1;
  }

  function getRecordTicketCount(row, headers) {
    if (!row) return 1;
    const { ticketHeader } = detectNameAndTicketHeaders(headers);
    const val = ticketHeader ? String(row[ticketHeader] ?? '').trim() : '';
    return parseTicketCountFromValue(val);
  }

  function getFilteredRecords(filterType) {
    const fType = filterType || state.ticketFilter || 'all';
    const countsMap = buildPersonTicketCountsMap();
    const { nameHeader } = detectNameAndTicketHeaders(state.excelHeaders);

    const list = [];
    state.excelRows.forEach((row, originalIndex) => {
      const rawName = normalizeName(row[nameHeader]);
      const key = rawName ? rawName.toLowerCase() : `row_${originalIndex}`;

      const personTotalTickets = countsMap.get(key) || getRecordTicketCount(row, state.excelHeaders);
      const isSingle   = personTotalTickets === 1;
      const isMultiple = personTotalTickets > 1;

      if (fType === 'selected' && state.selectedRowIndices && !state.selectedRowIndices.has(originalIndex)) return;
      if (fType === 'single'   && !isSingle) return;
      if (fType === 'multiple' && !isMultiple) return;

      list.push({
        row,
        originalIndex,
        personTotalTickets,
        ticketCount: getRecordTicketCount(row, state.excelHeaders),
        isSingle,
        isMultiple
      });
    });
    return list;
  }

  function setTicketFilter(filterType) {
    state.ticketFilter   = filterType;
    state.modalTabFilter = filterType;

    const filterLabels = {
      all: 'ទាំងអស់ (All)',
      selected: 'បានជ្រើសរើស (Selected)',
      single: 'សំបុត្រទោល (1)',
      multiple: 'សំបុត្រច្រើន (2+)'
    };
    const label = filterLabels[filterType] || filterType;

    const filtered = getFilteredRecords(state.ticketFilter);
    if (filtered.length > 0) {
      const hasCurrent = filtered.some(f => f.originalIndex === state.currentRecordIndex);
      if (!hasCurrent) state.currentRecordIndex = filtered[0].originalIndex;
    }

    syncFilterControlsUI();
    renderExcelTableModal();
    updateRecordDropdown();
    scheduleSaveState();

    if (state.mode === 'grid') {
      renderGridPreview();
      if (filtered.length > 0) {
        showToast(`កំពុងបង្ហាញក្នុង Grid៖ ${label} (${filtered.length} Posters)`, 'info', 2000);
      } else {
        showToast(`គ្មានទិន្នន័យក្នុងក្រុម "${label}" ទេ (0 Records)`, 'warning', 2500);
      }
      return;
    }

    if (filtered.length > 0) {
      setMode('preview');
      showToast(`កំពុងបង្ហាញ៖ ${label} (${filtered.length} Records)`, 'info', 2000);
    } else {
      renderCanvas();
      showToast(`គ្មានទិន្នន័យក្នុងក្រុម "${label}" ទេ (0 Records)`, 'warning', 2500);
    }
  }

  function updateRecordDropdown() {
    dom.recordDropdown.innerHTML = '<option value="template">— Mode: Edit Template —</option>';
    let filteredList = getFilteredRecords(state.ticketFilter);

    if (state.selectedRowIndices) {
      filteredList = filteredList.filter(item => state.selectedRowIndices.has(item.originalIndex));
    }

    const { nameHeader, ticketHeader } = detectNameAndTicketHeaders(state.excelHeaders);

    filteredList.forEach((item, i) => {
      const opt = document.createElement('option');
      opt.value = item.originalIndex;

      const nameVal   = String(item.row[nameHeader] || Object.values(item.row)[0] || `Record #${item.originalIndex + 1}`);
      const ticketVal = ticketHeader ? String(item.row[ticketHeader] || '') : '';
      const typeLabel = item.personTotalTickets > 1 ? `[${item.personTotalTickets}]` : '';
      opt.textContent = `${i + 1}. ${nameVal}${ticketVal ? ` (${ticketVal})` : ''} ${typeLabel}`.trim();

      if (state.mode === 'preview' && item.originalIndex === state.currentRecordIndex) {
        opt.selected = true;
      }
      dom.recordDropdown.appendChild(opt);
    });

    if (filteredList.length > 0 && !filteredList.some(item => item.originalIndex === state.currentRecordIndex)) {
      state.currentRecordIndex = filteredList[0].originalIndex;
      if (state.mode === 'preview') renderCanvas();
    }

    if (state.mode === 'template') {
      dom.recordDropdown.value = 'template';
    } else if (filteredList.some(item => item.originalIndex === state.currentRecordIndex)) {
      dom.recordDropdown.value = String(state.currentRecordIndex);
    }

    if (dom.filteredCountBadge) {
      dom.filteredCountBadge.textContent = `${filteredList.length}/${state.excelRows.length}`;
    }
  }

  function setMode(mode) {
    const prevMode = state.mode;
    const normalizedMode = (mode === 'grid' || mode === 'preview' || mode === 'template') ? mode : 'template';

    if (normalizedMode === 'grid' && (!state.excelRows || !state.excelRows.length)) {
      showToast('មិនទាន់មានទិន្នន័យសម្រាប់មើលក្នុង Grid ទេ — សូម Import Excel/PDF ជាមុនសិន!', 'warning', 3000);
      if (prevMode === 'grid') {
        state.mode = 'template';
      } else {
        return;
      }
    } else {
      state.mode = normalizedMode;
    }

    const isTemplate = state.mode === 'template';
    const isPreview  = state.mode === 'preview';
    const isGrid     = state.mode === 'grid';

    dom.modeTemplateBtn.classList.toggle('active', isTemplate);
    dom.modePreviewBtn.classList.toggle('active',  isPreview);
    if (dom.modeGridBtn) dom.modeGridBtn.classList.toggle('active', isGrid);

    if (dom.canvasViewport)   dom.canvasViewport.classList.toggle('hidden', isGrid);
    if (dom.gridPreviewPanel) dom.gridPreviewPanel.classList.toggle('hidden', !isGrid);

    if (isTemplate) {
      dom.recordDropdown.value = 'template';
    } else if (state.excelRows.length > 0) {
      dom.recordDropdown.value = String(state.currentRecordIndex);
    }

    if (isGrid) {
      renderGridPreview();
    } else {
      disconnectGridObserver();
      renderCanvas();
      if (prevMode === 'grid') {
        fitZoomToScreen();
      }
    }
    scheduleSaveState();
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Grid Preview (60fps Lazy Thumbnail Contact Sheet + Live Quick Edit)
  // ──────────────────────────────────────────────────────────────────────────
  let gridObserver = null;
  let gridRenderToken = 0;
  let gridRenderQueue = [];
  let gridRafId = null;
  let gridOffscreenCanvas = null;
  let gridQuickEditRowIdx = -1;
  let gridRefreshTimer = null;

  function disconnectGridObserver() {
    gridRenderToken++;
    gridRenderQueue = [];
    if (gridRafId) { cancelAnimationFrame(gridRafId); gridRafId = null; }
    if (gridObserver) { gridObserver.disconnect(); gridObserver = null; }
  }

  function scheduleGridPreviewRefresh() {
    if (state.mode !== 'grid') return;
    clearTimeout(gridRefreshTimer);
    gridRefreshTimer = setTimeout(() => {
      if (state.mode === 'grid') renderGridPreview();
    }, 120);
  }

  function applyGridCardSize(size) {
    const valid = (size === 'sm' || size === 'md' || size === 'lg') ? size : 'md';
    if (dom.gridPreviewCards) dom.gridPreviewCards.setAttribute('data-size', valid);
    if (dom.gridSizeGroup) {
      dom.gridSizeGroup.querySelectorAll('[data-grid-size]').forEach(btn => {
        btn.classList.toggle('active', btn.getAttribute('data-grid-size') === valid);
      });
    }
  }

  async function drawPosterIntoThumbCanvas(thumbCanvas, row, maxWidth = 460) {
    if (!thumbCanvas || !row) return;
    const w = Math.max(100, state.templateWidth || 1200);
    const h = Math.max(100, state.templateHeight || 630);

    // Preload any dynamic photo URLs for this record before painting
    const photoEls = (state.elements || []).filter(el => el.type === 'photoFrame');
    for (const el of photoEls) {
      const src = resolvePhotoSrcForElement(el, row);
      if (src) await preloadImageAsync(src);
    }

    if (!gridOffscreenCanvas) gridOffscreenCanvas = document.createElement('canvas');
    if (gridOffscreenCanvas.width !== w || gridOffscreenCanvas.height !== h) {
      gridOffscreenCanvas.width = w;
      gridOffscreenCanvas.height = h;
    }
    const offCtx = gridOffscreenCanvas.getContext('2d');
    renderCanvas(offCtx, row, true);

    const scale = Math.min(1, maxWidth / w);
    const tw = Math.max(80, Math.round(w * scale));
    const th = Math.max(60, Math.round(h * scale));
    thumbCanvas.width = tw;
    thumbCanvas.height = th;

    const tCtx = thumbCanvas.getContext('2d');
    tCtx.imageSmoothingEnabled = true;
    tCtx.imageSmoothingQuality = 'high';
    tCtx.fillStyle = '#ffffff';
    tCtx.fillRect(0, 0, tw, th);
    tCtx.drawImage(gridOffscreenCanvas, 0, 0, tw, th);
  }

  function pumpGridRenderQueue(token) {
    if (token !== gridRenderToken) return;
    gridRafId = null;
    if (!gridRenderQueue.length) return;

    const batch = gridRenderQueue.splice(0, 2);
    Promise.all(batch.map(async job => {
      if (token !== gridRenderToken) return;
      if (job.card.dataset.rendered === '1') return;
      const row = state.excelRows[job.originalIndex];
      if (!row) return;
      await drawPosterIntoThumbCanvas(job.canvas, row, 460);
      if (token !== gridRenderToken) return;
      job.card.dataset.rendered = '1';
      job.card.classList.remove('is-rendering');
    })).then(() => {
      if (token === gridRenderToken && gridRenderQueue.length > 0) {
        gridRafId = requestAnimationFrame(() => pumpGridRenderQueue(token));
      }
    });
  }

  function enqueueGridCardRender(card, canvas, originalIndex, token) {
    if (card.dataset.rendered === '1' || card.dataset.queued === '1') return;
    card.dataset.queued = '1';
    gridRenderQueue.push({ card, canvas, originalIndex });
    if (!gridRafId) {
      gridRafId = requestAnimationFrame(() => pumpGridRenderQueue(token));
    }
  }

  function renderGridPreview() {
    if (!dom.gridPreviewCards || !dom.gridPreviewPanel) return;
    disconnectGridObserver();
    const token = gridRenderToken;

    let items = getFilteredRecords(state.ticketFilter);
    const query = dom.gridPreviewSearchInput ? dom.gridPreviewSearchInput.value.trim().toLowerCase() : '';
    if (query) {
      items = items.filter(item =>
        Object.values(item.row).some(v => String(v ?? '').toLowerCase().includes(query))
      );
    }

    const totalAll = state.excelRows.length;
    if (dom.gridPreviewCountText) {
      dom.gridPreviewCountText.textContent = query
        ? `រកឃើញ ${items.length} / ${totalAll} Posters`
        : `${items.length} Posters (សរុប ${totalAll})`;
    }

    dom.gridPreviewCards.innerHTML = '';

    if (!items.length) {
      dom.gridPreviewCards.innerHTML = `
        <div class="grid-empty-state">
          <i data-lucide="search-x"></i>
          <strong>គ្មាន Poster ត្រូវតាមលក្ខខណ្ឌទេ</strong>
          <span>សូមសាកប្ដូរ Filter ខាងឆ្វេង ឬលុបពាក្យស្វែងរកខាងលើ។</span>
        </div>`;
      if (window.lucide) lucide.createIcons();
      return;
    }

    const { nameHeader, ticketHeader } = detectNameAndTicketHeaders(state.excelHeaders);
    const aspectRatio = `${Math.max(100, state.templateWidth || 1200)} / ${Math.max(100, state.templateHeight || 630)}`;

    const frag = document.createDocumentFragment();
    const pendingObserve = [];

    items.forEach((item, visualIdx) => {
      const isSelected = !state.selectedRowIndices || state.selectedRowIndices.has(item.originalIndex);
      const displayName = String(item.row[nameHeader] || Object.values(item.row)[0] || `Record #${item.originalIndex + 1}`).trim();
      const displayTicket = ticketHeader ? String(item.row[ticketHeader] ?? '').trim() : '';

      const card = document.createElement('div');
      card.className = `grid-poster-card is-rendering${isSelected ? '' : ' is-unselected'}${item.originalIndex === state.currentRecordIndex ? ' is-current' : ''}`;
      card.dataset.rowIdx = String(item.originalIndex);

      card.innerHTML = `
        <div class="grid-card-thumb" style="aspect-ratio:${aspectRatio};" title="ចុចដើម្បីបើកមើលធំ (Live Preview)">
          <canvas class="grid-card-canvas"></canvas>
          <span class="grid-card-loader">កំពុងបង្ហាញ…</span>
          <label class="grid-card-select" title="ធីកជ្រើស ឬដកសន្លឹកនេះចេញពី Export">
            <input type="checkbox" class="grid-card-check" ${isSelected ? 'checked' : ''} />
          </label>
          <span class="grid-card-num">#${visualIdx + 1}</span>
        </div>
        <div class="grid-card-footer">
          <div class="grid-card-meta">
            <strong class="grid-card-name" title="${escapeHtml(displayName)}">${escapeHtml(displayName)}</strong>
            ${displayTicket ? `<span class="grid-card-ticket" title="${escapeHtml(displayTicket)}">${escapeHtml(displayTicket)}</span>` : ''}
          </div>
          <div class="grid-card-actions">
            <button type="button" class="grid-card-btn btn-grid-edit" title="កែអក្សរ/ទិន្នន័យសន្លឹកនេះភ្លាម">
              <i data-lucide="pencil"></i>
            </button>
            <button type="button" class="grid-card-btn btn-grid-zoom" title="បើកមើលធំ (Live Preview)">
              <i data-lucide="maximize-2"></i>
            </button>
          </div>
        </div>
      `;

      const thumbWrap = card.querySelector('.grid-card-thumb');
      const canvas    = card.querySelector('.grid-card-canvas');
      const checkWrap = card.querySelector('.grid-card-select');
      const checkbox  = card.querySelector('.grid-card-check');
      const btnEdit   = card.querySelector('.btn-grid-edit');
      const btnZoom   = card.querySelector('.btn-grid-zoom');

      checkWrap.addEventListener('click', e => e.stopPropagation());
      checkbox.addEventListener('change', () => {
        mutateState(() => {
          if (!state.selectedRowIndices) {
            state.selectedRowIndices = new Set(state.excelRows.map((_, i) => i));
          }
          if (checkbox.checked) state.selectedRowIndices.add(item.originalIndex);
          else state.selectedRowIndices.delete(item.originalIndex);
        }, { recordHistory: false, dataUI: false, render: false, save: true, wizard: false });

        card.classList.toggle('is-unselected', !checkbox.checked);
        syncFilterControlsUI();
        updateRecordDropdown();
        if (state.ticketFilter === 'selected' && !checkbox.checked) {
          renderGridPreview();
        }
      });

      const openFullPreview = () => {
        state.currentRecordIndex = item.originalIndex;
        setMode('preview');
      };
      thumbWrap.addEventListener('click', openFullPreview);
      btnZoom.addEventListener('click', openFullPreview);
      btnEdit.addEventListener('click', () => openGridQuickEditModal(item.originalIndex));

      frag.appendChild(card);
      pendingObserve.push({ card, canvas, originalIndex: item.originalIndex });
    });

    dom.gridPreviewCards.appendChild(frag);
    if (window.lucide) lucide.createIcons();

    if ('IntersectionObserver' in window && dom.gridPreviewScroller) {
      gridObserver = new IntersectionObserver(entries => {
        if (token !== gridRenderToken) return;
        entries.forEach(entry => {
          if (!entry.isIntersecting) return;
          const card = entry.target;
          const idx = parseInt(card.dataset.rowIdx, 10);
          const cv = card.querySelector('.grid-card-canvas');
          if (cv && !isNaN(idx)) {
            enqueueGridCardRender(card, cv, idx, token);
          }
          if (gridObserver) gridObserver.unobserve(card);
        });
      }, { root: dom.gridPreviewScroller, rootMargin: '260px 0px' });

      pendingObserve.forEach(p => gridObserver.observe(p.card));
    } else {
      pendingObserve.forEach(p => enqueueGridCardRender(p.card, p.canvas, p.originalIndex, token));
    }
  }

  function openGridQuickEditModal(rowIdx) {
    if (!dom.gridQuickEditModal || !state.excelRows[rowIdx]) return;
    gridQuickEditRowIdx = rowIdx;
    const row = state.excelRows[rowIdx];

    if (dom.gridQuickEditTitle) {
      dom.gridQuickEditTitle.innerHTML = `<i data-lucide="pencil"></i> កែទិន្នន័យសន្លឹកទី ${rowIdx + 1}`;
    }

    const draftRow = { ...row };
    if (dom.gridQuickEditFields) {
      dom.gridQuickEditFields.innerHTML = '';
      state.excelHeaders.forEach((h, i) => {
        const group = document.createElement('div');
        group.className = 'form-group';
        const label = document.createElement('label');
        label.textContent = h;
        const input = document.createElement('input');
        input.type = 'text';
        input.className = 'form-control';
        input.value = String(row[h] ?? '');
        input.dataset.col = h;
        input.addEventListener('input', () => {
          draftRow[h] = input.value;
          if (dom.gridQuickEditCanvas) {
            drawPosterIntoThumbCanvas(dom.gridQuickEditCanvas, draftRow, 560);
          }
        });
        input.addEventListener('keydown', e => {
          if (e.key === 'Enter') {
            e.preventDefault();
            saveGridQuickEditModal();
          }
        });
        group.appendChild(label);
        group.appendChild(input);
        dom.gridQuickEditFields.appendChild(group);
        if (i === 1 || (state.excelHeaders.length === 1 && i === 0)) {
          setTimeout(() => input.focus(), 40);
        }
      });
    }

    dom.gridQuickEditModal.classList.remove('hidden');
    if (window.lucide) lucide.createIcons();
    if (dom.gridQuickEditCanvas) {
      drawPosterIntoThumbCanvas(dom.gridQuickEditCanvas, draftRow, 560);
    }
  }

  function closeGridQuickEditModal() {
    gridQuickEditRowIdx = -1;
    if (dom.gridQuickEditModal) dom.gridQuickEditModal.classList.add('hidden');
  }

  function saveGridQuickEditModal() {
    if (gridQuickEditRowIdx < 0 || !state.excelRows[gridQuickEditRowIdx]) {
      closeGridQuickEditModal();
      return;
    }
    const rowIdx = gridQuickEditRowIdx;
    const inputs = dom.gridQuickEditFields ? dom.gridQuickEditFields.querySelectorAll('input[data-col]') : [];

    mutateState(() => {
      const targetRow = state.excelRows[rowIdx];
      inputs.forEach(inp => {
        const col = inp.dataset.col;
        if (col) targetRow[col] = inp.value.trim();
      });
    }, { recordHistory: true, dataUI: false, render: false, save: true, wizard: false });

    syncFilterControlsUI();
    renderExcelTableModal();
    updateRecordDropdown();

    // Update that exact thumbnail card in place without resetting scroll!
    if (state.mode === 'grid' && dom.gridPreviewCards) {
      const card = dom.gridPreviewCards.querySelector(`.grid-poster-card[data-row-idx="${rowIdx}"]`);
      if (card) {
        const updatedRow = state.excelRows[rowIdx];
        const { nameHeader, ticketHeader } = detectNameAndTicketHeaders(state.excelHeaders);
        const nameEl = card.querySelector('.grid-card-name');
        const ticketEl = card.querySelector('.grid-card-ticket');
        const newName = String(updatedRow[nameHeader] || Object.values(updatedRow)[0] || '').trim();
        if (nameEl) { nameEl.textContent = newName; nameEl.title = newName; }
        if (ticketEl && ticketHeader) {
          const newTicket = String(updatedRow[ticketHeader] ?? '').trim();
          ticketEl.textContent = newTicket;
          ticketEl.title = newTicket;
        }
        const cv = card.querySelector('.grid-card-canvas');
        if (cv) drawPosterIntoThumbCanvas(cv, updatedRow, 460);
      }
    } else {
      renderCanvas();
    }

    closeGridQuickEditModal();
    showToast(`បានរក្សាទុកការកែសម្រួលសន្លឹកទី ${rowIdx + 1} រួចរាល់!`, 'success', 2200);
  }

  function navigateRecord(dir) {
    let filteredList = getFilteredRecords(state.ticketFilter);
    if (state.selectedRowIndices) {
      filteredList = filteredList.filter(item => state.selectedRowIndices.has(item.originalIndex));
    }
    if (!filteredList.length) {
      showToast('គ្មាន Record ក្នុង Filter បច្ចុប្បន្នទេ', 'warning', 2000);
      return;
    }

    let currentPos = filteredList.findIndex(item => item.originalIndex === state.currentRecordIndex);
    if (currentPos === -1) currentPos = 0;

    const nextPos = (currentPos + dir + filteredList.length) % filteredList.length;
    state.currentRecordIndex = filteredList[nextPos].originalIndex;
    setMode('preview');
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Canvas Rendering (Multi-line Khmer Wrapping, Auto-Fit, Real Photo Frames)
  // ──────────────────────────────────────────────────────────────────────────
  function renderCanvas(targetCtx, targetRow, fillOpaqueBg = false) {
    const ctx      = targetCtx || state.ctx;
    const isExport = !!targetCtx;
    const row      = targetRow !== undefined
      ? targetRow
      : (state.mode === 'preview' ? state.excelRows[state.currentRecordIndex] : null);

    ctx.clearRect(0, 0, state.templateWidth, state.templateHeight);

    if (fillOpaqueBg) {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, state.templateWidth, state.templateHeight);
    }

    if (state.bgImage) {
      ctx.drawImage(state.bgImage, 0, 0, state.templateWidth, state.templateHeight);
    } else {
      ctx.fillStyle = '#1e293b';
      ctx.fillRect(0, 0, state.templateWidth, state.templateHeight);
    }

    state.elements.forEach(el => {
      if (el.type === 'shape')           renderShapeElement(ctx, el);
      else if (el.type === 'photoFrame') renderPhotoFrame(ctx, el, row, isExport);
      else if (el.type === 'qrCode')     renderQrCodeElement(ctx, el, row);
      else if (el.type === 'text')       renderTextElement(ctx, el, row);
    });

    if (!isExport) renderOverlay();
  }

  // Khmer-safe word segmenter (never splits Khmer subjoined consonants)
  const kmWordSegmenter = (typeof Intl !== 'undefined' && Intl.Segmenter)
    ? new Intl.Segmenter('km', { granularity: 'word' })
    : null;
  const kmGraphemeSegmenter = (typeof Intl !== 'undefined' && Intl.Segmenter)
    ? new Intl.Segmenter('km', { granularity: 'grapheme' })
    : null;

  function segmentTokens(paragraph) {
    if (kmWordSegmenter) {
      return Array.from(kmWordSegmenter.segment(paragraph)).map(s => s.segment);
    }
    return paragraph.split(/(\s+)/);
  }

  function segmentGraphemes(word) {
    if (kmGraphemeSegmenter) {
      return Array.from(kmGraphemeSegmenter.segment(word)).map(s => s.segment);
    }
    return Array.from(word);
  }

  function wrapTextLines(ctx, text, maxWidth) {
    const paragraphs = String(text || '').split(/\r?\n/);
    const lines = [];
    const safeMaxW = Math.max(40, maxWidth);

    paragraphs.forEach(para => {
      if (para === '') {
        lines.push('');
        return;
      }
      if (ctx.measureText(para).width <= safeMaxW) {
        lines.push(para);
        return;
      }

      const tokens = segmentTokens(para);
      let current = '';

      tokens.forEach(tok => {
        const candidate = current + tok;
        if (ctx.measureText(candidate).width <= safeMaxW) {
          current = candidate;
        } else {
          if (current.trim().length > 0) {
            lines.push(current.trimEnd());
            current = tok.replace(/^\s+/, '');
          } else {
            // Single token wider than box: split safely by Khmer grapheme cluster
            const clusters = segmentGraphemes(tok);
            let piece = '';
            clusters.forEach(g => {
              if (ctx.measureText(piece + g).width <= safeMaxW || !piece) {
                piece += g;
              } else {
                lines.push(piece);
                piece = g;
              }
            });
            current = piece;
          }
        }
      });

      if (current.length > 0) lines.push(current.trimEnd());
    });

    return lines.length ? lines : [''];
  }

  function renderTextElement(ctx, el, row) {
    ctx.save();
    const text = row
      ? evaluateMerge(el.text, row, !!el.useKhmerDigits)
      : (el.useKhmerDigits ? toKhmerDigits(el.text || '') : (el.text || ''));

    const boxW = Math.max(40, el.width || 300);
    const boxH = Math.max(24, el.height || 60);
    const fontFamily = el.fontFamily || FONT_BATTAMBANG;
    const weightPrefix = el.fontWeight === 'bold' ? 'bold ' : '';
    const lineHeightRatio = el.lineHeight || 1.35;
    let fontSize = el.fontSize || 32;

    ctx.font = `${weightPrefix}${fontSize}px ${fontFamily}`;
    let lines = wrapTextLines(ctx, text, boxW);

    // Auto-Fit: shrink font gently until text fits cleanly inside (boxW, boxH)
    if (el.autoFit !== false && text.trim().length > 0) {
      const minFontSize = 11;
      const hasManualBreaks = /\r?\n/.test(text);
      const isSingleLineBox = !hasManualBreaks && boxH < fontSize * 2.1;

      while (fontSize > minFontSize) {
        ctx.font = `${weightPrefix}${fontSize}px ${fontFamily}`;
        if (isSingleLineBox) {
          if (ctx.measureText(text).width <= boxW) {
            lines = [text];
            break;
          }
        } else {
          lines = wrapTextLines(ctx, text, boxW);
          const totalH = lines.length * fontSize * lineHeightRatio;
          const widest = Math.max(...lines.map(l => ctx.measureText(l).width));
          if (totalH <= boxH + 4 && widest <= boxW + 2) {
            break;
          }
        }
        fontSize -= 1;
      }

      ctx.font = `${weightPrefix}${fontSize}px ${fontFamily}`;
      lines = isSingleLineBox && ctx.measureText(text).width <= boxW ? [text] : wrapTextLines(ctx, text, boxW);
    }

    const align = el.align || 'center';
    ctx.textAlign    = align;
    ctx.textBaseline = 'middle';

    // Anchor text strictly inside the overlay box bounds for left / center / right!
    let drawX = el.x;
    if (align === 'left')       drawX = el.x - boxW / 2;
    else if (align === 'right') drawX = el.x + boxW / 2;

    const lineStep = fontSize * lineHeightRatio;
    const startY   = el.y - ((lines.length - 1) * lineStep) / 2;

    if ((el.shadowBlur || 0) > 0) {
      ctx.shadowColor   = 'rgba(0,0,0,0.65)';
      ctx.shadowBlur    = el.shadowBlur;
      ctx.shadowOffsetX = 2;
      ctx.shadowOffsetY = 2;
    }

    lines.forEach((line, idx) => {
      const y = startY + idx * lineStep;
      if ((el.strokeWidth || 0) > 0) {
        ctx.lineWidth   = el.strokeWidth;
        ctx.strokeStyle = el.strokeColor || '#000000';
        ctx.lineJoin    = 'round';
        ctx.strokeText(line, drawX, y);
      }
      ctx.fillStyle = el.color || '#ffffff';
      ctx.fillText(line, drawX, y);
    });

    ctx.restore();
  }

  function tracePhotoShapePath(ctx, el, w, h) {
    const left = el.x - w / 2;
    const top  = el.y - h / 2;
    const shape = el.shape || 'circle';

    ctx.beginPath();
    if (shape === 'circle') {
      const r = Math.min(w, h) / 2;
      ctx.arc(el.x, el.y, r, 0, Math.PI * 2);
      ctx.closePath();
    } else if (shape === 'rounded') {
      const radius = Math.min(w, h) * 0.16;
      ctx.moveTo(left + radius, top);
      ctx.arcTo(left + w, top,     left + w, top + h, radius);
      ctx.arcTo(left + w, top + h, left,     top + h, radius);
      ctx.arcTo(left,     top + h, left,     top,     radius);
      ctx.arcTo(left,     top,     left + w, top,     radius);
      ctx.closePath();
    } else {
      ctx.rect(left, top, w, h);
    }
  }

  function renderPhotoFrame(ctx, el, row, isExport) {
    const w = Math.max(20, el.width || 160);
    const h = el.shape === 'circle' ? Math.min(w, Math.max(20, el.height || w)) : Math.max(20, el.height || 160);
    const drawW = el.shape === 'circle' ? h : w;
    const drawH = h;

    const imgSrc = resolvePhotoSrcForElement(el, row);
    const loadedImg = imgSrc ? ensureImageLoaded(imgSrc, () => renderCanvas()) : null;

    // On export, optionally omit completely empty placeholder frames so "Photo" text never ruins posters
    if (!loadedImg && isExport && el.hideWhenEmpty !== false) {
      return;
    }

    ctx.save();
    tracePhotoShapePath(ctx, el, drawW, drawH);

    if (loadedImg && loadedImg.naturalWidth > 0) {
      ctx.save();
      ctx.clip();

      const iw = loadedImg.naturalWidth;
      const ih = loadedImg.naturalHeight;
      const fit = el.fit || 'cover';
      const scale = fit === 'contain'
        ? Math.min(drawW / iw, drawH / ih)
        : Math.max(drawW / iw, drawH / ih);

      const sw = iw * scale;
      const sh = ih * scale;
      ctx.drawImage(loadedImg, el.x - sw / 2, el.y - sh / 2, sw, sh);
      ctx.restore();

      const bw = el.borderWidth !== undefined ? el.borderWidth : 4;
      if (bw > 0) {
        tracePhotoShapePath(ctx, el, drawW, drawH);
        ctx.lineWidth   = bw;
        ctx.strokeStyle = el.borderColor || '#d97706';
        ctx.stroke();
      }
    } else {
      // Subtle placeholder frame when empty
      ctx.fillStyle = 'rgba(255,255,255,0.22)';
      ctx.fill();
      const bw = el.borderWidth !== undefined ? el.borderWidth : 4;
      if (bw > 0) {
        ctx.setLineDash([8, 6]);
        ctx.lineWidth   = Math.max(2, bw);
        ctx.strokeStyle = el.borderColor || '#d97706';
        ctx.stroke();
        ctx.setLineDash([]);
      }
      ctx.fillStyle    = el.borderColor || '#d97706';
      ctx.font         = "600 15px 'Inter', 'Battambang', sans-serif";
      ctx.textAlign    = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(el.photoColumn ? `{{ ${el.photoColumn} }}` : 'Photo', el.x, el.y);
    }

    ctx.restore();
  }

  function renderShapeElement(ctx, el) {
    const w = Math.max(8, el.width || 240);
    const h = Math.max(4, el.height || 64);
    const left = el.x - w / 2;
    const top  = el.y - h / 2;
    const shapeType = el.shapeType || 'rounded';

    ctx.save();
    ctx.globalAlpha = Math.max(0, Math.min(1, (el.opacity !== undefined ? el.opacity : 100) / 100));

    if (shapeType === 'line') {
      ctx.beginPath();
      ctx.moveTo(left, el.y);
      ctx.lineTo(left + w, el.y);
      ctx.lineWidth   = Math.max(2, el.strokeWidth > 0 ? el.strokeWidth : Math.min(h, 24));
      ctx.strokeStyle = el.fillColor || '#b45309';
      ctx.lineCap     = 'round';
      ctx.stroke();
      ctx.restore();
      return;
    }

    ctx.beginPath();
    if (shapeType === 'circle') {
      ctx.ellipse(el.x, el.y, w / 2, h / 2, 0, 0, Math.PI * 2);
      ctx.closePath();
    } else if (shapeType === 'pill') {
      const r = Math.min(w, h) / 2;
      ctx.moveTo(left + r, top);
      ctx.arcTo(left + w, top,     left + w, top + h, r);
      ctx.arcTo(left + w, top + h, left,     top + h, r);
      ctx.arcTo(left,     top + h, left,     top,     r);
      ctx.arcTo(left,     top,     left + w, top,     r);
      ctx.closePath();
    } else if (shapeType === 'rounded') {
      const r = Math.min(el.borderRadius !== undefined ? el.borderRadius : 18, w / 2, h / 2);
      ctx.moveTo(left + r, top);
      ctx.arcTo(left + w, top,     left + w, top + h, r);
      ctx.arcTo(left + w, top + h, left,     top + h, r);
      ctx.arcTo(left,     top + h, left,     top,     r);
      ctx.arcTo(left,     top,     left + w, top,     r);
      ctx.closePath();
    } else {
      ctx.rect(left, top, w, h);
    }

    if (el.fillColor) {
      ctx.fillStyle = el.fillColor;
      ctx.fill();
    }
    if ((el.strokeWidth || 0) > 0) {
      ctx.lineWidth   = el.strokeWidth;
      ctx.strokeStyle = el.strokeColor || '#78281f';
      ctx.stroke();
    }
    ctx.restore();
  }

  function renderQrCodeElement(ctx, el, row) {
    const size = Math.max(40, Math.min(el.width || 140, el.height || el.width || 140));
    const left = el.x - size / 2;
    const top  = el.y - size / 2;
    const content = (row ? evaluateMerge(el.text, row, false) : (el.text || '')).trim() || 'https://example.com';

    ctx.save();
    if (!el.transparentBg) {
      ctx.fillStyle = el.bgColor || '#ffffff';
      roundRect(ctx, left, top, size, size, 6, true, false);
    }

    if (typeof window.qrcode !== 'function') {
      ctx.strokeStyle = el.fgColor || '#1c1917';
      ctx.lineWidth = 2;
      ctx.strokeRect(left + 4, top + 4, size - 8, size - 8);
      ctx.fillStyle = el.fgColor || '#1c1917';
      ctx.font = 'bold 14px sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText('QR', el.x, el.y);
      ctx.restore();
      return;
    }

    try {
      const ec = ['L', 'M', 'Q', 'H'].includes(el.ecLevel) ? el.ecLevel : 'M';
      const qr = window.qrcode(0, ec);
      qr.addData(content);
      qr.make();

      const count = qr.getModuleCount();
      const pad   = Math.min(size * 0.25, Math.max(0, el.padding !== undefined ? el.padding : 8));
      const inner = Math.max(16, size - pad * 2);
      const cell  = inner / count;

      ctx.fillStyle = el.fgColor || '#1c1917';
      for (let r = 0; r < count; r++) {
        for (let c = 0; c < count; c++) {
          if (qr.isDark(r, c)) {
            const x = left + pad + c * cell;
            const y = top  + pad + r * cell;
            ctx.fillRect(Math.floor(x), Math.floor(y), Math.ceil(cell), Math.ceil(cell));
          }
        }
      }
    } catch (err) {
      console.warn('[QR] Render error:', err);
      ctx.fillStyle = '#b91c1c';
      ctx.font = '12px sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText('QR Too Long', el.x, el.y);
    }
    ctx.restore();
  }
  // ──────────────────────────────────────────────────────────────────────────
  function renderOverlay() {
    dom.canvasOverlay.innerHTML = '';
    dom.canvasOverlay.classList.toggle('preview-overlay', state.mode === 'preview');

    // Render active magnetic snap guides if dragging
    if (state.activeSnapGuides.v !== null) {
      const gv = document.createElement('div');
      gv.className = 'snap-guide-line snap-guide-v';
      gv.style.left = state.activeSnapGuides.v + 'px';
      dom.canvasOverlay.appendChild(gv);
    }
    if (state.activeSnapGuides.h !== null) {
      const gh = document.createElement('div');
      gh.className = 'snap-guide-line snap-guide-h';
      gh.style.top = state.activeSnapGuides.h + 'px';
      dom.canvasOverlay.appendChild(gh);
    }

    state.elements.forEach(el => {
      const box = document.createElement('div');
      const isSelected = el.id === state.selectedElementId;
      box.className = 'element-box' + (isSelected ? ' active' : '');

      const isSquareEl = (el.type === 'photoFrame' && el.shape === 'circle') || el.type === 'qrCode';
      const boxW = isSquareEl
        ? Math.min(el.width || 160, el.height || 160)
        : (el.width || 200);
      const boxH = isSquareEl
        ? boxW
        : Math.max(16, el.height || 60);

      box.style.cssText = `
        left:${el.x - boxW / 2}px; top:${el.y - boxH / 2}px;
        width:${boxW}px; height:${boxH}px;
      `;

      box.addEventListener('mousedown', e => {
        if (e.target.classList.contains('resize-handle')) return;
        e.stopPropagation();
        e.preventDefault();
        beginDrag(e, el.id);
      });

      if (isSelected) {
        ['nw', 'ne', 'sw', 'se'].forEach(pos => {
          const h = document.createElement('div');
          h.className = `resize-handle handle-${pos}`;
          h.addEventListener('mousedown', e => {
            e.stopPropagation();
            e.preventDefault();
            beginResize(e, el.id, pos);
          });
          box.appendChild(h);
        });
      }

      dom.canvasOverlay.appendChild(box);
    });
  }

  // ── Drag with Magnetic Center & Peer Alignment Snap ───────────────────────
  function beginDrag(e, id) {
    if (state.selectedElementId !== id) {
      state.selectedElementId = id;
      updateInspectorForm();
      renderLayersList();
      renderOverlay();
    }

    const el = getActiveElement();
    if (!el) return;

    state.dragState.isDragging    = true;
    state.dragState.hasMoved      = false;
    state.dragState.startX        = e.clientX;
    state.dragState.startY        = e.clientY;
    state.dragState.elementStartX = el.x;
    state.dragState.elementStartY = el.y;

    const snapThreshold = 6;
    const snapXTargets = [Math.round(state.templateWidth / 2)];
    const snapYTargets = [Math.round(state.templateHeight / 2)];
    state.elements.forEach(other => {
      if (other.id !== el.id) {
        snapXTargets.push(Math.round(other.x));
        snapYTargets.push(Math.round(other.y));
      }
    });

    const move = ev => {
      if (!state.dragState.isDragging) return;
      const dx = (ev.clientX - state.dragState.startX) / state.zoomLevel;
      const dy = (ev.clientY - state.dragState.startY) / state.zoomLevel;

      if (!state.dragState.hasMoved && (Math.abs(dx) > 1 || Math.abs(dy) > 1)) {
        pushUndoSnapshot();
        state.dragState.hasMoved = true;
      }

      let nextX = Math.round(state.dragState.elementStartX + dx);
      let nextY = Math.round(state.dragState.elementStartY + dy);
      let snappedV = null;
      let snappedH = null;

      // Hold Alt to bypass magnetic snap
      if (!ev.altKey) {
        for (const tx of snapXTargets) {
          if (Math.abs(nextX - tx) <= snapThreshold) {
            nextX = tx;
            snappedV = tx;
            break;
          }
        }
        for (const ty of snapYTargets) {
          if (Math.abs(nextY - ty) <= snapThreshold) {
            nextY = ty;
            snappedH = ty;
            break;
          }
        }
      }

      el.x = nextX;
      el.y = nextY;
      state.activeSnapGuides = { v: snappedV, h: snappedH };
      dom.propX.value = el.x;
      dom.propY.value = el.y;
      renderCanvas();
    };

    const up = () => {
      state.dragState.isDragging = false;
      state.activeSnapGuides = { v: null, h: null };
      document.removeEventListener('mousemove', move);
      document.removeEventListener('mouseup',   up);
      renderOverlay();
      if (state.dragState.hasMoved) scheduleSaveState();
    };

    document.addEventListener('mousemove', move);
    document.addEventListener('mouseup',   up);
  }

  // ── 4-Corner Anchored Resize (nw, ne, sw, se) ─────────────────────────────
  function beginResize(e, id, pos) {
    state.selectedElementId = id;
    const el = getActiveElement();
    if (!el) return;

    state.dragState.isResizing    = true;
    state.dragState.resizePos     = pos || 'se';
    state.dragState.hasMoved      = false;
    state.dragState.startX        = e.clientX;
    state.dragState.startY        = e.clientY;
    state.dragState.elementStartX = el.x;
    state.dragState.elementStartY = el.y;
    state.dragState.elementStartW = el.width  || 200;
    state.dragState.elementStartH = el.height || 60;

    const minW = 24;
    const minH = el.type === 'shape' && el.shapeType === 'line' ? 6 : 20;
    const isCircle = (el.type === 'photoFrame' && el.shape === 'circle') || el.type === 'qrCode';

    const origLeft   = state.dragState.elementStartX - state.dragState.elementStartW / 2;
    const origRight  = state.dragState.elementStartX + state.dragState.elementStartW / 2;
    const origTop    = state.dragState.elementStartY - state.dragState.elementStartH / 2;
    const origBottom = state.dragState.elementStartY + state.dragState.elementStartH / 2;

    const move = ev => {
      if (!state.dragState.isResizing) return;
      const dx = (ev.clientX - state.dragState.startX) / state.zoomLevel;
      const dy = (ev.clientY - state.dragState.startY) / state.zoomLevel;

      if (!state.dragState.hasMoved && (Math.abs(dx) > 1 || Math.abs(dy) > 1)) {
        pushUndoSnapshot();
        state.dragState.hasMoved = true;
      }

      let left = origLeft, right = origRight, top = origTop, bottom = origBottom;

      if (pos.includes('e')) right  = Math.max(origLeft + minW, origRight + dx);
      if (pos.includes('w')) left   = Math.min(origRight - minW, origLeft + dx);
      if (pos.includes('s')) bottom = Math.max(origTop + minH, origBottom + dy);
      if (pos.includes('n')) top    = Math.min(origBottom - minH, origTop + dy);

      let newW = Math.round(right - left);
      let newH = Math.round(bottom - top);

      if (isCircle) {
        const size = Math.max(minW, Math.round(Math.max(newW, newH)));
        newW = size;
        newH = size;
        if (pos.includes('w')) left   = origRight - size;
        else                   right  = origLeft + size;
        if (pos.includes('n')) top    = origBottom - size;
        else                   bottom = origTop + size;
      }

      el.width  = newW;
      el.height = newH;
      el.x      = Math.round((left + right) / 2);
      el.y      = Math.round((top + bottom) / 2);

      dom.propX.value = el.x;
      dom.propY.value = el.y;
      if (dom.propW) dom.propW.value = el.width;
      if (dom.propH) dom.propH.value = el.height;
      renderCanvas();
    };

    const up = () => {
      state.dragState.isResizing = false;
      document.removeEventListener('mousemove', move);
      document.removeEventListener('mouseup',   up);
      if (state.dragState.hasMoved) scheduleSaveState();
    };

    document.addEventListener('mousemove', move);
    document.addEventListener('mouseup',   up);
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Excel Data Table Modal (Filter, Search, Inline Edit, Add/Delete Row)
  // ──────────────────────────────────────────────────────────────────────────
  function addInlineDataRow() {
    mutateState(() => {
      if (!state.excelHeaders.length) {
        state.excelHeaders = ['ល.រ', 'គោត្តនាម-នាម'];
      }
      const newRow = {};
      state.excelHeaders.forEach((h, i) => {
        newRow[h] = i === 0 ? String(state.excelRows.length + 1) : '';
      });
      state.excelRows.push(newRow);
      if (!state.selectedRowIndices) {
        state.selectedRowIndices = new Set(state.excelRows.map((_, i) => i));
      } else {
        state.selectedRowIndices.add(state.excelRows.length - 1);
      }
      state.hasCustomExcel = true;
    }, { recordHistory: true, dataUI: true, render: true, save: true });

    dom.excelStatusBadge.textContent = `${state.excelRows.length} Records`;
    dom.excelStatusBadge.classList.add('active');

    // Focus the newly added row's editable cell
    const newIdx = state.excelRows.length - 1;
    const cell = dom.excelTableContainer.querySelector(`td.editable-cell[data-row="${newIdx}"]`);
    if (cell) {
      cell.scrollIntoView({ behavior: 'smooth', block: 'center' });
      cell.focus();
    }
    showToast('បានបន្ថែមជួរថ្មី — ចុចវាយព័ត៌មានផ្ទាល់ក្នុងតារាងបានភ្លាមៗ', 'success', 2400);
  }

  function addInlineDataColumn() {
    const rawName = prompt('បញ្ចូលឈ្មោះជួរឈរថ្មី (ឧ. តួនាទី, តុលេខ, លេខកូដ, QR_Link):');
    if (!rawName) return;
    const colName = rawName.trim();
    if (!colName) return;
    if (state.excelHeaders.includes(colName)) {
      showToast(`ជួរឈរ "${colName}" មានរួចហើយ!`, 'warning');
      return;
    }

    mutateState(() => {
      state.excelHeaders.push(colName);
      state.excelRows.forEach(r => { r[colName] = ''; });
      if (!state.excelRows.length) {
        const firstRow = {};
        state.excelHeaders.forEach(h => { firstRow[h] = ''; });
        state.excelRows.push(firstRow);
        state.selectedRowIndices = new Set([0]);
      }
      state.hasCustomExcel = true;
    }, { recordHistory: true, dataUI: true, render: true, save: true });

    showToast(`បានបន្ថែមជួរឈរ "{{ ${colName} }}" រួចរាល់!`, 'success');
  }

  function parseCsvLine(line, delimiter = ',') {
    const out = [];
    let cur = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') { cur += '"'; i++; }
        else inQuotes = !inQuotes;
      } else if (ch === delimiter && !inQuotes) {
        out.push(cur.trim());
        cur = '';
      } else {
        cur += ch;
      }
    }
    out.push(cur.trim());
    return out;
  }

  function extractLargestCodeFence(text) {
    const str = String(text || '');
    const regex = /```[^\n]*\r?\n([\s\S]*?)```/g;
    let best = '';
    let match;
    while ((match = regex.exec(str)) !== null) {
      const body = (match[1] || '').trim();
      if (body.length > best.length) best = body;
    }
    return best || str;
  }

  function parseMarkdownPipeLine(line) {
    const trimmed = line.trim();
    const withoutOuter = trimmed.replace(/^\|/, '').replace(/\|$/, '');
    const cells = [];
    let cur = '';
    for (let i = 0; i < withoutOuter.length; i++) {
      if (withoutOuter[i] === '\\' && withoutOuter[i + 1] === '|') {
        cur += '|';
        i++;
      } else if (withoutOuter[i] === '|') {
        cells.push(cur);
        cur = '';
      } else {
        cur += withoutOuter[i];
      }
    }
    cells.push(cur);
    return cells.map(c => {
      let val = c.trim();
      // Strip markdown bold/italic wrappers Gemini often adds to table headers
      if (/^\*\*[^*]+\*\*$/.test(val)) val = val.slice(2, -2).trim();
      return val;
    });
  }

  function isMarkdownSeparatorLine(line) {
    const t = line.trim();
    return t.includes('-') && /^\|?[\s:\-\u2013\u2014|]+\|?$/.test(t);
  }

  function parsePastedData(rawText, firstRowHeader) {
    const cleanedSource = extractLargestCodeFence(rawText);
    const lines = String(cleanedSource || '').split(/\r?\n/).map(l => l.trimEnd()).filter(l => l.trim().length > 0);
    if (!lines.length) return null;

    // 1. Detect Markdown Pipe Table (Gemini / ChatGPT standard table output)
    const pipeLines = lines.filter(l => (l.match(/\|/g) || []).length >= 2 || (/^\|.*\|$/.test(l.trim())));
    const nonSepPipeLines = pipeLines.filter(l => !isMarkdownSeparatorLine(l));

    const tabLines = lines.filter(l => l.includes('\t'));
    const commaLines = lines.filter(l => l.includes(','));
    const semiLines = lines.filter(l => l.includes(';'));

    let matrix;
    if (nonSepPipeLines.length >= 2) {
      matrix = nonSepPipeLines.map(parseMarkdownPipeLine);
    } else if (tabLines.length >= 2 || (lines.length === 1 && tabLines.length === 1)) {
      const targetLines = tabLines.length >= 2 ? tabLines : lines;
      matrix = targetLines.map(l => l.split('\t').map(c => c.trim()));
    } else if (commaLines.length >= Math.max(2, Math.ceil(lines.length * 0.6))) {
      const targetLines = commaLines.length >= 2 ? commaLines : lines;
      matrix = targetLines.map(l => parseCsvLine(l, ','));
    } else if (semiLines.length >= Math.max(2, Math.ceil(lines.length * 0.6))) {
      const targetLines = semiLines.length >= 2 ? semiLines : lines;
      matrix = targetLines.map(l => parseCsvLine(l, ';'));
    } else {
      // Plain 1-column list (e.g. copied from Telegram / Messenger)
      if (firstRowHeader && lines.length > 1) {
        const hdr = lines[0].trim();
        const rows = lines.slice(1).map((v, i) => ({ 'ល.រ': String(i + 1), [hdr]: v.trim() }));
        return { headers: ['ល.រ', hdr], rows };
      }
      const rows = lines.map((v, i) => ({ 'ល.រ': String(i + 1), 'ឈ្មោះ': v.trim() }));
      return { headers: ['ល.រ', 'ឈ្មោះ'], rows };
    }

    const maxCols = Math.max(...matrix.map(r => r.length));
    let headers = [];
    let startIdx = 0;

    if (firstRowHeader && matrix.length > 1) {
      const seen = new Map();
      headers = Array.from({ length: maxCols }, (_, i) => {
        const base = (matrix[0][i] || '').trim() || `Column ${i + 1}`;
        const n = seen.get(base) || 0;
        seen.set(base, n + 1);
        return n > 0 ? `${base}_${n + 1}` : base;
      });
      startIdx = 1;
    } else {
      headers = Array.from({ length: maxCols }, (_, i) => `Column ${i + 1}`);
      startIdx = 0;
    }

    const rows = [];
    for (let r = startIdx; r < matrix.length; r++) {
      const arr = matrix[r];
      if (!arr || arr.every(c => !c)) continue;
      const obj = {};
      headers.forEach((h, i) => { obj[h] = arr[i] !== undefined ? arr[i] : ''; });
      rows.push(obj);
    }
    return { headers, rows };
  }

  // ──────────────────────────────────────────────────────────────────────────
  // 1-Click Gemini Web PDF Helper (Zero API Key, Zero Bot/Scraping)
  // ──────────────────────────────────────────────────────────────────────────
  async function copyTextToClipboard(text) {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        return true;
      }
    } catch (_) {}

    // Reliable fallback for non-HTTPS local origins
    try {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.focus();
      ta.select();
      const ok = document.execCommand('copy');
      ta.remove();
      return ok;
    } catch (_) {
      return false;
    }
  }

  function openGeminiPdfHelperModal(context = {}) {
    if (!dom.geminiPdfHelperModal) return;

    const reason = context.reason || 'manual';
    const fileName = context.fileName || '';
    const pageCount = context.pageCount || 0;
    const thumbDataUrl = context.thumbDataUrl || '';

    if (dom.geminiPdfThumbWrap && dom.geminiPdfThumbImg) {
      if (thumbDataUrl) {
        dom.geminiPdfThumbImg.src = thumbDataUrl;
        dom.geminiPdfThumbWrap.classList.remove('hidden');
        if (dom.geminiPdfPageBadge) {
          dom.geminiPdfPageBadge.textContent = pageCount > 0 ? `${pageCount} ទំព័រ` : 'PDF';
        }
      } else {
        dom.geminiPdfThumbWrap.classList.add('hidden');
      }
    }

    if (dom.geminiHelperReasonTitle && dom.geminiHelperReasonDesc) {
      if (reason === 'scanned') {
        dom.geminiHelperReasonTitle.textContent = `📷 ឯកសារ "${fileName}" ជា PDF ស្កេន/រូបភាព (គ្មានអក្សរឱ្យទាញដោយផ្ទាល់)`;
        dom.geminiHelperReasonDesc.textContent = 'សូមប្រើជំនួយ Gemini Web ឥតគិតថ្លៃខាងក្រោម (គ្មាន API Key) ដើម្បីឱ្យ AI អានតារាងភាសាខ្មែរចេញមកស្អាត ១០០% ក្នុង ១០ វិនាទី។';
      } else if (reason === 'encoding') {
        dom.geminiHelperReasonTitle.textContent = `🔤 ជួសជុល PDF ខ្មែរដាច់ជើង ("${fileName}") តាម Gemini Web`;
        dom.geminiHelperReasonDesc.textContent = 'PDF នេះប្រើ Font ចាស់ ឬបំបែកជើងអក្សរខ្មែរ — Gemini Web អាចមើលរូបទំព័រ PDF ហើយសរសេរតារាងខ្មែរត្រឹមត្រូវ ១០០% ជូនបងដោយឥតប្រើ API Key។';
      } else if (reason === 'assist' && fileName) {
        dom.geminiHelperReasonTitle.textContent = `✨ អានតារាងពី "${fileName}" ឱ្យកាន់តែស្អាតតាម Gemini Web`;
        dom.geminiHelperReasonDesc.textContent = 'ប្រើគណនី Google ធម្មតាលើ Gemini Web (គ្មាន API Key / មិនប៉ះពាល់ API Quota) ហើយបិទភ្ជាប់តារាងត្រឡប់មកវិញភ្លាមៗ។';
      } else {
        dom.geminiHelperReasonTitle.textContent = '✨ បំប្លែង PDF ស្កេន ឬ PDF ខ្មែរដាច់ជើង ទៅជាតារាងស្អាត ១០០%';
        dom.geminiHelperReasonDesc.textContent = 'ប្រើគណនី Google ធម្មតារបស់អ្នកលើ Gemini Web — ឥតគិតថ្លៃ មិនប្រើ API Key និងមិនប៉ះពាល់ API Quota ណាទាំងអស់ (ចំណាយពេលប្រហែល ១០ វិនាទី)។';
      }
    }

    if (dom.geminiStep2Hint) {
      if (fileName) {
        dom.geminiStep2Hint.innerHTML = `អូសទម្លាក់ឯកសារ <strong>${escapeHtml(fileName)}</strong> ចូលប្រអប់ Chat របស់ Gemini Web រួចចុច <kbd>Ctrl+V</kbd> ដើម្បីបិទភ្ជាប់ Prompt និងផ្ញើ។ ពេល Gemini បង្ហាញតារាងរួច ចុច <strong>Copy</strong>។`;
      } else {
        dom.geminiStep2Hint.innerHTML = 'អូសទម្លាក់ឯកសារ PDF របស់អ្នកចូលប្រអប់ Chat របស់ Gemini Web រួចចុច <kbd>Ctrl+V</kbd> ដើម្បីបិទភ្ជាប់ Prompt និងផ្ញើ។ ពេល Gemini បង្ហាញតារាងរួច ចុច <strong>Copy</strong>។';
      }
    }

    updateGeminiLivePreview();
    dom.geminiPdfHelperModal.classList.remove('hidden');
    if (window.lucide) lucide.createIcons();
  }

  function closeGeminiPdfHelperModal() {
    if (dom.geminiPdfHelperModal) {
      dom.geminiPdfHelperModal.classList.add('hidden');
    }
  }

  async function handleCopyAndOpenGemini() {
    const prompt = dom.geminiPromptTextarea ? dom.geminiPromptTextarea.value.trim() : '';
    const copied = await copyTextToClipboard(prompt);
    window.open('https://gemini.google.com/app', '_blank', 'noopener');
    if (copied) {
      showToast('បាន Copy Prompt & បើក Gemini Web ហើយ! សូមទម្លាក់ PDF រួចចុច Ctrl+V → Enter', 'success', 5000);
    } else {
      showToast('បានបើក Gemini Web ហើយ — សូម Copy Prompt ពីប្រអប់ខាងក្រោមដោយដៃ', 'warning', 4500);
    }
  }

  async function handleCopyGeminiPromptOnly() {
    const prompt = dom.geminiPromptTextarea ? dom.geminiPromptTextarea.value.trim() : '';
    const copied = await copyTextToClipboard(prompt);
    if (copied) {
      showToast('បាន Copy Prompt ចូល Clipboard រួចរាល់!', 'success', 3000);
    } else {
      showToast('មិនអាច Copy ស្វ័យប្រវត្តិបានទេ សូមជ្រើសរើសរួចចុច Ctrl+C', 'warning', 3500);
    }
  }

  async function handlePasteFromClipboardGemini() {
    if (!dom.geminiResultTextarea) return;
    try {
      if (navigator.clipboard && navigator.clipboard.readText) {
        const text = await navigator.clipboard.readText();
        if (text && text.trim()) {
          dom.geminiResultTextarea.value = text;
          updateGeminiLivePreview();
          showToast('បានបិទភ្ជាប់លទ្ធផលពី Clipboard រួចរាល់!', 'success', 2500);
          return;
        }
        showToast('Clipboard ទទេ — សូម Copy តារាងពី Gemini Web ជាមុនសិន', 'warning', 3000);
        return;
      }
    } catch (_) {}
    dom.geminiResultTextarea.focus();
    showToast('សូមចុច Ctrl+V ក្នុងប្រអប់ខាងក្រោមដើម្បីបិទភ្ជាប់លទ្ធផលពី Gemini', 'info', 3500);
  }

  function updateGeminiLivePreview() {
    if (!dom.geminiParsePreview || !dom.geminiResultTextarea) return;
    const raw = dom.geminiResultTextarea.value || '';
    const firstRowHeader = dom.geminiFirstRowHeader ? dom.geminiFirstRowHeader.checked : true;

    if (!raw.trim()) {
      dom.geminiParsePreview.innerHTML = '<span class="gemini-parse-empty">រង់ចាំការបិទភ្ជាប់លទ្ធផលពី Gemini…</span>';
      if (dom.btnApplyGeminiResult) dom.btnApplyGeminiResult.disabled = true;
      return;
    }

    const parsed = parsePastedData(raw, firstRowHeader);
    if (!parsed || !parsed.rows.length) {
      dom.geminiParsePreview.innerHTML = '<span class="gemini-parse-warn">⚠️ មិនទាន់ស្គាល់ទម្រង់តារាងទេ — សូមពិនិត្យថាអ្នកបាន Copy តារាងពី Gemini ត្រឹមត្រូវ។</span>';
      if (dom.btnApplyGeminiResult) dom.btnApplyGeminiResult.disabled = true;
      return;
    }

    const colPreview = parsed.headers.slice(0, 5).map(h => escapeHtml(h)).join(' • ');
    const moreCols = parsed.headers.length > 5 ? ` (+${parsed.headers.length - 5})` : '';
    const sampleRow = parsed.rows[0];
    const sampleVals = parsed.headers.slice(0, 3).map(h => escapeHtml(sampleRow[h] || '—')).join(' | ');
    dom.geminiParsePreview.innerHTML = `
      <div class="gemini-parse-ok">
        <strong>✅ ស្គាល់តារាងបាន៖ ${parsed.rows.length} ជួរ × ${parsed.headers.length} ជួរឈរ</strong>
        <span>ជួរឈរ៖ ${colPreview}${moreCols} • ជួរទី ១៖ ${sampleVals}</span>
      </div>`;
    if (dom.btnApplyGeminiResult) dom.btnApplyGeminiResult.disabled = false;
  }

  function applyParsedTableRows(parsed, { mode = 'replace', autoGroup = false } = {}) {
    let finalRows = parsed.rows;
    if (autoGroup) {
      finalRows = groupDuplicateRecords(finalRows, parsed.headers);
    }

    mutateState(() => {
      if (mode === 'append' && state.excelHeaders.length && state.excelRows.length) {
        const mergedHeaders = [...state.excelHeaders];
        const usePositional = !parsed.headers.some(h => state.excelHeaders.includes(h));
        if (!usePositional) {
          parsed.headers.forEach(h => { if (!mergedHeaders.includes(h)) mergedHeaders.push(h); });
        }
        const startLen = state.excelRows.length;
        finalRows.forEach(r => {
          const obj = {};
          mergedHeaders.forEach((h, idx) => {
            if (usePositional) {
              const pCol = parsed.headers[idx];
              obj[h] = pCol ? (r[pCol] ?? '') : '';
            } else {
              obj[h] = r[h] ?? '';
            }
          });
          state.excelRows.push(obj);
        });
        state.excelHeaders = mergedHeaders;
        if (!state.selectedRowIndices) state.selectedRowIndices = new Set();
        for (let i = startLen; i < state.excelRows.length; i++) state.selectedRowIndices.add(i);
      } else {
        const prevHeaders = [...(state.excelHeaders || [])];
        state.excelHeaders = parsed.headers;
        state.excelRows = finalRows;
        state.selectedRowIndices = new Set(finalRows.map((_, i) => i));
        state.currentRecordIndex = 0;
        state.ticketFilter = 'all';
        state.modalTabFilter = 'all';
        state.modalSearchQuery = '';
        if (dom.modalSearchInput) dom.modalSearchInput.value = '';
        autoMapPlaceholders(parsed.headers, prevHeaders);
      }
      state.hasCustomExcel = true;
    }, { recordHistory: true, dataUI: false, render: false, save: true, wizard: true });

    dom.excelStatusBadge.textContent = `${state.excelRows.length} Records`;
    dom.excelStatusBadge.classList.add('active');

    syncFilterControlsUI();
    updateMergeFieldsList();
    updatePhotoColumnOptions();
    updateInspectorForm();
    renderLayersList();
    renderExcelTableModal();
    updateRecordDropdown();
    setMode('preview');

    return finalRows.length;
  }

  function handleApplyGeminiResult() {
    const raw = dom.geminiResultTextarea ? dom.geminiResultTextarea.value : '';
    if (!raw.trim()) {
      showToast('សូមបិទភ្ជាប់លទ្ធផលតារាងពី Gemini ជាមុនសិន!', 'warning');
      return;
    }
    const firstRowHeader = dom.geminiFirstRowHeader ? dom.geminiFirstRowHeader.checked : true;
    const autoGroup = dom.geminiAutoGroupOption ? dom.geminiAutoGroupOption.checked : false;
    const mode = dom.geminiImportMode ? dom.geminiImportMode.value : 'replace';

    const parsed = parsePastedData(raw, firstRowHeader);
    if (!parsed || !parsed.rows.length) {
      showToast('មិនអាចបំបែកតារាងបានទេ សូមពិនិត្យលទ្ធផលម្តងទៀត!', 'warning');
      return;
    }

    const appliedCount = applyParsedTableRows(parsed, { mode, autoGroup });
    if (dom.geminiResultTextarea) dom.geminiResultTextarea.value = '';
    updateGeminiLivePreview();
    closeGeminiPdfHelperModal();
    showToast(
      `បានបញ្ចូលទិន្នន័យពី Gemini Web ចំនួន ${appliedCount} ជួរ (${parsed.headers.length} ជួរឈរ) រួចរាល់!`,
      'success',
      4200
    );
  }

  function handleApplyQuickPaste() {
    const rawText = dom.quickPasteTextarea ? dom.quickPasteTextarea.value : '';
    if (!rawText.trim()) {
      showToast('សូម Paste ទិន្នន័យចូលប្រអប់ជាមុនសិន!', 'warning');
      return;
    }
    const firstRowHeader = dom.qpFirstRowHeader ? dom.qpFirstRowHeader.checked : true;
    const mode = dom.qpImportMode ? dom.qpImportMode.value : 'replace';

    const parsed = parsePastedData(rawText, firstRowHeader);
    if (!parsed || !parsed.rows.length) {
      showToast('មិនអាចបំបែកទិន្នន័យបានទេ សូមពិនិត្យទម្រង់ម្តងទៀត!', 'warning');
      return;
    }

    mutateState(() => {
      if (mode === 'append' && state.excelHeaders.length && state.excelRows.length) {
        // Merge headers cleanly and append rows
        const mergedHeaders = [...state.excelHeaders];
        const usePositional = !parsed.headers.some(h => state.excelHeaders.includes(h));
        if (!usePositional) {
          parsed.headers.forEach(h => { if (!mergedHeaders.includes(h)) mergedHeaders.push(h); });
        }
        const startLen = state.excelRows.length;
        parsed.rows.forEach(r => {
          const obj = {};
          mergedHeaders.forEach((h, idx) => {
            if (usePositional) {
              const pCol = parsed.headers[idx];
              obj[h] = pCol ? (r[pCol] ?? '') : '';
            } else {
              obj[h] = r[h] ?? '';
            }
          });
          state.excelRows.push(obj);
        });
        state.excelHeaders = mergedHeaders;
        if (!state.selectedRowIndices) state.selectedRowIndices = new Set();
        for (let i = startLen; i < state.excelRows.length; i++) state.selectedRowIndices.add(i);
      } else {
        const prevHeaders = [...(state.excelHeaders || [])];
        state.excelHeaders = parsed.headers;
        state.excelRows = parsed.rows;
        state.selectedRowIndices = new Set(parsed.rows.map((_, i) => i));
        state.currentRecordIndex = 0;
        state.ticketFilter = 'all';
        state.modalTabFilter = 'all';
        state.modalSearchQuery = '';
        if (dom.modalSearchInput) dom.modalSearchInput.value = '';
        autoMapPlaceholders(parsed.headers, prevHeaders);
      }
      state.hasCustomExcel = true;
    }, { recordHistory: true, dataUI: false, render: false, save: true, wizard: true });

    dom.excelStatusBadge.textContent = `${state.excelRows.length} Records`;
    dom.excelStatusBadge.classList.add('active');
    if (dom.quickPastePanel) dom.quickPastePanel.classList.add('hidden');
    if (dom.quickPasteTextarea) dom.quickPasteTextarea.value = '';

    syncFilterControlsUI();
    updateMergeFieldsList();
    updatePhotoColumnOptions();
    updateInspectorForm();
    renderLayersList();
    renderExcelTableModal();
    updateRecordDropdown();
    setMode('preview');

    showToast(`បញ្ចូលទិន្នន័យ Paste បានជោគជ័យ (${parsed.rows.length} ជួរ)!`, 'success', 3500);
  }

  function updateCountsUI() {
    let singleCount = 0;
    let multipleCount = 0;
    const countsMap = buildPersonTicketCountsMap();
    const { nameHeader } = detectNameAndTicketHeaders(state.excelHeaders);

    state.excelRows.forEach((row, i) => {
      const rawName = normalizeName(row[nameHeader]);
      const key = rawName ? rawName.toLowerCase() : `row_${i}`;
      const totalT = countsMap.get(key) || getRecordTicketCount(row, state.excelHeaders);
      if (totalT > 1) multipleCount++; else singleCount++;
    });

    const totalCount = state.excelRows.length;
    const selCount   = state.selectedRowIndices ? state.selectedRowIndices.size : totalCount;

    if (dom.modalCountAll)      dom.modalCountAll.textContent      = String(totalCount);
    if (dom.modalCountSelected) dom.modalCountSelected.textContent = String(selCount);
    if (dom.modalCountSingle)   dom.modalCountSingle.textContent   = String(singleCount);
    if (dom.modalCountMultiple) dom.modalCountMultiple.textContent = String(multipleCount);

    if (dom.sideCountAll)      dom.sideCountAll.textContent      = String(totalCount);
    if (dom.sideCountSelected) dom.sideCountSelected.textContent = String(selCount);
    if (dom.sideCountSingle)   dom.sideCountSingle.textContent   = String(singleCount);
    if (dom.sideCountMultiple) dom.sideCountMultiple.textContent = String(multipleCount);

    const selectedBadge = document.getElementById('selectedCountBadge');
    if (selectedBadge) {
      selectedBadge.textContent = `ជ្រើសរើស ${selCount} / ${totalCount}`;
    }
  }

  function renderExcelTableModal() {
    if (!state.excelRows.length) {
      dom.excelTableContainer.innerHTML = '<p class="empty-hint" style="text-align:center;padding:24px;">មិនទាន់មានទិន្នន័យ Excel — ចុច "បន្ថែមជួរថ្មី" ឬ Upload Excel</p>';
      updateCountsUI();
      updateRecordDropdown();
      return;
    }

    if (!state.selectedRowIndices) {
      state.selectedRowIndices = new Set(state.excelRows.map((_, i) => i));
    }

    updateCountsUI();

    const masterCb = document.getElementById('modalMasterSelectAll');
    if (masterCb) {
      masterCb.checked = state.selectedRowIndices.size === state.excelRows.length && state.excelRows.length > 0;
    }

    const query = (state.modalSearchQuery || '').toLowerCase().trim();
    const tabFilter = state.modalTabFilter || 'all';

    const filteredByTab = getFilteredRecords(tabFilter);
    const visibleRows = filteredByTab.filter(item => {
      if (!query) return true;
      const rowText = Object.values(item.row).join(' ').toLowerCase();
      return rowText.includes(query) || toLatinDigits(rowText).includes(toLatinDigits(query));
    });

    if (!visibleRows.length) {
      dom.excelTableContainer.innerHTML = '<p class="empty-hint" style="text-align:center;padding:24px;">មិនមានទិន្នន័យត្រូវនឹងការ Filter/ស្វែងរកនេះទេ</p>';
      updateRecordDropdown();
      return;
    }

    const allVisibleChecked = visibleRows.every(v => state.selectedRowIndices.has(v.originalIndex));

    let html = '<table class="data-table"><thead><tr>';
    html += `<th style="width:40px;text-align:center;"><input type="checkbox" id="modalTableThSelectAll" ${allVisibleChecked ? 'checked' : ''} style="accent-color:var(--gold);width:15px;height:15px;cursor:pointer;"></th>`;
    html += '<th style="width:52px;">#</th>';
    state.excelHeaders.forEach(h => { html += `<th>${escapeHtml(h)}</th>`; });
    html += '<th style="text-align:center;width:130px;">សកម្មភាព</th></tr></thead><tbody>';

    visibleRows.forEach(item => {
      const isCurrent = item.originalIndex === state.currentRecordIndex;
      const isChecked = state.selectedRowIndices.has(item.originalIndex);

      html += `<tr style="${isCurrent ? 'background:rgba(217,119,6,0.16);' : (isChecked ? '' : 'opacity:0.5;')}">
        <td style="text-align:center;">
          <input type="checkbox" class="row-select-cb" data-index="${item.originalIndex}" ${isChecked ? 'checked' : ''} style="accent-color:var(--gold);width:15px;height:15px;cursor:pointer;">
        </td>
        <td>${item.originalIndex + 1}</td>`;

      state.excelHeaders.forEach(h => {
        const val = String(item.row[h] ?? '');
        html += `<td class="editable-cell" contenteditable="true" data-row="${item.originalIndex}" data-col="${escapeHtml(h)}">${escapeHtml(val)}</td>`;
      });

      html += `<td class="row-actions-cell">
        <button type="button" class="btn btn-secondary btn-sm-preview" data-index="${item.originalIndex}" style="padding:3px 8px;font-size:0.74rem;" title="មើល Poster នៃជួរនេះ">
          <i data-lucide="eye" style="width:12px;height:12px"></i> Preview
        </button>
        <button type="button" class="btn-icon btn-sm-delete-row" data-index="${item.originalIndex}" style="width:24px;height:24px;color:var(--red);" title="លុបជួរនេះ">
          <i data-lucide="trash-2" style="width:12px;height:12px"></i>
        </button>
      </td></tr>`;
    });

    html += '</tbody></table>';
    dom.excelTableContainer.innerHTML = html;
    if (window.lucide) lucide.createIcons();

    // Master Select All
    if (masterCb) {
      masterCb.onchange = e => {
        if (e.target.checked) {
          state.excelRows.forEach((_, i) => state.selectedRowIndices.add(i));
        } else {
          state.selectedRowIndices.clear();
        }
        renderExcelTableModal();
        scheduleSaveState();
      };
    }

    // Header TH checkbox (visible rows)
    const thCb = document.getElementById('modalTableThSelectAll');
    if (thCb) {
      thCb.onchange = e => {
        visibleRows.forEach(v => {
          if (e.target.checked) state.selectedRowIndices.add(v.originalIndex);
          else state.selectedRowIndices.delete(v.originalIndex);
        });
        renderExcelTableModal();
        scheduleSaveState();
      };
    }

    // Row checkboxes
    dom.excelTableContainer.querySelectorAll('.row-select-cb').forEach(cb => {
      cb.onchange = e => {
        const idx = parseInt(e.target.getAttribute('data-index'), 10);
        if (e.target.checked) state.selectedRowIndices.add(idx);
        else state.selectedRowIndices.delete(idx);
        renderExcelTableModal();
        scheduleSaveState();
      };
    });

    // Inline cell editing
    dom.excelTableContainer.querySelectorAll('td.editable-cell').forEach(td => {
      td.addEventListener('keydown', e => {
        if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          td.blur();
        }
      });
      td.addEventListener('blur', () => {
        const rIdx = parseInt(td.getAttribute('data-row'), 10);
        const col  = td.getAttribute('data-col');
        const nextVal = td.textContent.trim();
        if (!isNaN(rIdx) && state.excelRows[rIdx] && state.excelRows[rIdx][col] !== nextVal) {
          mutateState(() => {
            state.excelRows[rIdx][col] = nextVal;
          }, { recordHistory: true, render: true, save: true, wizard: false });
          updateCountsUI();
          updateRecordDropdown();
        }
      });
    });

    // Range selection
    const btnRange   = document.getElementById('btnApplyRangeSelect');
    const inputRange = document.getElementById('quickSelectRangeInput');
    if (btnRange && inputRange) {
      btnRange.onclick = () => {
        const rawVal = inputRange.value.trim();
        if (!rawVal) return;
        const latinVal = toLatinDigits(rawVal);

        const targetIndices = new Set();
        const parts = latinVal.split(/[,;\s]+/).filter(Boolean);

        parts.forEach(part => {
          const rangeMatch = part.match(/^(\d+)[\-\u2013\u2014](\d+)$/);
          if (rangeMatch) {
            const start = parseInt(rangeMatch[1], 10) - 1;
            const end   = parseInt(rangeMatch[2], 10) - 1;
            const min   = Math.max(0, Math.min(start, end));
            const max   = Math.min(state.excelRows.length - 1, Math.max(start, end));
            for (let i = min; i <= max; i++) targetIndices.add(i);
          } else if (/^\d+$/.test(part)) {
            const idx = parseInt(part, 10) - 1;
            if (idx >= 0 && idx < state.excelRows.length) targetIndices.add(idx);
          }
        });

        if (targetIndices.size > 0) {
          state.selectedRowIndices = targetIndices;
          renderExcelTableModal();
          scheduleSaveState();
          showToast(`បានជ្រើសរើស ${targetIndices.size} ជួរតាម Range`, 'success', 2000);
        } else {
          showToast('មិនអាចរកឃើញលេខជួរដែលបានបញ្ចូលទេ! (ឧ. 1-10, 15)', 'warning');
        }
      };
    }

    // Preview button per row
    dom.excelTableContainer.querySelectorAll('.btn-sm-preview').forEach(btn => {
      btn.addEventListener('click', e => {
        const idx = parseInt(e.currentTarget.getAttribute('data-index'), 10);
        if (!isNaN(idx)) {
          state.currentRecordIndex = idx;
          setMode('preview');
          dom.dataModal.classList.add('hidden');
        }
      });
    });

    // Delete row button
    dom.excelTableContainer.querySelectorAll('.btn-sm-delete-row').forEach(btn => {
      btn.addEventListener('click', e => {
        const idx = parseInt(e.currentTarget.getAttribute('data-index'), 10);
        if (isNaN(idx)) return;
        mutateState(() => {
          state.excelRows.splice(idx, 1);
          const nextSelected = new Set();
          state.selectedRowIndices.forEach(sIdx => {
            if (sIdx < idx) nextSelected.add(sIdx);
            else if (sIdx > idx) nextSelected.add(sIdx - 1);
          });
          state.selectedRowIndices = nextSelected;
          state.currentRecordIndex = Math.min(state.currentRecordIndex, Math.max(0, state.excelRows.length - 1));
        }, { recordHistory: true, dataUI: true, render: true, save: true });
        dom.excelStatusBadge.textContent = `${state.excelRows.length} Records`;
      });
    });

    updateRecordDropdown();
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Custom Filename Generator (with PNG/JPG extension & Duplicate Guard)
  // ──────────────────────────────────────────────────────────────────────────
  function generateExportFilename(row, index, headers, format = 'png') {
    const currentHeaders = headers || state.excelHeaders;
    const { nameHeader, ticketHeader } = detectNameAndTicketHeaders(currentHeaders);

    const rawName  = String((row && row[nameHeader]) || (row && Object.values(row)[0]) || `poster_${index + 1}`).trim();
    const safeName = rawName.replace(/[\\/:*?"<>|]/g, '_');

    const rawTicket  = ticketHeader && row ? String(row[ticketHeader] || '').trim() : '';
    const safeTicket = rawTicket.replace(/[\\/:*?"<>|]/g, '_');

    const paddedIndex = String(index + 1).padStart(3, '0');
    const preset = state.exportFilenamePreset || 'index_name';
    const ext = format === 'jpeg' ? '.jpg' : '.png';

    let base = '';
    if (preset === 'name_only') {
      base = safeName || `poster_${paddedIndex}`;
    } else if (preset === 'name_ticket') {
      base = safeTicket ? `${safeName}_${safeTicket}` : safeName;
    } else if (preset === 'custom') {
      let pattern = state.exportFilenameCustomPattern || 'poster_{{ Index }}_{{ Name }}';
      pattern = pattern.replace(/\{\{\s*Index\s*\}\}/gi, paddedIndex);
      pattern = pattern.replace(/\{\{\s*Name\s*\}\}/gi, safeName);
      pattern = pattern.replace(/\{\{\s*Ticket\s*\}\}/gi, safeTicket);
      pattern = pattern.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (_, col) => {
        const val = row ? row[col.trim()] : undefined;
        return val !== undefined ? String(val).replace(/[\\/:*?"<>|]/g, '_') : '';
      });
      base = pattern.trim().replace(/[\\/:*?"<>|]/g, '_') || `poster_${paddedIndex}`;
    } else {
      base = `poster_${paddedIndex}_${safeName}`;
    }

    base = base.replace(/\.(png|jpe?g)$/i, '');
    return base + ext;
  }

  function makeUniqueFilename(filename, usedMap) {
    const key = filename.toLowerCase();
    const count = usedMap.get(key) || 0;
    usedMap.set(key, count + 1);
    if (count === 0) return filename;
    return filename.replace(/(\.[^.]+)$/, `_${count + 1}$1`);
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Export Modal (Step 1: Setup & Preview -> Step 2: Live Batch Rendering)
  // ──────────────────────────────────────────────────────────────────────────
  function openExportModal(filteredOnly = false) {
    state.pendingExportFilteredOnly = !!filteredOnly;

    let exportTargetRows = [];
    let zipFilename = 'Posters_Export.zip';
    let scopeLabel = '';

    if (!state.excelRows.length) {
      exportTargetRows = [null]; // Single blank/template export
      scopeLabel = 'Export ផ្ទាំង Template បច្ចុប្បន្ន (១ សន្លឹក)';
    } else {
      if (!state.selectedRowIndices) {
        state.selectedRowIndices = new Set(state.excelRows.map((_, i) => i));
      }
      if (state.selectedRowIndices.size === 0) {
        showToast('សូមជ្រើសរើស (Check) យ៉ាងហោចណាស់ 1 Record ជាមុនសិន!', 'warning');
        return;
      }

      const activeFilter = filteredOnly
        ? (state.modalTabFilter !== 'all' ? state.modalTabFilter : state.ticketFilter)
        : state.ticketFilter;

      let items = getFilteredRecords(activeFilter);

      // Apply search query ONLY when explicitly exporting from the Data Modal
      if (filteredOnly) {
        const query = (state.modalSearchQuery || '').toLowerCase().trim();
        if (query) {
          items = items.filter(item => {
            const rowText = Object.values(item.row).join(' ').toLowerCase();
            return rowText.includes(query) || toLatinDigits(rowText).includes(toLatinDigits(query));
          });
        }
      }

      const selectedItems = items.filter(item => state.selectedRowIndices.has(item.originalIndex));
      exportTargetRows = selectedItems.map(item => item.row);

      if (!exportTargetRows.length) {
        showToast('គ្មានទិន្នន័យដែលបានជ្រើសរើសសម្រាប់ Export ក្នុង Filter នេះទេ!', 'warning');
        return;
      }

      const filterNames = {
        all: 'ទាំងអស់',
        selected: 'បានជ្រើសរើស',
        single: 'សំបុត្រទោល',
        multiple: 'សំបុត្រច្រើន'
      };
      const tag = activeFilter === 'single' ? 'Single' : (activeFilter === 'multiple' ? 'Multiple' : (activeFilter === 'selected' ? 'Selected' : 'All'));
      zipFilename = `Posters_${tag}_${exportTargetRows.length}.zip`;
      scopeLabel = `Filter: ${filterNames[activeFilter] || activeFilter} • ជ្រើសរើស ${exportTargetRows.length} / ${state.excelRows.length} Records`;
    }

    state.pendingExportRows = exportTargetRows;
    state.pendingExportZipName = zipFilename;

    // Populate Config Modal UI
    if (dom.exportModalTitle) {
      dom.exportModalTitle.innerHTML = `<i data-lucide="download-cloud"></i> Export Posters`;
    }
    if (dom.exportSummaryCount) {
      dom.exportSummaryCount.textContent = `${exportTargetRows.length} Poster${exportTargetRows.length > 1 ? 's' : ''}`;
    }
    if (dom.exportSummaryScope) {
      dom.exportSummaryScope.textContent = scopeLabel;
    }
    if (dom.exportPackageGroup) {
      dom.exportPackageGroup.classList.toggle('hidden', exportTargetRows.length <= 1);
    }

    syncFilenamePresetUI();

    dom.exportConfigStep.classList.remove('hidden');
    dom.exportProgressStep.classList.add('hidden');
    dom.exportModal.classList.remove('hidden');
    if (window.lucide) lucide.createIcons();
  }

  async function preloadRowPhotos(row) {
    const tasks = [];
    state.elements.forEach(el => {
      if (el.type === 'photoFrame') {
        const src = resolvePhotoSrcForElement(el, row);
        if (src) tasks.push(preloadImageAsync(src));
      }
    });
    if (tasks.length) await Promise.all(tasks);
  }

  function computeA4Grid(perPage, orientation, cardW, cardH) {
    const isCardLandscape = cardW >= cardH;
    let orient = orientation;
    if (orient === 'auto') {
      if (perPage === 1)      orient = isCardLandscape ? 'landscape' : 'portrait';
      else if (perPage === 2) orient = isCardLandscape ? 'portrait'  : 'landscape';
      else if (perPage === 4) orient = isCardLandscape ? 'landscape' : 'portrait';
      else                    orient = 'portrait';
    }

    const isPageLandscape = orient === 'landscape';
    let cols = 1, rows = 1;
    if (perPage === 1)       { cols = 1; rows = 1; }
    else if (perPage === 2)  { cols = isPageLandscape ? 2 : 1; rows = isPageLandscape ? 1 : 2; }
    else if (perPage === 4)  { cols = 2; rows = 2; }
    else if (perPage === 6)  { cols = isPageLandscape ? 3 : 2; rows = isPageLandscape ? 2 : 3; }
    else if (perPage === 8)  { cols = isPageLandscape ? 4 : 2; rows = isPageLandscape ? 2 : 4; }
    else if (perPage === 9)  { cols = 3; rows = 3; }
    else if (perPage === 10) { cols = isPageLandscape ? 5 : 2; rows = isPageLandscape ? 2 : 5; }

    return {
      orient,
      pageW: isPageLandscape ? 297 : 210,
      pageH: isPageLandscape ? 210 : 297,
      cols,
      rows
    };
  }

  function drawPdfCropMarks(doc, x, y, w, h) {
    const len = 3.2;
    const off = 1.0;
    doc.setDrawColor(145, 145, 145);
    doc.setLineWidth(0.2);

    // Top-left
    doc.line(x - off - len, y, x - off, y);
    doc.line(x, y - off - len, x, y - off);
    // Top-right
    doc.line(x + w + off, y, x + w + off + len, y);
    doc.line(x + w, y - off - len, x + w, y - off);
    // Bottom-left
    doc.line(x - off - len, y + h, x - off, y + h);
    doc.line(x, y + h + off, x, y + h + off + len);
    // Bottom-right
    doc.line(x + w + off, y + h, x + w + off + len, y + h);
    doc.line(x + w, y + h + off, x + w, y + h + off + len);
  }

  async function runBatchExport() {
    const exportTargetRows = state.pendingExportRows || [];
    if (!exportTargetRows.length) return;

    const total = exportTargetRows.length;
    const isPdf = state.exportFormat === 'pdf_a4';
    const format = state.exportFormat === 'jpeg' ? 'jpeg' : 'png';
    const mimeType = format === 'jpeg' ? 'image/jpeg' : 'image/png';
    const quality = format === 'jpeg' ? 0.92 : 0.95;
    const isZip = !isPdf && total > 1 && state.exportPackageMode !== 'individual';

    if (isPdf && (!window.jspdf || !window.jspdf.jsPDF)) {
      showToast('Library បង្កើត PDF មិនទាន់ផ្ទុកបានទេ សូមពិនិត្យ Internet រួចសាកល្បងម្តងទៀត!', 'error', 4500);
      return;
    }

    state.cancelExport = false;
    state.isExportRunning = true;

    dom.exportConfigStep.classList.add('hidden');
    dom.exportProgressStep.classList.remove('hidden');
    dom.exportProgressBar.style.width = '0%';

    if (dom.exportModalTitle) {
      dom.exportModalTitle.innerHTML = isPdf
        ? `<i data-lucide="printer"></i> Building A4 Print PDF (${total} cards)…`
        : (isZip
          ? `<i data-lucide="package-check"></i> Packaging ${total} Posters (ZIP)…`
          : `<i data-lucide="download"></i> Downloading ${total} Poster${total > 1 ? 's' : ''}…`);
      if (window.lucide) lucide.createIcons();
    }

    const off = document.createElement('canvas');
    off.width  = state.templateWidth;
    off.height = state.templateHeight;
    const offCtx = off.getContext('2d');

    const usedFilenames = new Map();

    try {
      if (isPdf) {
        const perPage = Math.max(1, state.pdfPerPage || 1);
        const margin  = Math.max(0, Math.min(25, state.pdfMarginMm ?? 8));
        const gap     = perPage > 1 ? Math.max(0, Math.min(20, state.pdfGapMm ?? 4)) : 0;
        const grid    = computeA4Grid(perPage, state.pdfOrientation || 'auto', state.templateWidth, state.templateHeight);

        const { jsPDF } = window.jspdf;
        const doc = new jsPDF({
          orientation: grid.orient,
          unit: 'mm',
          format: 'a4',
          compress: true
        });

        const availW = Math.max(20, grid.pageW - margin * 2 - gap * (grid.cols - 1));
        const availH = Math.max(20, grid.pageH - margin * 2 - gap * (grid.rows - 1));
        const cellW  = availW / grid.cols;
        const cellH  = availH / grid.rows;

        const aspect = state.templateWidth / state.templateHeight;
        let drawW = cellW;
        let drawH = drawW / aspect;
        if (drawH > cellH) {
          drawH = cellH;
          drawW = drawH * aspect;
        }

        const totalPages = Math.max(1, Math.ceil(total / perPage));

        for (let i = 0; i < total; i++) {
          if (state.cancelExport) break;
          const slot = i % perPage;
          if (i > 0 && slot === 0) doc.addPage('a4', grid.orient);

          const colIdx = slot % grid.cols;
          const rowIdx = Math.floor(slot / grid.cols);
          const cellX  = margin + colIdx * (cellW + gap);
          const cellY  = margin + rowIdx * (cellH + gap);
          const imgX   = cellX + (cellW - drawW) / 2;
          const imgY   = cellY + (cellH - drawH) / 2;

          const row = exportTargetRows[i];
          await preloadRowPhotos(row);
          renderCanvas(offCtx, row, true);

          const imgData = off.toDataURL('image/jpeg', 0.94);
          doc.addImage(imgData, 'JPEG', imgX, imgY, drawW, drawH, undefined, 'FAST');

          if (state.pdfCutMarks !== false) {
            drawPdfCropMarks(doc, imgX, imgY, drawW, drawH);
          }

          const pct = Math.round(((i + 1) / total) * 100);
          dom.exportProgressBar.style.width = pct + '%';
          dom.exportStatusText.textContent = `កំពុងដាក់សន្លឹកទី ${i + 1} / ${total} លើទំព័រ A4 (${Math.floor(i / perPage) + 1}/${totalPages})…`;
          await new Promise(r => setTimeout(r, 12));
        }

        if (!state.cancelExport) {
          dom.exportStatusText.textContent = 'កំពុងបង្កើតឯកសារ PDF A4…';
          const pdfFilename = `Posters_A4_Print_${total}cards_${totalPages}p.pdf`;
          doc.save(pdfFilename);
          state.hasExportedOnce = true;
          updateStepWizard();
          scheduleSaveState();
          showToast(`Export PDF ព្រីន A4 ជោគជ័យ (${total} សន្លឹក / ${totalPages} ទំព័រ A4)!`, 'success', 4200);
        }
      } else if (isZip) {
        const zip = new JSZip();
        for (let i = 0; i < total; i++) {
          if (state.cancelExport) break;
          const row = exportTargetRows[i];
          await preloadRowPhotos(row);
          renderCanvas(offCtx, row, format === 'jpeg');

          const blob = await new Promise(res => off.toBlob(res, mimeType, quality));
          const rawFilename = row
            ? generateExportFilename(row, i, state.excelHeaders, format)
            : `poster_template.${format === 'jpeg' ? 'jpg' : 'png'}`;
          const filename = makeUniqueFilename(rawFilename, usedFilenames);
          zip.file(filename, blob);

          const pct = Math.round(((i + 1) / total) * 100);
          dom.exportProgressBar.style.width = pct + '%';
          dom.exportStatusText.textContent = `កំពុងបង្កើត Poster ${i + 1} / ${total} (${filename})…`;
          await new Promise(r => setTimeout(r, 10));
        }

        if (!state.cancelExport) {
          dom.exportStatusText.textContent = 'កំពុងបង្ហាប់ឯកសារ ZIP…';
          const content = await zip.generateAsync({ type: 'blob' });
          saveAs(content, state.pendingExportZipName || 'Posters_Export.zip');
          state.hasExportedOnce = true;
          updateStepWizard();
          scheduleSaveState();
          showToast(`Export ZIP ជោគជ័យ (${total} Posters)!`, 'success', 4000);
        }
      } else {
        for (let i = 0; i < total; i++) {
          if (state.cancelExport) break;
          const row = exportTargetRows[i];
          await preloadRowPhotos(row);
          renderCanvas(offCtx, row, format === 'jpeg');

          const blob = await new Promise(res => off.toBlob(res, mimeType, quality));
          const rawFilename = row
            ? generateExportFilename(row, i, state.excelHeaders, format)
            : `poster_template.${format === 'jpeg' ? 'jpg' : 'png'}`;
          const filename = makeUniqueFilename(rawFilename, usedFilenames);
          saveAs(blob, filename);

          const pct = Math.round(((i + 1) / total) * 100);
          dom.exportProgressBar.style.width = pct + '%';
          dom.exportStatusText.textContent = `កំពុង Download រូបទី ${i + 1} / ${total} (${filename})…`;
          if (total > 1) await new Promise(r => setTimeout(r, 180));
        }

        if (!state.cancelExport) {
          state.hasExportedOnce = true;
          updateStepWizard();
          scheduleSaveState();
          showToast(`Export រូបភាពជោគជ័យ (${total} Poster${total > 1 ? 's' : ''})!`, 'success', 3500);
        }
      }
    } catch (err) {
      console.error('[Export] Failed:', err);
      showToast('មានបញ្ហាក្នុងការ Export: ' + err.message, 'error', 4500);
    } finally {
      state.isExportRunning = false;
      dom.exportModal.classList.add('hidden');
    }
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Poster ➜ FB AutoPoster Bridge (cross-tab postMessage — images only, 1 poster = 1 Post)
  // ──────────────────────────────────────────────────────────────────────────
  const AUTOPOSTER_WINDOW_NAME = 'bpg_fb_autoposter';

  function getAutoPosterUrl() {
    const host = location.hostname;
    if (host === 'localhost' || host === '127.0.0.1') return `http://${host}:9090/`;
    return 'https://bulk-post.vercel.app/';
  }

  // Must run synchronously inside the click handler (popup-blocker safe).
  // Reuses an already-open AutoPoster tab without reloading it when possible.
  function openAutoPosterWindow(url) {
    let win = null;
    try { win = window.open('', AUTOPOSTER_WINDOW_NAME); } catch (_) { win = null; }
    if (!win) return null;
    let isBlank = false;
    try { isBlank = !win.location.href || win.location.href === 'about:blank'; } catch (_) { isBlank = false; }
    if (isBlank) {
      try { win.location.href = url; } catch (_) { return window.open(url, AUTOPOSTER_WINDOW_NAME); }
    }
    return win;
  }

  function createAutoPosterChannel(win, origin) {
    const waiters = [];
    const onMessage = (e) => {
      if (e.source !== win || e.origin !== origin) return;
      const d = e.data;
      if (!d || d.bpgBridge !== 1) return;
      for (let i = waiters.length - 1; i >= 0; i--) {
        if (waiters[i].match(d)) {
          const w = waiters.splice(i, 1)[0];
          clearTimeout(w.timer);
          w.resolve(d);
        }
      }
    };
    window.addEventListener('message', onMessage);
    return {
      send(msg) {
        try { win.postMessage({ bpgBridge: 1, ...msg }, origin); } catch (_) { /* target not loaded yet */ }
      },
      waitFor(match, timeoutMs) {
        return new Promise((resolve, reject) => {
          const w = { match, resolve };
          w.timer = setTimeout(() => {
            const idx = waiters.indexOf(w);
            if (idx >= 0) waiters.splice(idx, 1);
            reject(new Error('timeout'));
          }, timeoutMs);
          waiters.push(w);
        });
      },
      close() {
        window.removeEventListener('message', onMessage);
        waiters.forEach(w => clearTimeout(w.timer));
        waiters.length = 0;
      }
    };
  }

  async function waitForAutoPosterReady(win, channel, url) {
    const startedAt = Date.now();
    let renavigated = false;
    while (Date.now() - startedAt < 45000) {
      if (state.cancelExport) throw new Error('cancelled');
      if (win.closed) throw new Error('closed');
      channel.send({ type: 'PING' });
      try {
        await channel.waitFor(d => d.type === 'READY', 700);
        return;
      } catch (_) { /* keep pinging */ }
      // Reused tab may have navigated elsewhere — reload AutoPoster once
      if (!renavigated && Date.now() - startedAt > 10000) {
        renavigated = true;
        try { win.location.href = url; } catch (_) {}
      }
    }
    throw new Error('timeout');
  }

  async function sendPostersToAutoPoster() {
    const rows = state.pendingExportRows || [];
    if (!rows.length || state.isExportRunning) return;

    const url = getAutoPosterUrl();
    const origin = new URL(url).origin;
    const win = openAutoPosterWindow(url);
    if (!win) {
      showToast('Browser បានបិទ Popup — សូមអនុញ្ញាត Popup សម្រាប់គេហទំព័រនេះ រួចចុចម្តងទៀត!', 'error', 5000);
      return;
    }

    const total = rows.length;
    const sessionId = 'bpg_' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
    const channel = createAutoPosterChannel(win, origin);

    state.cancelExport = false;
    state.isExportRunning = true;
    dom.exportConfigStep.classList.add('hidden');
    dom.exportProgressStep.classList.remove('hidden');
    dom.exportProgressBar.style.width = '0%';
    if (dom.exportModalTitle) {
      dom.exportModalTitle.innerHTML = `<i data-lucide="send"></i> បាញ់ ${total} Poster${total > 1 ? 's' : ''} ទៅ FB AutoPoster…`;
      if (window.lucide) lucide.createIcons();
    }
    dom.exportStatusText.textContent = 'កំពុងបើក FB AutoPoster និងរង់ចាំការតភ្ជាប់…';

    let batchStarted = false;
    try {
      await waitForAutoPosterReady(win, channel, url);

      const bridgeHeaders = Array.isArray(state.excelHeaders) ? state.excelHeaders.map(h => String(h)) : [];
      const { nameHeader: bridgeNameHeader } = detectNameAndTicketHeaders(bridgeHeaders);
      channel.send({ type: 'BATCH_START', sessionId, total, headers: bridgeHeaders, nameHeader: bridgeNameHeader || '' });
      batchStarted = true;

      const off = document.createElement('canvas');
      off.width  = state.templateWidth;
      off.height = state.templateHeight;
      const offCtx = off.getContext('2d');

      for (let i = 0; i < total; i++) {
        if (state.cancelExport) throw new Error('cancelled');
        if (win.closed) throw new Error('closed');

        const row = rows[i];
        await preloadRowPhotos(row);
        renderCanvas(offCtx, row, true);
        const blob = await new Promise(res => off.toBlob(res, 'image/jpeg', 0.95));
        if (!blob) throw new Error('render_failed');
        const name = row
          ? generateExportFilename(row, i, state.excelHeaders, 'jpeg')
          : 'poster_template.jpg';

        const ackPromise = channel.waitFor(d => d.type === 'ACK' && d.sessionId === sessionId && d.index === i, 30000);
        // Row data (Excel columns) → lets AutoPoster auto-build thank-you captions
        const fields = {};
        if (row && typeof row === 'object') {
          const keys = bridgeHeaders.length ? bridgeHeaders : Object.keys(row);
          keys.forEach(h => {
            const v = row[h];
            if (v !== undefined && v !== null && typeof v !== 'object') fields[String(h)] = String(v).trim();
          });
        }
        channel.send({ type: 'IMAGE', sessionId, index: i, name, blob, fields, nameHeader: bridgeNameHeader || '' });
        const ack = await ackPromise;
        if (ack.ok === false) throw new Error(ack.error || 'rejected');

        const pct = Math.round(((i + 1) / total) * 100);
        dom.exportProgressBar.style.width = pct + '%';
        dom.exportStatusText.textContent = `កំពុងបាញ់ Poster ${i + 1} / ${total} (${name})…`;
      }

      dom.exportStatusText.textContent = 'កំពុងបង្កើត Posts នៅក្នុង FB AutoPoster…';
      const donePromise = channel.waitFor(d => d.type === 'DONE' && d.sessionId === sessionId, 30000);
      channel.send({ type: 'BATCH_END', sessionId });
      const done = await donePromise;
      batchStarted = false;

      state.hasExportedOnce = true;
      updateStepWizard();
      scheduleSaveState();
      showToast(`បាញ់ Poster ${done.added} សន្លឹកទៅ FB AutoPoster ជោគជ័យ — សូមមើលផ្ទាំង AutoPoster!`, 'success', 5000);
      try { win.focus(); } catch (_) {}
    } catch (err) {
      if (batchStarted) channel.send({ type: 'BATCH_ABORT', sessionId });
      const code = err && err.message;
      const messages = {
        cancelled: 'បានបោះបង់ការបាញ់ទៅ FB AutoPoster (មិនបានបន្ថែម Post ណាមួយទេ)',
        closed: 'ផ្ទាំង FB AutoPoster ត្រូវបានបិទ — សូមចុចបាញ់ម្តងទៀត',
        timeout: 'មិនអាចតភ្ជាប់ទៅ FB AutoPoster បានទេ (អស់ពេលរង់ចាំ) — សូមពិនិត្យ Internet ឬបិទផ្ទាំង AutoPoster រួចសាកម្តងទៀត',
        invalid_session: 'ផ្ទាំង FB AutoPoster ត្រូវបាន Reload ពេលកំពុងបាញ់ — សូមចុចបាញ់ម្តងទៀត',
        invalid_image: 'រូបភាព Poster ធំពេក ឬមិនត្រឹមត្រូវ (លើស 25MB)',
        decode_failed: 'FB AutoPoster មិនអាចអានរូបភាព Poster បានទេ',
        render_failed: 'មិនអាចបង្កើតរូបភាព Poster បានទេ'
      };
      console.error('[AutoPoster Bridge] Failed:', err);
      showToast(messages[code] || ('មានបញ្ហាក្នុងការបាញ់ទៅ FB AutoPoster: ' + code), code === 'cancelled' ? 'info' : 'error', 5000);
    } finally {
      channel.close();
      state.isExportRunning = false;
      dom.exportModal.classList.add('hidden');
    }
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Starter Templates Gallery (5 Real-World Khmer Templates) & Saved Projects
  // ──────────────────────────────────────────────────────────────────────────
  const starterThumbCache = new Map();

  function buildCertificateTemplate() {
    const w = 1600, h = 1131;
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const s = c.getContext('2d');

    const grad = s.createLinearGradient(0, 0, w, h);
    grad.addColorStop(0, '#fffdf8');
    grad.addColorStop(0.5, '#f9f3e4');
    grad.addColorStop(1, '#efe4cc');
    s.fillStyle = grad;
    s.fillRect(0, 0, w, h);

    // Royal navy & gold double ornamental frame
    s.strokeStyle = '#1e3a5f'; s.lineWidth = 22;
    s.strokeRect(36, 36, w - 72, h - 72);
    s.strokeStyle = '#c28b2c'; s.lineWidth = 5;
    s.strokeRect(58, 58, w - 116, h - 116);
    s.strokeStyle = '#c28b2c'; s.lineWidth = 2;
    s.strokeRect(68, 68, w - 136, h - 136);

    // Corner gold medallions
    [[86, 86], [w - 86, 86], [86, h - 86], [w - 86, h - 86]].forEach(([cx, cy]) => {
      s.beginPath();
      s.arc(cx, cy, 18, 0, Math.PI * 2);
      s.fillStyle = '#c28b2c';
      s.fill();
    });

    s.textAlign = 'center';
    s.fillStyle = '#1e3a5f';
    s.font = "34px 'Moul', serif";
    s.fillText('ព្រះរាជាណាចក្រកម្ពុជា', w / 2, 165);
    s.font = "24px 'Battambang', sans-serif";
    s.fillStyle = '#64748b';
    s.fillText('ជាតិ  សាសនា  ព្រះមហាក្សត្រ', w / 2, 212);

    s.fillStyle = '#b45309';
    s.font = "54px 'Moul', serif";
    s.fillText('វិញ្ញាបនបត្របញ្ជាក់ការសិក្សា', w / 2, 330);
    s.font = "600 22px 'Playfair Display', serif";
    s.fillStyle = '#1e3a5f';
    s.fillText('CERTIFICATE OF ACHIEVEMENT', w / 2, 376);

    s.font = "26px 'Battambang', sans-serif";
    s.fillStyle = '#475569';
    s.fillText('សូមប្រគល់ជូន', w / 2, 456);

    // Subtle divider line under recipient name
    s.strokeStyle = '#c28b2c'; s.lineWidth = 2;
    s.beginPath(); s.moveTo(420, 608); s.lineTo(1180, 608); s.stroke();

    s.font = "24px 'Battambang', sans-serif";
    s.fillStyle = '#475569';
    s.fillText('ដែលបានបញ្ចប់ដោយជោគជ័យនូវវគ្គសិក្សា', w / 2, 668);

    // Signature line (bottom right)
    s.strokeStyle = '#64748b'; s.lineWidth = 1.5;
    s.beginPath(); s.moveTo(1080, 965); s.lineTo(1410, 965); s.stroke();
    s.font = "22px 'Battambang', sans-serif";
    s.fillStyle = '#1e3a5f';
    s.fillText('នាយកសាលា / Director', 1245, 1002);

    const t = Date.now();
    return {
      width: w, height: h,
      bgDataUrl: c.toDataURL('image/png'),
      defaultPdfPerPage: 1,
      elements: [
        {
          id: `el_${t}_1`, type: 'text', text: '{{ ឈ្មោះសិស្ស }}',
          x: 800, y: 545, width: 920, height: 96,
          fontFamily: FONT_MOUL, fontSize: 52, fontWeight: 'normal', lineHeight: 1.35,
          autoFit: true, useKhmerDigits: false,
          color: '#1e3a5f', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_2`, type: 'text', text: '{{ វគ្គសិក្សា }}',
          x: 800, y: 742, width: 1020, height: 74,
          fontFamily: FONT_BATTAMBANG, fontSize: 36, fontWeight: 'bold', lineHeight: 1.35,
          autoFit: true, useKhmerDigits: false,
          color: '#b45309', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_3`, type: 'shape', shapeType: 'pill',
          x: 800, y: 825, width: 340, height: 50,
          fillColor: '#1e3a5f', strokeColor: '#c28b2c', strokeWidth: 2, opacity: 100, borderRadius: 25
        },
        {
          id: `el_${t}_4`, type: 'text', text: 'និទ្ទេស៖ {{ និទ្ទេស }}',
          x: 800, y: 826, width: 320, height: 42,
          fontFamily: FONT_BATTAMBANG, fontSize: 22, fontWeight: 'bold', lineHeight: 1.3,
          autoFit: true, useKhmerDigits: false,
          color: '#fef3c7', strokeColor: '#000000', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_5`, type: 'text', text: 'លេខកូដ៖ {{ លេខកូដ }}  |  {{ ថ្ងៃខែឆ្នាំ }}',
          x: 800, y: 990, width: 580, height: 40,
          fontFamily: FONT_BATTAMBANG, fontSize: 20, fontWeight: 'normal', lineHeight: 1.3,
          autoFit: true, useKhmerDigits: false,
          color: '#475569', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_6`, type: 'qrCode', text: 'https://verify.academy.kh/{{ លេខកូដ }}',
          x: 245, y: 925, width: 155, height: 155,
          fgColor: '#1e3a5f', bgColor: '#ffffff', transparentBg: false, padding: 8, ecLevel: 'M'
        }
      ],
      headers: ['លេខកូដ', 'ឈ្មោះសិស្ស', 'វគ្គសិក្សា', 'និទ្ទេស', 'ថ្ងៃខែឆ្នាំ'],
      rows: [
        { 'លេខកូដ': 'CERT-2026-001', 'ឈ្មោះសិស្ស': 'សុខ សុវណ្ណារ៉ា', 'វគ្គសិក្សា': 'ការរចនាក្រាហ្វិក និង UX/UI កម្រិតខ្ពស់', 'និទ្ទេស': 'ល្អប្រសើរ (A)', 'ថ្ងៃខែឆ្នាំ': '០៦ ធ្នូ ២០២៦' },
        { 'លេខកូដ': 'CERT-2026-002', 'ឈ្មោះសិស្ស': 'ចាន់ ម៉ាលីស', 'វគ្គសិក្សា': 'ការរចនាក្រាហ្វិក និង UX/UI កម្រិតខ្ពស់', 'និទ្ទេស': 'ល្អប្រសើរ (A)', 'ថ្ងៃខែឆ្នាំ': '០៦ ធ្នូ ២០២៦' },
        { 'លេខកូដ': 'CERT-2026-003', 'ឈ្មោះសិស្ស': 'លី វិសាល', 'វគ្គសិក្សា': 'ការអភិវឌ្ឍន៍គេហទំព័រ Full-Stack', 'និទ្ទេស': 'ល្អ (B+)', 'ថ្ងៃខែឆ្នាំ': '០៦ ធ្នូ ២០២៦' },
        { 'លេខកូដ': 'CERT-2026-004', 'ឈ្មោះសិស្ស': 'ពេជ្រ ស្រីនាង', 'វគ្គសិក្សា': 'គណនេយ្យ និងគ្រប់គ្រងហិរញ្ញវត្ថុ', 'និទ្ទេស': 'ល្អប្រសើរ (A)', 'ថ្ងៃខែឆ្នាំ': '០៦ ធ្នូ ២០២៦' }
      ]
    };
  }

  function buildIdCardTemplate() {
    const w = 638, h = 1011;
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const s = c.getContext('2d');

    s.fillStyle = '#ffffff';
    s.fillRect(0, 0, w, h);

    // Top corporate header curve
    const topGrad = s.createLinearGradient(0, 0, w, 300);
    topGrad.addColorStop(0, '#78281f');
    topGrad.addColorStop(1, '#451a03');
    s.fillStyle = topGrad;
    s.beginPath();
    s.moveTo(0, 0);
    s.lineTo(w, 0);
    s.lineTo(w, 265);
    s.quadraticCurveTo(w / 2, 345, 0, 265);
    s.closePath();
    s.fill();

    // Gold accent stripe
    s.fillStyle = '#d97706';
    s.fillRect(0, h - 22, w, 22);

    // Subtle outer border
    s.strokeStyle = '#e7e5e4'; s.lineWidth = 4;
    s.strokeRect(2, 2, w - 4, h - 4);

    s.textAlign = 'center';
    s.fillStyle = '#fef3c7';
    s.font = "28px 'Moul', serif";
    s.fillText('ក្រុមហ៊ុន ខេមរា គ្រុប', w / 2, 82);
    s.font = "600 16px 'Inter', sans-serif";
    s.fillStyle = '#fcd34d';
    s.fillText('STAFF IDENTIFICATION CARD', w / 2, 122);

    // Lanyard slot guide
    s.fillStyle = 'rgba(255,255,255,0.28)';
    roundRect(s, w / 2 - 48, 18, 96, 14, 7, true, false);

    const t = Date.now();
    return {
      width: w, height: h,
      bgDataUrl: c.toDataURL('image/png'),
      defaultPdfPerPage: 9,
      elements: [
        {
          id: `el_${t}_1`, type: 'photoFrame',
          x: 319, y: 295, width: 250, height: 250,
          shape: 'circle', fit: 'cover',
          borderColor: '#d97706', borderWidth: 8,
          hideWhenEmpty: false, photoColumn: 'លេខកូដ', staticImageSrc: ''
        },
        {
          id: `el_${t}_2`, type: 'text', text: '{{ ឈ្មោះ }}',
          x: 319, y: 486, width: 540, height: 68,
          fontFamily: FONT_MOUL, fontSize: 34, fontWeight: 'normal', lineHeight: 1.3,
          autoFit: true, useKhmerDigits: false,
          color: '#1c1917', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_3`, type: 'shape', shapeType: 'pill',
          x: 319, y: 556, width: 360, height: 48,
          fillColor: '#78281f', strokeColor: '#d97706', strokeWidth: 2, opacity: 100, borderRadius: 24
        },
        {
          id: `el_${t}_4`, type: 'text', text: '{{ តួនាទី }}',
          x: 319, y: 557, width: 330, height: 40,
          fontFamily: FONT_BATTAMBANG, fontSize: 22, fontWeight: 'bold', lineHeight: 1.3,
          autoFit: true, useKhmerDigits: false,
          color: '#ffffff', strokeColor: '#000000', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_5`, type: 'text', text: 'ផ្នែក៖ {{ ផ្នែក }}\nID: {{ លេខកូដ }}  •  Tel: {{ ទូរស័ព្ទ }}',
          x: 319, y: 654, width: 520, height: 96,
          fontFamily: FONT_BATTAMBANG, fontSize: 21, fontWeight: 'normal', lineHeight: 1.45,
          autoFit: true, useKhmerDigits: false,
          color: '#44403c', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_6`, type: 'qrCode', text: 'ID:{{ លេខកូដ }}|{{ ឈ្មោះ }}',
          x: 319, y: 842, width: 175, height: 175,
          fgColor: '#1c1917', bgColor: '#ffffff', transparentBg: false, padding: 8, ecLevel: 'M'
        }
      ],
      headers: ['លេខកូដ', 'ឈ្មោះ', 'តួនាទី', 'ផ្នែក', 'ទូរស័ព្ទ'],
      rows: [
        { 'លេខកូដ': 'EMP-001', 'ឈ្មោះ': 'គឹម សុខា', 'តួនាទី': 'ប្រធានផ្នែកព័ត៌មានវិទ្យា', 'ផ្នែក': 'បច្ចេកវិទ្យា (IT)', 'ទូរស័ព្ទ': '012 889 101' },
        { 'លេខកូដ': 'EMP-002', 'ឈ្មោះ': 'វ៉ាន់ ស្រីពៅ', 'តួនាទី': 'គណនេយ្យករជាន់ខ្ពស់', 'ផ្នែក': 'ហិរញ្ញវត្ថុ', 'ទូរស័ព្ទ': '092 441 202' },
        { 'លេខកូដ': 'EMP-003', 'ឈ្មោះ': 'នួន ដារ៉ា', 'តួនាទី': 'អ្នករចនាក្រាហ្វិក', 'ផ្នែក': 'ទីផ្សារ & ផ្សព្វផ្សាយ', 'ទូរស័ព្ទ': '096 772 303' },
        { 'លេខកូដ': 'EMP-004', 'ឈ្មោះ': 'ហេង ប៊ុនថន', 'តួនាទី': 'ប្រធានប្រតិបត្តិការ', 'ផ្នែក': 'ប្រតិបត្តិការ', 'ទូរស័ព្ទ': '015 554 404' },
        { 'លេខកូដ': 'EMP-005', 'ឈ្មោះ': 'ស៊ុន កញ្ញា', 'តួនាទី': 'មន្ត្រីធនធានមនុស្ស', 'ផ្នែក': 'រដ្ឋបាល & HR', 'ទូរស័ព្ទ': '070 331 505' },
        { 'លេខកូដ': 'EMP-006', 'ឈ្មោះ': 'ឈឹម រតនៈ', 'តួនាទី': 'អ្នកគ្រប់គ្រងផ្នែកលក់', 'ផ្នែក': 'លក់ & អតិថិជន', 'ទូរស័ព្ទ': '089 662 606' }
      ]
    };
  }

  function buildInvitationTemplate() {
    const w = 1200, h = 850;
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const s = c.getContext('2d');

    const grad = s.createLinearGradient(0, 0, w, h);
    grad.addColorStop(0, '#fffaf4');
    grad.addColorStop(1, '#f4e3cf');
    s.fillStyle = grad;
    s.fillRect(0, 0, w, h);

    s.strokeStyle = '#78281f'; s.lineWidth = 14;
    s.strokeRect(26, 26, w - 52, h - 52);
    s.strokeStyle = '#c28b2c'; s.lineWidth = 3;
    s.strokeRect(42, 42, w - 84, h - 84);

    s.textAlign = 'center';
    s.fillStyle = '#78281f';
    s.font = "40px 'Moul', serif";
    s.fillText('សិរីមង្គល និង លិខិតអញ្ជើញកិត្តិយស', w / 2, 138);
    s.font = "italic 22px 'Playfair Display', serif";
    s.fillStyle = '#b45309';
    s.fillText('HONORARY INVITATION CARD', w / 2, 182);

    s.fillStyle = '#44403c';
    s.font = "24px 'Battambang', sans-serif";
    s.fillText('សូមគោរពអញ្ជើញ', w / 2, 258);

    // Name plate box
    s.fillStyle = 'rgba(255,255,255,0.85)';
    s.strokeStyle = '#c28b2c'; s.lineWidth = 2.5;
    roundRect(s, 170, 290, 860, 145, 24, true, true);

    s.fillStyle = '#57534e';
    s.font = "22px 'Battambang', sans-serif";
    s.fillText('ថ្ងៃអាទិត្យ ទី២០ ខែធ្នូ ឆ្នាំ២០២៦  •  វេលាម៉ោង ០៥:០០ ល្ងាច', w / 2, 535);
    s.fillText('ទីតាំង៖ មជ្ឈមណ្ឌលសន្និបាត កោះពេជ្រ អគារ A រាជធានីភ្នំពេញ', w / 2, 578);

    const t = Date.now();
    return {
      width: w, height: h,
      bgDataUrl: c.toDataURL('image/png'),
      defaultPdfPerPage: 4,
      elements: [
        {
          id: `el_${t}_1`, type: 'text', text: '{{ គោរពអញ្ជើញ }}',
          x: 600, y: 344, width: 790, height: 64,
          fontFamily: FONT_MOUL, fontSize: 34, fontWeight: 'normal', lineHeight: 1.3,
          autoFit: true, useKhmerDigits: false,
          color: '#78281f', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_2`, type: 'text', text: '{{ តួនាទី-ស្ថាប័ន }}',
          x: 600, y: 402, width: 760, height: 42,
          fontFamily: FONT_BATTAMBANG, fontSize: 22, fontWeight: 'normal', lineHeight: 1.3,
          autoFit: true, useKhmerDigits: false,
          color: '#57534e', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_3`, type: 'shape', shapeType: 'pill',
          x: 600, y: 676, width: 320, height: 56,
          fillColor: '#78281f', strokeColor: '#c28b2c', strokeWidth: 2, opacity: 100, borderRadius: 28
        },
        {
          id: `el_${t}_4`, type: 'text', text: 'តុលេខ៖ {{ តុលេខ }}',
          x: 600, y: 677, width: 290, height: 44,
          fontFamily: FONT_MOUL, fontSize: 24, fontWeight: 'normal', lineHeight: 1.3,
          autoFit: true, useKhmerDigits: false,
          color: '#fef3c7', strokeColor: '#000000', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_5`, type: 'qrCode', text: 'VIP:{{ កូដភ្ញៀវ }}|{{ គោរពអញ្ជើញ }}|{{ តុលេខ }}',
          x: 1040, y: 695, width: 135, height: 135,
          fgColor: '#78281f', bgColor: '#ffffff', transparentBg: false, padding: 6, ecLevel: 'M'
        }
      ],
      headers: ['កូដភ្ញៀវ', 'គោរពអញ្ជើញ', 'តួនាទី-ស្ថាប័ន', 'តុលេខ'],
      rows: [
        { 'កូដភ្ញៀវ': 'VIP-01', 'គោរពអញ្ជើញ': 'ឯកឧត្តម សុខ វិបុល និងលោកជំទាវ', 'តួនាទី-ស្ថាប័ន': 'ទីប្រឹក្សាក្រសួង និងភ្ញៀវកិត្តិយស', 'តុលេខ': 'VIP 01' },
        { 'កូដភ្ញៀវ': 'VIP-02', 'គោរពអញ្ជើញ': 'លោកជំទាវ លី សុជាតា', 'តួនាទី-ស្ថាប័ន': 'អគ្គនាយិកា ក្រុមហ៊ុនអភិវឌ្ឍន៍', 'តុលេខ': 'VIP 01' },
        { 'កូដភ្ញៀវ': 'VIP-03', 'គោរពអញ្ជើញ': 'លោក ចាន់ សំណាង និងភរិយា', 'តួនាទី-ស្ថាប័ន': 'នាយកប្រតិបត្តិ ធនាគារដៃគូ', 'តុលេខ': 'A 05' },
        { 'កូដភ្ញៀវ': 'VIP-04', 'គោរពអញ្ជើញ': 'អ្នកស្រី ហេង សុភ័ក្ត្រ', 'តួនាទី-ស្ថាប័ន': 'ម្ចាស់សហគ្រាស ដៃគូសហការ', 'តុលេខ': 'A 08' }
      ]
    };
  }

  function buildProductCardTemplate() {
    const w = 1080, h = 1080;
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const s = c.getContext('2d');

    const grad = s.createLinearGradient(0, 0, w, h);
    grad.addColorStop(0, '#fdfbf7');
    grad.addColorStop(1, '#f3ebe0');
    s.fillStyle = grad;
    s.fillRect(0, 0, w, h);

    // Top accent bar
    s.fillStyle = '#1c1917';
    s.fillRect(0, 0, w, 92);
    s.fillStyle = '#f59e0b';
    s.fillRect(0, 92, w, 6);

    s.textAlign = 'left';
    s.fillStyle = '#ffffff';
    s.font = "bold 30px 'Battambang', sans-serif";
    s.fillText('KHMER STUDIO SHOP • ប្រូម៉ូសិនពិសេស', 48, 58);

    // Bottom clean info panel
    s.fillStyle = '#ffffff';
    roundRect(s, 48, 690, w - 96, 342, 24, true, false);
    s.strokeStyle = '#e7e5e4'; s.lineWidth = 2;
    roundRect(s, 48, 690, w - 96, 342, 24, false, true);

    const t = Date.now();
    return {
      width: w, height: h,
      bgDataUrl: c.toDataURL('image/png'),
      defaultPdfPerPage: 4,
      elements: [
        {
          id: `el_${t}_1`, type: 'photoFrame',
          x: 540, y: 394, width: 880, height: 510,
          shape: 'rounded', fit: 'cover',
          borderColor: '#d6d3d1', borderWidth: 3,
          hideWhenEmpty: false, photoColumn: 'កូដទំនិញ', staticImageSrc: ''
        },
        {
          id: `el_${t}_2`, type: 'shape', shapeType: 'pill',
          x: 865, y: 185, width: 220, height: 64,
          fillColor: '#b91c1c', strokeColor: '#ffffff', strokeWidth: 4, opacity: 100, borderRadius: 32
        },
        {
          id: `el_${t}_3`, type: 'text', text: '{{ បញ្ចុះតម្លៃ }}',
          x: 865, y: 186, width: 195, height: 50,
          fontFamily: FONT_BATTAMBANG, fontSize: 28, fontWeight: 'bold', lineHeight: 1.2,
          autoFit: true, useKhmerDigits: false,
          color: '#ffffff', strokeColor: '#000000', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_4`, type: 'text', text: '{{ ឈ្មោះផលិតផល }}',
          x: 430, y: 762, width: 690, height: 74,
          fontFamily: FONT_MOUL, fontSize: 36, fontWeight: 'normal', lineHeight: 1.3,
          autoFit: true, useKhmerDigits: false,
          color: '#1c1917', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'left'
        },
        {
          id: `el_${t}_5`, type: 'text', text: '{{ ពណ៌នាសង្ខេប }}',
          x: 430, y: 842, width: 690, height: 68,
          fontFamily: FONT_BATTAMBANG, fontSize: 24, fontWeight: 'normal', lineHeight: 1.4,
          autoFit: true, useKhmerDigits: false,
          color: '#57534e', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'left'
        },
        {
          id: `el_${t}_6`, type: 'shape', shapeType: 'pill',
          x: 245, y: 954, width: 320, height: 72,
          fillColor: '#b45309', strokeColor: '#78281f', strokeWidth: 0, opacity: 100, borderRadius: 36
        },
        {
          id: `el_${t}_7`, type: 'text', text: 'តម្លៃ {{ តម្លៃ }}',
          x: 245, y: 955, width: 290, height: 56,
          fontFamily: FONT_BATTAMBANG, fontSize: 34, fontWeight: 'bold', lineHeight: 1.2,
          autoFit: true, useKhmerDigits: false,
          color: '#ffffff', strokeColor: '#000000', strokeWidth: 0, shadowBlur: 0, align: 'center'
        },
        {
          id: `el_${t}_8`, type: 'qrCode', text: 'https://shop.kh/item/{{ កូដទំនិញ }}',
          x: 912, y: 892, width: 170, height: 170,
          fgColor: '#1c1917', bgColor: '#ffffff', transparentBg: false, padding: 8, ecLevel: 'M'
        }
      ],
      headers: ['កូដទំនិញ', 'ឈ្មោះផលិតផល', 'ពណ៌នាសង្ខេប', 'តម្លៃ', 'បញ្ចុះតម្លៃ'],
      rows: [
        { 'កូដទំនិញ': 'SKU-101', 'ឈ្មោះផលិតផល': 'កាហ្វេគ្រាប់មណ្ឌលគិរី ១០០%', 'ពណ៌នាសង្ខេប': 'លីងស្រស់ប្រចាំថ្ងៃ ក្លិនឈ្ងុយធម្មជាតិ 500g', 'តម្លៃ': '$12.50', 'បញ្ចុះតម្លៃ': '-20% OFF' },
        { 'កូដទំនិញ': 'SKU-102', 'ឈ្មោះផលិតផល': 'ម្រេចកំពតក្រហម លេខ ១', 'ពណ៌នាសង្ខេប': 'ម្រេចសរីរាង្គស្តង់ដារ GI វេចខ្ចប់ប្រណីត 250g', 'តម្លៃ': '$9.00', 'បញ្ចុះតម្លៃ': 'HOT DEAL' },
        { 'កូដទំនិញ': 'SKU-103', 'ឈ្មោះផលិតផល': 'ទឹកឃ្មុំព្រៃធម្មជាតិ ស្ទឹងត្រែង', 'ពណ៌នាសង្ខេប': 'សុទ្ធ ១០០% គ្មានជាតិស្ករ ដបកែវ 500ml', 'តម្លៃ': '$18.00', 'បញ្ចុះតម្លៃ': '-15% OFF' },
        { 'កូដទំនិញ': 'SKU-104', 'ឈ្មោះផលិតផល': 'ក្រមាហូលខ្មែរ សូត្រសុទ្ធ', 'ពណ៌នាសង្ខេប': 'ត្បាញដោយដៃផ្ចិតផ្ចង់ សាកសមជាកាដូកិត្តិយស', 'តម្លៃ': '$35.00', 'បញ្ចុះតម្លៃ': 'NEW' }
      ]
    };
  }

  const STARTER_TEMPLATES = [
    {
      id: 'certificate',
      title: '🎓 វិញ្ញាបនបត្រ / ប័ណ្ណសរសើរ',
      sizeLabel: 'A4 ផ្ដេក (1600×1131)',
      desc: 'សម្រាប់សាលារៀន វគ្គបណ្តុះបណ្តាល — មានឈ្មោះសិស្ស វគ្គសិក្សា និទ្ទេស និង QR ផ្ទៀងផ្ទាត់។',
      build: buildCertificateTemplate
    },
    {
      id: 'id_card',
      title: '🪪 ប័ណ្ណសម្គាល់ខ្លួន / Staff ID Card',
      sizeLabel: 'CR80 (638×1011)',
      desc: 'សម្រាប់បុគ្គលិក សិស្ស ឬព្រឹត្តិការណ៍ — មាន Photo Frame, ផ្លាកតួនាទី, QR Check-in (ល្អសម្រាប់ព្រីន 9 សន្លឹក/A4)។',
      build: buildIdCardTemplate
    },
    {
      id: 'invitation',
      title: '💌 ធៀបអញ្ជើញ / ប័ណ្ណកិត្តិយស',
      sizeLabel: '1200×850',
      desc: 'សម្រាប់កម្មវិធីសម្ពោធ ពិធីមង្គល ឬអញ្ជើញភ្ញៀវ VIP — មានឈ្មោះភ្ញៀវ តួនាទី លេខតុ និង QR។',
      build: buildInvitationTemplate
    },
    {
      id: 'product_card',
      title: '🏷️ ប័ណ្ណផលិតផល / តម្លៃផ្សព្វផ្សាយ',
      sizeLabel: 'Square (1080×1080)',
      desc: 'សម្រាប់ហាងអនឡាញ / Catalog ផលិតផល — មានរូបផលិតផល ផ្លាកបញ្ចុះតម្លៃ តម្លៃ និង QR កម្ម៉ង់។',
      build: buildProductCardTemplate
    },
    {
      id: 'ceremony_lottery',
      title: '🪷 បុណ្យសឡាកភត្ត / សំបុត្រកម្មវិធី',
      sizeLabel: '1200×630',
      desc: 'ពុម្ពគំរូប្រពៃណីដើម សម្រាប់កម្មវិធីបុណ្យ សំបុត្រឆ្នោត និងលេខរៀង (គាំទ្រ Group ឈ្មោះដូចគ្នា)។',
      build: null // invokes loadSampleData()
    }
  ];

  function openTemplatesModal(initialTab = 'starters') {
    if (!dom.templatesModal) return;
    switchTemplatesTab(initialTab);
    renderStarterTemplatesGrid();
    renderSavedProjectsGrid();
    dom.templatesModal.classList.remove('hidden');
    if (window.lucide) lucide.createIcons();
  }

  function switchTemplatesTab(tabName) {
    if (dom.tplModalTabs) {
      dom.tplModalTabs.querySelectorAll('[data-tpl-tab]').forEach(btn => {
        btn.classList.toggle('active', btn.getAttribute('data-tpl-tab') === tabName);
      });
    }
    if (dom.tplTabStarters) dom.tplTabStarters.classList.toggle('hidden', tabName !== 'starters');
    if (dom.tplTabProjects) dom.tplTabProjects.classList.toggle('hidden', tabName !== 'projects');
    if (dom.tplTabBlank)    dom.tplTabBlank.classList.toggle('hidden', tabName !== 'blank');
    if (tabName === 'projects') renderSavedProjectsGrid();
  }

  function renderStarterTemplatesGrid() {
    if (!dom.starterTemplatesGrid) return;
    dom.starterTemplatesGrid.innerHTML = '';

    STARTER_TEMPLATES.forEach(tpl => {
      let thumbSrc = starterThumbCache.get(tpl.id);
      if (!thumbSrc) {
        if (tpl.build) {
          const built = tpl.build();
          thumbSrc = built.bgDataUrl;
        } else {
          // Compact preview for classic ceremony template
          const c = document.createElement('canvas');
          c.width = 400; c.height = 210;
          const s = c.getContext('2d');
          s.fillStyle = '#f4ece1'; s.fillRect(0, 0, 400, 210);
          s.strokeStyle = '#a17937'; s.lineWidth = 6; s.strokeRect(8, 8, 384, 194);
          s.fillStyle = '#6b4712'; s.font = "16px 'Moul', serif"; s.textAlign = 'center';
          s.fillText('បុណ្យសឡាកភត្ត (ចាប់ឆ្នោត)', 200, 72);
          s.fillStyle = '#d97706'; s.beginPath(); s.arc(90, 130, 32, 0, Math.PI * 2); s.stroke();
          s.fillStyle = '#ffffff'; roundRect(s, 155, 102, 200, 36, 14, true, true);
          thumbSrc = c.toDataURL('image/png');
        }
        starterThumbCache.set(tpl.id, thumbSrc);
      }

      const card = document.createElement('div');
      card.className = 'tpl-card';
      card.innerHTML = `
        <div class="tpl-thumb">
          <img src="${thumbSrc}" alt="${escapeHtml(tpl.title)}" />
          <span class="tpl-size-pill">${escapeHtml(tpl.sizeLabel)}</span>
        </div>
        <div class="tpl-card-body">
          <div class="tpl-card-title">${escapeHtml(tpl.title)}</div>
          <div class="tpl-card-desc">${escapeHtml(tpl.desc)}</div>
          <div class="tpl-card-actions">
            <button type="button" class="btn btn-primary btn-use-starter" data-tpl-id="${tpl.id}">
              <i data-lucide="sparkles"></i> ប្រើពុម្ពនេះ
            </button>
          </div>
        </div>`;

      card.querySelector('.btn-use-starter').addEventListener('click', () => {
        applyStarterTemplate(tpl.id);
        dom.templatesModal.classList.add('hidden');
      });
      dom.starterTemplatesGrid.appendChild(card);
    });
    if (window.lucide) lucide.createIcons();
  }

  function applyStarterTemplate(tplId) {
    const tpl = STARTER_TEMPLATES.find(t => t.id === tplId);
    if (!tpl) return;

    pushUndoSnapshot();
    if (!tpl.build) {
      loadSampleData();
      scheduleSaveState();
      showToast(`បានផ្ទុកពុម្ព "${tpl.title}" រួចរាល់`, 'success');
      return;
    }

    const built = tpl.build();
    state.isCustomTemplate = true;
    state.hasCustomExcel   = true;
    state.pdfPerPage       = built.defaultPdfPerPage || 1;

    const payload = {
      bgImageSrc: built.bgDataUrl,
      isCustomTemplate: true,
      hasCustomExcel: true,
      hasExportedOnce: false,
      templateWidth: built.width,
      templateHeight: built.height,
      elements: built.elements,
      excelHeaders: built.headers,
      excelRows: built.rows,
      selectedRowIndices: built.rows.map((_, i) => i),
      photoLibrary: state.photoLibrary,
      ticketFilter: 'all',
      mode: 'preview',
      currentRecordIndex: 0,
      exportFilenamePreset: state.exportFilenamePreset,
      exportFilenameCustomPattern: state.exportFilenameCustomPattern,
      exportFormat: state.exportFormat,
      exportPackageMode: state.exportPackageMode,
      pdfPerPage: built.defaultPdfPerPage || 1,
      pdfOrientation: 'auto',
      pdfMarginMm: 8,
      pdfGapMm: 4,
      pdfCutMarks: true
    };
    applyWorkspacePayload(payload);
    scheduleSaveState();
    showToast(`បានផ្ទុកពុម្ព "${tpl.title}" — សាកល្បងចុច Export → PDF A4 ឬកែទិន្នន័យបានភ្លាមៗ!`, 'success', 4000);
  }

  function captureCanvasThumbnail() {
    try {
      const thumbW = 360;
      const thumbH = Math.max(120, Math.round(thumbW * (state.templateHeight / state.templateWidth)));
      const c = document.createElement('canvas');
      c.width = thumbW;
      c.height = thumbH;
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, thumbW, thumbH);
      ctx.drawImage(state.canvas, 0, 0, thumbW, thumbH);
      return c.toDataURL('image/jpeg', 0.8);
    } catch (e) {
      return '';
    }
  }

  async function renderSavedProjectsGrid() {
    if (!dom.savedProjectsGrid) return;
    const projects = await listSavedProjects();
    if (dom.savedProjectsCount) dom.savedProjectsCount.textContent = String(projects.length);

    if (!projects.length) {
      dom.savedProjectsGrid.innerHTML = '<p class="empty-hint" style="text-align:center;padding:28px;grid-column:1/-1;">មិនទាន់មានគម្រោងរក្សាទុកទេ — វាយឈ្មោះគម្រោងខាងលើ រួចចុច "រក្សាទុកគម្រោងនេះ"។</p>';
      return;
    }

    dom.savedProjectsGrid.innerHTML = '';
    projects.forEach(proj => {
      const dt = new Date(proj.updatedAt || Date.now());
      const dateStr = dt.toLocaleString('km-KH', { dateStyle: 'medium', timeStyle: 'short' });
      const card = document.createElement('div');
      card.className = 'tpl-card';
      card.innerHTML = `
        <div class="tpl-thumb">
          ${proj.thumbDataUrl ? `<img src="${proj.thumbDataUrl}" alt="${escapeHtml(proj.name)}" />` : '<span class="empty-hint">No Preview</span>'}
          <span class="tpl-size-pill">${proj.templateWidth || 1200}×${proj.templateHeight || 630}</span>
        </div>
        <div class="tpl-card-body">
          <div class="tpl-card-title">${escapeHtml(proj.name)}</div>
          <div class="tpl-card-desc">${proj.recordCount || 0} Records • រក្សាទុក៖ ${escapeHtml(dateStr)}</div>
          <div class="tpl-card-actions">
            <button type="button" class="btn btn-primary btn-open-proj">
              <i data-lucide="folder-open"></i> បើកប្រើ
            </button>
            <button type="button" class="btn-icon btn-del-proj" style="color:var(--red);" title="លុបគម្រោងនេះ">
              <i data-lucide="trash-2"></i>
            </button>
          </div>
        </div>`;

      card.querySelector('.btn-open-proj').addEventListener('click', () => {
        pushUndoSnapshot();
        applyWorkspacePayload(proj.data);
        scheduleSaveState();
        dom.templatesModal.classList.add('hidden');
        showToast(`បានបើកគម្រោង "${proj.name}" រួចរាល់!`, 'success');
      });
      card.querySelector('.btn-del-proj').addEventListener('click', async () => {
        if (!confirm(`លុបគម្រោង "${proj.name}" ចេញពីបញ្ជីមែនទេ?`)) return;
        await deleteProjectRecord(proj.id);
        renderSavedProjectsGrid();
        showToast(`បានលុបគម្រោង "${proj.name}"`, 'info');
      });

      dom.savedProjectsGrid.appendChild(card);
    });
    if (window.lucide) lucide.createIcons();
  }

  async function handleSaveCurrentProject() {
    const rawName = dom.saveProjectNameInput ? dom.saveProjectNameInput.value.trim() : '';
    const projName = rawName || `គម្រោង ${new Date().toLocaleDateString('km-KH')} (${state.templateWidth}×${state.templateHeight})`;

    const record = {
      id: 'proj_' + Date.now(),
      name: projName,
      updatedAt: Date.now(),
      thumbDataUrl: captureCanvasThumbnail(),
      recordCount: state.excelRows.length,
      templateWidth: state.templateWidth,
      templateHeight: state.templateHeight,
      data: buildWorkspacePayload()
    };

    try {
      await saveProjectRecord(record);
      if (dom.saveProjectNameInput) dom.saveProjectNameInput.value = '';
      await renderSavedProjectsGrid();
      showToast(`បានរក្សាទុកគម្រោង "${projName}" ជោគជ័យ!`, 'success');
    } catch (err) {
      showToast('មិនអាចរក្សាទុកគម្រោងបានទេ: ' + err.message, 'error');
    }
  }

  function handleExportProjectJson() {
    const payload = {
      app: 'BulkPosterGenerator',
      version: 2,
      exportedAt: new Date().toISOString(),
      workspace: buildWorkspacePayload()
    };
    const blob = new Blob([JSON.stringify(payload)], { type: 'application/json;charset=utf-8' });
    const stamp = new Date().toISOString().slice(0, 10);
    saveAs(blob, `bulk_poster_project_${stamp}.bpg.json`);
    showToast('បានទាញយកឯកសារ Backup (.bpg.json) រួចរាល់!', 'success');
  }

  function handleImportProjectJson(e) {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    const reader = new FileReader();
    reader.onload = ev => {
      try {
        const parsed = JSON.parse(ev.target.result);
        const ws = parsed.workspace || parsed;
        if (!ws || (!ws.elements && !ws.bgImageSrc && !ws.excelRows)) {
          throw new Error('ឯកសារមិនត្រឹមត្រូវតាមទម្រង់ Project');
        }
        pushUndoSnapshot();
        applyWorkspacePayload(ws);
        scheduleSaveState();
        if (dom.templatesModal) dom.templatesModal.classList.add('hidden');
        showToast(`បាន Restore Project ពី "${file.name}" ជោគជ័យ!`, 'success');
      } catch (err) {
        showToast('មិនអាចបើកឯកសារ Project បានទេ: ' + err.message, 'error', 4000);
      }
    };
    reader.readAsText(file);
  }

  function handleCreateBlankCanvas() {
    const w = Math.max(200, Math.min(4000, parseInt(dom.blankWidthInput?.value, 10) || 1200));
    const h = Math.max(200, Math.min(4000, parseInt(dom.blankHeightInput?.value, 10) || 630));
    const bg = (dom.blankBgColorInput && dom.blankBgColorInput.value) || '#ffffff';

    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const ctx = c.getContext('2d');
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, w, h);

    pushUndoSnapshot();
    const t = Date.now();
    const defaultCol = state.excelHeaders.length ? state.excelHeaders[0] : 'ឈ្មោះ';
    const hasRows = state.excelRows.length > 0;
    const headers = hasRows ? state.excelHeaders : ['ល.រ', 'ឈ្មោះ'];
    const rows    = hasRows ? state.excelRows : [{ 'ល.រ': '1', 'ឈ្មោះ': 'ឧទាហរណ៍ ឈ្មោះទី ១' }];

    applyWorkspacePayload({
      bgImageSrc: c.toDataURL('image/png'),
      isCustomTemplate: true,
      hasCustomExcel: state.hasCustomExcel,
      hasExportedOnce: false,
      templateWidth: w,
      templateHeight: h,
      elements: [{
        id: `el_${t}_1`, type: 'text',
        text: `{{ ${hasRows ? defaultCol : 'ឈ្មោះ'} }}`,
        x: Math.round(w / 2), y: Math.round(h / 2),
        width: Math.round(w * 0.72), height: Math.max(64, Math.round(h * 0.12)),
        fontFamily: FONT_MOUL, fontSize: Math.max(24, Math.round(Math.min(w, h) * 0.05)),
        fontWeight: 'normal', lineHeight: 1.35, autoFit: true, useKhmerDigits: false,
        color: '#1c1917', strokeColor: '#ffffff', strokeWidth: 0, shadowBlur: 0, align: 'center'
      }],
      excelHeaders: headers,
      excelRows: rows,
      selectedRowIndices: rows.map((_, i) => i),
      photoLibrary: state.photoLibrary,
      ticketFilter: 'all',
      mode: 'template',
      currentRecordIndex: 0,
      exportFilenamePreset: state.exportFilenamePreset,
      exportFilenameCustomPattern: state.exportFilenameCustomPattern,
      exportFormat: state.exportFormat,
      exportPackageMode: state.exportPackageMode,
      pdfPerPage: w < h && w < 800 ? 9 : 1,
      pdfOrientation: 'auto',
      pdfMarginMm: 8,
      pdfGapMm: 4,
      pdfCutMarks: true
    });
    scheduleSaveState();
    if (dom.templatesModal) dom.templatesModal.classList.add('hidden');
    showToast(`បានបង្កើតផ្ទាំងថ្មីទំហំ ${w}×${h}px រួចរាល់!`, 'success');
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Utilities
  // ──────────────────────────────────────────────────────────────────────────
  function escapeHtml(str) {
    return String(str)
      .replace(/&/g,  '&amp;')
      .replace(/</g,  '&lt;')
      .replace(/>/g,  '&gt;')
      .replace(/"/g,  '&quot;');
  }

  // ──────────────────────────────────────────────────────────────────────────
  // Boot
  // ──────────────────────────────────────────────────────────────────────────
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
