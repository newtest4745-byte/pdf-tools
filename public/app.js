document.addEventListener('DOMContentLoaded', () => {
  // ── Elements ──────────────────────────────────────────────
  const dropZone = document.getElementById('dropZone');
  const fileInput = document.getElementById('fileInput');
  const fileInputMore = document.getElementById('fileInputMore');
  const btnSubmit = document.getElementById('btnSubmit');
  const btnSubmitText = document.getElementById('btnSubmitText');
  const btnQuickSample = document.getElementById('btnQuickSample');
  const btnTrySampleNav = document.getElementById('btnTrySampleNav');
  const btnNewUpload = document.getElementById('btnNewUpload');
  const btnAddMore = document.getElementById('btnAddMore');

  // Invert & Crop Options for 2-Column Notes
  const chkNotesInvertColors = document.getElementById('chkNotesInvertColors');
  const chkNotesSmartCrop = document.getElementById('chkNotesSmartCrop');
  const optCardInvert = document.getElementById('optCardInvert');
  const optCardCrop = document.getElementById('optCardCrop');
  const notesInvertModesRow = document.getElementById('notesInvertModesRow');
  const notesModePills = document.getElementById('notesModePills');
  const btnToggleInvertStudio = document.getElementById('btnToggleInvertStudio');

  let selectedNotesInvertMode = 'print-saver';
  let studioInvertActive = false;

  const fileQueueWrap = document.getElementById('fileQueueWrap');
  const fileQueueList = document.getElementById('fileQueueList');
  const fqCount = document.getElementById('fqCount');

  const homeSection = document.getElementById('homeSection');
  const cardNotesFeature = document.getElementById('cardNotesFeature');
  const btnLaunchNotesTool = document.getElementById('btnLaunchNotesTool');
  const btnBackToHome = document.getElementById('btnBackToHome');
  const navbarBrand = document.querySelector('.navbar-brand');

  const uploadSection = document.getElementById('uploadSection');
  const loadingSection = document.getElementById('loadingSection');
  const studioSection = document.getElementById('studioSection');
  const loadingTitle = document.getElementById('loadingTitle');
  const loadingSubtitle = document.getElementById('loadingSubtitle');

  // Loading Progress Bar & Badges
  const loadingProgressFill = document.getElementById('loadingProgressFill');
  const loadingPercentText = document.getElementById('loadingPercentText');
  const loadingStepStatus = document.getElementById('loadingStepStatus');
  const loadingElapsedTimer = document.getElementById('loadingElapsedTimer');
  const stepBadge1 = document.getElementById('stepBadge1');
  const stepBadge2 = document.getElementById('stepBadge2');
  const stepBadge3 = document.getElementById('stepBadge3');
  const stepBadge4 = document.getElementById('stepBadge4');

  let loadingTimerInterval = null;
  let loadingProgressTimer = null;

  function startLoadingProgress({ title, subtitle, steps = ['Upload', 'Processing', 'Generating', 'Ready'] }) {
    if (loadingSection) loadingSection.style.display = 'block';
    if (loadingTitle && title) loadingTitle.textContent = title;
    if (loadingSubtitle && subtitle) loadingSubtitle.textContent = subtitle;

    const badges = [stepBadge1, stepBadge2, stepBadge3, stepBadge4];
    badges.forEach((b, idx) => {
      if (!b) return;
      b.classList.remove('active', 'done');
      const label = b.querySelector('.step-label');
      if (label && steps[idx]) label.textContent = `${idx + 1}. ${steps[idx]}`;
    });
    if (stepBadge1) stepBadge1.classList.add('active');

    let currentPct = 10;
    setLoadingProgress(currentPct, 'Uploading documents & preparing...');

    clearInterval(loadingTimerInterval);
    clearInterval(loadingProgressTimer);

    const startTime = Date.now();
    if (loadingElapsedTimer) loadingElapsedTimer.textContent = '⏱️ 0.0s elapsed';

    loadingTimerInterval = setInterval(() => {
      const elapsed = ((Date.now() - startTime) / 1000).toFixed(1);
      if (loadingElapsedTimer) loadingElapsedTimer.textContent = `⏱️ ${elapsed}s elapsed`;
    }, 100);

    // Smooth realistic progression based on elapsed time
    loadingProgressTimer = setInterval(() => {
      const elapsedSec = (Date.now() - startTime) / 1000;
      if (elapsedSec < 1.2) {
        currentPct = Math.min(25, currentPct + 2.5);
        setLoadingProgress(currentPct, 'Uploading documents & preparing parser...');
      } else if (elapsedSec < 3.5) {
        if (stepBadge1) { stepBadge1.classList.remove('active'); stepBadge1.classList.add('done'); }
        if (stepBadge2) stepBadge2.classList.add('active');
        currentPct = Math.min(65, currentPct + 2.2);
        setLoadingProgress(currentPct, 'Inverting page colors & cleansing noise...');
      } else if (elapsedSec < 7.0) {
        if (stepBadge2) { stepBadge2.classList.remove('active'); stepBadge2.classList.add('done'); }
        if (stepBadge3) stepBadge3.classList.add('active');
        currentPct = Math.min(88, currentPct + 1.2);
        setLoadingProgress(currentPct, 'Compiling converted PDF document...');
      } else if (elapsedSec < 14.0) {
        currentPct = Math.min(95, currentPct + 0.4);
        setLoadingProgress(currentPct, 'Finalizing high-res pages and layout...');
      }
    }, 180);
  }

  function setLoadingProgress(percent, statusText) {
    const clamped = Math.max(0, Math.min(100, Math.round(percent)));
    if (loadingProgressFill) loadingProgressFill.style.width = `${clamped}%`;
    if (loadingPercentText) loadingPercentText.textContent = `${clamped}%`;
    if (loadingStepStatus && statusText) loadingStepStatus.textContent = statusText;
  }

  function finishLoadingProgress(callback) {
    clearInterval(loadingProgressTimer);
    clearInterval(loadingTimerInterval);

    [stepBadge1, stepBadge2, stepBadge3].forEach((b) => {
      if (b) { b.classList.remove('active'); b.classList.add('done'); }
    });
    if (stepBadge4) { stepBadge4.classList.add('active', 'done'); }

    setLoadingProgress(100, 'Done! Opening Studio...');

    setTimeout(() => {
      if (loadingSection) loadingSection.style.display = 'none';
      if (callback) callback();
    }, 280);
  }

  function abortLoadingProgress() {
    clearInterval(loadingProgressTimer);
    clearInterval(loadingTimerInterval);
    if (loadingSection) loadingSection.style.display = 'none';
  }

  const docTitle = document.getElementById('docTitle');
  const docStatsPill = document.getElementById('docStatsPill');
  const btnProcessDocx = document.getElementById('btnProcessDocx');
  const btnToggleAllFullView = document.getElementById('btnToggleAllFullView');
  const btnRemoveRedundant = document.getElementById('btnRemoveRedundant');
  const btnRecoverBanner = document.getElementById('btnRecoverBanner');
  const bannerRecoverCount = document.getElementById('bannerRecoverCount');
  const btnDownloadAll = document.getElementById('btnDownloadAll');
  const btnResetAllCrops = document.getElementById('btnResetAllCrops');
  const pagesColumnContainer = document.getElementById('pagesColumnContainer');
  const sidebarPageCount = document.getElementById('sidebarPageCount');
  const sidebarPagesList = document.getElementById('sidebarPagesList');
  const sidebarDeletedWrap = document.getElementById('sidebarDeletedWrap');
  const sidebarDeletedCount = document.getElementById('sidebarDeletedCount');
  const btnSidebarRecoverAll = document.getElementById('btnSidebarRecoverAll');
  const sidebarDeletedList = document.getElementById('sidebarDeletedList');

  // Floating Undo Toast
  const undoToast = document.getElementById('undoToast');
  const undoToastMsg = document.getElementById('undoToastMsg');
  const btnUndoToast = document.getElementById('btnUndoToast');
  const btnCloseToast = document.getElementById('btnCloseToast');
  let undoToastTimeout = null;
  let lastDeletedPageNum = null;

  let scrollObserver = null;
  const pagesMap = new Map();
  const userCrops = {};
  const screenCrops = {};
  const fullPageViews = new Set(); // pageNum set of pages currently in full page view mode
  const deletedPages = new Map(); // pageNum -> { pageItem, userCrop, screenCrop }
  let allFullPageActive = false;
  let activeDragPage = null, isDraggingBox = false, activeHandle = null;
  let dragStartX = 0, dragStartY = 0;
  let startCrop = { left: 0, top: 0, width: 0, height: 0 };

  // ── File Queue State ───────────────────────────────────────
  // Each entry: { id, file, name, size }
  let fileQueue = [];
  let nextId = 0;
  let dragSrcIndex = null;

  // ── Elements: PDF Color Inverter ──────────────────────────
  const cardInverterFeature = document.getElementById('cardInverterFeature');
  const btnLaunchInverterTool = document.getElementById('btnLaunchInverterTool');
  const btnInverterBackToHome = document.getElementById('btnInverterBackToHome');
  const inverterUploadSection = document.getElementById('inverterUploadSection');
  const inverterStudioSection = document.getElementById('inverterStudioSection');

  // ── Elements: YouTube Thumbnail Studio ─────────────────────
  const cardThumbnailFeature = document.getElementById('cardThumbnailFeature');
  const btnLaunchThumbnailTool = document.getElementById('btnLaunchThumbnailTool');
  const btnThumbnailBackToHome = document.getElementById('btnThumbnailBackToHome');
  const thumbnailSection = document.getElementById('thumbnailSection');

  // ── Elements: MCQ Slide Generator ──────────────────────────
  const cardMcqFeature = document.getElementById('cardMcqFeature');
  const btnLaunchMcqTool = document.getElementById('btnLaunchMcqTool');
  const btnMcqBackToHome = document.getElementById('btnMcqBackToHome');
  const mcqSection = document.getElementById('mcqSection');
  const mcqGeneratorForm = document.getElementById('mcqGeneratorForm');
  const mcqTemplateInput = document.getElementById('mcqTemplateInput');
  const mcqQuestionsInput = document.getElementById('mcqQuestionsInput');
  const mcqStartSlideInput = document.getElementById('mcqStartSlideInput');
  const mcqStatusBanner = document.getElementById('mcqStatusBanner');
  const btnGenerateMcqSlides = document.getElementById('btnGenerateMcqSlides');
  const btnGenerateMcqText = document.getElementById('btnGenerateMcqText');
  const btnPreviewMcqSlides = document.getElementById('btnPreviewMcqSlides');
  const btnPreviewMcqText = document.getElementById('btnPreviewMcqText');
  const mcqPreviewWrap = document.getElementById('mcqPreviewWrap');
  const btnMcqPrevSlide = document.getElementById('btnMcqPrevSlide');
  const btnMcqNextSlide = document.getElementById('btnMcqNextSlide');
  const mcqSlideCounter = document.getElementById('mcqSlideCounter');
  const chkMcqShowGuides = document.getElementById('chkMcqShowGuides');
  const btnDownloadPreviewMcq = document.getElementById('btnDownloadPreviewMcq');
  const mcqSlidePills = document.getElementById('mcqSlidePills');
  const mcqSlideStage = document.getElementById('mcqSlideStage');
  const mcqPreviewMetrics = document.getElementById('mcqPreviewMetrics');
  const mcqTemplateInspectBox = document.getElementById('mcqTemplateInspectBox');
  const mcqSlideWarning = document.getElementById('mcqSlideWarning');
  const mcqAddShapesPanel = document.getElementById('mcqAddShapesPanel');
  const chkAutoAddMcqShapes = document.getElementById('chkAutoAddMcqShapes');
  const btnSaveMcqShapesTemplate = document.getElementById('btnSaveMcqShapesTemplate');
  const cfgShapeLeftPct = document.getElementById('cfgShapeLeftPct');
  const cfgShapeTopPct = document.getElementById('cfgShapeTopPct');
  const cfgShapeWidthPct = document.getElementById('cfgShapeWidthPct');
  const cfgShapeQFontPt = document.getElementById('cfgShapeQFontPt');
  const cfgShapeOptFontPt = document.getElementById('cfgShapeOptFontPt');
  const cfgShapeFontFamily = document.getElementById('cfgShapeFontFamily');
  const cfgShapeQColor = document.getElementById('cfgShapeQColor');
  const cfgShapeOptColor = document.getElementById('cfgShapeOptColor');
  const cfgShapeQBold = document.getElementById('cfgShapeQBold');
  const cfgShapeOptBold = document.getElementById('cfgShapeOptBold');
  const cfgShapeIncludeOpt5 = document.getElementById('cfgShapeIncludeOpt5');
  const mcqVisualEditorWrap = document.getElementById('mcqVisualEditorWrap');
  const mcqVisualCanvas = document.getElementById('mcqVisualCanvas');
  const btnToggleMcqVisualEditor = document.getElementById('btnToggleMcqVisualEditor');

  let mcqInspectInfo = null;
  let mcqPreviewState = {
    previewId: null,
    filename: 'generated-mcq-slides.pptx',
    slides: [],
    currentIndex: 0
  };

  function hideAllSections() {
    document.body.classList.remove('thumbnail-studio-active');
    document.body.classList.remove('mcq-studio-active');
    if (homeSection) homeSection.style.display = 'none';
    if (uploadSection) uploadSection.style.display = 'none';
    if (studioSection) studioSection.style.display = 'none';
    if (inverterUploadSection) inverterUploadSection.style.display = 'none';
    if (inverterStudioSection) inverterStudioSection.style.display = 'none';
    if (loadingSection) loadingSection.style.display = 'none';
    if (thumbnailSection) thumbnailSection.style.display = 'none';
    if (mcqSection) mcqSection.style.display = 'none';
  }

  // ── Home <-> Feature Tools Navigation ──────────────────────
  function openNotesTool() {
    hideAllSections();
    if (btnTrySampleNav) btnTrySampleNav.style.display = 'inline-flex';
    if (uploadSection) uploadSection.style.display = 'block';
    if (window.location.pathname === '/thumbnail-generator' || window.location.pathname === '/mcq-slide-generator') {
      window.history.pushState({}, '', '/');
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function openInverterTool() {
    hideAllSections();
    if (btnTrySampleNav) btnTrySampleNav.style.display = 'inline-flex';
    if (inverterUploadSection) inverterUploadSection.style.display = 'block';
    if (window.location.pathname === '/thumbnail-generator' || window.location.pathname === '/mcq-slide-generator') {
      window.history.pushState({}, '', '/');
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function openThumbnailTool(pushHistory = true) {
    hideAllSections();
    document.body.classList.add('thumbnail-studio-active');
    if (btnTrySampleNav) btnTrySampleNav.style.display = 'none';
    if (thumbnailSection) thumbnailSection.style.display = 'block';
    if (pushHistory && window.location.pathname !== '/thumbnail-generator') {
      window.history.pushState({ tool: 'thumbnail-generator' }, '', '/thumbnail-generator');
    }
    if (typeof loadTeachersList === 'function') {
      loadTeachersList();
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function openMcqTool(pushHistory = true) {
    hideAllSections();
    document.body.classList.add('mcq-studio-active');
    if (btnTrySampleNav) btnTrySampleNav.style.display = 'none';
    if (mcqSection) mcqSection.style.display = 'block';
    if (pushHistory && window.location.pathname !== '/mcq-slide-generator') {
      window.history.pushState({ tool: 'mcq-slide-generator' }, '', '/mcq-slide-generator');
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function goToHome(pushHistory = true) {
    hideAllSections();
    if (btnTrySampleNav) btnTrySampleNav.style.display = 'inline-flex';
    if (homeSection) homeSection.style.display = 'block';
    if (pushHistory && (window.location.pathname === '/thumbnail-generator' || window.location.pathname === '/mcq-slide-generator')) {
      window.history.pushState({}, '', '/');
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  if (cardNotesFeature) {
    cardNotesFeature.addEventListener('click', (e) => {
      openNotesTool();
    });
  }

  if (btnLaunchNotesTool) {
    btnLaunchNotesTool.addEventListener('click', (e) => {
      e.stopPropagation();
      openNotesTool();
    });
  }

  if (cardInverterFeature) {
    cardInverterFeature.addEventListener('click', (e) => {
      openInverterTool();
    });
  }

  if (btnLaunchInverterTool) {
    btnLaunchInverterTool.addEventListener('click', (e) => {
      e.stopPropagation();
      openInverterTool();
    });
  }

  if (cardThumbnailFeature) {
    cardThumbnailFeature.addEventListener('click', () => {
      openThumbnailTool(true);
    });
  }

  if (btnLaunchThumbnailTool) {
    btnLaunchThumbnailTool.addEventListener('click', (e) => {
      e.stopPropagation();
      openThumbnailTool(true);
    });
  }

  if (btnBackToHome) {
    btnBackToHome.addEventListener('click', () => {
      goToHome(true);
    });
  }

  if (btnInverterBackToHome) {
    btnInverterBackToHome.addEventListener('click', () => {
      goToHome(true);
    });
  }

  if (btnThumbnailBackToHome) {
    btnThumbnailBackToHome.addEventListener('click', () => {
      goToHome(true);
    });
  }

  if (cardMcqFeature) {
    cardMcqFeature.addEventListener('click', () => {
      openMcqTool(true);
    });
  }

  if (btnLaunchMcqTool) {
    btnLaunchMcqTool.addEventListener('click', (e) => {
      e.stopPropagation();
      openMcqTool(true);
    });
  }

  if (btnMcqBackToHome) {
    btnMcqBackToHome.addEventListener('click', () => {
      goToHome(true);
    });
  }

  if (mcqGeneratorForm) {
    const showMcqStatus = (msg, isError) => {
      if (!mcqStatusBanner) return;
      mcqStatusBanner.textContent = msg;
      mcqStatusBanner.className = `mcq-status-banner ${isError ? 'error' : 'success'}`;
      mcqStatusBanner.style.display = 'block';
    };

    const getShapeConfigPayload = () => ({
      leftPct: Number(cfgShapeLeftPct?.value ?? 6),
      topPct: Number(cfgShapeTopPct?.value ?? 14),
      widthPct: Number(cfgShapeWidthPct?.value ?? 88),
      qFontPt: Number(cfgShapeQFontPt?.value ?? 26),
      optFontPt: Number(cfgShapeOptFontPt?.value ?? 24),
      fontFamily: cfgShapeFontFamily?.value?.trim() || 'Cambria',
      qColor: cfgShapeQColor?.value || '#FFFFFF',
      optColor: cfgShapeOptColor?.value || '#FFE066',
      qBold: cfgShapeQBold ? cfgShapeQBold.checked : true,
      optBold: cfgShapeOptBold ? cfgShapeOptBold.checked : false,
      includeOption5: cfgShapeIncludeOpt5 ? cfgShapeIncludeOpt5.checked : false
    });

    let visualDragState = null;

    const renderMcqVisualEditor = () => {
      if (!mcqVisualCanvas || !mcqInspectInfo) return;
      if (mcqAddShapesPanel && mcqAddShapesPanel.style.display === 'none') return;

      const selectedNum = parseInt(mcqStartSlideInput?.value || '1', 10);
      const slideMeta = (mcqInspectInfo.slides || []).find((s) => s.slideNumber === selectedNum);
      if (!slideMeta) return;

      const slideW = mcqInspectInfo.slideWidthPt || 960;
      const slideH = mcqInspectInfo.slideHeightPt || 540;
      const canvasW = mcqVisualCanvas.clientWidth || 720;
      const scale = canvasW / slideW;
      const canvasH = slideH * scale;

      const decor = slideMeta.decor || { backgroundColor: '#FFFFFF', decorElements: [] };
      mcqVisualCanvas.innerHTML = '';
      mcqVisualCanvas.style.height = `${canvasH}px`;
      mcqVisualCanvas.style.backgroundColor = decor.backgroundColor || '#FFFFFF';
      if (decor.backgroundImageUrl) {
        mcqVisualCanvas.style.backgroundImage = `url("${decor.backgroundImageUrl}")`;
        mcqVisualCanvas.style.backgroundSize = '100% 100%';
      } else {
        mcqVisualCanvas.style.backgroundImage = 'none';
      }

      (decor.decorElements || []).forEach((d) => {
        if (d.kind === 'decorImage' && d.assetUrl) {
          const img = document.createElement('img');
          img.className = 'mcq-el';
          img.src = d.assetUrl;
          img.draggable = false;
          img.style.left = `${d.leftPt * scale}px`;
          img.style.top = `${d.topPt * scale}px`;
          img.style.width = `${d.widthPt * scale}px`;
          img.style.height = `${d.heightPt * scale}px`;
          img.style.objectFit = 'fill';
          mcqVisualCanvas.appendChild(img);
        } else if (d.kind === 'decorShape') {
          const div = document.createElement('div');
          div.className = 'mcq-el';
          div.style.left = `${d.leftPt * scale}px`;
          div.style.top = `${d.topPt * scale}px`;
          div.style.width = `${d.widthPt * scale}px`;
          div.style.height = `${d.heightPt * scale}px`;
          if (d.fillColor) div.style.backgroundColor = d.fillColor;
          if (d.text && d.textStyle) {
            div.style.display = 'flex';
            div.style.alignItems = 'center';
            div.style.padding = `0 ${6 * scale}px`;
            div.style.color = d.textStyle.color;
            div.style.fontFamily = d.textStyle.fontFamily;
            div.style.fontSize = `${d.textStyle.fontSizePt * scale}px`;
            div.style.fontWeight = d.textStyle.bold ? '700' : '400';
            div.textContent = d.text;
          }
          mcqVisualCanvas.appendChild(div);
        }
      });

      // 90% slide height limit line
      const limitLine = document.createElement('div');
      limitLine.className = 'mcq-limit-line';
      limitLine.style.top = `${canvasH * 0.9}px`;
      const limitBadge = document.createElement('span');
      limitBadge.className = 'mcq-limit-badge';
      limitBadge.textContent = '90% Limit';
      limitLine.appendChild(limitBadge);
      mcqVisualCanvas.appendChild(limitLine);

      const cfg = getShapeConfigPayload();
      const leftPct = Math.max(0, Math.min(85, cfg.leftPct));
      const topPct = Math.max(0, Math.min(85, cfg.topPct));
      const widthPct = Math.max(15, Math.min(100 - leftPct, cfg.widthPct));

      const qH = Math.max(60, cfg.qFontPt * 2.8);
      const optH = Math.max(36, cfg.optFontPt * 1.6);
      const optCount = cfg.includeOption5 ? 5 : 4;
      const totalBoxPt = qH + 8 + optH * optCount;
      const heightPct = Math.min(95 - topPct, (totalBoxPt / slideH) * 100);

      const dragBox = document.createElement('div');
      dragBox.className = 'mcq-drag-box';
      dragBox.tabIndex = 0;
      dragBox.setAttribute('role', 'application');
      dragBox.setAttribute('aria-label', 'MCQ placement box');
      dragBox.setAttribute(
        'aria-valuetext',
        `Left ${Math.round(leftPct)} percent, Top ${Math.round(topPct)} percent, Width ${Math.round(widthPct)} percent`
      );
      dragBox.style.left = `${leftPct}%`;
      dragBox.style.top = `${topPct}%`;
      dragBox.style.width = `${widthPct}%`;
      dragBox.style.height = `${heightPct}%`;

      dragBox.addEventListener('keydown', (e) => {
        const step = e.altKey ? 5 : 1;
        let l = Number(cfgShapeLeftPct?.value ?? 6);
        let t = Number(cfgShapeTopPct?.value ?? 14);
        let w = Number(cfgShapeWidthPct?.value ?? 88);
        let handled = true;

        if (e.shiftKey && e.key === 'ArrowRight') {
          w = Math.min(100 - l, w + step);
        } else if (e.shiftKey && e.key === 'ArrowLeft') {
          w = Math.max(15, w - step);
        } else if (e.key === 'ArrowLeft') {
          l = Math.max(0, l - step);
        } else if (e.key === 'ArrowRight') {
          l = Math.min(100 - w, l + step);
        } else if (e.key === 'ArrowUp') {
          t = Math.max(0, t - step);
        } else if (e.key === 'ArrowDown') {
          t = Math.min(82, t + step);
        } else {
          handled = false;
        }

        if (handled) {
          e.preventDefault();
          if (cfgShapeLeftPct) cfgShapeLeftPct.value = String(Math.round(l));
          if (cfgShapeTopPct) cfgShapeTopPct.value = String(Math.round(t));
          if (cfgShapeWidthPct) cfgShapeWidthPct.value = String(Math.round(w));
          renderMcqVisualEditor();
          mcqVisualCanvas.querySelector('.mcq-drag-box')?.focus();
        }
      });

      const badge = document.createElement('span');
      badge.className = 'mcq-drag-box-badge';
      badge.textContent = `L:${Math.round(leftPct)}% · T:${Math.round(topPct)}% · W:${Math.round(widthPct)}%`;
      dragBox.appendChild(badge);

      const sampleWrap = document.createElement('div');
      sampleWrap.style.padding = `${4 * scale}px ${7.2 * scale}px`;
      sampleWrap.style.fontFamily = cfg.fontFamily;
      sampleWrap.style.lineHeight = '1.25';
      sampleWrap.style.pointerEvents = 'none';

      const qSample = document.createElement('div');
      qSample.style.fontSize = `${cfg.qFontPt * scale}px`;
      qSample.style.fontWeight = cfg.qBold ? '700' : '400';
      qSample.style.color = cfg.qColor;
      qSample.style.marginBottom = `${8 * scale}px`;
      qSample.textContent = '1. Sample Question text appears in this area...';
      sampleWrap.appendChild(qSample);

      const letters = ['A', 'B', 'C', 'D', 'E'];
      for (let i = 0; i < optCount; i++) {
        const oSample = document.createElement('div');
        oSample.style.fontSize = `${cfg.optFontPt * scale}px`;
        oSample.style.fontWeight = cfg.optBold ? '700' : '400';
        oSample.style.color = cfg.optColor;
        oSample.textContent = `${letters[i]}) Option ${i + 1}`;
        sampleWrap.appendChild(oSample);
      }
      dragBox.appendChild(sampleWrap);

      ['nw', 'ne', 'sw', 'se', 'w', 'e', 'n'].forEach((dir) => {
        const h = document.createElement('div');
        h.className = `mcq-drag-handle ${dir}`;
        h.dataset.handle = dir;
        dragBox.appendChild(h);
      });

      dragBox.addEventListener('pointerdown', (e) => {
        e.preventDefault();
        const handle = e.target?.dataset?.handle || 'move';
        const rect = mcqVisualCanvas.getBoundingClientRect();
        visualDragState = {
          handle,
          startX: e.clientX,
          startY: e.clientY,
          canvasW: rect.width,
          canvasH: rect.height,
          origLeft: leftPct,
          origTop: topPct,
          origWidth: widthPct
        };
      });

      mcqVisualCanvas.appendChild(dragBox);
    };

    window.addEventListener('pointermove', (e) => {
      if (!visualDragState) return;
      const dxPct = ((e.clientX - visualDragState.startX) / visualDragState.canvasW) * 100;
      const dyPct = ((e.clientY - visualDragState.startY) / visualDragState.canvasH) * 100;

      let newL = visualDragState.origLeft;
      let newT = visualDragState.origTop;
      let newW = visualDragState.origWidth;

      if (visualDragState.handle === 'move') {
        newL = Math.max(0, Math.min(100 - newW, visualDragState.origLeft + dxPct));
        newT = Math.max(0, Math.min(82, visualDragState.origTop + dyPct));
      } else {
        if (visualDragState.handle.includes('e')) {
          newW = Math.max(15, Math.min(100 - newL, visualDragState.origWidth + dxPct));
        }
        if (visualDragState.handle.includes('w')) {
          const rightEdge = visualDragState.origLeft + visualDragState.origWidth;
          newL = Math.max(0, Math.min(rightEdge - 15, visualDragState.origLeft + dxPct));
          newW = rightEdge - newL;
        }
        if (visualDragState.handle.includes('n')) {
          newT = Math.max(0, Math.min(82, visualDragState.origTop + dyPct));
        }
      }

      if (cfgShapeLeftPct) cfgShapeLeftPct.value = String(Math.round(newL));
      if (cfgShapeTopPct) cfgShapeTopPct.value = String(Math.round(newT));
      if (cfgShapeWidthPct) cfgShapeWidthPct.value = String(Math.round(newW));
      renderMcqVisualEditor();
    });

    window.addEventListener('pointerup', () => {
      visualDragState = null;
    });

    [
      cfgShapeLeftPct,
      cfgShapeTopPct,
      cfgShapeWidthPct,
      cfgShapeQFontPt,
      cfgShapeOptFontPt,
      cfgShapeFontFamily,
      cfgShapeQColor,
      cfgShapeOptColor,
      cfgShapeQBold,
      cfgShapeOptBold,
      cfgShapeIncludeOpt5
    ].forEach((el) => {
      if (!el) return;
      el.addEventListener('input', renderMcqVisualEditor);
      el.addEventListener('change', renderMcqVisualEditor);
    });

    if (mcqVisualEditorWrap) {
      mcqVisualEditorWrap.querySelectorAll('.mcq-preset-pill').forEach((pill) => {
        pill.addEventListener('click', () => {
          if (cfgShapeLeftPct) cfgShapeLeftPct.value = pill.dataset.left;
          if (cfgShapeTopPct) cfgShapeTopPct.value = pill.dataset.top;
          if (cfgShapeWidthPct) cfgShapeWidthPct.value = pill.dataset.width;
          renderMcqVisualEditor();
        });
      });
    }

    const setMcqAddPanelVisible = (visible) => {
      if (mcqAddShapesPanel) mcqAddShapesPanel.style.display = visible ? 'flex' : 'none';
      if (btnToggleMcqVisualEditor) {
        btnToggleMcqVisualEditor.setAttribute('aria-expanded', visible ? 'true' : 'false');
        btnToggleMcqVisualEditor.textContent = visible
          ? 'Hide Visual Shape Placement'
          : '🎯 Customize / Add Shapes Visually';
      }
      if (visible) {
        requestAnimationFrame(renderMcqVisualEditor);
      }
    };

    if (btnToggleMcqVisualEditor) {
      btnToggleMcqVisualEditor.addEventListener('click', () => {
        const isOpen = mcqAddShapesPanel && mcqAddShapesPanel.style.display !== 'none';
        setMcqAddPanelVisible(!isOpen);
      });
    }

    const updateMcqSlideWarningAndChips = () => {
      const selectedNum = parseInt(mcqStartSlideInput?.value || '1', 10);
      if (mcqTemplateInspectBox && mcqInspectInfo) {
        mcqTemplateInspectBox.querySelectorAll('.mcq-inspect-chip').forEach((btn) => {
          const isSel = parseInt(btn.dataset.slide, 10) === selectedNum;
          btn.classList.toggle('selected', isSel);
          btn.setAttribute('aria-pressed', isSel ? 'true' : 'false');
        });
      }
      if (!mcqSlideWarning || !mcqInspectInfo) return;
      if (btnToggleMcqVisualEditor) btnToggleMcqVisualEditor.style.display = 'inline-flex';
      const slideMeta = (mcqInspectInfo.slides || []).find((s) => s.slideNumber === selectedNum);
      if (slideMeta && !slideMeta.hasMcqShapes) {
        const missing = (slideMeta.missingShapes || []).join(', ');
        mcqSlideWarning.textContent = `⚠️ Slide ${selectedNum} is missing MCQ shape(s): ${missing || 'MCQ_Question, MCQ_Option1–4'}. Position the green box visually below or choose another slide.`;
        mcqSlideWarning.style.display = 'block';
        if (chkAutoAddMcqShapes) chkAutoAddMcqShapes.checked = true;
        setMcqAddPanelVisible(true);
      } else if (slideMeta && slideMeta.isLastSlide && mcqInspectInfo.totalSlides >= 2) {
        const rec = mcqInspectInfo.recommendedSlideNumber;
        const altMsg = rec && rec !== selectedNum ? ` Try Slide ${rec} (second-to-last / MCQ template) so the closing slide stays at the end.` : '';
        mcqSlideWarning.textContent = `⚠️ Slide ${selectedNum} is the last slide (${slideMeta.titlePreview || 'closing slide'}).${altMsg}`;
        mcqSlideWarning.style.display = 'block';
        if (chkAutoAddMcqShapes) chkAutoAddMcqShapes.checked = false;
        setMcqAddPanelVisible(false);
      } else {
        mcqSlideWarning.style.display = 'none';
        if (chkAutoAddMcqShapes) chkAutoAddMcqShapes.checked = false;
        setMcqAddPanelVisible(false);
      }
    };

    // --- Saved Templates, Multi-DOCX Queue, Font Override & Thumbnail Placements ---
    const mcqSavedTemplatesList = document.getElementById('mcqSavedTemplatesList');
    const btnRefreshMcqTemplates = document.getElementById('btnRefreshMcqTemplates');
    const mcqSelectedSavedTemplateBanner = document.getElementById('mcqSelectedSavedTemplateBanner');
    const mcqSelectedSavedTemplateLabel = document.getElementById('mcqSelectedSavedTemplateLabel');
    const btnClearSavedTemplate = document.getElementById('btnClearSavedTemplate');
    const mcqSaveTemplateRow = document.getElementById('mcqSaveTemplateRow');
    const mcqSaveTemplateName = document.getElementById('mcqSaveTemplateName');
    const btnSaveMcqTemplate = document.getElementById('btnSaveMcqTemplate');

    const mcqDocxQueueBox = document.getElementById('mcqDocxQueueBox');
    const mcqDocxQueueSummary = document.getElementById('mcqDocxQueueSummary');
    const mcqDocxQueueList = document.getElementById('mcqDocxQueueList');
    const btnClearDocxQueue = document.getElementById('btnClearDocxQueue');
    const mcqStartQuestionInput = document.getElementById('mcqStartQuestionInput');
    const chkMcqJustifyQuestion = document.getElementById('chkMcqJustifyQuestion');

    const mcqFontFamilySelect = document.getElementById('mcqFontFamilySelect');
    const mcqCustomFontWrap = document.getElementById('mcqCustomFontWrap');
    const mcqFontFamilyCustom = document.getElementById('mcqFontFamilyCustom');
    const mcqQuestionFontPt = document.getElementById('mcqQuestionFontPt');
    const mcqOptionFontPt = document.getElementById('mcqOptionFontPt');

    const mcqThumbnailNameInput = document.getElementById('mcqThumbnailNameInput');
    const mcqThumbnailUploadInput = document.getElementById('mcqThumbnailUploadInput');
    const btnRefreshMcqThumbnails = document.getElementById('btnRefreshMcqThumbnails');
    const mcqSavedThumbnailsGallery = document.getElementById('mcqSavedThumbnailsGallery');
    const mcqThumbPlacementsWrap = document.getElementById('mcqThumbPlacementsWrap');
    const mcqThumbPlacementCount = document.getElementById('mcqThumbPlacementCount');
    const btnClearThumbPlacements = document.getElementById('btnClearThumbPlacements');
    const mcqThumbnailPlacementsList = document.getElementById('mcqThumbnailPlacementsList');

    let mcqSavedTemplates = [];
    let selectedSavedTemplateId = null;
    let mcqDocxQueue = [];
    let mcqSavedThumbnails = [];
    let mcqThumbnailPlacements = [];

    const applyInspectData = (data) => {
      mcqInspectInfo = data;
      if (mcqStartSlideInput && data.recommendedSlideNumber) {
        mcqStartSlideInput.value = String(data.recommendedSlideNumber);
        mcqStartSlideInput.max = String(data.totalSlides);
      }

      if (!mcqTemplateInspectBox) return;
      mcqTemplateInspectBox.style.display = 'block';
      mcqTemplateInspectBox.innerHTML = '';
      const summary = document.createElement('div');
      summary.textContent = `Detected ${data.totalSlides} slide(s). Auto-selected Slide ${data.recommendedSlideNumber} (click a slide below to change):`;
      mcqTemplateInspectBox.appendChild(summary);

      const chips = document.createElement('div');
      chips.className = 'mcq-inspect-chips';
      (data.slides || []).forEach((s) => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.dataset.slide = String(s.slideNumber);
        btn.className = `mcq-inspect-chip${s.hasMcqShapes ? ' has-mcq' : ''}`;
        const tag = s.hasMcqShapes
          ? s.isLastSlide
            ? 'MCQ · Last'
            : s.isSecondToLastSlide
              ? 'MCQ · 2nd-last'
              : 'MCQ'
          : s.isLastSlide
            ? 'Last'
            : '';
        const label = tag ? `Slide ${s.slideNumber} (${tag})` : `Slide ${s.slideNumber}`;
        btn.textContent = label;
        btn.title = s.titlePreview || label;
        btn.addEventListener('click', () => {
          if (mcqStartSlideInput) mcqStartSlideInput.value = String(s.slideNumber);
          updateMcqSlideWarningAndChips();
        });
        chips.appendChild(btn);
      });
      mcqTemplateInspectBox.appendChild(chips);
      updateMcqSlideWarningAndChips();
    };

    const inspectSavedTemplateById = async (templateId) => {
      if (!mcqTemplateInspectBox) return;
      mcqTemplateInspectBox.style.display = 'block';
      mcqTemplateInspectBox.textContent = 'Inspecting saved template slides...';
      try {
        const resp = await fetch(`/api/tools/mcq-templates/${encodeURIComponent(templateId)}/inspect`, {
          method: 'POST'
        });
        const data = await resp.json();
        if (!resp.ok) {
          mcqTemplateInspectBox.textContent = data.error || 'Could not inspect saved template.';
          return;
        }
        applyInspectData(data);
      } catch (err) {
        mcqTemplateInspectBox.textContent = `Inspection error: ${err.message}`;
      }
    };

    const renderSavedTemplates = () => {
      if (!mcqSavedTemplatesList) return;
      const selectedTpl = mcqSavedTemplates.find((t) => t.id === selectedSavedTemplateId) || null;
      if (mcqSelectedSavedTemplateBanner) {
        mcqSelectedSavedTemplateBanner.style.display = selectedTpl ? 'flex' : 'none';
      }
      if (mcqSelectedSavedTemplateLabel && selectedTpl) {
        mcqSelectedSavedTemplateLabel.textContent = `✓ Reusing Saved Template: ${selectedTpl.name}`;
      }

      mcqSavedTemplatesList.innerHTML = '';
      if (mcqSavedTemplates.length === 0) {
        const empty = document.createElement('span');
        empty.className = 'mcq-hint';
        empty.textContent = 'No saved templates yet.';
        mcqSavedTemplatesList.appendChild(empty);
        return;
      }

      mcqSavedTemplates.forEach((tpl) => {
        const row = document.createElement('div');
        row.className = `mcq-saved-item${tpl.id === selectedSavedTemplateId ? ' selected' : ''}`;
        row.setAttribute('role', 'listitem');

        const meta = document.createElement('div');
        meta.className = 'mcq-item-meta';
        const nameEl = document.createElement('span');
        nameEl.className = 'mcq-item-name';
        nameEl.textContent = tpl.name;
        nameEl.title = tpl.originalFilename || tpl.name;
        const subEl = document.createElement('span');
        subEl.className = 'mcq-item-sub';
        const kb = Math.max(1, Math.round((tpl.sizeBytes || 0) / 1024));
        subEl.textContent = `${tpl.totalSlides || '?'} slide(s) · Suggested #${tpl.recommendedSlideNumber || 1} · ${kb} KB`;
        meta.appendChild(nameEl);
        meta.appendChild(subEl);

        const actions = document.createElement('div');
        actions.className = 'mcq-item-actions';

        const useBtn = document.createElement('button');
        useBtn.type = 'button';
        useBtn.className = 'mcq-mini-btn';
        useBtn.textContent = tpl.id === selectedSavedTemplateId ? '✓ Selected' : 'Reuse';
        useBtn.addEventListener('click', () => {
          selectedSavedTemplateId = tpl.id;
          if (mcqTemplateInput) mcqTemplateInput.value = '';
          if (mcqSaveTemplateRow) mcqSaveTemplateRow.style.display = 'none';
          renderSavedTemplates();
          inspectSavedTemplateById(tpl.id);
        });

        const delBtn = document.createElement('button');
        delBtn.type = 'button';
        delBtn.className = 'mcq-mini-btn danger';
        delBtn.textContent = 'Delete';
        delBtn.title = `Delete saved template ${tpl.name}`;
        delBtn.addEventListener('click', async () => {
          try {
            const resp = await fetch(`/api/tools/mcq-templates/${encodeURIComponent(tpl.id)}`, {
              method: 'DELETE'
            });
            if (!resp.ok) {
              const errData = await resp.json().catch(() => ({}));
              showMcqStatus(errData.error || 'Failed to delete template.', true);
              return;
            }
            if (selectedSavedTemplateId === tpl.id) {
              selectedSavedTemplateId = null;
              mcqInspectInfo = null;
              if (mcqTemplateInspectBox) mcqTemplateInspectBox.style.display = 'none';
            }
            await loadSavedTemplates();
            showMcqStatus(`Deleted saved template "${tpl.name}".`, false);
          } catch (err) {
            showMcqStatus(`Delete failed: ${err.message}`, true);
          }
        });

        const editBtn = document.createElement('button');
        editBtn.type = 'button';
        editBtn.className = 'mcq-mini-btn';
        editBtn.textContent = '✏️ Edit';
        editBtn.title = `Edit pages & text boxes in ${tpl.name}`;
        editBtn.addEventListener('click', () => {
          openTemplateEditor({ savedTemplateId: tpl.id });
        });

        actions.appendChild(useBtn);
        actions.appendChild(editBtn);
        actions.appendChild(delBtn);
        row.appendChild(meta);
        row.appendChild(actions);
        mcqSavedTemplatesList.appendChild(row);
      });
    };

    const loadSavedTemplates = async () => {
      try {
        const resp = await fetch('/api/tools/mcq-templates');
        if (!resp.ok) return;
        const data = await resp.json();
        mcqSavedTemplates = data.templates || [];
        if (selectedSavedTemplateId && !mcqSavedTemplates.some((t) => t.id === selectedSavedTemplateId)) {
          selectedSavedTemplateId = null;
        }
        renderSavedTemplates();
      } catch (_) {}
    };

    if (btnRefreshMcqTemplates) {
      btnRefreshMcqTemplates.addEventListener('click', loadSavedTemplates);
    }

    if (btnClearSavedTemplate) {
      btnClearSavedTemplate.addEventListener('click', () => {
        selectedSavedTemplateId = null;
        if (!mcqTemplateInput?.files?.[0]) {
          mcqInspectInfo = null;
          if (mcqTemplateInspectBox) mcqTemplateInspectBox.style.display = 'none';
          if (mcqSlideWarning) mcqSlideWarning.style.display = 'none';
        }
        renderSavedTemplates();
      });
    }

    if (btnSaveMcqTemplate) {
      btnSaveMcqTemplate.addEventListener('click', async () => {
        const file = mcqTemplateInput?.files?.[0];
        if (!file) {
          showMcqStatus('Select a .pptx file first before clicking Save Template.', true);
          mcqTemplateInput?.focus();
          return;
        }
        btnSaveMcqTemplate.disabled = true;
        try {
          const fd = new FormData();
          fd.append('template', file);
          if (mcqSaveTemplateName?.value?.trim()) {
            fd.append('name', mcqSaveTemplateName.value.trim());
          }
          const resp = await fetch('/api/tools/mcq-templates', { method: 'POST', body: fd });
          const data = await resp.json();
          if (!resp.ok) {
            showMcqStatus(data.error || 'Failed to save template.', true);
            return;
          }
          if (mcqSaveTemplateName) mcqSaveTemplateName.value = '';
          selectedSavedTemplateId = data.template?.id || null;
          if (mcqTemplateInput) mcqTemplateInput.value = '';
          if (mcqSaveTemplateRow) mcqSaveTemplateRow.style.display = 'none';
          await loadSavedTemplates();
          if (selectedSavedTemplateId) {
            await inspectSavedTemplateById(selectedSavedTemplateId);
          }
          showMcqStatus(`Saved template "${data.template?.name || file.name}" for reuse.`, false);
        } catch (err) {
          showMcqStatus(`Failed to save template: ${err.message}`, true);
        } finally {
          btnSaveMcqTemplate.disabled = false;
        }
      });
    }

    // --- Multi-.docx Queue ---
    const renderDocxQueue = () => {
      if (!mcqDocxQueueBox || !mcqDocxQueueList) return;
      mcqDocxQueueBox.style.display = mcqDocxQueue.length > 0 ? 'flex' : 'none';
      if (mcqDocxQueueSummary) {
        mcqDocxQueueSummary.textContent = `${mcqDocxQueue.length} question file(s) queued — merged sequentially (1, 2, ...)`;
      }
      mcqDocxQueueList.innerHTML = '';
      mcqDocxQueue.forEach((file, idx) => {
        const row = document.createElement('div');
        row.className = 'mcq-queue-item';
        row.setAttribute('role', 'listitem');

        const badge = document.createElement('span');
        badge.className = 'mcq-queue-index';
        badge.textContent = String(idx + 1);

        const meta = document.createElement('div');
        meta.className = 'mcq-item-meta';
        const nameEl = document.createElement('span');
        nameEl.className = 'mcq-item-name';
        nameEl.textContent = file.name;
        const subEl = document.createElement('span');
        subEl.className = 'mcq-item-sub';
        const fileExt = file.name.toLowerCase().endsWith('.csv') ? 'CSV' : 'DOCX';
        subEl.textContent = `${fileExt} · ${Math.max(1, Math.round(file.size / 1024))} KB`;
        meta.appendChild(nameEl);
        meta.appendChild(subEl);

        const actions = document.createElement('div');
        actions.className = 'mcq-item-actions';

        const upBtn = document.createElement('button');
        upBtn.type = 'button';
        upBtn.className = 'mcq-mini-btn';
        upBtn.textContent = '↑';
        upBtn.title = 'Move up';
        upBtn.disabled = idx === 0;
        upBtn.addEventListener('click', () => {
          if (idx > 0) {
            const tmp = mcqDocxQueue[idx - 1];
            mcqDocxQueue[idx - 1] = mcqDocxQueue[idx];
            mcqDocxQueue[idx] = tmp;
            renderDocxQueue();
          }
        });

        const downBtn = document.createElement('button');
        downBtn.type = 'button';
        downBtn.className = 'mcq-mini-btn';
        downBtn.textContent = '↓';
        downBtn.title = 'Move down';
        downBtn.disabled = idx === mcqDocxQueue.length - 1;
        downBtn.addEventListener('click', () => {
          if (idx < mcqDocxQueue.length - 1) {
            const tmp = mcqDocxQueue[idx + 1];
            mcqDocxQueue[idx + 1] = mcqDocxQueue[idx];
            mcqDocxQueue[idx] = tmp;
            renderDocxQueue();
          }
        });

        const rmBtn = document.createElement('button');
        rmBtn.type = 'button';
        rmBtn.className = 'mcq-mini-btn danger';
        rmBtn.textContent = '✕';
        rmBtn.title = `Remove ${file.name}`;
        rmBtn.addEventListener('click', () => {
          mcqDocxQueue.splice(idx, 1);
          renderDocxQueue();
        });

        actions.appendChild(upBtn);
        actions.appendChild(downBtn);
        actions.appendChild(rmBtn);
        row.appendChild(badge);
        row.appendChild(meta);
        row.appendChild(actions);
        mcqDocxQueueList.appendChild(row);
      });
    };

    if (mcqQuestionsInput) {
      mcqQuestionsInput.addEventListener('change', () => {
        const picked = Array.from(mcqQuestionsInput.files || []);
        if (picked.length > 0) {
          mcqDocxQueue.push(...picked);
          mcqQuestionsInput.value = '';
          renderDocxQueue();
        }
      });
    }

    if (btnClearDocxQueue) {
      btnClearDocxQueue.addEventListener('click', () => {
        mcqDocxQueue = [];
        if (mcqQuestionsInput) mcqQuestionsInput.value = '';
        renderDocxQueue();
      });
    }

    // --- Font Override ---
    if (mcqFontFamilySelect) {
      mcqFontFamilySelect.addEventListener('change', () => {
        if (mcqCustomFontWrap) {
          mcqCustomFontWrap.style.display =
            mcqFontFamilySelect.value === '__custom__' ? 'flex' : 'none';
        }
      });
    }

    const getFontOverridePayload = () => {
      const payload = {};
      if (mcqFontFamilySelect) {
        const fontFamily =
          mcqFontFamilySelect.value === '__custom__'
            ? (mcqFontFamilyCustom?.value || '').trim()
            : (mcqFontFamilySelect.value || '').trim();
        if (fontFamily) payload.fontFamily = fontFamily;
      }
      const qPt = Number(mcqQuestionFontPt?.value);
      if (Number.isFinite(qPt) && qPt >= 8 && qPt <= 120) payload.qFontPt = qPt;
      const optPt = Number(mcqOptionFontPt?.value);
      if (Number.isFinite(optPt) && optPt >= 8 && optPt <= 120) payload.optFontPt = optPt;
      return payload;
    };

    // --- Thumbnails Library & Slide Placements ---
    const renderThumbnailPlacements = () => {
      if (mcqThumbPlacementsWrap) {
        mcqThumbPlacementsWrap.style.display =
          mcqThumbnailPlacements.length > 0 ? 'flex' : 'none';
      }
      if (mcqThumbPlacementCount) {
        mcqThumbPlacementCount.textContent = String(mcqThumbnailPlacements.length);
      }
      if (btnClearThumbPlacements) {
        btnClearThumbPlacements.style.display =
          mcqThumbnailPlacements.length > 0 ? 'inline-block' : 'none';
      }
      if (!mcqThumbnailPlacementsList) return;
      mcqThumbnailPlacementsList.innerHTML = '';

      if (mcqThumbnailPlacements.length === 0) {
        return;
      }

      mcqThumbnailPlacements.forEach((p, idx) => {
        const row = document.createElement('div');
        row.className = 'mcq-placement-row';

        const img = document.createElement('img');
        img.className = 'mcq-placement-thumb';
        img.src = p.imageUrl;
        img.alt = p.name;

        const meta = document.createElement('div');
        meta.className = 'mcq-item-meta';
        const nameEl = document.createElement('span');
        nameEl.className = 'mcq-item-name';
        nameEl.textContent = p.name;
        meta.appendChild(nameEl);

        const posSelect = document.createElement('select');
        posSelect.className = 'mcq-select-input mcq-placement-pos-select';
        posSelect.setAttribute('aria-label', `Position for ${p.name}`);
        [
          { val: 'start', label: 'Start (Slide 1)' },
          { val: 'before-questions', label: 'Before MCQ Questions' },
          { val: 'after-questions', label: 'After MCQ Questions' },
          { val: 'end', label: 'At End (Last Slide)' },
          { val: 'exact', label: 'Exact Slide #...' }
        ].forEach((opt) => {
          const o = document.createElement('option');
          o.value = opt.val;
          o.textContent = opt.label;
          posSelect.appendChild(o);
        });
        posSelect.value = p.mode === 'exact' ? 'exact' : p.position || 'start';
        posSelect.addEventListener('change', () => {
          if (posSelect.value === 'exact') {
            p.mode = 'exact';
            if (!p.exactPosition || p.exactPosition < 1) p.exactPosition = 1;
          } else {
            p.mode = 'anchor';
            p.position = posSelect.value;
          }
          renderThumbnailPlacements();
        });

        row.appendChild(img);
        row.appendChild(meta);
        row.appendChild(posSelect);

        if (p.mode === 'exact') {
          const numInput = document.createElement('input');
          numInput.type = 'number';
          numInput.min = '1';
          numInput.max = '999';
          numInput.className = 'mcq-number-input mcq-placement-exact-input';
          numInput.value = String(p.exactPosition || 1);
          numInput.title = '1-based slide position in final presentation';
          numInput.addEventListener('input', () => {
            p.exactPosition = Math.max(1, parseInt(numInput.value || '1', 10) || 1);
          });
          row.appendChild(numInput);
        }

        const actions = document.createElement('div');
        actions.className = 'mcq-item-actions';

        const upBtn = document.createElement('button');
        upBtn.type = 'button';
        upBtn.className = 'mcq-mini-btn';
        upBtn.textContent = '↑';
        upBtn.disabled = idx === 0;
        upBtn.addEventListener('click', () => {
          if (idx > 0) {
            const tmp = mcqThumbnailPlacements[idx - 1];
            mcqThumbnailPlacements[idx - 1] = mcqThumbnailPlacements[idx];
            mcqThumbnailPlacements[idx] = tmp;
            renderThumbnailPlacements();
          }
        });

        const downBtn = document.createElement('button');
        downBtn.type = 'button';
        downBtn.className = 'mcq-mini-btn';
        downBtn.textContent = '↓';
        downBtn.disabled = idx === mcqThumbnailPlacements.length - 1;
        downBtn.addEventListener('click', () => {
          if (idx < mcqThumbnailPlacements.length - 1) {
            const tmp = mcqThumbnailPlacements[idx + 1];
            mcqThumbnailPlacements[idx + 1] = mcqThumbnailPlacements[idx];
            mcqThumbnailPlacements[idx] = tmp;
            renderThumbnailPlacements();
          }
        });

        const rmBtn = document.createElement('button');
        rmBtn.type = 'button';
        rmBtn.className = 'mcq-mini-btn danger';
        rmBtn.textContent = 'Remove';
        rmBtn.addEventListener('click', () => {
          mcqThumbnailPlacements.splice(idx, 1);
          renderThumbnailPlacements();
        });

        actions.appendChild(upBtn);
        actions.appendChild(downBtn);
        actions.appendChild(rmBtn);
        row.appendChild(actions);
        mcqThumbnailPlacementsList.appendChild(row);
      });
    };

    const addSavedThumbnailPlacement = (thumb, position = 'start') => {
      mcqThumbnailPlacements.push({
        uid: `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        thumbnailId: thumb.id,
        name: thumb.name,
        imageUrl: thumb.imageUrl,
        mode: 'anchor',
        position,
        exactPosition: 1
      });
      renderThumbnailPlacements();
    };

    const renderSavedThumbnails = () => {
      if (!mcqSavedThumbnailsGallery) return;
      mcqSavedThumbnailsGallery.innerHTML = '';

      if (mcqSavedThumbnails.length === 0) {
        const empty = document.createElement('span');
        empty.className = 'mcq-hint';
        empty.textContent = 'No saved thumbnails yet.';
        mcqSavedThumbnailsGallery.appendChild(empty);
        return;
      }

      mcqSavedThumbnails.forEach((thumb) => {
        const card = document.createElement('div');
        card.className = 'mcq-thumb-card';

        const img = document.createElement('img');
        img.className = 'mcq-thumb-card-img';
        img.src = thumb.imageUrl;
        img.alt = thumb.name;

        const body = document.createElement('div');
        body.className = 'mcq-thumb-card-body';

        const nameEl = document.createElement('span');
        nameEl.className = 'mcq-item-name';
        nameEl.textContent = thumb.name;
        nameEl.title = `${thumb.name} (${thumb.widthPx || '?'}×${thumb.heightPx || '?'})`;

        const dimEl = document.createElement('span');
        dimEl.className = 'mcq-item-sub';
        dimEl.textContent =
          thumb.widthPx && thumb.heightPx ? `${thumb.widthPx}×${thumb.heightPx} px` : 'Image';

        const actions = document.createElement('div');
        actions.className = 'mcq-thumb-card-actions';

        const addBtn = document.createElement('button');
        addBtn.type = 'button';
        addBtn.className = 'mcq-mini-btn';
        addBtn.textContent = '+ Add to PPT';
        addBtn.addEventListener('click', () => {
          addSavedThumbnailPlacement(thumb, 'start');
        });

        const delBtn = document.createElement('button');
        delBtn.type = 'button';
        delBtn.className = 'mcq-mini-btn danger';
        delBtn.textContent = '🗑️';
        delBtn.title = `Delete thumbnail ${thumb.name}`;
        delBtn.addEventListener('click', async () => {
          try {
            const resp = await fetch(`/api/tools/mcq-thumbnails/${encodeURIComponent(thumb.id)}`, {
              method: 'DELETE'
            });
            if (!resp.ok) return;
            mcqThumbnailPlacements = mcqThumbnailPlacements.filter((p) => p.thumbnailId !== thumb.id);
            renderThumbnailPlacements();
            await loadSavedThumbnails();
          } catch (_) {}
        });

        actions.appendChild(addBtn);
        actions.appendChild(delBtn);
        body.appendChild(nameEl);
        body.appendChild(dimEl);
        body.appendChild(actions);
        card.appendChild(img);
        card.appendChild(body);
        mcqSavedThumbnailsGallery.appendChild(card);
      });
    };

    const loadSavedThumbnails = async () => {
      try {
        const resp = await fetch('/api/tools/mcq-thumbnails');
        if (!resp.ok) return;
        const data = await resp.json();
        mcqSavedThumbnails = data.thumbnails || [];
        renderSavedThumbnails();
      } catch (_) {}
    };

    if (btnRefreshMcqThumbnails) {
      btnRefreshMcqThumbnails.addEventListener('click', loadSavedThumbnails);
    }

    if (btnClearThumbPlacements) {
      btnClearThumbPlacements.addEventListener('click', () => {
        mcqThumbnailPlacements = [];
        renderThumbnailPlacements();
      });
    }

    if (mcqThumbnailUploadInput) {
      mcqThumbnailUploadInput.addEventListener('change', async () => {
        const files = Array.from(mcqThumbnailUploadInput.files || []);
        if (files.length === 0) return;
        try {
          const fd = new FormData();
          files.forEach((f) => fd.append('thumbnails', f));
          if (files.length === 1 && mcqThumbnailNameInput?.value?.trim()) {
            fd.append('name', mcqThumbnailNameInput.value.trim());
          }
          const resp = await fetch('/api/tools/mcq-thumbnails', { method: 'POST', body: fd });
          const data = await resp.json();
          if (!resp.ok) {
            showMcqStatus(data.error || 'Failed to upload thumbnail.', true);
            return;
          }
          if (mcqThumbnailNameInput) mcqThumbnailNameInput.value = '';
          mcqThumbnailUploadInput.value = '';
          await loadSavedThumbnails();
          (data.thumbnails || []).forEach((t) => addSavedThumbnailPlacement(t, 'start'));
          showMcqStatus(
            `Saved ${(data.thumbnails || []).length} thumbnail(s) to library and scheduled in PPT (adjust position below).`,
            false
          );
        } catch (err) {
          showMcqStatus(`Thumbnail upload failed: ${err.message}`, true);
        }
      });
    }

    loadSavedTemplates();
    loadSavedThumbnails();
    renderThumbnailPlacements();

    if (btnSaveMcqShapesTemplate) {
      btnSaveMcqShapesTemplate.addEventListener('click', async () => {
        const templateFile = mcqTemplateInput?.files?.[0];
        const slideNumber = parseInt(mcqStartSlideInput?.value || '1', 10);
        if (!templateFile && !selectedSavedTemplateId) {
          showMcqStatus('Please upload or select a saved .pptx template file first.', true);
          return;
        }
        btnSaveMcqShapesTemplate.disabled = true;
        try {
          const fd = new FormData();
          if (templateFile) {
            fd.append('template', templateFile);
          } else {
            fd.append('savedTemplateId', selectedSavedTemplateId);
          }
          fd.append('slideNumber', String(slideNumber));
          fd.append('shapeConfig', JSON.stringify(getShapeConfigPayload()));

          const resp = await fetch('/api/tools/add-mcq-shapes', { method: 'POST', body: fd });
          if (!resp.ok) {
            const errData = await resp.json().catch(() => ({}));
            showMcqStatus(errData.error || 'Failed to add MCQ shapes.', true);
            return;
          }
          const blob = await resp.blob();
          const disposition = resp.headers.get('Content-Disposition') || '';
          const match = /filename="([^"]+)"/i.exec(disposition);
          const filename = match ? match[1] : 'template-with-mcq-shapes.pptx';
          const addedList = resp.headers.get('X-MCQ-Added-Shapes') || '';

          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = filename;
          document.body.appendChild(a);
          a.click();
          a.remove();
          URL.revokeObjectURL(url);

          showMcqStatus(
            addedList
              ? `Saved ${filename} with shapes added on Slide ${slideNumber}: ${addedList}`
              : `Saved ${filename} (Slide ${slideNumber} already had all shapes).`,
            false
          );
        } catch (err) {
          showMcqStatus(`Failed to save template: ${err.message}`, true);
        } finally {
          btnSaveMcqShapesTemplate.disabled = false;
        }
      });
    }

    if (mcqStartSlideInput) {
      mcqStartSlideInput.addEventListener('input', updateMcqSlideWarningAndChips);
    }

    // --- Interactive Template Editor (Add/Remove Pages & Edit Any Text Box for Reuse) ---
    const btnEditSelectedSavedTemplate = document.getElementById('btnEditSelectedSavedTemplate');
    const btnEditUploadedTemplate = document.getElementById('btnEditUploadedTemplate');
    const mcqTemplateEditorModal = document.getElementById('mcqTemplateEditorModal');
    const tplEdBackdrop = document.getElementById('tplEdBackdrop');
    const btnTplEdClose = document.getElementById('btnTplEdClose');
    const btnTplEdCancel = document.getElementById('btnTplEdCancel');
    const tplEdNameInput = document.getElementById('tplEdNameInput');
    const tplEdPageCount = document.getElementById('tplEdPageCount');
    const tplEdPagesList = document.getElementById('tplEdPagesList');
    const btnTplEdDupSlide = document.getElementById('btnTplEdDupSlide');
    const btnTplEdAddBlank = document.getElementById('btnTplEdAddBlank');
    const tplEdCanvasOuter = document.getElementById('tplEdCanvasOuter');
    const tplEdStage = document.getElementById('tplEdStage');
    const tplEdBoxesHeader = document.getElementById('tplEdBoxesHeader');
    const tplEdBoxesList = document.getElementById('tplEdBoxesList');
    const tplEdStatus = document.getElementById('tplEdStatus');
    const btnTplEdDownload = document.getElementById('btnTplEdDownload');
    const btnTplEdSaveAsNew = document.getElementById('btnTplEdSaveAsNew');
    const btnTplEdSaveUpdate = document.getElementById('btnTplEdSaveUpdate');

    const tplEdFormatBar = document.getElementById('tplEdFormatBar');
    const tplEdFontFamily = document.getElementById('tplEdFontFamily');
    const tplEdFontSize = document.getElementById('tplEdFontSize');
    const tplEdTextColor = document.getElementById('tplEdTextColor');
    const tplEdFillColor = document.getElementById('tplEdFillColor');
    const btnTplEdNoFill = document.getElementById('btnTplEdNoFill');
    const btnTplEdBold = document.getElementById('btnTplEdBold');
    const btnTplEdItalic = document.getElementById('btnTplEdItalic');
    const btnTplEdUnderline = document.getElementById('btnTplEdUnderline');
    const btnTplEdAlignL = document.getElementById('btnTplEdAlignL');
    const btnTplEdAlignC = document.getElementById('btnTplEdAlignC');
    const btnTplEdAlignR = document.getElementById('btnTplEdAlignR');
    const tplEdLeftPct = document.getElementById('tplEdLeftPct');
    const tplEdTopPct = document.getElementById('tplEdTopPct');
    const tplEdWidthPct = document.getElementById('tplEdWidthPct');
    const tplEdHeightPct = document.getElementById('tplEdHeightPct');
    const btnTplEdDeleteBox = document.getElementById('btnTplEdDeleteBox');
    const btnTplEdAddBox = document.getElementById('btnTplEdAddBox');

    const tplEdThumbPicker = document.getElementById('tplEdThumbPicker');
    const tplEdThumbPickerTitle = document.getElementById('tplEdThumbPickerTitle');
    const btnTplEdThumbPickerClose = document.getElementById('btnTplEdThumbPickerClose');
    const tplEdThumbUploadInput = document.getElementById('tplEdThumbUploadInput');
    const tplEdThumbSavedList = document.getElementById('tplEdThumbSavedList');
    let tplEdThumbTargetIdx = 0;

    const closeThumbPicker = () => {
      if (tplEdThumbPicker) tplEdThumbPicker.style.display = 'none';
      if (tplEdThumbUploadInput) tplEdThumbUploadInput.value = '';
    };

    const replaceEditorPageWithThumbnail = (pageIdx, thumb) => {
      const cur = tplEditorState.slides[pageIdx];
      if (!cur || !thumb) return;
      const sw = cur.slideWidthPt || tplEditorState.slideWidthPt || 960;
      const sh = cur.slideHeightPt || tplEditorState.slideHeightPt || 540;
      const backup = cur.sourceKind === 'thumbnail' ? cur._originalBackup : cur;
      tplEditorState.slides[pageIdx] = {
        sourceKind: 'thumbnail',
        thumbnailId: thumb.id,
        name: thumb.name || 'Thumbnail Slide',
        thumbnail: thumb,
        slideWidthPt: sw,
        slideHeightPt: sh,
        textBoxes: [],
        _originalBackup: backup
      };
      tplEditorState.activeSlideIdx = pageIdx;
      tplEditorState.activeBoxKey = null;
      closeThumbPicker();
      renderTplEdPagesList();
      renderTplEdCanvas();
      renderTplEdBoxesList();
    };

    const openThumbPickerForPage = async (pageIdx) => {
      tplEdThumbTargetIdx = pageIdx;
      if (tplEdThumbPickerTitle) {
        tplEdThumbPickerTitle.textContent = `🖼️ Replace Page ${pageIdx + 1} with Thumbnail`;
      }
      if (mcqSavedThumbnails.length === 0) {
        await loadSavedThumbnails();
      }
      if (tplEdThumbSavedList) {
        tplEdThumbSavedList.innerHTML = '';
        if (mcqSavedThumbnails.length === 0) {
          const empty = document.createElement('span');
          empty.className = 'mcq-hint';
          empty.textContent = 'No saved thumbnails yet. Upload an image above.';
          tplEdThumbSavedList.appendChild(empty);
        } else {
          mcqSavedThumbnails.forEach((thumb) => {
            const card = document.createElement('div');
            card.className = 'mcq-thumb-card';
            const img = document.createElement('img');
            img.className = 'mcq-thumb-card-img';
            img.src = thumb.imageUrl;
            img.alt = thumb.name;
            const body = document.createElement('div');
            body.className = 'mcq-thumb-card-body';
            const nameEl = document.createElement('span');
            nameEl.className = 'mcq-item-name';
            nameEl.textContent = thumb.name;
            const dimEl = document.createElement('span');
            dimEl.className = 'mcq-item-sub';
            dimEl.textContent =
              thumb.widthPx && thumb.heightPx ? `${thumb.widthPx}×${thumb.heightPx} px` : 'Image';
            const useBtn = document.createElement('button');
            useBtn.type = 'button';
            useBtn.className = 'mcq-mini-btn';
            useBtn.style.width = '100%';
            useBtn.textContent = `Replace Page ${pageIdx + 1}`;
            useBtn.addEventListener('click', () => {
              replaceEditorPageWithThumbnail(tplEdThumbTargetIdx, thumb);
            });
            body.appendChild(nameEl);
            body.appendChild(dimEl);
            body.appendChild(useBtn);
            card.appendChild(img);
            card.appendChild(body);
            tplEdThumbSavedList.appendChild(card);
          });
        }
      }
      if (tplEdThumbPicker) tplEdThumbPicker.style.display = 'flex';
    };

    btnTplEdThumbPickerClose?.addEventListener('click', closeThumbPicker);
    tplEdThumbPicker?.addEventListener('click', (e) => {
      if (e.target === tplEdThumbPicker) closeThumbPicker();
    });
    tplEdThumbUploadInput?.addEventListener('change', async () => {
      const file = tplEdThumbUploadInput.files?.[0];
      if (!file) return;
      try {
        const fd = new FormData();
        fd.append('thumbnails', file);
        const resp = await fetch('/api/tools/mcq-thumbnails', { method: 'POST', body: fd });
        const data = await resp.json();
        if (!resp.ok || !data.thumbnail) {
          setTplEdStatus(data.error || 'Failed to upload thumbnail.', true);
          return;
        }
        await loadSavedThumbnails();
        replaceEditorPageWithThumbnail(tplEdThumbTargetIdx, data.thumbnail);
        setTplEdStatus(`Replaced Page ${tplEdThumbTargetIdx + 1} with "${data.thumbnail.name}".`, false);
      } catch (err) {
        setTplEdStatus(`Thumbnail upload failed: ${err.message}`, true);
      }
    });

    let tplEditorState = {
      open: false,
      savedTemplateId: null,
      uploadedFile: null,
      slideWidthPt: 960,
      slideHeightPt: 540,
      slides: [],
      activeSlideIdx: 0,
      activeBoxKey: null
    };

    const setTplEdStatus = (msg, isError = false) => {
      if (!tplEdStatus) return;
      if (!msg) {
        tplEdStatus.style.display = 'none';
        return;
      }
      tplEdStatus.textContent = msg;
      tplEdStatus.className = `mcq-status-banner ${isError ? 'is-error' : 'is-success'}`;
      tplEdStatus.style.display = 'block';
    };

    const closeTemplateEditor = () => {
      if (mcqTemplateEditorModal) mcqTemplateEditorModal.style.display = 'none';
      if (!mcqPreviewWrap?.classList.contains('ppt-fullpage')) {
        document.body.style.overflow = '';
      }
      tplEditorState.open = false;
      setTplEdStatus('');
    };

    const cloneEditorSlide = (src) => JSON.parse(JSON.stringify(src));

    const getBoxKey = (box, idx) =>
      box.key || (box.isNew ? `new_${idx}` : `sp_${box.spIndex ?? idx}`);

    const getVisibleBoxesOnSlide = (slide) => {
      if (!slide) return [];
      return (slide.textBoxes || [])
        .map((b, idx) => {
          b.key = getBoxKey(b, idx);
          return b;
        })
        .filter((b) => !b._deleted);
    };

    const getSelectedEditorBox = () => {
      const slide = tplEditorState.slides[tplEditorState.activeSlideIdx];
      const boxes = getVisibleBoxesOnSlide(slide);
      if (boxes.length === 0) return null;
      let found = boxes.find((b) => b.key === tplEditorState.activeBoxKey);
      if (!found) {
        found = boxes[0];
        tplEditorState.activeBoxKey = found.key;
      }
      return { slide, box: found };
    };

    const syncTplEdFormatBar = () => {
      const sel = getSelectedEditorBox();
      if (!sel) {
        tplEdFormatBar?.classList.add('disabled');
        return;
      }
      tplEdFormatBar?.classList.remove('disabled');
      const { slide, box } = sel;
      const st = box.style || {};

      if (tplEdFontFamily) {
        const curFont = st.fontFamily || '';
        const hasOption = Array.from(tplEdFontFamily.options).some((o) => o.value === curFont);
        if (curFont && !hasOption) {
          const opt = document.createElement('option');
          opt.value = curFont;
          opt.textContent = curFont;
          tplEdFontFamily.appendChild(opt);
        }
        tplEdFontFamily.value = curFont;
      }
      if (tplEdFontSize) tplEdFontSize.value = String(Math.round(st.fontSizePt || 20));
      if (tplEdTextColor) tplEdTextColor.value = /^#[0-9a-f]{6}$/i.test(st.color || '') ? st.color : '#FFFFFF';
      if (tplEdFillColor) {
        tplEdFillColor.value =
          box.fillColor && /^#[0-9a-f]{6}$/i.test(box.fillColor) ? box.fillColor : '#FFC000';
      }
      btnTplEdNoFill?.classList.toggle('active', !box.fillColor || box.fillColor === 'none');
      btnTplEdBold?.classList.toggle('active', Boolean(st.bold));
      btnTplEdBold?.setAttribute('aria-pressed', st.bold ? 'true' : 'false');
      btnTplEdItalic?.classList.toggle('active', Boolean(st.italic));
      btnTplEdItalic?.setAttribute('aria-pressed', st.italic ? 'true' : 'false');
      btnTplEdUnderline?.classList.toggle('active', Boolean(st.underline));
      btnTplEdUnderline?.setAttribute('aria-pressed', st.underline ? 'true' : 'false');

      const al = st.align || 'left';
      btnTplEdAlignL?.classList.toggle('active', al === 'left');
      btnTplEdAlignC?.classList.toggle('active', al === 'center');
      btnTplEdAlignR?.classList.toggle('active', al === 'right');

      const sw = slide.slideWidthPt || 960;
      const sh = slide.slideHeightPt || 540;
      if (tplEdLeftPct) tplEdLeftPct.value = String(Math.round((box.leftPt / sw) * 100));
      if (tplEdTopPct) tplEdTopPct.value = String(Math.round((box.topPt / sh) * 100));
      if (tplEdWidthPct) tplEdWidthPct.value = String(Math.round((box.widthPt / sw) * 100));
      if (tplEdHeightPct) tplEdHeightPct.value = String(Math.round((box.heightPt / sh) * 100));
    };

    const getEditorSlideDecorOverlapsBox = (decorEl, allOriginalBoxes) => {
      if (decorEl.kind !== 'decorShape') return false;
      return (allOriginalBoxes || []).some((b) => {
        const ref = b._origBounds || b;
        return (
          Math.abs((decorEl.leftPt || 0) - ref.leftPt) < 4 &&
          Math.abs((decorEl.topPt || 0) - ref.topPt) < 4 &&
          Math.abs((decorEl.widthPt || 0) - ref.widthPt) < 6 &&
          Math.abs((decorEl.heightPt || 0) - ref.heightPt) < 6
        );
      });
    };

    const renderTplEdCanvas = () => {
      if (!tplEdStage) return;
      const slide = tplEditorState.slides[tplEditorState.activeSlideIdx];
      if (!slide) return;

      const availW = Math.max(280, (tplEdCanvasOuter?.clientWidth || 640) - 24);
      const availH = Math.max(240, window.innerHeight * 0.62);
      const scale = Math.min(availW / slide.slideWidthPt, availH / slide.slideHeightPt);

      tplEdStage.innerHTML = '';
      tplEdStage.style.width = `${slide.slideWidthPt * scale}px`;
      tplEdStage.style.height = `${slide.slideHeightPt * scale}px`;

      const decor = slide.decor || {};
      tplEdStage.style.backgroundColor = decor.backgroundColor || '#FFFFFF';
      if (decor.backgroundImageUrl) {
        tplEdStage.style.backgroundImage = `url("${decor.backgroundImageUrl}")`;
        tplEdStage.style.backgroundSize = '100% 100%';
      } else {
        tplEdStage.style.backgroundImage = 'none';
      }

      const allBoxes = slide.textBoxes || [];
      const visibleBoxes = getVisibleBoxesOnSlide(slide);
      if (visibleBoxes.length > 0 && !visibleBoxes.some((b) => b.key === tplEditorState.activeBoxKey)) {
        tplEditorState.activeBoxKey = visibleBoxes[0].key;
      }

      if (slide.sourceKind === 'thumbnail' && slide.thumbnail) {
        tplEdStage.style.backgroundColor = '#000000';
        tplEdStage.style.backgroundImage = 'none';
        const thm = slide.thumbnail;
        const w = thm.widthPx > 0 ? thm.widthPx : slide.slideWidthPt;
        const h = thm.heightPx > 0 ? thm.heightPx : slide.slideHeightPt;
        const imgAspect = w / h;
        const slideAspect = slide.slideWidthPt / slide.slideHeightPt;
        let picL = 0;
        let picT = 0;
        let picW = slide.slideWidthPt;
        let picH = slide.slideHeightPt;
        if (Math.abs(imgAspect - slideAspect) / slideAspect > 0.025) {
          const fit = Math.min(slide.slideWidthPt / w, slide.slideHeightPt / h);
          picW = w * fit;
          picH = h * fit;
          picL = (slide.slideWidthPt - picW) / 2;
          picT = (slide.slideHeightPt - picH) / 2;
        }
        const img = document.createElement('img');
        img.className = 'mcq-el';
        img.src = thm.imageUrl || '';
        img.alt = thm.name || 'Thumbnail Slide';
        img.style.left = `${picL * scale}px`;
        img.style.top = `${picT * scale}px`;
        img.style.width = `${picW * scale}px`;
        img.style.height = `${picH * scale}px`;
        img.style.objectFit = 'fill';
        tplEdStage.appendChild(img);
      } else {
        (decor.decorElements || []).forEach((d) => {
        if (d.kind === 'decorImage') {
          const img = document.createElement('img');
          img.className = 'mcq-el';
          img.src = d.assetUrl;
          img.style.left = `${d.leftPt * scale}px`;
          img.style.top = `${d.topPt * scale}px`;
          img.style.width = `${d.widthPt * scale}px`;
          img.style.height = `${d.heightPt * scale}px`;
          img.style.objectFit = 'fill';
          tplEdStage.appendChild(img);
        } else if (d.kind === 'decorShape') {
          // Skip static decorShape when covered by an editable box so moving/deleting/recoloring stays clean
          if (getEditorSlideDecorOverlapsBox(d, allBoxes)) return;
          const div = document.createElement('div');
          div.className = 'mcq-el';
          div.style.left = `${d.leftPt * scale}px`;
          div.style.top = `${d.topPt * scale}px`;
          div.style.width = `${d.widthPt * scale}px`;
          div.style.height = `${d.heightPt * scale}px`;
          if (d.fillColor) div.style.backgroundColor = d.fillColor;
          if (d.text && d.textStyle) {
            div.style.display = 'flex';
            div.style.alignItems = 'center';
            div.style.padding = `0 ${6 * scale}px`;
            div.style.color = d.textStyle.color;
            div.style.fontFamily = d.textStyle.fontFamily;
            div.style.fontSize = `${d.textStyle.fontSizePt * scale}px`;
            div.style.fontWeight = d.textStyle.bold ? '700' : '400';
            div.textContent = d.text;
          }
          tplEdStage.appendChild(div);
        }
      });
      }

      visibleBoxes.forEach((box) => {
        const isActive = tplEditorState.activeBoxKey === box.key;
        const div = document.createElement('div');
        div.className = `mcq-el mcq-textbox tpl-ed-box-overlay${isActive ? ' active' : ''}`;
        div.style.left = `${box.leftPt * scale}px`;
        div.style.top = `${box.topPt * scale}px`;
        div.style.width = `${box.widthPt * scale}px`;
        div.style.height = `${box.heightPt * scale}px`;
        div.style.padding = `${3 * scale}px ${6 * scale}px`;
        if (box.fillColor && box.fillColor !== 'none') {
          div.style.backgroundColor = box.fillColor;
        }
        const st = box.style || {};
        div.style.fontFamily = st.fontFamily || 'Arial';
        div.style.fontSize = `${(st.fontSizePt || 20) * scale}px`;
        div.style.fontWeight = st.bold ? '700' : '400';
        div.style.fontStyle = st.italic ? 'italic' : 'normal';
        div.style.textDecoration = st.underline ? 'underline' : 'none';
        div.style.color = st.color || '#FFFFFF';
        div.style.textAlign = st.align || 'left';
        div.style.whiteSpace = 'pre-wrap';
        div.title = `${box.shapeName}: drag to move`;
        div.textContent = box.text || '';

        // Drag to move
        div.addEventListener('pointerdown', (e) => {
          if (e.target?.classList?.contains('tpl-ed-resize-handle')) return;
          e.preventDefault();
          if (tplEditorState.activeBoxKey !== box.key) {
            tplEditorState.activeBoxKey = box.key;
            renderTplEdBoxesList();
            syncTplEdFormatBar();
            Array.from(tplEdStage.querySelectorAll('.tpl-ed-box-overlay')).forEach((el) =>
              el.classList.remove('active')
            );
            div.classList.add('active');
          }
          const startX = e.clientX;
          const startY = e.clientY;
          const origL = box.leftPt;
          const origT = box.topPt;
          let moved = false;

          const onMove = (mv) => {
            const dxPt = (mv.clientX - startX) / scale;
            const dyPt = (mv.clientY - startY) / scale;
            if (Math.abs(dxPt) > 0.8 || Math.abs(dyPt) > 0.8) moved = true;
            box.leftPt = Math.max(0, Math.min(slide.slideWidthPt - box.widthPt, origL + dxPt));
            box.topPt = Math.max(0, Math.min(slide.slideHeightPt - box.heightPt, origT + dyPt));
            box._edited = true;
            div.style.left = `${box.leftPt * scale}px`;
            div.style.top = `${box.topPt * scale}px`;
            syncTplEdFormatBar();
          };
          const onUp = () => {
            window.removeEventListener('pointermove', onMove);
            window.removeEventListener('pointerup', onUp);
            if (!moved) {
              renderTplEdCanvas();
              const targetTa = tplEdBoxesList?.querySelector(`[data-box-key="${box.key}"]`);
              targetTa?.focus();
              targetTa?.scrollIntoView({ block: 'nearest' });
            }
          };
          window.addEventListener('pointermove', onMove);
          window.addEventListener('pointerup', onUp);
        });

        if (isActive) {
          const handle = document.createElement('div');
          handle.className = 'tpl-ed-resize-handle';
          handle.title = 'Drag to resize box';
          handle.addEventListener('pointerdown', (e) => {
            e.preventDefault();
            e.stopPropagation();
            const startX = e.clientX;
            const startY = e.clientY;
            const origW = box.widthPt;
            const origH = box.heightPt;
            const onMove = (mv) => {
              const dxPt = (mv.clientX - startX) / scale;
              const dyPt = (mv.clientY - startY) / scale;
              box.widthPt = Math.max(30, Math.min(slide.slideWidthPt - box.leftPt, origW + dxPt));
              box.heightPt = Math.max(20, Math.min(slide.slideHeightPt - box.topPt, origH + dyPt));
              box._edited = true;
              div.style.width = `${box.widthPt * scale}px`;
              div.style.height = `${box.heightPt * scale}px`;
              syncTplEdFormatBar();
            };
            const onUp = () => {
              window.removeEventListener('pointermove', onMove);
              window.removeEventListener('pointerup', onUp);
            };
            window.addEventListener('pointermove', onMove);
            window.addEventListener('pointerup', onUp);
          });
          div.appendChild(handle);
        }

        tplEdStage.appendChild(div);
      });

      syncTplEdFormatBar();
    };

    const renderTplEdBoxesList = () => {
      if (!tplEdBoxesList) return;
      const slide = tplEditorState.slides[tplEditorState.activeSlideIdx];
      tplEdBoxesList.innerHTML = '';
      if (!slide) return;

      if (tplEdBoxesHeader) {
        tplEdBoxesHeader.textContent = `Page ${tplEditorState.activeSlideIdx + 1} Text Boxes`;
      }

      const boxes = getVisibleBoxesOnSlide(slide);
      if (boxes.length === 0) {
        const empty = document.createElement('span');
        empty.className = 'mcq-hint';
        empty.textContent = 'No text boxes on this page. Click "+ Text Box" to add one.';
        tplEdBoxesList.appendChild(empty);
        syncTplEdFormatBar();
        return;
      }

      boxes.forEach((box, bIdx) => {
        const boxKey = box.key;
        const card = document.createElement('div');
        card.className = `tpl-ed-box-card${tplEditorState.activeBoxKey === boxKey ? ' active' : ''}`;

        const lbl = document.createElement('div');
        lbl.className = 'tpl-ed-box-label';
        const nameSpan = document.createElement('span');
        nameSpan.textContent = box.shapeName || `TextBox ${bIdx + 1}`;

        const metaRight = document.createElement('span');
        metaRight.className = 'mcq-item-actions';
        const sizeSpan = document.createElement('span');
        sizeSpan.className = 'mcq-item-sub';
        sizeSpan.textContent = `${Math.round(box.style?.fontSizePt || 20)}pt`;
        const delBoxBtn = document.createElement('button');
        delBoxBtn.type = 'button';
        delBoxBtn.className = 'mcq-mini-btn danger';
        delBoxBtn.textContent = '✕';
        delBoxBtn.title = `Delete ${box.shapeName}`;
        delBoxBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          box._deleted = true;
          if (tplEditorState.activeBoxKey === boxKey) tplEditorState.activeBoxKey = null;
          renderTplEdCanvas();
          renderTplEdBoxesList();
          renderTplEdPagesList();
        });
        metaRight.appendChild(sizeSpan);
        metaRight.appendChild(delBoxBtn);
        lbl.appendChild(nameSpan);
        lbl.appendChild(metaRight);

        const ta = document.createElement('textarea');
        ta.className = 'tpl-ed-textarea';
        ta.dataset.boxKey = boxKey;
        ta.value = box.text || '';
        ta.addEventListener('focus', () => {
          if (tplEditorState.activeBoxKey !== boxKey) {
            tplEditorState.activeBoxKey = boxKey;
            renderTplEdCanvas();
            Array.from(tplEdBoxesList.children).forEach((c) => c.classList.remove('active'));
            card.classList.add('active');
          }
        });
        ta.addEventListener('input', () => {
          box.text = ta.value;
          box._edited = true;
          renderTplEdCanvas();
          renderTplEdPagesList();
        });

        card.appendChild(lbl);
        card.appendChild(ta);
        tplEdBoxesList.appendChild(card);
      });
      syncTplEdFormatBar();
    };

    const updateActiveEditorBox = (mutator) => {
      const sel = getSelectedEditorBox();
      if (!sel) return;
      mutator(sel.box, sel.slide);
      sel.box._edited = true;
      renderTplEdCanvas();
      renderTplEdBoxesList();
      renderTplEdPagesList();
    };

    tplEdFontFamily?.addEventListener('change', () => {
      let chosen = tplEdFontFamily.value;
      if (chosen === '__custom__') {
        const custom = window.prompt('Enter exact font family name (e.g., Noto Sans):');
        if (!custom || !custom.trim()) {
          syncTplEdFormatBar();
          return;
        }
        chosen = custom.trim();
      }
      updateActiveEditorBox((b) => {
        b.style = b.style || {};
        b.style.fontFamily = chosen || b.style.fontFamily;
      });
    });
    tplEdFontSize?.addEventListener('input', () => {
      const val = Number(tplEdFontSize.value);
      if (!Number.isFinite(val) || val < 6 || val > 120) return;
      updateActiveEditorBox((b) => {
        b.style = b.style || {};
        b.style.fontSizePt = val;
      });
    });
    tplEdTextColor?.addEventListener('input', () =>
      updateActiveEditorBox((b) => {
        b.style = b.style || {};
        b.style.color = tplEdTextColor.value.toUpperCase();
      })
    );
    tplEdFillColor?.addEventListener('input', () =>
      updateActiveEditorBox((b) => {
        b.fillColor = tplEdFillColor.value.toUpperCase();
      })
    );
    btnTplEdNoFill?.addEventListener('click', () =>
      updateActiveEditorBox((b) => {
        b.fillColor = 'none';
      })
    );
    btnTplEdBold?.addEventListener('click', () =>
      updateActiveEditorBox((b) => {
        b.style = b.style || {};
        b.style.bold = !b.style.bold;
      })
    );
    btnTplEdItalic?.addEventListener('click', () =>
      updateActiveEditorBox((b) => {
        b.style = b.style || {};
        b.style.italic = !b.style.italic;
      })
    );
    btnTplEdUnderline?.addEventListener('click', () =>
      updateActiveEditorBox((b) => {
        b.style = b.style || {};
        b.style.underline = !b.style.underline;
      })
    );
    [
      [btnTplEdAlignL, 'left'],
      [btnTplEdAlignC, 'center'],
      [btnTplEdAlignR, 'right']
    ].forEach(([btn, al]) => {
      btn?.addEventListener('click', () =>
        updateActiveEditorBox((b) => {
          b.style = b.style || {};
          b.style.align = al;
        })
      );
    });
    tplEdLeftPct?.addEventListener('input', () =>
      updateActiveEditorBox((b, s) => {
        const pct = Math.max(0, Math.min(95, Number(tplEdLeftPct.value) || 0));
        b.leftPt = ((s.slideWidthPt || 960) * pct) / 100;
      })
    );
    tplEdTopPct?.addEventListener('input', () =>
      updateActiveEditorBox((b, s) => {
        const pct = Math.max(0, Math.min(95, Number(tplEdTopPct.value) || 0));
        b.topPt = ((s.slideHeightPt || 540) * pct) / 100;
      })
    );
    tplEdWidthPct?.addEventListener('input', () =>
      updateActiveEditorBox((b, s) => {
        const pct = Math.max(3, Math.min(100, Number(tplEdWidthPct.value) || 10));
        b.widthPt = ((s.slideWidthPt || 960) * pct) / 100;
      })
    );
    tplEdHeightPct?.addEventListener('input', () =>
      updateActiveEditorBox((b, s) => {
        const pct = Math.max(3, Math.min(100, Number(tplEdHeightPct.value) || 10));
        b.heightPt = ((s.slideHeightPt || 540) * pct) / 100;
      })
    );
    btnTplEdDeleteBox?.addEventListener('click', () => {
      const sel = getSelectedEditorBox();
      if (!sel) return;
      sel.box._deleted = true;
      tplEditorState.activeBoxKey = null;
      renderTplEdCanvas();
      renderTplEdBoxesList();
      renderTplEdPagesList();
    });
    btnTplEdAddBox?.addEventListener('click', () => {
      const slide = tplEditorState.slides[tplEditorState.activeSlideIdx];
      if (!slide) return;
      slide.textBoxes = slide.textBoxes || [];
      const sw = slide.slideWidthPt || 960;
      const sh = slide.slideHeightPt || 540;
      const newKey = `new_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
      slide.textBoxes.push({
        key: newKey,
        isNew: true,
        shapeName: `TextBox ${slide.textBoxes.length + 1}`,
        leftPt: sw * 0.15,
        topPt: sh * 0.2,
        widthPt: sw * 0.65,
        heightPt: 68,
        fillColor: null,
        style: {
          fontFamily: 'Cambria',
          fontSizePt: 24,
          bold: false,
          italic: false,
          underline: false,
          color: '#FFFFFF',
          align: 'left'
        },
        text: 'New Text',
        _edited: true
      });
      tplEditorState.activeBoxKey = newKey;
      renderTplEdCanvas();
      renderTplEdBoxesList();
      renderTplEdPagesList();
    });

    const renderTplEdPagesList = () => {
      if (!tplEdPagesList) return;
      if (tplEdPageCount) tplEdPageCount.textContent = String(tplEditorState.slides.length);
      tplEdPagesList.innerHTML = '';

      tplEditorState.slides.forEach((s, idx) => {
        const row = document.createElement('div');
        row.className = `tpl-ed-page-row${idx === tplEditorState.activeSlideIdx ? ' active' : ''}`;
        row.setAttribute('role', 'listitem');

        const top = document.createElement('div');
        top.className = 'tpl-ed-page-top';

        const title = document.createElement('span');
        title.className = 'tpl-ed-page-title';
        title.textContent =
          s.sourceKind === 'blank'
            ? `Page ${idx + 1} (Blank)`
            : s.sourceKind === 'thumbnail'
              ? `Page ${idx + 1} (🖼️)`
              : `Page ${idx + 1}`;

        const actions = document.createElement('div');
        actions.className = 'mcq-item-actions';

        const thumbBtn = document.createElement('button');
        thumbBtn.type = 'button';
        thumbBtn.className = 'mcq-mini-btn';
        thumbBtn.textContent = '🖼️ Replace';
        thumbBtn.title = 'Replace this page with a thumbnail (saved or upload)';
        thumbBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          tplEditorState.activeSlideIdx = idx;
          tplEditorState.activeBoxKey = null;
          renderTplEdPagesList();
          renderTplEdCanvas();
          renderTplEdBoxesList();
          openThumbPickerForPage(idx);
        });
        actions.appendChild(thumbBtn);

        if (s.sourceKind === 'thumbnail' && s._originalBackup) {
          const restoreBtn = document.createElement('button');
          restoreBtn.type = 'button';
          restoreBtn.className = 'mcq-mini-btn';
          restoreBtn.textContent = '↺';
          restoreBtn.title = 'Restore original page';
          restoreBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            tplEditorState.slides[idx] = cloneEditorSlide(s._originalBackup);
            tplEditorState.activeSlideIdx = idx;
            tplEditorState.activeBoxKey = null;
            renderTplEdPagesList();
            renderTplEdCanvas();
            renderTplEdBoxesList();
          });
          actions.appendChild(restoreBtn);
        }

        const upBtn = document.createElement('button');
        upBtn.type = 'button';
        upBtn.className = 'mcq-mini-btn';
        upBtn.textContent = '↑';
        upBtn.disabled = idx === 0;
        upBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          if (idx > 0) {
            const tmp = tplEditorState.slides[idx - 1];
            tplEditorState.slides[idx - 1] = tplEditorState.slides[idx];
            tplEditorState.slides[idx] = tmp;
            tplEditorState.activeSlideIdx = idx - 1;
            renderTplEdPagesList();
            renderTplEdCanvas();
            renderTplEdBoxesList();
          }
        });

        const downBtn = document.createElement('button');
        downBtn.type = 'button';
        downBtn.className = 'mcq-mini-btn';
        downBtn.textContent = '↓';
        downBtn.disabled = idx === tplEditorState.slides.length - 1;
        downBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          if (idx < tplEditorState.slides.length - 1) {
            const tmp = tplEditorState.slides[idx + 1];
            tplEditorState.slides[idx + 1] = tplEditorState.slides[idx];
            tplEditorState.slides[idx] = tmp;
            tplEditorState.activeSlideIdx = idx + 1;
            renderTplEdPagesList();
            renderTplEdCanvas();
            renderTplEdBoxesList();
          }
        });

        const rmBtn = document.createElement('button');
        rmBtn.type = 'button';
        rmBtn.className = 'mcq-mini-btn danger';
        rmBtn.textContent = '✕';
        rmBtn.title = 'Remove this page';
        rmBtn.disabled = tplEditorState.slides.length <= 1;
        rmBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          if (tplEditorState.slides.length <= 1) return;
          tplEditorState.slides.splice(idx, 1);
          tplEditorState.activeSlideIdx = Math.min(
            tplEditorState.activeSlideIdx,
            tplEditorState.slides.length - 1
          );
          tplEditorState.activeBoxKey = null;
          renderTplEdPagesList();
          renderTplEdCanvas();
          renderTplEdBoxesList();
        });

        actions.appendChild(upBtn);
        actions.appendChild(downBtn);
        actions.appendChild(rmBtn);
        top.appendChild(title);
        top.appendChild(actions);

        const snippetText =
          s.sourceKind === 'thumbnail'
            ? `Thumbnail: ${s.name || 'Image'}`
            : getVisibleBoxesOnSlide(s)
                .map((b) => (b.text || '').trim())
                .filter(Boolean)
                .join(' · ') || 'No text';
        const sub = document.createElement('span');
        sub.className = 'tpl-ed-page-sub';
        sub.textContent = snippetText;

        row.appendChild(top);
        row.appendChild(sub);
        row.addEventListener('click', () => {
          tplEditorState.activeSlideIdx = idx;
          tplEditorState.activeBoxKey = null;
          renderTplEdPagesList();
          renderTplEdCanvas();
          renderTplEdBoxesList();
        });
        tplEdPagesList.appendChild(row);
      });
    };

    const openTemplateEditor = async ({ savedTemplateId = null, file = null } = {}) => {
      if (!savedTemplateId && !file) {
        showMcqStatus('Please select or upload a .pptx template first.', true);
        return;
      }
      try {
        const fd = new FormData();
        if (file) {
          fd.append('template', file);
        } else {
          fd.append('savedTemplateId', savedTemplateId);
        }
        showMcqStatus('Loading template into editor...', false);
        const resp = await fetch('/api/tools/template-editor/inspect', {
          method: 'POST',
          body: fd
        });
        const data = await resp.json();
        if (!resp.ok) {
          showMcqStatus(data.error || 'Could not open template editor.', true);
          return;
        }
        if (mcqStatusBanner) mcqStatusBanner.style.display = 'none';

        const preparedSlides = (data.slides || []).map((s) => ({
          ...s,
          textBoxes: (s.textBoxes || []).map((b, bIdx) => ({
            ...b,
            key: `sp_${b.spIndex ?? bIdx}`,
            _origBounds: {
              leftPt: b.leftPt,
              topPt: b.topPt,
              widthPt: b.widthPt,
              heightPt: b.heightPt
            }
          }))
        }));

        tplEditorState = {
          open: true,
          savedTemplateId: data.savedTemplateId || null,
          uploadedFile: file || null,
          slideWidthPt: data.slideWidthPt || 960,
          slideHeightPt: data.slideHeightPt || 540,
          slides: preparedSlides,
          activeSlideIdx: 0,
          activeBoxKey: null
        };

        if (tplEdNameInput) {
          tplEdNameInput.value =
            (mcqSaveTemplateName?.value || '').trim() || data.templateName || 'Edited Template';
        }
        if (btnTplEdSaveUpdate) {
          btnTplEdSaveUpdate.textContent = tplEditorState.savedTemplateId
            ? '✓ Save Changes & Reuse'
            : '💾 Save & Reuse Template';
        }
        if (btnTplEdSaveAsNew) {
          btnTplEdSaveAsNew.style.display = tplEditorState.savedTemplateId ? 'inline-block' : 'none';
        }

        if (mcqTemplateEditorModal) mcqTemplateEditorModal.style.display = 'flex';
        document.body.style.overflow = 'hidden';
        setTplEdStatus('');
        renderTplEdPagesList();
        renderTplEdCanvas();
        renderTplEdBoxesList();
      } catch (err) {
        showMcqStatus(`Failed to open template editor: ${err.message}`, true);
      }
    };

    const saveTemplateEditor = async (saveMode) => {
      if (!tplEditorState.slides || tplEditorState.slides.length === 0) {
        setTplEdStatus('Template must have at least 1 slide.', true);
        return;
      }
      const serializeBoxPayload = (b) => ({
        spIndex: b.spIndex,
        shapeName: b.shapeName,
        deleted: Boolean(b._deleted),
        text: b.text,
        fontFamily: b.style?.fontFamily,
        fontSizePt: b.style?.fontSizePt,
        color: b.style?.color,
        bold: b.style?.bold,
        italic: b.style?.italic,
        underline: b.style?.underline,
        align: b.style?.align,
        fillColor: b.fillColor === null ? undefined : b.fillColor,
        leftPt: b.leftPt,
        topPt: b.topPt,
        widthPt: b.widthPt,
        heightPt: b.heightPt
      });

      const slideOps = tplEditorState.slides.map((s) => {
        if (s.sourceKind === 'thumbnail') {
          const addedBoxes = (s.textBoxes || [])
            .filter((b) => b.isNew && !b._deleted)
            .map(serializeBoxPayload);
          return {
            sourceKind: 'thumbnail',
            thumbnailId: s.thumbnailId,
            name: s.name || 'Thumbnail',
            addedBoxes
          };
        }
        if (s.sourceKind === 'blank') {
          const allBoxes = (s.textBoxes || []).filter((b) => !b._deleted);
          const primary = allBoxes[0];
          const extra = allBoxes.slice(1).map(serializeBoxPayload);
          return {
            sourceKind: 'blank',
            baseSlideIndex: s.baseSlideIndex ?? 0,
            ...(primary ? serializeBoxPayload(primary) : { text: '' }),
            addedBoxes: extra
          };
        }
        const textEdits = (s.textBoxes || [])
          .filter((b) => !b.isNew && (b._edited || b._deleted))
          .map(serializeBoxPayload);
        const addedBoxes = (s.textBoxes || [])
          .filter((b) => b.isNew && !b._deleted)
          .map(serializeBoxPayload);
        return {
          sourceKind: 'original',
          sourceSlideIndex: s.sourceSlideIndex,
          textEdits,
          addedBoxes
        };
      });

      const fd = new FormData();
      if (tplEditorState.uploadedFile) {
        fd.append('template', tplEditorState.uploadedFile);
      } else if (tplEditorState.savedTemplateId) {
        fd.append('savedTemplateId', tplEditorState.savedTemplateId);
      }
      fd.append('saveMode', saveMode);
      fd.append('templateName', (tplEdNameInput?.value || '').trim());
      fd.append('slideOps', JSON.stringify(slideOps));

      [btnTplEdDownload, btnTplEdSaveAsNew, btnTplEdSaveUpdate].forEach((b) => {
        if (b) b.disabled = true;
      });
      setTplEdStatus('Saving edited template...', false);

      try {
        const resp = await fetch('/api/tools/template-editor/save', {
          method: 'POST',
          body: fd
        });
        if (!resp.ok) {
          const errData = await resp.json().catch(() => ({}));
          setTplEdStatus(errData.error || 'Failed to save template changes.', true);
          return;
        }

        if (saveMode === 'download') {
          const blob = await resp.blob();
          const disp = resp.headers.get('Content-Disposition') || '';
          const m = /filename="([^"]+)"/i.exec(disp);
          const filename = m ? m[1] : 'edited-template.pptx';
          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = filename;
          document.body.appendChild(a);
          a.click();
          a.remove();
          URL.revokeObjectURL(url);
          setTplEdStatus(`Downloaded ${filename}.`, false);
          return;
        }

        const data = await resp.json();
        const savedTpl = data.template;
        selectedSavedTemplateId = savedTpl?.id || tplEditorState.savedTemplateId;
        if (mcqTemplateInput) mcqTemplateInput.value = '';
        if (mcqSaveTemplateRow) mcqSaveTemplateRow.style.display = 'none';
        closeTemplateEditor();
        await loadSavedTemplates();
        if (selectedSavedTemplateId) {
          await inspectSavedTemplateById(selectedSavedTemplateId);
        }
        showMcqStatus(
          `Template "${savedTpl?.name || 'Updated'}" saved (${savedTpl?.totalSlides || slideOps.length} slides) and selected for reuse.`,
          false
        );
      } catch (err) {
        setTplEdStatus(`Save error: ${err.message}`, true);
      } finally {
        [btnTplEdDownload, btnTplEdSaveAsNew, btnTplEdSaveUpdate].forEach((b) => {
          if (b) b.disabled = false;
        });
      }
    };

    if (btnEditSelectedSavedTemplate) {
      btnEditSelectedSavedTemplate.addEventListener('click', () => {
        if (selectedSavedTemplateId) {
          openTemplateEditor({ savedTemplateId: selectedSavedTemplateId });
        }
      });
    }
    if (btnEditUploadedTemplate) {
      btnEditUploadedTemplate.addEventListener('click', () => {
        const file = mcqTemplateInput?.files?.[0];
        if (file) {
          openTemplateEditor({ file });
        }
      });
    }
    if (btnTplEdDupSlide) {
      btnTplEdDupSlide.addEventListener('click', () => {
        const cur = tplEditorState.slides[tplEditorState.activeSlideIdx];
        if (!cur) return;
        const copy = cloneEditorSlide(cur);
        tplEditorState.slides.splice(tplEditorState.activeSlideIdx + 1, 0, copy);
        tplEditorState.activeSlideIdx += 1;
        tplEditorState.activeBoxKey = null;
        renderTplEdPagesList();
        renderTplEdCanvas();
        renderTplEdBoxesList();
      });
    }
    if (btnTplEdAddBlank) {
      btnTplEdAddBlank.addEventListener('click', () => {
        const cur = tplEditorState.slides[tplEditorState.activeSlideIdx];
        const baseIdx = cur && cur.sourceKind === 'original' ? cur.sourceSlideIndex : 0;
        const sw = tplEditorState.slideWidthPt || 960;
        const sh = tplEditorState.slideHeightPt || 540;
        const blankSlide = {
          sourceKind: 'blank',
          baseSlideIndex: baseIdx,
          slideWidthPt: sw,
          slideHeightPt: sh,
          decor: cur?.decor
            ? {
                backgroundColor: cur.decor.backgroundColor,
                backgroundImageUrl: cur.decor.backgroundImageUrl,
                decorElements: (cur.decor.decorElements || []).filter((d) => d.kind === 'decorImage')
              }
            : { backgroundColor: '#111827', decorElements: [] },
          textBoxes: [
            {
              key: 'blank_title',
              isNew: true,
              shapeName: 'Slide_Title',
              leftPt: sw * 0.1,
              topPt: sh * 0.25,
              widthPt: sw * 0.8,
              heightPt: sh * 0.45,
              fillColor: null,
              style: {
                fontFamily: 'Cambria',
                fontSizePt: 36,
                bold: true,
                italic: false,
                underline: false,
                color: '#FFFFFF',
                align: 'center'
              },
              text: 'Section Title',
              _edited: true
            }
          ]
        };
        tplEditorState.slides.splice(tplEditorState.activeSlideIdx + 1, 0, blankSlide);
        tplEditorState.activeSlideIdx += 1;
        tplEditorState.activeBoxKey = 'blank_title';
        renderTplEdPagesList();
        renderTplEdCanvas();
        renderTplEdBoxesList();
      });
    }
    [tplEdBackdrop, btnTplEdClose, btnTplEdCancel].forEach((el) => {
      el?.addEventListener('click', closeTemplateEditor);
    });
    btnTplEdDownload?.addEventListener('click', () => saveTemplateEditor('download'));
    btnTplEdSaveAsNew?.addEventListener('click', () => saveTemplateEditor('save-as-new'));
    btnTplEdSaveUpdate?.addEventListener('click', () =>
      saveTemplateEditor(tplEditorState.savedTemplateId ? 'update' : 'save-as-new')
    );

    if (mcqTemplateInput) {
      mcqTemplateInput.addEventListener('change', async () => {
        const file = mcqTemplateInput.files?.[0];
        if (mcqSaveTemplateRow) {
          mcqSaveTemplateRow.style.display = file ? 'flex' : 'none';
        }
        if (file) {
          selectedSavedTemplateId = null;
          renderSavedTemplates();
        }
        mcqInspectInfo = null;
        if (mcqSlideWarning) mcqSlideWarning.style.display = 'none';
        if (!file || !mcqTemplateInspectBox) {
          if (mcqTemplateInspectBox) mcqTemplateInspectBox.style.display = 'none';
          return;
        }
        mcqTemplateInspectBox.style.display = 'block';
        mcqTemplateInspectBox.textContent = 'Inspecting template slides...';
        try {
          const fd = new FormData();
          fd.append('template', file);
          const resp = await fetch('/api/tools/inspect-pptx', { method: 'POST', body: fd });
          const data = await resp.json();
          if (!resp.ok) {
            mcqTemplateInspectBox.textContent = data.error || 'Could not inspect template.';
            return;
          }
          applyInspectData(data);
        } catch (err) {
          mcqTemplateInspectBox.textContent = `Inspection error: ${err.message}`;
        }
      });
    }

    const buildMcqFormData = () => {
      const templateFile = mcqTemplateInput?.files?.[0];
      const docxList =
        mcqDocxQueue.length > 0
          ? mcqDocxQueue
          : Array.from(mcqQuestionsInput?.files || []);
      const startSlideNumber = parseInt(mcqStartSlideInput?.value || '1', 10);
      if (!templateFile && !selectedSavedTemplateId) {
        showMcqStatus('Please upload a PowerPoint template (.pptx) or select a saved template.', true);
        mcqTemplateInput?.focus();
        return null;
      }
      if (docxList.length === 0) {
        showMcqStatus('Please select one or more Word (.docx) or CSV (.csv) question bank files.', true);
        mcqQuestionsInput?.focus();
        return null;
      }
      const rawStartQ = (mcqStartQuestionInput?.value || '1').trim();
      const startQuestionNumber = Number(rawStartQ || '1');
      if (!Number.isInteger(startQuestionNumber) || startQuestionNumber < 1) {
        showMcqStatus('Start Question Number must be a valid positive integer (1 or higher).', true);
        mcqStartQuestionInput?.focus();
        return null;
      }
      const fd = new FormData();
      if (templateFile) {
        fd.append('template', templateFile);
      } else {
        fd.append('savedTemplateId', selectedSavedTemplateId);
      }
      docxList.forEach((df) => fd.append('questions', df));
      fd.append('startSlideNumber', String(startSlideNumber));
      fd.append('startQuestionNumber', String(startQuestionNumber));
      if (chkMcqJustifyQuestion?.checked) {
        fd.append('justifyQuestion', 'true');
        fd.append('questionAlign', 'justify');
      }

      if (chkAutoAddMcqShapes?.checked) {
        fd.append('autoAddShapes', 'true');
        fd.append('shapeConfig', JSON.stringify(getShapeConfigPayload()));
      }

      const fontOverride = getFontOverridePayload();
      if (Object.keys(fontOverride).length > 0) {
        fd.append('fontOverride', JSON.stringify(fontOverride));
      }

      if (mcqThumbnailPlacements.length > 0) {
        const placementsPayload = mcqThumbnailPlacements.map((p) => ({
          source: 'saved',
          thumbnailId: p.thumbnailId,
          name: p.name,
          position:
            p.mode === 'exact'
              ? Math.max(1, parseInt(p.exactPosition || '1', 10) || 1)
              : p.position || 'start'
        }));
        fd.append('thumbnailPlacements', JSON.stringify(placementsPayload));
      }
      return fd;
    };

    const mcqPreviewDeckTitle = document.getElementById('mcqPreviewDeckTitle');
    const mcqStageOuter = document.getElementById('mcqStageOuter');
    const btnMcqFullPage = document.getElementById('btnMcqFullPage');
    const btnMcqFullscreen = document.getElementById('btnMcqFullscreen');
    const mcqFullscreenHud = document.getElementById('mcqFullscreenHud');
    const mcqFsCounter = document.getElementById('mcqFsCounter');
    const btnFsPrev = document.getElementById('btnFsPrev');
    const btnFsNext = document.getElementById('btnFsNext');
    const btnFsExit = document.getElementById('btnFsExit');

    const isMcqFullPage = () => Boolean(mcqPreviewWrap?.classList.contains('ppt-fullpage'));

    const isMcqFullscreen = () =>
      Boolean(
        (document.fullscreenElement && document.fullscreenElement === mcqStageOuter) ||
          mcqStageOuter?.classList.contains('ppt-fs-fallback')
      );

    const renderSlideStageContent = (stageEl, slide, scale, showGuides) => {
      if (!stageEl || !slide) return;
      const stageWidth = slide.slideWidthPt * scale;
      const stageHeight = slide.slideHeightPt * scale;
      stageEl.innerHTML = '';
      stageEl.style.width = `${stageWidth}px`;
      stageEl.style.height = `${stageHeight}px`;

      if (slide.kind === 'thumbnail') {
        stageEl.style.backgroundColor = '#000000';
        stageEl.style.backgroundImage = 'none';
        const bounds = slide.bounds || {
          leftPt: 0,
          topPt: 0,
          widthPt: slide.slideWidthPt,
          heightPt: slide.slideHeightPt
        };
        const img = document.createElement('img');
        img.className = 'mcq-el';
        img.src = slide.assetUrl || '';
        img.alt = slide.name || 'Thumbnail Slide';
        img.style.left = `${bounds.leftPt * scale}px`;
        img.style.top = `${bounds.topPt * scale}px`;
        img.style.width = `${bounds.widthPt * scale}px`;
        img.style.height = `${bounds.heightPt * scale}px`;
        img.style.objectFit = 'contain';
        stageEl.appendChild(img);
        return;
      }

      const decor =
        slide.kind === 'template'
          ? slide.decor || {}
          : mcqPreviewState.templateDecor || slide.decor || slide;

      stageEl.style.backgroundColor = decor.backgroundColor || '#FFFFFF';
      const bgImgUrl = decor.backgroundImageUrl || decor.backgroundImage;
      if (bgImgUrl) {
        stageEl.style.backgroundImage = `url("${bgImgUrl}")`;
        stageEl.style.backgroundSize = '100% 100%';
      } else {
        stageEl.style.backgroundImage = 'none';
      }

      (decor.decorElements || []).forEach((d) => {
        if (d.kind === 'decorImage') {
          const img = document.createElement('img');
          img.className = 'mcq-el';
          img.src = d.assetUrl || d.dataUri;
          img.style.left = `${d.leftPt * scale}px`;
          img.style.top = `${d.topPt * scale}px`;
          img.style.width = `${d.widthPt * scale}px`;
          img.style.height = `${d.heightPt * scale}px`;
          img.style.objectFit = 'fill';
          stageEl.appendChild(img);
        } else if (d.kind === 'decorShape') {
          const div = document.createElement('div');
          div.className = 'mcq-el';
          div.style.left = `${d.leftPt * scale}px`;
          div.style.top = `${d.topPt * scale}px`;
          div.style.width = `${d.widthPt * scale}px`;
          div.style.height = `${d.heightPt * scale}px`;
          if (d.fillColor) div.style.backgroundColor = d.fillColor;
          if (d.text && d.textStyle) {
            div.style.display = 'flex';
            div.style.alignItems = 'center';
            div.style.padding = `0 ${6 * scale}px`;
            div.style.color = d.textStyle.color;
            div.style.fontFamily = d.textStyle.fontFamily;
            div.style.fontSize = `${d.textStyle.fontSizePt * scale}px`;
            div.style.fontWeight = d.textStyle.bold ? '700' : '400';
            div.style.justifyContent =
              d.textStyle.align === 'center'
                ? 'center'
                : d.textStyle.align === 'right'
                  ? 'flex-end'
                  : 'flex-start';
            div.textContent = d.text;
          }
          stageEl.appendChild(div);
        }
      });

      if (slide.kind === 'template') {
        return;
      }

      const renderTextBox = (box, tagLabel) => {
        const div = document.createElement('div');
        div.className = `mcq-el mcq-textbox${showGuides ? ' mcq-guide-outline' : ''}`;
        div.style.left = `${box.leftPt * scale}px`;
        div.style.top = `${box.topPt * scale}px`;
        div.style.width = `${box.widthPt * scale}px`;
        div.style.height = `${box.heightPt * scale}px`;
        const m = box.marginsPt || { left: 7.2, right: 7.2, top: 3.6, bottom: 3.6 };
        div.style.padding = `${m.top * scale}px ${m.right * scale}px ${m.bottom * scale}px ${m.left * scale}px`;
        div.style.fontFamily = box.style.fontFamily;
        div.style.fontSize = `${box.style.fontSizePt * scale}px`;
        div.style.fontWeight = box.style.bold ? '700' : '400';
        div.style.fontStyle = box.style.italic ? 'italic' : 'normal';
        div.style.color = box.style.color;
        div.style.textAlign = box.style.align || 'left';

        if (showGuides && tagLabel) {
          const tag = document.createElement('span');
          tag.className = 'mcq-guide-tag';
          tag.textContent = tagLabel;
          div.appendChild(tag);
        }

        (box.paragraphs || []).forEach((para) => {
          const pEl = document.createElement('p');
          (para.runs || []).forEach((run) => {
            if (run.type === 'math' && run.mathMl) {
              const span = document.createElement('span');
              span.innerHTML = run.mathMl;
              pEl.appendChild(span);
            } else if (run.type === 'text') {
              const node =
                run.vertAlign === 'superscript'
                  ? document.createElement('sup')
                  : run.vertAlign === 'subscript'
                    ? document.createElement('sub')
                    : document.createElement('span');
              node.textContent = run.text;
              pEl.appendChild(node);
            }
          });
          div.appendChild(pEl);
        });

        stageEl.appendChild(div);
      };

      renderTextBox(slide.questionBox, `MCQ_Question (${slide.metrics.qFontPt}pt)`);

      (slide.questionImages || []).forEach((qImg, i) => {
        const wrap = document.createElement('div');
        wrap.className = `mcq-el${showGuides ? ' mcq-guide-outline' : ''}`;
        wrap.style.left = `${qImg.leftPt * scale}px`;
        wrap.style.top = `${qImg.topPt * scale}px`;
        wrap.style.width = `${qImg.widthPt * scale}px`;
        wrap.style.height = `${qImg.heightPt * scale}px`;
        const img = document.createElement('img');
        img.src = qImg.assetUrl || qImg.dataUri;
        img.style.width = '100%';
        img.style.height = '100%';
        img.style.display = 'block';
        wrap.appendChild(img);
        if (showGuides) {
          const tag = document.createElement('span');
          tag.className = 'mcq-guide-tag';
          tag.textContent = `Q_Img_${i + 1} (${Math.round(qImg.heightPt)}pt)`;
          wrap.appendChild(tag);
        }
        stageEl.appendChild(wrap);
      });

      (slide.options || []).forEach((opt) => {
        if (opt.kind === 'optionText') {
          renderTextBox(opt, `${opt.name} (${slide.metrics.optFontPt}pt)`);
        } else if (opt.kind === 'optionCard') {
          const card = document.createElement('div');
          card.className = 'mcq-el';
          card.style.left = `${opt.leftPt * scale}px`;
          card.style.top = `${opt.topPt * scale}px`;
          card.style.width = `${opt.widthPt * scale}px`;
          card.style.height = `${opt.heightPt * scale}px`;
          card.style.backgroundColor = '#FFFFFF';
          card.style.border = `${Math.max(1, 1 * scale)}px solid #D2D7DC`;
          stageEl.appendChild(card);

          if (opt.image) {
            const img = document.createElement('img');
            img.className = 'mcq-el';
            img.src = opt.image.assetUrl || opt.image.dataUri;
            img.style.left = `${opt.image.leftPt * scale}px`;
            img.style.top = `${opt.image.topPt * scale}px`;
            img.style.width = `${opt.image.widthPt * scale}px`;
            img.style.height = `${opt.image.heightPt * scale}px`;
            stageEl.appendChild(img);
          }

          const lbl = document.createElement('div');
          lbl.className = `mcq-el mcq-textbox${showGuides ? ' mcq-guide-outline' : ''}`;
          lbl.style.left = `${opt.label.leftPt * scale}px`;
          lbl.style.top = `${opt.label.topPt * scale}px`;
          lbl.style.width = `${opt.label.widthPt * scale}px`;
          lbl.style.height = `${opt.label.heightPt * scale}px`;
          lbl.style.display = 'flex';
          lbl.style.alignItems = 'center';
          lbl.style.justifyContent = 'center';
          lbl.style.fontFamily = opt.label.style.fontFamily;
          lbl.style.fontSize = `${opt.label.style.fontSizePt * scale}px`;
          lbl.style.fontWeight = '700';
          lbl.style.color = opt.label.style.color;
          lbl.textContent = opt.letter;
          stageEl.appendChild(lbl);
        }
      });

      if (showGuides) {
        const limitLine = document.createElement('div');
        limitLine.className = 'mcq-limit-line';
        limitLine.style.top = `${slide.metrics.maxAllowedBottomPt * scale}px`;
        const badge = document.createElement('span');
        badge.className = 'mcq-limit-badge';
        badge.textContent = `90% Height Limit (${slide.metrics.maxAllowedBottomPt} pt)`;
        limitLine.appendChild(badge);
        stageEl.appendChild(limitLine);
      }
    };

    const buildPptFilmstrip = () => {
      if (!mcqSlidePills) return;
      const slides = mcqPreviewState.slides || [];
      mcqSlidePills.innerHTML = '';

      slides.forEach((s, i) => {
        const rowBtn = document.createElement('button');
        rowBtn.type = 'button';
        rowBtn.setAttribute('role', 'tab');
        rowBtn.setAttribute('aria-selected', i === mcqPreviewState.currentIndex ? 'true' : 'false');
        rowBtn.tabIndex = i === mcqPreviewState.currentIndex ? 0 : -1;
        rowBtn.className = `ppt-thumb-row${i === mcqPreviewState.currentIndex ? ' active' : ''}`;

        const numEl = document.createElement('span');
        numEl.className = 'ppt-thumb-num';
        numEl.textContent = String(s.slidePosition || i + 1);

        const boxEl = document.createElement('div');
        boxEl.className = 'ppt-thumb-box';

        const miniStage = document.createElement('div');
        miniStage.className = 'ppt-thumb-stage';
        const thumbWidth = window.innerWidth <= 820 ? 116 : 168;
        const thumbScale = thumbWidth / s.slideWidthPt;
        renderSlideStageContent(miniStage, s, thumbScale, false);
        miniStage.style.width = '100%';

        const badge = document.createElement('span');
        badge.className = 'ppt-thumb-badge';
        badge.textContent =
          s.kind === 'thumbnail'
            ? 'IMG'
            : s.kind === 'template'
              ? 'TPL'
              : `Q${s.questionNumber}`;

        boxEl.appendChild(miniStage);
        boxEl.appendChild(badge);
        rowBtn.appendChild(numEl);
        rowBtn.appendChild(boxEl);

        rowBtn.addEventListener('click', () => {
          mcqPreviewState.currentIndex = i;
          renderMcqPreviewSlide();
        });

        rowBtn.addEventListener('keydown', (e) => {
          if ((e.key === 'ArrowDown' || e.key === 'ArrowRight') && i < slides.length - 1) {
            e.preventDefault();
            mcqPreviewState.currentIndex = i + 1;
            renderMcqPreviewSlide();
            mcqSlidePills.children[i + 1]?.focus();
          } else if ((e.key === 'ArrowUp' || e.key === 'ArrowLeft') && i > 0) {
            e.preventDefault();
            mcqPreviewState.currentIndex = i - 1;
            renderMcqPreviewSlide();
            mcqSlidePills.children[i - 1]?.focus();
          }
        });

        mcqSlidePills.appendChild(rowBtn);
      });
    };

    const renderMcqPreviewSlide = () => {
      const slides = mcqPreviewState.slides || [];
      if (!mcqSlideStage || slides.length === 0) return;

      const idx = Math.max(0, Math.min(slides.length - 1, mcqPreviewState.currentIndex));
      mcqPreviewState.currentIndex = idx;
      const slide = slides[idx];

      if (mcqPreviewDeckTitle) {
        mcqPreviewDeckTitle.textContent = mcqPreviewState.filename || 'presentation.pptx';
      }

      const slideLabel =
        slide.kind === 'thumbnail'
          ? `Thumbnail: ${slide.name || 'Image'}`
          : slide.kind === 'template'
            ? `Template: ${slide.name || 'Slide'}`
            : `Question ${slide.questionNumber}`;

      if (mcqSlideCounter) {
        mcqSlideCounter.textContent = `Slide ${idx + 1} of ${slides.length} · ${slideLabel}`;
      }
      if (mcqFsCounter) {
        mcqFsCounter.textContent = `${idx + 1} / ${slides.length}`;
      }
      if (btnMcqPrevSlide) btnMcqPrevSlide.disabled = idx === 0;
      if (btnMcqNextSlide) btnMcqNextSlide.disabled = idx === slides.length - 1;
      if (btnFsPrev) btnFsPrev.disabled = idx === 0;
      if (btnFsNext) btnFsNext.disabled = idx === slides.length - 1;

      if (mcqSlidePills && mcqSlidePills.children.length === slides.length) {
        Array.from(mcqSlidePills.children).forEach((child, i) => {
          const isActive = i === idx;
          child.classList.toggle('active', isActive);
          child.setAttribute('aria-selected', isActive ? 'true' : 'false');
          child.tabIndex = isActive ? 0 : -1;
        });
        mcqSlidePills.children[idx]?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }

      const fsActive = isMcqFullscreen();
      const fpActive = isMcqFullPage();
      if (mcqFullscreenHud) {
        mcqFullscreenHud.style.display = fsActive ? 'flex' : 'none';
      }

      const outerWidth = mcqStageOuter?.clientWidth || 880;
      const availWidth = fsActive
        ? Math.max(320, window.innerWidth - 36)
        : Math.max(300, outerWidth - 56);
      const availHeight = fsActive
        ? Math.max(240, window.innerHeight - 54)
        : fpActive
          ? Math.max(320, window.innerHeight - 135)
          : Math.max(320, Math.min(window.innerHeight * 0.65, 620));
      const scale = Math.min(availWidth / slide.slideWidthPt, availHeight / slide.slideHeightPt);

      const showGuides = Boolean(chkMcqShowGuides?.checked) && !fsActive;
      renderSlideStageContent(mcqSlideStage, slide, scale, showGuides);

      if (mcqPreviewMetrics) {
        if (slide.kind === 'thumbnail') {
          const m = slide.metrics || {};
          const dimText = m.widthPx && m.heightPx ? `${m.widthPx}×${m.heightPx} px` : 'Fitted';
          mcqPreviewMetrics.innerHTML = `
            <span class="mcq-metric-chip"><strong>Thumbnail Slide</strong></span>
            <span class="mcq-metric-chip">${dimText}</span>
          `;
        } else if (slide.kind === 'template') {
          mcqPreviewMetrics.innerHTML = `
            <span class="mcq-metric-chip"><strong>Template Slide</strong></span>
          `;
        } else {
          const m = slide.metrics;
          mcqPreviewMetrics.innerHTML = `
            <span class="mcq-metric-chip">Q: <strong>${m.qFontPt}pt</strong> · Opt: <strong>${m.hasImageOptions ? m.qFontPt : m.optFontPt}pt</strong></span>
            <span class="mcq-metric-chip${m.withinLimit ? '' : ' warn'}">Height: <strong>${m.heightRatioPct}%</strong></span>
            <span class="mcq-metric-chip">Math: <strong>${m.mathCount}</strong> · Imgs: <strong>${m.questionImageCount}</strong></span>
          `;
        }
      }
    };

    const toggleMcqFullscreen = async () => {
      if (!mcqStageOuter) return;
      if (isMcqFullscreen()) {
        mcqStageOuter.classList.remove('ppt-fs-fallback');
        if (document.fullscreenElement) {
          await document.exitFullscreen().catch(() => {});
        }
        renderMcqPreviewSlide();
        return;
      }
      if (mcqStageOuter.requestFullscreen) {
        try {
          await mcqStageOuter.requestFullscreen();
          renderMcqPreviewSlide();
          return;
        } catch (_) {}
      }
      mcqStageOuter.classList.add('ppt-fs-fallback');
      renderMcqPreviewSlide();
    };

    const setMcqFullPage = (enable) => {
      if (!mcqPreviewWrap) return;
      mcqPreviewWrap.classList.toggle('ppt-fullpage', enable);
      document.body.style.overflow = enable ? 'hidden' : '';
      if (btnMcqFullPage) {
        btnMcqFullPage.setAttribute('aria-pressed', enable ? 'true' : 'false');
        btnMcqFullPage.textContent = enable ? '✕ Exit Full Page' : '⛶ Full Page';
      }
      renderMcqPreviewSlide();
    };

    if (btnMcqFullPage) {
      btnMcqFullPage.addEventListener('click', () => {
        setMcqFullPage(!isMcqFullPage());
      });
    }

    if (btnMcqFullscreen) {
      btnMcqFullscreen.addEventListener('click', toggleMcqFullscreen);
    }
    if (btnFsExit) {
      btnFsExit.addEventListener('click', toggleMcqFullscreen);
    }
    if (btnFsPrev) {
      btnFsPrev.addEventListener('click', () => {
        if (mcqPreviewState.currentIndex > 0) {
          mcqPreviewState.currentIndex--;
          renderMcqPreviewSlide();
        }
      });
    }
    if (btnFsNext) {
      btnFsNext.addEventListener('click', () => {
        if (mcqPreviewState.currentIndex < mcqPreviewState.slides.length - 1) {
          mcqPreviewState.currentIndex++;
          renderMcqPreviewSlide();
        }
      });
    }
    document.addEventListener('fullscreenchange', () => {
      if (mcqPreviewWrap && mcqPreviewWrap.style.display !== 'none') {
        renderMcqPreviewSlide();
      }
    });

    if (chkMcqShowGuides) {
      chkMcqShowGuides.addEventListener('change', renderMcqPreviewSlide);
    }
    if (btnMcqPrevSlide) {
      btnMcqPrevSlide.addEventListener('click', () => {
        if (mcqPreviewState.currentIndex > 0) {
          mcqPreviewState.currentIndex--;
          renderMcqPreviewSlide();
        }
      });
    }
    if (btnMcqNextSlide) {
      btnMcqNextSlide.addEventListener('click', () => {
        if (mcqPreviewState.currentIndex < mcqPreviewState.slides.length - 1) {
          mcqPreviewState.currentIndex++;
          renderMcqPreviewSlide();
        }
      });
    }
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && tplEdThumbPicker && tplEdThumbPicker.style.display !== 'none') {
        closeThumbPicker();
        return;
      }
      if (e.key === 'Escape' && tplEditorState.open) {
        closeTemplateEditor();
        return;
      }
      if (!mcqPreviewWrap || mcqPreviewWrap.style.display === 'none') return;
      const tag = e.target?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
      if (e.target?.closest('.ppt-filmstrip')) return;

      if (e.key === 'Escape') {
        if (mcqStageOuter?.classList.contains('ppt-fs-fallback')) {
          mcqStageOuter.classList.remove('ppt-fs-fallback');
          renderMcqPreviewSlide();
          return;
        }
        if (isMcqFullPage() && !isMcqFullscreen()) {
          setMcqFullPage(false);
          return;
        }
      }
      if (e.key === 'ArrowRight' || (isMcqFullscreen() && (e.key === ' ' || e.key === 'PageDown' || e.key === 'ArrowDown'))) {
        if (mcqPreviewState.currentIndex < mcqPreviewState.slides.length - 1) {
          e.preventDefault();
          mcqPreviewState.currentIndex++;
          renderMcqPreviewSlide();
        }
      } else if (e.key === 'ArrowLeft' || (isMcqFullscreen() && (e.key === 'PageUp' || e.key === 'ArrowUp'))) {
        if (mcqPreviewState.currentIndex > 0) {
          e.preventDefault();
          mcqPreviewState.currentIndex--;
          renderMcqPreviewSlide();
        }
      }
    });
    window.addEventListener('resize', () => {
      if (tplEditorState.open) {
        renderTplEdCanvas();
      }
      if (mcqPreviewWrap && mcqPreviewWrap.style.display !== 'none' && mcqPreviewState.slides.length > 0) {
        buildPptFilmstrip();
        renderMcqPreviewSlide();
      }
      if (mcqAddShapesPanel && mcqAddShapesPanel.style.display !== 'none' && mcqInspectInfo) {
        renderMcqVisualEditor();
      }
    });

    // Submit -> Preview & Verify Slides
    mcqGeneratorForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      const fd = buildMcqFormData();
      if (!fd) return;

      btnPreviewMcqSlides.disabled = true;
      btnGenerateMcqSlides.disabled = true;
      if (btnPreviewMcqText) btnPreviewMcqText.textContent = '⏳ Rendering Preview...';
      if (mcqStatusBanner) mcqStatusBanner.style.display = 'none';

      try {
        const resp = await fetch('/api/tools/preview-mcq-slides', {
          method: 'POST',
          body: fd
        });
        const data = await resp.json();
        if (!resp.ok) {
          showMcqStatus(data.error || `Preview failed (${resp.status})`, true);
          return;
        }

        const allSlides =
          Array.isArray(data.deckSlides) && data.deckSlides.length > 0
            ? data.deckSlides
            : data.slides || [];
        const firstInteractiveIdx = allSlides.findIndex((s) => s.kind !== 'template');

        mcqPreviewState = {
          previewId: data.previewId,
          filename: data.filename || 'generated-mcq-slides.pptx',
          templateDecor: data.templateDecor || null,
          slides: allSlides,
          currentIndex: firstInteractiveIdx >= 0 ? firstInteractiveIdx : 0
        };

        const mcqWorkspacePlaceholder = document.getElementById('mcqWorkspacePlaceholder');
        if (mcqWorkspacePlaceholder) mcqWorkspacePlaceholder.style.display = 'none';
        if (mcqPreviewWrap) mcqPreviewWrap.style.display = 'flex';
        buildPptFilmstrip();
        renderMcqPreviewSlide();
        const extraParts = [];
        if (data.sourceDocxCount > 1) extraParts.push(`${data.sourceDocxCount} Word files merged`);
        if (data.thumbnailSlidesInserted > 0) extraParts.push(`${data.thumbnailSlidesInserted} thumbnail slide(s)`);
        const extraText = extraParts.length ? ` (${extraParts.join(', ')})` : '';
        showMcqStatus(
          `Preview ready: ${data.slidesGenerated} generated slide(s)${extraText}, ${data.totalSlides} total slides in deck.`,
          false
        );
        mcqPreviewWrap?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      } catch (err) {
        showMcqStatus(`Network error: ${err.message}`, true);
      } finally {
        btnPreviewMcqSlides.disabled = false;
        btnGenerateMcqSlides.disabled = false;
        if (btnPreviewMcqText) btnPreviewMcqText.textContent = '👁️ Preview & Verify Slides';
      }
    });

    // Download verified .pptx from cached preview
    if (btnDownloadPreviewMcq) {
      btnDownloadPreviewMcq.addEventListener('click', async () => {
        if (!mcqPreviewState.previewId) return;
        btnDownloadPreviewMcq.disabled = true;
        try {
          const resp = await fetch(`/api/tools/download-mcq-slides/${encodeURIComponent(mcqPreviewState.previewId)}`);
          if (!resp.ok) {
            const errData = await resp.json().catch(() => ({}));
            showMcqStatus(errData.error || 'Preview expired; please preview again.', true);
            return;
          }
          const blob = await resp.blob();
          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = mcqPreviewState.filename;
          document.body.appendChild(a);
          a.click();
          a.remove();
          URL.revokeObjectURL(url);
          showMcqStatus(`Downloaded verified presentation: ${mcqPreviewState.filename}`, false);
        } catch (err) {
          showMcqStatus(`Download failed: ${err.message}`, true);
        } finally {
          btnDownloadPreviewMcq.disabled = false;
        }
      });
    }

    // Direct Download button (without preview step)
    if (btnGenerateMcqSlides) {
      btnGenerateMcqSlides.addEventListener('click', async () => {
        const fd = buildMcqFormData();
        if (!fd) return;

        btnGenerateMcqSlides.disabled = true;
        btnPreviewMcqSlides.disabled = true;
        if (btnGenerateMcqText) btnGenerateMcqText.textContent = '⏳ Generating .pptx...';
        if (mcqStatusBanner) mcqStatusBanner.style.display = 'none';

        try {
          const resp = await fetch('/api/tools/generate-mcq-slides', {
            method: 'POST',
            body: fd
          });

          if (!resp.ok) {
            let errMsg = `Request failed (${resp.status})`;
            try {
              const data = await resp.json();
              if (data.error) errMsg = data.error;
            } catch (_) {}
            showMcqStatus(errMsg, true);
            return;
          }

          const blob = await resp.blob();
          const disposition = resp.headers.get('Content-Disposition') || '';
          const match = /filename="([^"]+)"/i.exec(disposition);
          const filename = match ? match[1] : 'generated-mcq-slides.pptx';
          const generatedCount = resp.headers.get('X-MCQ-Slides-Generated') || '';
          const totalCount = resp.headers.get('X-MCQ-Total-Slides') || '';

          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = filename;
          document.body.appendChild(a);
          a.click();
          a.remove();
          URL.revokeObjectURL(url);

          const summary = generatedCount
            ? `Generated ${generatedCount} MCQ slide(s) (${totalCount} total slides) and downloaded ${filename}.`
            : `Downloaded ${filename}.`;
          showMcqStatus(summary, false);
        } catch (err) {
          showMcqStatus(`Network error: ${err.message}`, true);
        } finally {
          btnGenerateMcqSlides.disabled = false;
          btnPreviewMcqSlides.disabled = false;
          if (btnGenerateMcqText) btnGenerateMcqText.textContent = '⚡ Download .pptx';
        }
      });
    }

    const btnMcqTopPreview = document.getElementById('btnMcqTopPreview');
    const btnMcqTopDownload = document.getElementById('btnMcqTopDownload');
    const btnMcqWelcomePreview = document.getElementById('btnMcqWelcomePreview');
    const mcqSaasReadyPill = document.getElementById('mcqSaasReadyPill');
    const mcqStepBadgeTpl = document.getElementById('mcqStepBadgeTpl');
    const mcqStepBadgeDocx = document.getElementById('mcqStepBadgeDocx');
    const mcqStepBadgeOpt = document.getElementById('mcqStepBadgeOpt');
    const mcqStepDescTpl = document.getElementById('mcqStepDescTpl');
    const mcqStepDescDocx = document.getElementById('mcqStepDescDocx');

    const updateMcqSaasReadiness = () => {
      const uploadedTpl = mcqTemplateInput?.files?.[0];
      const savedTpl = mcqSavedTemplates.find((t) => t.id === selectedSavedTemplateId) || null;
      const hasTpl = Boolean(uploadedTpl || savedTpl);
      const docxCount = mcqDocxQueue.length > 0 ? mcqDocxQueue.length : mcqQuestionsInput?.files?.length || 0;
      const hasDocx = docxCount > 0;

      mcqStepBadgeTpl?.classList.toggle('is-ready', hasTpl);
      mcqStepBadgeDocx?.classList.toggle('is-ready', hasDocx);
      mcqStepBadgeOpt?.classList.toggle('is-ready', hasTpl && hasDocx);

      if (mcqStepDescTpl) {
        mcqStepDescTpl.textContent = savedTpl
          ? `Active: "${savedTpl.name}" (${savedTpl.totalSlides} slides)`
          : uploadedTpl
            ? `Uploaded: "${uploadedTpl.name}"`
            : 'Pick a saved template or upload a .pptx file on the left.';
      }
      if (mcqStepDescDocx) {
        const startQVal = parseInt(mcqStartQuestionInput?.value || '1', 10);
        const startQText = Number.isInteger(startQVal) && startQVal > 1 ? ` · starts at #${startQVal}` : '';
        const justifyText = chkMcqJustifyQuestion?.checked ? ' · justified' : '';
        mcqStepDescDocx.textContent = hasDocx
          ? `${docxCount} question file(s) queued${startQText}${justifyText} — ready to merge.`
          : 'Upload one or multiple .docx or .csv files to merge sequentially.';
      }
      if (mcqSaasReadyPill) {
        mcqSaasReadyPill.textContent =
          hasTpl && hasDocx
            ? '✓ Ready to Generate'
            : hasTpl
              ? 'Add .docx / .csv File(s)'
              : 'Cambria Default';
      }
    };

    btnMcqTopPreview?.addEventListener('click', () => btnPreviewMcqSlides?.click());
    btnMcqWelcomePreview?.addEventListener('click', () => btnPreviewMcqSlides?.click());
    btnMcqTopDownload?.addEventListener('click', () => btnGenerateMcqSlides?.click());
    ['change', 'click'].forEach((evt) => {
      mcqSection?.addEventListener(evt, () => setTimeout(updateMcqSaasReadiness, 20));
    });
    updateMcqSaasReadiness();
  }

  if (navbarBrand) {
    navbarBrand.style.cursor = 'pointer';
    navbarBrand.title = 'Back to Home';
    navbarBrand.addEventListener('click', () => {
      goToHome(true);
    });
  }

  window.addEventListener('popstate', () => {
    if (window.location.pathname === '/thumbnail-generator') {
      openThumbnailTool(false);
    } else {
      goToHome(false);
    }
  });

  // ── Invert & Crop Options for 2-Column Notes ────────────────
  function updateNotesSubmitButtonText() {
    if (!btnSubmitText) return;
    const invertOn = chkNotesInvertColors ? chkNotesInvertColors.checked : true;
    const cropOn = chkNotesSmartCrop ? chkNotesSmartCrop.checked : true;

    if (invertOn && cropOn) {
      btnSubmitText.textContent = '⚡ Invert & Crop into Studio';
    } else if (invertOn) {
      btnSubmitText.textContent = '🎨 Invert Colors into Studio';
    } else if (cropOn) {
      btnSubmitText.textContent = '✂️ Crop into Studio';
    } else {
      btnSubmitText.textContent = 'Load into Studio';
    }
  }

  if (chkNotesInvertColors) {
    chkNotesInvertColors.addEventListener('change', () => {
      if (optCardInvert) optCardInvert.classList.toggle('active', chkNotesInvertColors.checked);
      if (notesInvertModesRow) {
        notesInvertModesRow.style.display = chkNotesInvertColors.checked ? 'flex' : 'none';
      }
      updateNotesSubmitButtonText();
    });
  }

  if (chkNotesSmartCrop) {
    chkNotesSmartCrop.addEventListener('change', () => {
      if (optCardCrop) optCardCrop.classList.toggle('active', chkNotesSmartCrop.checked);
      updateNotesSubmitButtonText();
    });
  }

  if (notesModePills) {
    const pills = notesModePills.querySelectorAll('.mode-pill');
    pills.forEach((pill) => {
      pill.addEventListener('click', (e) => {
        e.preventDefault();
        pills.forEach((p) => p.classList.remove('active'));
        pill.classList.add('active');
        selectedNotesInvertMode = pill.getAttribute('data-mode') || 'print-saver';
      });
    });
  }

  // ── Drop Zone ──────────────────────────────────────────────
  dropZone.addEventListener('click', () => fileInput.click());

  dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.classList.add('dragover');
  });
  dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
  dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
    addFilesToQueue(e.dataTransfer.files);
  });

  fileInput.addEventListener('change', (e) => {
    addFilesToQueue(e.target.files);
    e.target.value = '';
  });

  fileInputMore.addEventListener('change', (e) => {
    addFilesToQueue(e.target.files);
    e.target.value = '';
  });

  // ── Add Files to Queue ─────────────────────────────────────
  function addFilesToQueue(files) {
    Array.from(files).forEach(f => {
      if (!f.name.toLowerCase().endsWith('.pdf')) return;
      fileQueue.push({ id: nextId++, file: f, name: f.name, size: f.size });
    });
    renderFileQueue();
  }

  function removeFromQueue(id) {
    fileQueue = fileQueue.filter(e => e.id !== id);
    renderFileQueue();
  }

  function renderFileQueue() {
    if (fileQueue.length === 0) {
      fileQueueWrap.style.display = 'none';
      btnAddMore.style.display = 'none';
      btnSubmit.disabled = true;
      return;
    }

    fileQueueWrap.style.display = 'block';
    btnAddMore.style.display = '';
    btnSubmit.disabled = false;
    fqCount.textContent = fileQueue.length;

    fileQueueList.innerHTML = '';
    fileQueue.forEach((entry, idx) => {
      const item = createQueueItem(entry, idx);
      fileQueueList.appendChild(item);
    });
  }

  function createQueueItem(entry, idx) {
    const div = document.createElement('div');
    div.className = 'fq-item';
    div.dataset.id = entry.id;
    div.draggable = true;

    div.innerHTML = `
      <span class="fq-drag-handle" title="Drag to reorder">⠿</span>
      <span class="fq-order">${idx + 1}</span>
      <span class="fq-pdf-icon">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
          <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
          <polyline points="14 2 14 8 20 8"></polyline>
        </svg>
      </span>
      <div class="fq-info">
        <span class="fq-name" title="${entry.name}">${entry.name}</span>
        <span class="fq-size">${formatBytes(entry.size)}</span>
      </div>
      <span class="fq-status ready">Ready</span>
      <button class="fq-remove" data-id="${entry.id}" title="Remove">&times;</button>
    `;

    // Remove button
    div.querySelector('.fq-remove').addEventListener('click', (e) => {
      e.stopPropagation();
      removeFromQueue(entry.id);
    });

    // Drag-to-reorder
    div.addEventListener('dragstart', (e) => {
      dragSrcIndex = idx;
      div.classList.add('dragging');
      e.dataTransfer.effectAllowed = 'move';
    });
    div.addEventListener('dragend', () => {
      div.classList.remove('dragging');
      document.querySelectorAll('.fq-item').forEach(el => el.classList.remove('drag-over'));
    });
    div.addEventListener('dragover', (e) => {
      e.preventDefault();
      e.dataTransfer.dropEffect = 'move';
      document.querySelectorAll('.fq-item').forEach(el => el.classList.remove('drag-over'));
      div.classList.add('drag-over');
    });
    div.addEventListener('drop', (e) => {
      e.preventDefault();
      if (dragSrcIndex === null || dragSrcIndex === idx) return;
      // Reorder
      const moved = fileQueue.splice(dragSrcIndex, 1)[0];
      fileQueue.splice(idx, 0, moved);
      dragSrcIndex = null;
      renderFileQueue();
    });

    return div;
  }

  // ── Sample PDF ─────────────────────────────────────────────
  btnTrySampleNav.addEventListener('click', loadSample);
  btnQuickSample.addEventListener('click', loadSample);

  async function loadSample() {
    await processMultipleFiles(null); // null = use sample endpoint
  }

  // ── New Upload ─────────────────────────────────────────────
  btnNewUpload.addEventListener('click', () => {
    studioSection.style.display = 'none';
    if (homeSection) homeSection.style.display = 'none';
    uploadSection.style.display = 'block';
    fileQueue = [];
    deletedPages.clear();
    fullPageViews.clear();
    updateDeletedPagesUI();
    if (undoToast) undoToast.style.display = 'none';
    renderFileQueue();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  });

  // ── Process Button ─────────────────────────────────────────
  btnSubmit.addEventListener('click', async () => {
    if (fileQueue.length === 0) return;
    await processMultipleFiles(fileQueue);
  });

  // ── Multi-file Processing ──────────────────────────────────
  async function processMultipleFiles(queue) {
    if (homeSection) homeSection.style.display = 'none';
    uploadSection.style.display = 'none';
    studioSection.style.display = 'none';

    const invertOn = chkNotesInvertColors ? chkNotesInvertColors.checked : true;
    const cropOn = chkNotesSmartCrop ? chkNotesSmartCrop.checked : true;
    const invMode = selectedNotesInvertMode || 'print-saver';
    studioInvertActive = invertOn;

    const actionDesc = (invertOn && cropOn)
      ? 'Inverting slide colors & auto-cropping borders (3px)...'
      : (invertOn ? 'Inverting slide colors (Print Saver)...' : 'Auto-cropping slide borders (3px)...');

    startLoadingProgress({
      title: (invertOn && cropOn) ? 'Inverting & Cropping for Word Notes' : 'Processing PDF for Word Notes',
      subtitle: queue ? `Processing ${queue.length} file(s) · ${actionDesc}` : `Rendering sample PDF · ${actionDesc}`,
      steps: ['Upload Files', invertOn ? 'Invert Colors' : 'Crop Margins', 'Assemble Grid', 'Open Studio']
    });

    // Clear studio state
    pagesMap.clear();
    deletedPages.clear();
    fullPageViews.clear();
    updateDeletedPagesUI();
    if (undoToast) undoToast.style.display = 'none';
    for (const k in userCrops) delete userCrops[k];
    for (const k in screenCrops) delete screenCrops[k];
    pagesColumnContainer.innerHTML = '';
    if (sidebarPagesList) sidebarPagesList.innerHTML = '';

    let globalPageOffset = 0;
    const allFilenames = [];

    try {
      if (!queue) {
        // Sample PDF
        const res = await fetch('/api/process-sample', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            margin: 3,
            smartCrop: cropOn,
            cropToContent: cropOn,
            invertColors: invertOn,
            invertMode: invMode,
            scale: 1.5,
            pages: 'all'
          })
        });
        const data = await res.json();
        if (!res.ok || !data.success) throw new Error(data.error || 'Server error');
        allFilenames.push(data.filename || 'sample.pdf');
        appendDocToStudio(data, globalPageOffset);
        globalPageOffset += data.screenshots.length;
      } else {
        // Process each file in queue order
        for (let i = 0; i < queue.length; i++) {
          const entry = queue[i];

          // Update status badge
          const statusEl = fileQueueList?.querySelector(`[data-id="${entry.id}"] .fq-status`);
          if (statusEl) { statusEl.className = 'fq-status processing'; statusEl.textContent = 'Processing…'; }

          const formData = new FormData();
          formData.append('pdf', entry.file);
          formData.append('margin', '3');
          formData.append('smartCrop', String(cropOn));
          formData.append('cropToContent', String(cropOn));
          formData.append('invertColors', String(invertOn));
          formData.append('invertMode', invMode);
          formData.append('scale', '1.5');
          formData.append('pages', 'all');

          const res = await fetch('/api/process', { method: 'POST', body: formData });
          const data = await res.json();
          if (!res.ok || !data.success) throw new Error(`${entry.name}: ${data.error || 'Server error'}`);

          if (statusEl) { statusEl.className = 'fq-status done'; statusEl.textContent = 'Done ✓'; }

          allFilenames.push(data.filename || entry.name);
          appendDocToStudio(data, globalPageOffset);
          globalPageOffset += data.screenshots.length;
        }
      }

      // Update title
      docTitle.textContent = allFilenames.length === 1
        ? allFilenames[0]
        : `${allFilenames.length} files`;

      updateTotalPagesCount();
      initScrollSpyObserver();

      finishLoadingProgress(() => {
        updateStudioInvertButtonState();
        studioSection.style.display = 'flex';
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });

    } catch (err) {
      abortLoadingProgress();
      uploadSection.style.display = 'block';
      alert('Error: ' + err.message);
    }
  }

  // Append one doc's pages (with global offset for page numbering)
  function appendDocToStudio(doc, offset) {
    doc.screenshots.forEach((shot) => {
      const globalPageNum = offset + shot.pageNumber;
      const enrichedShot = { ...shot, pageNumber: globalPageNum };

      pagesMap.set(globalPageNum, {
        pageNumber: globalPageNum,
        fullImageUrl: shot.fullImageUrl || shot.url,
        croppedImageUrl: shot.croppedImageUrl || shot.url,
        width: shot.width,
        height: shot.height,
        cropBounds: shot.cropBounds,
        isInverted: Boolean(shot.isInverted),
        isDeleted: false
      });

      if (shot.cropBounds) {
        userCrops[globalPageNum] = {
          x: shot.cropBounds.x,
          y: shot.cropBounds.y,
          width: shot.cropBounds.width,
          height: shot.cropBounds.height
        };
      }

      const card = createPageCardElement(enrichedShot);
      pagesColumnContainer.appendChild(card);

      if (sidebarPagesList) {
        const sideItem = createSidebarItemElement(enrichedShot);
        sidebarPagesList.appendChild(sideItem);
      }
    });
  }

  // 3. Render Scrollable Vertical Column Studio (single-doc fallback)
  function renderColumnStudio(doc) {
    docTitle.textContent = doc.filename || 'document.pdf';
    pagesMap.clear();
    for (const key in userCrops) delete userCrops[key];
    for (const key in screenCrops) delete screenCrops[key];
    pagesColumnContainer.innerHTML = '';
    if (sidebarPagesList) sidebarPagesList.innerHTML = '';
    appendDocToStudio(doc, 0);
    updateTotalPagesCount();
    initScrollSpyObserver();
    uploadSection.style.display = 'none';
    studioSection.style.display = 'flex';
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function updateTotalPagesCount() {
    let activeCount = 0;
    pagesMap.forEach((p) => {
      if (!p.isDeleted) activeCount++;
    });
    docStatsPill.textContent = `${activeCount} Pages Remaining`;
    if (sidebarPageCount) sidebarPageCount.textContent = activeCount;
  }

  function initScrollSpyObserver() {
    if (scrollObserver) scrollObserver.disconnect();

    scrollObserver = new IntersectionObserver((entries) => {
      entries.forEach((entry) => {
        if (entry.isIntersecting) {
          const pageNum = entry.target.dataset.page;
          document.querySelectorAll('.sidebar-page-item').forEach((item) => {
            item.classList.toggle('active', item.dataset.page === pageNum);
          });
          const activeSideItem = document.getElementById(`sidebarItem-${pageNum}`);
          if (activeSideItem) {
            activeSideItem.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
          }
        }
      });
    }, { root: null, rootMargin: '-20% 0px -50% 0px', threshold: 0.1 });

    document.querySelectorAll('.page-card').forEach((card) => {
      scrollObserver.observe(card);
    });
  }

  // Create Side Page Navigator Item
  function createSidebarItemElement(shot) {
    const pageNum = shot.pageNumber;
    const cropW = shot.cropBounds?.width || shot.width;
    const cropH = shot.cropBounds?.height || shot.height;

    const item = document.createElement('div');
    item.className = 'sidebar-page-item';
    item.id = `sidebarItem-${pageNum}`;
    item.dataset.page = pageNum;

    item.innerHTML = `
      <div class="sidebar-thumb-wrap">
        <img src="${shot.croppedImageUrl || shot.fullImageUrl || shot.url}" alt="P${pageNum}" loading="lazy" />
        <span class="sidebar-page-num">${pageNum}</span>
      </div>
      <div class="sidebar-page-meta">
        <span class="sidebar-page-label">Page ${pageNum}</span>
        <span class="sidebar-crop-size" id="sidebarDim-${pageNum}">${cropW} × ${cropH}</span>
      </div>
      <button type="button" class="btn-sidebar-delete" data-page="${pageNum}" title="Delete Page ${pageNum}">&times;</button>
    `;

    item.addEventListener('click', (e) => {
      if (e.target.closest('.btn-sidebar-delete')) {
        deletePage(pageNum);
        return;
      }
      const targetCard = document.getElementById(`pageCard-${pageNum}`);
      if (targetCard) {
        targetCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    });

    return item;
  }

  // 4. Create Individual Page Card
  function createPageCardElement(shot) {
    const pageNum = shot.pageNumber;
    const cropW = shot.cropBounds?.width || shot.width;
    const cropH = shot.cropBounds?.height || shot.height;

    const card = document.createElement('div');
    card.className = 'page-card';
    card.id = `pageCard-${pageNum}`;
    card.dataset.page = pageNum;

    card.innerHTML = `
      <div class="page-card-header">
        <div class="page-header-left">
          <span class="page-number-pill btn-lightbox-trigger" data-page="${pageNum}" title="Click to inspect full resolution image">Page ${pageNum} 🔍</span>
          <span class="crop-dim-badge" id="cropDimBadge-${pageNum}">${cropW} × ${cropH} px</span>
          <span class="margin-badge">3px Margin</span>
        </div>
        <div class="page-header-right">
          <button type="button" class="btn btn-xs btn-secondary btn-toggle-full-page" data-page="${pageNum}" id="btnToggleFull-${pageNum}" title="Toggle between cropped view and full page view">
            👁️ Full Page
          </button>
          <button type="button" class="btn btn-xs btn-secondary btn-reset-page-crop" data-page="${pageNum}" title="Reset to auto crop">
            🔄 Reset Crop
          </button>
          <button type="button" class="btn btn-xs btn-primary btn-download-page-crop" data-page="${pageNum}" title="Download this cropped page">
            ⬇ Download PNG
          </button>
          <button type="button" class="btn btn-xs btn-danger btn-delete-page" data-page="${pageNum}" title="Remove this page (can be recovered anytime)">
            🗑️ Delete Page
          </button>
        </div>
      </div>

      <div class="page-card-stage-wrap" id="stageWrap-${pageNum}">
        <div class="page-crop-stage" id="cropStage-${pageNum}">
          <img src="${shot.fullImageUrl || shot.url}" alt="Page ${pageNum}" class="page-source-image" id="pageImg-${pageNum}" loading="lazy" />
          <div class="page-crop-overlay" id="cropOverlay-${pageNum}">
            <div class="crop-mask mask-top" id="maskTop-${pageNum}"></div>
            <div class="crop-mask mask-bottom" id="maskBottom-${pageNum}"></div>
            <div class="crop-mask mask-left" id="maskLeft-${pageNum}"></div>
            <div class="crop-mask mask-right" id="maskRight-${pageNum}"></div>

            <div class="page-crop-box" id="cropBox-${pageNum}" data-page="${pageNum}">
              <div class="crop-box-badge" id="cropBadge-${pageNum}">${cropW} × ${cropH}</div>
              <div class="crop-handle handle-nw" data-dir="nw" data-page="${pageNum}"></div>
              <div class="crop-handle handle-n" data-dir="n" data-page="${pageNum}"></div>
              <div class="crop-handle handle-ne" data-dir="ne" data-page="${pageNum}"></div>
              <div class="crop-handle handle-e" data-dir="e" data-page="${pageNum}"></div>
              <div class="crop-handle handle-se" data-dir="se" data-page="${pageNum}"></div>
              <div class="crop-handle handle-s" data-dir="s" data-page="${pageNum}"></div>
              <div class="crop-handle handle-sw" data-dir="sw" data-page="${pageNum}"></div>
              <div class="crop-handle handle-w" data-dir="w" data-page="${pageNum}"></div>
            </div>
          </div>
        </div>
      </div>
    `;

    // Once the image loads, calculate screen crop coordinates
    const img = card.querySelector(`#pageImg-${pageNum}`);
    img.onload = () => {
      initPageCrop(pageNum);
    };

    return card;
  }

  // 5. Initialize Crop Coordinates for a Page
  function initPageCrop(pageNum) {
    const pageItem = pagesMap.get(pageNum);
    if (!pageItem) return;

    const img = document.getElementById(`pageImg-${pageNum}`);
    if (!img || !img.clientWidth || !img.naturalWidth) return;

    const scaleRatio = img.clientWidth / img.naturalWidth;
    let natCrop = userCrops[pageNum];
    if (!natCrop && pageItem.cropBounds) {
      natCrop = {
        x: pageItem.cropBounds.x,
        y: pageItem.cropBounds.y,
        width: pageItem.cropBounds.width,
        height: pageItem.cropBounds.height
      };
    }

    if (!natCrop) {
      natCrop = {
        x: 0,
        y: 0,
        width: img.naturalWidth,
        height: img.naturalHeight
      };
    }

    userCrops[pageNum] = natCrop;

    screenCrops[pageNum] = {
      left: Math.round(natCrop.x * scaleRatio),
      top: Math.round(natCrop.y * scaleRatio),
      width: Math.round(natCrop.width * scaleRatio),
      height: Math.round(natCrop.height * scaleRatio)
    };

    renderPageCropOverlay(pageNum);
  }

  function renderPageCropOverlay(pageNum) {
    const img = document.getElementById(`pageImg-${pageNum}`);
    const cropBox = document.getElementById(`cropBox-${pageNum}`);
    const maskTop = document.getElementById(`maskTop-${pageNum}`);
    const maskBottom = document.getElementById(`maskBottom-${pageNum}`);
    const maskLeft = document.getElementById(`maskLeft-${pageNum}`);
    const maskRight = document.getElementById(`maskRight-${pageNum}`);
    const cropDimBadge = document.getElementById(`cropDimBadge-${pageNum}`);
    const cropBadge = document.getElementById(`cropBadge-${pageNum}`);
    const stageWrap = document.getElementById(`stageWrap-${pageNum}`);
    const cropStage = document.getElementById(`cropStage-${pageNum}`);

    if (!img || !cropBox || !screenCrops[pageNum]) return;

    const maxW = img.clientWidth;
    const maxH = img.clientHeight;
    if (maxW <= 0 || maxH <= 0) return;

    const sc = screenCrops[pageNum];

    // Clamp bounds
    sc.width = Math.max(20, Math.min(sc.width, maxW));
    sc.height = Math.max(20, Math.min(sc.height, maxH));
    sc.left = Math.max(0, Math.min(sc.left, maxW - sc.width));
    sc.top = Math.max(0, Math.min(sc.top, maxH - sc.height));

    // Position crop box
    cropBox.style.left = `${sc.left}px`;
    cropBox.style.top = `${sc.top}px`;
    cropBox.style.width = `${sc.width}px`;
    cropBox.style.height = `${sc.height}px`;

    // Position 4 masks
    maskTop.style.top = '0px';
    maskTop.style.left = '0px';
    maskTop.style.width = '100%';
    maskTop.style.height = `${sc.top}px`;

    maskBottom.style.top = `${sc.top + sc.height}px`;
    maskBottom.style.left = '0px';
    maskBottom.style.width = '100%';
    maskBottom.style.height = `${Math.max(0, maxH - (sc.top + sc.height))}px`;

    maskLeft.style.top = `${sc.top}px`;
    maskLeft.style.left = '0px';
    maskLeft.style.width = `${sc.left}px`;
    maskLeft.style.height = `${sc.height}px`;

    maskRight.style.top = `${sc.top}px`;
    maskRight.style.left = `${sc.left + sc.width}px`;
    maskRight.style.width = `${Math.max(0, maxW - (sc.left + sc.width))}px`;
    maskRight.style.height = `${sc.height}px`;

    // --- VIEW MODE: Toggle between Full Page View and Compact Cropped View ---
    const isFullView = fullPageViews.has(pageNum);
    const toggleBtn = document.getElementById(`btnToggleFull-${pageNum}`);
    if (toggleBtn) {
      if (isFullView) {
        toggleBtn.innerHTML = '✂️ Crop View';
        toggleBtn.classList.add('active-toggle');
        toggleBtn.title = 'Switch back to compact crop view';
      } else {
        toggleBtn.innerHTML = '👁️ Full Page';
        toggleBtn.classList.remove('active-toggle');
        toggleBtn.title = 'View entire full page with crop box';
      }
    }

    if (stageWrap && cropStage) {
      if (isFullView) {
        // Full Page View: show entire page unclipped
        stageWrap.style.height = 'auto';
        cropStage.style.transform = 'none';
      } else {
        // Compact View: clip stage wrap to crop region with small padding
        const ctxPad = 24;
        const visibleTop = Math.max(0, sc.top - ctxPad);
        const visibleH = Math.min(sc.height + ctxPad * 2, maxH - visibleTop);
        stageWrap.style.height = `${visibleH}px`;
        cropStage.style.transform = `translateY(${-visibleTop}px)`;
      }
    }

    // Calculate natural coordinates
    const scaleRatio = img.naturalWidth / img.clientWidth;
    const natX = Math.round(sc.left * scaleRatio);
    const natY = Math.round(sc.top * scaleRatio);
    const natW = Math.round(sc.width * scaleRatio);
    const natH = Math.round(sc.height * scaleRatio);

    userCrops[pageNum] = { x: natX, y: natY, width: natW, height: natH };

    if (cropDimBadge) cropDimBadge.textContent = `${natW} × ${natH} px`;
    if (cropBadge) cropBadge.textContent = `${natW} × ${natH}`;
    const sidebarDim = document.getElementById(`sidebarDim-${pageNum}`);
    if (sidebarDim) sidebarDim.textContent = `${natW} × ${natH}`;
  }

  // 6. Interactive Drag & Resize Handling across the Pages Column
  pagesColumnContainer.addEventListener('mousedown', (e) => {
    const handle = e.target.closest('.crop-handle');
    const box = e.target.closest('.page-crop-box');

    if (handle) {
      e.preventDefault();
      e.stopPropagation();
      activeDragPage = parseInt(handle.dataset.page, 10);
      activeHandle = handle.dataset.dir;
      isDraggingBox = false;
      dragStartX = e.clientX;
      dragStartY = e.clientY;
      startCrop = { ...screenCrops[activeDragPage] };
    } else if (box) {
      e.preventDefault();
      e.stopPropagation();
      activeDragPage = parseInt(box.dataset.page, 10);
      activeHandle = null;
      isDraggingBox = true;
      dragStartX = e.clientX;
      dragStartY = e.clientY;
      startCrop = { ...screenCrops[activeDragPage] };
    }
  });

  window.addEventListener('mousemove', (e) => {
    if (!activeDragPage || (!isDraggingBox && !activeHandle)) return;
    e.preventDefault();

    const img = document.getElementById(`pageImg-${activeDragPage}`);
    if (!img) return;

    const dx = e.clientX - dragStartX;
    const dy = e.clientY - dragStartY;
    const maxW = img.clientWidth;
    const maxH = img.clientHeight;
    const sc = screenCrops[activeDragPage];

    if (isDraggingBox) {
      sc.left = Math.max(0, Math.min(startCrop.left + dx, maxW - sc.width));
      sc.top = Math.max(0, Math.min(startCrop.top + dy, maxH - sc.height));
    } else if (activeHandle) {
      const minSize = 20;

      // West / East resizing
      if (activeHandle.includes('e')) {
        sc.width = Math.max(minSize, Math.min(startCrop.width + dx, maxW - startCrop.left));
      } else if (activeHandle.includes('w')) {
        const newLeft = Math.max(0, Math.min(startCrop.left + dx, startCrop.left + startCrop.width - minSize));
        sc.width = startCrop.left + startCrop.width - newLeft;
        sc.left = newLeft;
      }

      // North / South resizing
      if (activeHandle.includes('s')) {
        sc.height = Math.max(minSize, Math.min(startCrop.height + dy, maxH - startCrop.top));
      } else if (activeHandle.includes('n')) {
        const newTop = Math.max(0, Math.min(startCrop.top + dy, startCrop.top + startCrop.height - minSize));
        sc.height = startCrop.top + startCrop.height - newTop;
        sc.top = newTop;
      }
    }

    renderPageCropOverlay(activeDragPage);
  });

  window.addEventListener('mouseup', () => {
    if (activeDragPage) {
      activeDragPage = null;
      activeHandle = null;
      isDraggingBox = false;
    }
  });

  // Re-calculate screen coordinates on window resize
  window.addEventListener('resize', () => {
    if (studioSection.style.display !== 'none') {
      pagesMap.forEach((p) => {
        if (!p.isDeleted) initPageCrop(p.pageNumber);
      });
    }
  });

  // 7. Event Delegation for Page Actions (Delete, Full Page, Reset, Download, Lightbox)
  pagesColumnContainer.addEventListener('click', (e) => {
    // Delete Page button
    const deleteBtn = e.target.closest('.btn-delete-page');
    if (deleteBtn) {
      const pageNum = parseInt(deleteBtn.dataset.page, 10);
      deletePage(pageNum);
      return;
    }

    // Toggle Full Page button
    const toggleFullBtn = e.target.closest('.btn-toggle-full-page');
    if (toggleFullBtn) {
      const pageNum = parseInt(toggleFullBtn.dataset.page, 10);
      toggleFullPageView(pageNum);
      return;
    }

    // Lightbox zoom on page number pill
    const lightboxTrigger = e.target.closest('.btn-lightbox-trigger');
    if (lightboxTrigger) {
      const pageNum = parseInt(lightboxTrigger.dataset.page, 10);
      openLightbox(pageNum);
      return;
    }

    // Reset Crop button
    const resetBtn = e.target.closest('.btn-reset-page-crop');
    if (resetBtn) {
      const pageNum = parseInt(resetBtn.dataset.page, 10);
      resetPageCrop(pageNum);
      return;
    }

    // Download PNG button
    const downloadBtn = e.target.closest('.btn-download-page-crop');
    if (downloadBtn) {
      const pageNum = parseInt(downloadBtn.dataset.page, 10);
      downloadSinglePageCropped(pageNum);
      return;
    }
  });

  // 7b. Toggle Full Page View for a single page
  function toggleFullPageView(pageNum) {
    if (fullPageViews.has(pageNum)) {
      fullPageViews.delete(pageNum);
    } else {
      fullPageViews.add(pageNum);
    }
    renderPageCropOverlay(pageNum);
  }

  // 7c. Global Toggle Full Page for all pages
  if (btnToggleAllFullView) {
    btnToggleAllFullView.addEventListener('click', () => {
      allFullPageActive = !allFullPageActive;
      pagesMap.forEach((p) => {
        if (!p.isDeleted) {
          if (allFullPageActive) {
            fullPageViews.add(p.pageNumber);
          } else {
            fullPageViews.delete(p.pageNumber);
          }
          renderPageCropOverlay(p.pageNumber);
        }
      });
      btnToggleAllFullView.innerHTML = allFullPageActive ? '✂️ View Compact Crops' : '👁️ View Full Pages';
    });
  }

  // 7b. Studio Invert Colors Toggle Button
  function updateStudioInvertButtonState() {
    if (!btnToggleInvertStudio) return;
    if (studioInvertActive) {
      btnToggleInvertStudio.classList.add('btn-process-highlight');
      btnToggleInvertStudio.innerHTML = '🎨 Inverted (Print Saver) ✓';
      btnToggleInvertStudio.title = 'Inversion active: Clean white paper with dark ink. Click to toggle original colors.';
    } else {
      btnToggleInvertStudio.classList.remove('btn-process-highlight');
      btnToggleInvertStudio.innerHTML = '🎨 Invert Colors';
      btnToggleInvertStudio.title = 'Invert dark slide colors into white paper to save printer ink.';
    }
  }

  if (btnToggleInvertStudio) {
    btnToggleInvertStudio.addEventListener('click', () => {
      studioInvertActive = !studioInvertActive;
      updateStudioInvertButtonState();

      // Apply CSS visual filter to all page images and sidebar thumbnails
      const imgs = pagesColumnContainer.querySelectorAll('.page-img');
      imgs.forEach((img) => {
        const card = img.closest('.page-card');
        const pageNum = card ? parseInt(card.dataset.page, 10) : null;
        const pageItem = pageNum ? pagesMap.get(pageNum) : null;
        const serverInverted = pageItem ? pageItem.isInverted : false;

        const needsFilter = (studioInvertActive && !serverInverted) || (!studioInvertActive && serverInverted);
        img.style.filter = needsFilter ? 'invert(1) hue-rotate(180deg)' : 'none';
      });

      const sideThumbs = document.querySelectorAll('.sidebar-thumb-wrap img');
      sideThumbs.forEach((img) => {
        const item = img.closest('.sidebar-page-item');
        const pageNum = item ? parseInt(item.dataset.page, 10) : null;
        const pageItem = pageNum ? pagesMap.get(pageNum) : null;
        const serverInverted = pageItem ? pageItem.isInverted : false;

        const needsFilter = (studioInvertActive && !serverInverted) || (!studioInvertActive && serverInverted);
        img.style.filter = needsFilter ? 'invert(1) hue-rotate(180deg)' : 'none';
      });
    });
  }

  // 8. Delete Page Handler with Recovery Tracking
  function deletePage(pageNum) {
    const card = document.getElementById(`pageCard-${pageNum}`);
    const sideItem = document.getElementById(`sidebarItem-${pageNum}`);
    const p = pagesMap.get(pageNum);
    if (!p || p.isDeleted) return;

    // Record for recovery
    deletedPages.set(pageNum, {
      pageItem: { ...p },
      userCrop: userCrops[pageNum] ? { ...userCrops[pageNum] } : null,
      screenCrop: screenCrops[pageNum] ? { ...screenCrops[pageNum] } : null
    });

    if (card) card.classList.add('deleting');
    if (sideItem) sideItem.classList.add('deleting');

    setTimeout(() => {
      if (card) card.remove();
      if (sideItem) sideItem.remove();
      p.isDeleted = true;
      updateTotalPagesCount();
      updateDeletedPagesUI();
      showUndoToast(pageNum);
    }, 220);
  }

  // 8b. Recover Deleted Page Handler
  function recoverPage(pageNum) {
    const delData = deletedPages.get(pageNum);
    if (!delData) return;

    const p = pagesMap.get(pageNum);
    if (p) p.isDeleted = false;

    if (delData.userCrop) userCrops[pageNum] = delData.userCrop;
    if (delData.screenCrop) screenCrops[pageNum] = delData.screenCrop;

    deletedPages.delete(pageNum);

    const shot = {
      pageNumber: pageNum,
      fullImageUrl: delData.pageItem.fullImageUrl,
      croppedImageUrl: delData.pageItem.croppedImageUrl,
      width: delData.pageItem.width,
      height: delData.pageItem.height,
      cropBounds: delData.pageItem.cropBounds
    };

    const newCard = createPageCardElement(shot);
    const newSideItem = createSidebarItemElement(shot);

    insertCardSorted(newCard, pageNum);
    insertSideItemSorted(newSideItem, pageNum);

    updateTotalPagesCount();
    updateDeletedPagesUI();
    hideUndoToastIfPage(pageNum);

    setTimeout(() => {
      newCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
      initPageCrop(pageNum);
    }, 100);
  }

  function recoverAllDeletedPages() {
    const toRecover = Array.from(deletedPages.keys());
    toRecover.forEach((num) => recoverPage(num));
  }

  function insertCardSorted(card, pageNum) {
    const existingCards = Array.from(pagesColumnContainer.querySelectorAll('.page-card'));
    const nextCard = existingCards.find(c => parseInt(c.dataset.page, 10) > pageNum);
    if (nextCard) {
      pagesColumnContainer.insertBefore(card, nextCard);
    } else {
      pagesColumnContainer.appendChild(card);
    }
  }

  function insertSideItemSorted(item, pageNum) {
    const existingItems = Array.from(sidebarPagesList.querySelectorAll('.sidebar-page-item'));
    const nextItem = existingItems.find(i => parseInt(i.dataset.page, 10) > pageNum);
    if (nextItem) {
      sidebarPagesList.insertBefore(item, nextItem);
    } else {
      sidebarPagesList.appendChild(item);
    }
  }

  function updateDeletedPagesUI() {
    const count = deletedPages.size;

    // Update banner recover button
    if (btnRecoverBanner && bannerRecoverCount) {
      bannerRecoverCount.textContent = count;
      btnRecoverBanner.style.display = count > 0 ? 'inline-flex' : 'none';
    }

    // Update sidebar deleted panel
    if (sidebarDeletedWrap && sidebarDeletedCount && sidebarDeletedList) {
      sidebarDeletedCount.textContent = count;
      sidebarDeletedWrap.style.display = count > 0 ? 'flex' : 'none';

      sidebarDeletedList.innerHTML = '';
      deletedPages.forEach((data, num) => {
        const item = document.createElement('div');
        item.className = 'sidebar-deleted-item';
        item.innerHTML = `
          <div class="sidebar-thumb-wrap">
            <img src="${data.pageItem.croppedImageUrl || data.pageItem.fullImageUrl}" alt="P${num}" />
          </div>
          <span class="sidebar-del-name">Page ${num}</span>
          <button type="button" class="btn-recover-item" data-page="${num}" title="Restore Page ${num}">↶ Recover</button>
        `;
        sidebarDeletedList.appendChild(item);
      });
    }
  }

  // Floating Undo Toast logic
  function showUndoToast(pageNum) {
    lastDeletedPageNum = pageNum;
    if (undoToastTimeout) clearTimeout(undoToastTimeout);

    if (undoToast && undoToastMsg) {
      undoToastMsg.textContent = `Page ${pageNum} removed`;
      undoToast.style.display = 'flex';
      undoToastTimeout = setTimeout(() => {
        undoToast.style.display = 'none';
      }, 7000);
    }
  }

  function hideUndoToastIfPage(pageNum) {
    if (lastDeletedPageNum === pageNum && undoToast) {
      undoToast.style.display = 'none';
    }
  }

  if (btnUndoToast) {
    btnUndoToast.addEventListener('click', () => {
      if (lastDeletedPageNum && deletedPages.has(lastDeletedPageNum)) {
        recoverPage(lastDeletedPageNum);
      } else if (deletedPages.size > 0) {
        const last = Array.from(deletedPages.keys()).pop();
        recoverPage(last);
      }
      if (undoToast) undoToast.style.display = 'none';
    });
  }

  if (btnCloseToast) {
    btnCloseToast.addEventListener('click', () => {
      if (undoToast) undoToast.style.display = 'none';
    });
  }

  if (btnRecoverBanner) {
    btnRecoverBanner.addEventListener('click', () => {
      recoverAllDeletedPages();
    });
  }

  if (btnSidebarRecoverAll) {
    btnSidebarRecoverAll.addEventListener('click', () => {
      recoverAllDeletedPages();
    });
  }

  if (sidebarDeletedList) {
    sidebarDeletedList.addEventListener('click', (e) => {
      const recBtn = e.target.closest('.btn-recover-item');
      if (recBtn) {
        const pageNum = parseInt(recBtn.dataset.page, 10);
        recoverPage(pageNum);
      }
    });
  }

  // 8c. Smart Remove Redundant Pages
  if (btnRemoveRedundant) {
    btnRemoveRedundant.addEventListener('click', () => {
      const activePages = [];
      pagesMap.forEach((p) => {
        if (!p.isDeleted) activePages.push(p);
      });

      if (activePages.length <= 1) {
        alert('Not enough active pages to check for redundancy.');
        return;
      }

      const redundant = [];

      // Check 1: Empty / very small content crop (< 60px height or width)
      activePages.forEach((p) => {
        const crop = userCrops[p.pageNumber] || p.cropBounds;
        if (crop && (crop.width < 60 || crop.height < 60)) {
          redundant.push(p.pageNumber);
        }
      });

      // Check 2: Consecutive duplicate slides with identical dimensions & crops
      for (let i = 1; i < activePages.length; i++) {
        const prev = activePages[i - 1];
        const curr = activePages[i];
        const c1 = userCrops[prev.pageNumber] || prev.cropBounds;
        const c2 = userCrops[curr.pageNumber] || curr.cropBounds;

        if (c1 && c2 && Math.abs(c1.x - c2.x) < 2 && Math.abs(c1.y - c2.y) < 2 &&
          Math.abs(c1.width - c2.width) < 2 && Math.abs(c1.height - c2.height) < 2) {
          if (!redundant.includes(curr.pageNumber)) {
            redundant.push(curr.pageNumber);
          }
        }
      }

      if (redundant.length === 0) {
        alert('No obvious blank or duplicate redundant pages detected. You can remove any page using its "🗑️ Delete Page" button.');
        return;
      }

      const confirmed = confirm(`Found ${redundant.length} potentially redundant page(s): ${redundant.map(n => 'Page ' + n).join(', ')}.\n\nWould you like to remove them? (You can recover them anytime with the Recover button)`);
      if (confirmed) {
        redundant.forEach(n => deletePage(n));
      }
    });
  }

  // Lightbox Zoom Modal handlers
  const lightboxModal = document.getElementById('lightboxModal');
  const lightboxImg = document.getElementById('lightboxImg');
  const lightboxCaption = document.getElementById('lightboxCaption');
  const lightboxClose = document.getElementById('lightboxClose');

  function openLightbox(pageNum) {
    const p = pagesMap.get(pageNum);
    if (!p || !lightboxModal || !lightboxImg) return;
    lightboxImg.src = p.fullImageUrl;
    if (lightboxCaption) lightboxCaption.textContent = `Full Page ${pageNum} (${p.width} × ${p.height} px)`;
    lightboxModal.classList.add('open');
  }

  if (lightboxClose) {
    lightboxClose.addEventListener('click', () => {
      lightboxModal.classList.remove('open');
    });
  }

  if (lightboxModal) {
    lightboxModal.addEventListener('click', (e) => {
      if (e.target === lightboxModal) lightboxModal.classList.remove('open');
    });
  }

  // 9. Reset Single Page Crop
  function resetPageCrop(pageNum) {
    const pageItem = pagesMap.get(pageNum);
    if (!pageItem || !pageItem.cropBounds) return;

    userCrops[pageNum] = {
      x: pageItem.cropBounds.x,
      y: pageItem.cropBounds.y,
      width: pageItem.cropBounds.width,
      height: pageItem.cropBounds.height
    };

    initPageCrop(pageNum);
  }

  // 10. Reset All Crops
  btnResetAllCrops.addEventListener('click', () => {
    pagesMap.forEach((p) => {
      if (!p.isDeleted) resetPageCrop(p.pageNumber);
    });
  });

  // 11. Download Single Page Cropped
  async function downloadSinglePageCropped(pageNum) {
    const pageItem = pagesMap.get(pageNum);
    const img = document.getElementById(`pageImg-${pageNum}`);
    const natCrop = userCrops[pageNum];

    if (!pageItem || !img || !natCrop) return;

    const canvas = document.createElement('canvas');
    canvas.width = natCrop.width;
    canvas.height = natCrop.height;
    const ctx = canvas.getContext('2d');

    ctx.drawImage(
      img,
      natCrop.x,
      natCrop.y,
      natCrop.width,
      natCrop.height,
      0,
      0,
      natCrop.width,
      natCrop.height
    );

    const dataUrl = canvas.toDataURL('image/png');
    const link = document.createElement('a');
    link.download = `page-${pageNum}-cropped.png`;
    link.href = dataUrl;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  }

  // 12. Process Button: Generate 2-Column Word Document (.docx) to save paper
  if (btnProcessDocx) {
    btnProcessDocx.addEventListener('click', async () => {
      const activePages = [];
      pagesMap.forEach((p) => {
        if (!p.isDeleted) activePages.push(p);
      });

      // Sort by pageNumber ascending
      activePages.sort((a, b) => a.pageNumber - b.pageNumber);

      if (activePages.length === 0) {
        alert('No active pages available to process into Word notes.');
        return;
      }

      const origHtml = btnProcessDocx.innerHTML;
      btnProcessDocx.disabled = true;
      btnProcessDocx.innerHTML = '⏳ Preparing...';

      try {
        const items = [];

        for (let i = 0; i < activePages.length; i++) {
          const pageItem = activePages[i];
          btnProcessDocx.innerHTML = `⏳ Slicing ${i + 1}/${activePages.length}...`;

          // Ensure source image is loaded
          let img = document.getElementById(`pageImg-${pageItem.pageNumber}`);
          if (!img || !img.complete || img.naturalWidth === 0) {
            img = new Image();
            img.crossOrigin = 'anonymous';
            await new Promise((resolve, reject) => {
              img.onload = resolve;
              img.onerror = reject;
              img.src = pageItem.fullImageUrl;
            });
          }

          const natCrop = userCrops[pageItem.pageNumber] || pageItem.cropBounds || {
            x: 0,
            y: 0,
            width: img.naturalWidth,
            height: img.naturalHeight
          };

          // Draw crop on offscreen canvas
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(10, natCrop.width);
          canvas.height = Math.max(10, natCrop.height);
          const ctx = canvas.getContext('2d');

          ctx.drawImage(
            img,
            natCrop.x,
            natCrop.y,
            natCrop.width,
            natCrop.height,
            0,
            0,
            canvas.width,
            canvas.height
          );

          // Apply inversion to Word export if studioInvertActive doesn't match pageItem.isInverted
          const serverInverted = Boolean(pageItem.isInverted);
          if (studioInvertActive && !serverInverted) {
            const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
            const d = imgData.data;
            for (let p = 0; p < d.length; p += 4) {
              d[p] = 255 - d[p];
              d[p + 1] = 255 - d[p + 1];
              d[p + 2] = 255 - d[p + 2];
            }
            ctx.putImageData(imgData, 0, 0);
          } else if (!studioInvertActive && serverInverted) {
            const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
            const d = imgData.data;
            for (let p = 0; p < d.length; p += 4) {
              d[p] = 255 - d[p];
              d[p + 1] = 255 - d[p + 1];
              d[p + 2] = 255 - d[p + 2];
            }
            ctx.putImageData(imgData, 0, 0);
          }

          // Encode as high-quality JPEG (0.94) to keep Word document size compact and fast to process
          const dataUrl = canvas.toDataURL('image/jpeg', 0.94);

          items.push({
            pageNumber: pageItem.pageNumber,
            dataUrl: dataUrl,
            width: canvas.width,
            height: canvas.height
          });

          // Small yield to keep UI responsive
          if (i % 3 === 0) {
            await new Promise((r) => setTimeout(r, 10));
          }
        }

        btnProcessDocx.innerHTML = '⏳ Generating Word Doc...';

        const titleText = docTitle.textContent || 'PDF-Notes';
        const res = await fetch('/api/export-docx', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            title: titleText,
            items: items
          })
        });

        if (!res.ok) {
          const errData = await res.json().catch(() => ({}));
          const errMsg = errData.error || (res.status === 413 ? 'Document payload too large for server.' : `Server returned status ${res.status}`);
          throw new Error(errMsg);
        }

        const blob = await res.blob();
        const downloadUrl = URL.createObjectURL(blob);
        const link = document.createElement('a');
        const safeName = titleText.replace(/[^a-zA-Z0-9_-]/g, '_').replace(/_+/g, '_');
        link.download = `${safeName}-2column-notes.docx`;
        link.href = downloadUrl;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(downloadUrl);

        if (undoToast && undoToastMsg) {
          undoToastMsg.textContent = `✅ Word notes document downloaded (${items.length} pages in 2 columns)!`;
          undoToast.style.display = 'flex';
          setTimeout(() => {
            undoToast.style.display = 'none';
          }, 6000);
        }
      } catch (err) {
        alert('Process error: ' + err.message);
      } finally {
        btnProcessDocx.disabled = false;
        btnProcessDocx.innerHTML = origHtml;
      }
    });
  }

  // 13. Download All Active Pages Cropped
  btnDownloadAll.addEventListener('click', async () => {
    const activePages = [];
    pagesMap.forEach((p) => {
      if (!p.isDeleted) activePages.push(p);
    });

    if (activePages.length === 0) {
      alert('No pages available to download.');
      return;
    }

    const origText = btnDownloadAll.textContent;
    btnDownloadAll.disabled = true;
    btnDownloadAll.textContent = '⏳ Preparing...';

    try {
      for (let i = 0; i < activePages.length; i++) {
        const pageItem = activePages[i];
        btnDownloadAll.textContent = `⏳ Slicing ${i + 1}/${activePages.length}...`;

        // Get or load natural image
        let img = document.getElementById(`pageImg-${pageItem.pageNumber}`);
        if (!img || !img.complete || img.naturalWidth === 0) {
          img = new Image();
          img.crossOrigin = 'anonymous';
          await new Promise((resolve, reject) => {
            img.onload = resolve;
            img.onerror = reject;
            img.src = pageItem.fullImageUrl;
          });
        }

        const natCrop = userCrops[pageItem.pageNumber] || pageItem.cropBounds || {
          x: 0,
          y: 0,
          width: img.naturalWidth,
          height: img.naturalHeight
        };

        const canvas = document.createElement('canvas');
        canvas.width = natCrop.width;
        canvas.height = natCrop.height;
        const ctx = canvas.getContext('2d');

        ctx.drawImage(
          img,
          natCrop.x,
          natCrop.y,
          natCrop.width,
          natCrop.height,
          0,
          0,
          natCrop.width,
          natCrop.height
        );

        const dataUrl = canvas.toDataURL('image/png');
        const link = document.createElement('a');
        link.download = `page-${pageItem.pageNumber}-cropped.png`;
        link.href = dataUrl;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);

        await new Promise((r) => setTimeout(r, 220));
      }
    } catch (err) {
      alert('Download error: ' + err.message);
    } finally {
      btnDownloadAll.disabled = false;
      btnDownloadAll.textContent = origText;
    }
  });

  function formatBytes(bytes, decimals = 1) {
    if (!bytes || bytes === 0) return '0 Bytes';
    const k = 1024;
    const dm = decimals < 0 ? 0 : decimals;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return `${parseFloat((bytes / Math.pow(k, i)).toFixed(dm))} ${sizes[i]}`;
  }

  // ==========================================================================
  // PDF COLOR INVERTER CONTROLLER (Multi-File Supported)
  // ==========================================================================
  let inverterFileQueue = [];
  let inverterNextId = 0;
  let inverterDragSrcIndex = null;
  let selectedInvertMode = 'print-saver';
  let inverterData = null;
  let currentInvertIdx = 0;
  let currentInvView = 'split'; // 'split' | 'side' | 'inverted' | 'original'
  let splitPercent = 50;
  let isDraggingSplit = false;

  // DOM Elements
  const inverterDropZone = document.getElementById('inverterDropZone');
  const inverterFileInput = document.getElementById('inverterFileInput');
  const inverterFileInputMore = document.getElementById('inverterFileInputMore');
  const inverterFileQueueWrap = document.getElementById('inverterFileQueueWrap');
  const inverterFileQueueList = document.getElementById('inverterFileQueueList');
  const inverterFqCount = document.getElementById('inverterFqCount');
  const btnAddMoreInverter = document.getElementById('btnAddMoreInverter');

  const inverterModesGrid = document.getElementById('inverterModesGrid');
  const btnInverterSample = document.getElementById('btnInverterSample');
  const btnRunInvert = document.getElementById('btnRunInvert');

  // Studio DOM Elements
  const invDocTitle = document.getElementById('invDocTitle');
  const invDocStats = document.getElementById('invDocStats');
  const selectInvertModeInline = document.getElementById('selectInvertModeInline');
  const btnDownloadInvertedPdf = document.getElementById('btnDownloadInvertedPdf');
  const btnInvertNewUpload = document.getElementById('btnInvertNewUpload');

  const btnTabSplit = document.getElementById('btnTabSplit');
  const btnTabSide = document.getElementById('btnTabSide');
  const btnTabInverted = document.getElementById('btnTabInverted');
  const btnTabOriginal = document.getElementById('btnTabOriginal');

  const invStageContainer = document.getElementById('invStageContainer');
  const invSplitContainer = document.getElementById('invSplitContainer');
  const invSplitOriginalImg = document.getElementById('invSplitOriginalImg');
  const invSplitInvertedImg = document.getElementById('invSplitInvertedImg');
  const invSplitClipped = document.getElementById('invSplitClipped');
  const invSplitDivider = document.getElementById('invSplitDivider');
  const invLabelModText = document.getElementById('invLabelModText');

  const invSideContainer = document.getElementById('invSideContainer');
  const invSideOriginalImg = document.getElementById('invSideOriginalImg');
  const invSideInvertedImg = document.getElementById('invSideInvertedImg');

  const invSingleContainer = document.getElementById('invSingleContainer');
  const invSingleImg = document.getElementById('invSingleImg');

  const btnInvPrevPage = document.getElementById('btnInvPrevPage');
  const btnInvNextPage = document.getElementById('btnInvNextPage');
  const invCurrentPageNum = document.getElementById('invCurrentPageNum');
  const invTotalPagesNum = document.getElementById('invTotalPagesNum');
  const btnDownloadInvPagePng = document.getElementById('btnDownloadInvPagePng');

  const invThumbsList = document.getElementById('invThumbsList');
  const invSidebarPageCount = document.getElementById('invSidebarPageCount');

  // 1. Multi-File Selection & Drag-and-Drop Queue for Inverter
  if (inverterDropZone && inverterFileInput) {
    inverterDropZone.addEventListener('click', () => inverterFileInput.click());

    inverterDropZone.addEventListener('dragover', (e) => {
      e.preventDefault();
      inverterDropZone.classList.add('dragover');
    });

    inverterDropZone.addEventListener('dragleave', () => inverterDropZone.classList.remove('dragover'));

    inverterDropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      inverterDropZone.classList.remove('dragover');
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        addInverterFilesToQueue(e.dataTransfer.files);
      }
    });

    inverterFileInput.addEventListener('change', (e) => {
      if (e.target.files && e.target.files.length > 0) {
        addInverterFilesToQueue(e.target.files);
      }
      e.target.value = '';
    });
  }

  if (inverterFileInputMore) {
    inverterFileInputMore.addEventListener('change', (e) => {
      if (e.target.files && e.target.files.length > 0) {
        addInverterFilesToQueue(e.target.files);
      }
      e.target.value = '';
    });
  }

  function addInverterFilesToQueue(files) {
    Array.from(files).forEach((f) => {
      if (!f.name.toLowerCase().endsWith('.pdf')) return;
      inverterFileQueue.push({ id: inverterNextId++, file: f, name: f.name, size: f.size });
    });
    renderInverterFileQueue();
  }

  function removeInverterFileFromQueue(id) {
    inverterFileQueue = inverterFileQueue.filter((e) => e.id !== id);
    renderInverterFileQueue();
  }

  function renderInverterFileQueue() {
    if (!inverterFileQueueWrap) return;

    if (inverterFileQueue.length === 0) {
      inverterFileQueueWrap.style.display = 'none';
      if (btnAddMoreInverter) btnAddMoreInverter.style.display = 'none';
      if (btnRunInvert) btnRunInvert.disabled = true;
      return;
    }

    inverterFileQueueWrap.style.display = 'block';
    if (btnAddMoreInverter) btnAddMoreInverter.style.display = '';
    if (btnRunInvert) btnRunInvert.disabled = false;
    if (inverterFqCount) inverterFqCount.textContent = inverterFileQueue.length;

    inverterFileQueueList.innerHTML = '';
    inverterFileQueue.forEach((entry, idx) => {
      const item = createInverterQueueItem(entry, idx);
      inverterFileQueueList.appendChild(item);
    });
  }

  function createInverterQueueItem(entry, idx) {
    const div = document.createElement('div');
    div.className = 'fq-item';
    div.dataset.id = entry.id;
    div.draggable = true;

    div.innerHTML = `
      <span class="fq-drag-handle" title="Drag to reorder">⠿</span>
      <span class="fq-order">${idx + 1}</span>
      <span class="fq-name" title="${entry.name}">${entry.name}</span>
      <span class="fq-size">${formatBytes(entry.size)}</span>
      <button type="button" class="fq-btn-remove" title="Remove file">&times;</button>
    `;

    div.querySelector('.fq-btn-remove').addEventListener('click', (e) => {
      e.stopPropagation();
      removeInverterFileFromQueue(entry.id);
    });

    // Drag-and-drop reordering
    div.addEventListener('dragstart', (e) => {
      inverterDragSrcIndex = idx;
      div.classList.add('fq-dragging');
      e.dataTransfer.effectAllowed = 'move';
      e.dataTransfer.setData('text/plain', String(idx));
    });

    div.addEventListener('dragover', (e) => {
      e.preventDefault();
      e.dataTransfer.dropEffect = 'move';
    });

    div.addEventListener('dragenter', () => {
      if (inverterDragSrcIndex !== null && inverterDragSrcIndex !== idx) {
        div.classList.add('fq-dragover');
      }
    });

    div.addEventListener('dragleave', () => {
      div.classList.remove('fq-dragover');
    });

    div.addEventListener('drop', (e) => {
      e.preventDefault();
      div.classList.remove('fq-dragover');
      if (inverterDragSrcIndex !== null && inverterDragSrcIndex !== idx) {
        const moved = inverterFileQueue.splice(inverterDragSrcIndex, 1)[0];
        inverterFileQueue.splice(idx, 0, moved);
        renderInverterFileQueue();
      }
    });

    div.addEventListener('dragend', () => {
      div.classList.remove('fq-dragging');
      inverterDragSrcIndex = null;
    });

    return div;
  }

  // 2. Preset Mode Selection Cards
  if (inverterModesGrid) {
    const cards = inverterModesGrid.querySelectorAll('.mode-card');
    cards.forEach((card) => {
      card.addEventListener('click', () => {
        cards.forEach((c) => c.classList.remove('active'));
        card.classList.add('active');
        selectedInvertMode = card.getAttribute('data-mode') || 'smart-dark';
      });
    });
  }

  // 3. Execution (Upload or Sample)
  if (btnRunInvert) {
    btnRunInvert.addEventListener('click', () => {
      if (inverterFileQueue.length === 0) return;
      executeInvertProcess({
        files: inverterFileQueue.map((e) => e.file),
        mode: selectedInvertMode
      });
    });
  }

  if (btnInverterSample) {
    btnInverterSample.addEventListener('click', () => {
      executeInvertProcess({ useSample: true, mode: selectedInvertMode });
    });
  }

  if (btnInvertNewUpload) {
    btnInvertNewUpload.addEventListener('click', () => {
      if (inverterStudioSection) inverterStudioSection.style.display = 'none';
      if (inverterUploadSection) inverterUploadSection.style.display = 'block';
      window.scrollTo({ top: 0, behavior: 'smooth' });
    });
  }

  async function executeInvertProcess({ files = null, file = null, useSample = false, cachedFilePath = null, cachedFilePaths = null, mode = 'print-saver' }) {
    if (inverterUploadSection) inverterUploadSection.style.display = 'none';
    if (inverterStudioSection) inverterStudioSection.style.display = 'none';

    const modeName = mode.replace(/-/g, ' ').toUpperCase();
    startLoadingProgress({
      title: 'Inverting PDF Colors',
      subtitle: `Applying ${modeName} color algorithm and generating converted PDF...`,
      steps: ['Upload Files', 'Color Invert', 'Generate PDF', 'Open Studio']
    });

    try {
      const formData = new FormData();
      formData.append('mode', mode);
      formData.append('scale', '1.5');
      formData.append('pages', 'all');

      if (files && files.length > 0) {
        files.forEach((f) => formData.append('pdf', f));
      } else if (file) {
        formData.append('pdf', file);
      } else if (useSample) {
        formData.append('useSample', 'true');
      } else if (cachedFilePaths && cachedFilePaths.length > 0) {
        formData.append('cachedFilePaths', JSON.stringify(cachedFilePaths));
        formData.append('originalName', inverterData ? inverterData.originalName : 'combined_pdfs');
      } else if (cachedFilePath) {
        formData.append('cachedFilePath', cachedFilePath);
        formData.append('originalName', inverterData ? inverterData.originalName : 'document');
      }

      const res = await fetch('/api/invert-pdf', {
        method: 'POST',
        body: formData
      });

      if (!res.ok) {
        const errJson = await res.json().catch(() => ({}));
        throw new Error(errJson.error || `Server returned error status ${res.status}`);
      }

      const data = await res.json();
      inverterData = data;
      currentInvertIdx = 0;

      // Finish animated loading bar, then transition into studio
      finishLoadingProgress(() => {
        try {
          populateInverterStudio(data);
        } catch (populateErr) {
          console.error('populateInverterStudio error:', populateErr);
        }

        if (inverterStudioSection) inverterStudioSection.style.display = 'block';
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });

    } catch (err) {
      abortLoadingProgress();
      if (inverterUploadSection) inverterUploadSection.style.display = 'block';
      alert('Error during PDF Color Inversion: ' + err.message);
    }
  }

  // 4. Populate Inverter Studio
  function populateInverterStudio(data) {
    if (!data) return;

    const fileLabel = data.fileCount && data.fileCount > 1
      ? `${data.fileCount} Combined PDFs`
      : (data.originalName || 'document');

    if (invDocTitle) {
      invDocTitle.textContent = `${fileLabel} (${data.modeInfo ? data.modeInfo.name : (data.mode || 'Print Saver')})`;
    }
    if (invDocStats) {
      const pageTotal = data.totalPages || (data.pages ? data.pages.length : 0);
      invDocStats.textContent = `${pageTotal} Page${pageTotal > 1 ? 's' : ''}`;
    }

    if (selectInvertModeInline && data.mode) {
      selectInvertModeInline.value = data.mode;
    }

    if (btnDownloadInvertedPdf) {
      btnDownloadInvertedPdf.href = data.pdfDownloadUrl || '#';
      btnDownloadInvertedPdf.download = `inverted_${(data.originalName || 'document')}_${data.mode || 'print-saver'}.pdf`;
    }

    const pageCount = (data.pages && data.pages.length) ? data.pages.length : (data.totalPages || 0);
    if (invTotalPagesNum) invTotalPagesNum.textContent = pageCount;
    if (invSidebarPageCount) invSidebarPageCount.textContent = pageCount;

    // Render Thumbnails in Sidebar
    if (data.pages && Array.isArray(data.pages)) {
      renderInverterThumbnails(data.pages);
      // Load first page
      if (data.pages.length > 0) {
        loadInvertPage(0);
      }
    }
  }

  function renderInverterThumbnails(pages) {
    if (!invThumbsList) return;
    invThumbsList.innerHTML = '';

    pages.forEach((page, index) => {
      const card = document.createElement('div');
      card.className = `inv-thumb-card ${index === currentInvertIdx ? 'active' : ''}`;
      card.setAttribute('data-index', index);

      const thumbImg = document.createElement('img');
      thumbImg.className = 'inv-thumb-img';
      thumbImg.src = page.invertedImageUrl || page.originalImageUrl;
      thumbImg.alt = `Page ${page.globalPageNumber || page.pageNumber}`;
      thumbImg.loading = 'lazy';

      const info = document.createElement('div');
      info.className = 'inv-thumb-info';

      const num = document.createElement('span');
      num.className = 'inv-thumb-num';
      const fileTag = page.fileName ? ` &middot; ${page.fileName}` : '';
      num.innerHTML = `Page ${page.globalPageNumber || page.pageNumber}<small style="color:var(--text-muted);font-weight:normal;">${fileTag}</small>`;

      const dims = document.createElement('span');
      dims.className = 'inv-thumb-dims';
      dims.textContent = `${page.width} × ${page.height} px`;

      info.appendChild(num);
      info.appendChild(dims);

      card.appendChild(thumbImg);
      card.appendChild(info);

      card.addEventListener('click', () => {
        loadInvertPage(index);
      });

      invThumbsList.appendChild(card);
    });
  }

  function loadInvertPage(index) {
    if (!inverterData || !inverterData.pages || !inverterData.pages[index]) return;
    currentInvertIdx = index;
    const page = inverterData.pages[index];

    // Update indicator
    if (invCurrentPageNum) invCurrentPageNum.textContent = page.globalPageNumber || page.pageNumber;

    // Prev / Next button states
    if (btnInvPrevPage) btnInvPrevPage.disabled = (index === 0);
    if (btnInvNextPage) btnInvNextPage.disabled = (index === inverterData.pages.length - 1);

    // Update thumbnail active state
    if (invThumbsList) {
      const thumbs = invThumbsList.querySelectorAll('.inv-thumb-card');
      thumbs.forEach((t, i) => {
        if (i === index) {
          t.classList.add('active');
          t.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        } else {
          t.classList.remove('active');
        }
      });
    }

    // Set images for all 3 view modes
    const origSrc = page.originalImageUrl;
    const invSrc = page.invertedImageUrl;

    // Split View
    if (invSplitOriginalImg) invSplitOriginalImg.src = origSrc;
    if (invSplitInvertedImg) invSplitInvertedImg.src = invSrc;
    if (invLabelModText) invLabelModText.textContent = inverterData.modeInfo ? inverterData.modeInfo.name : 'Inverted';

    // Side-by-Side View
    if (invSideOriginalImg) invSideOriginalImg.src = origSrc;
    if (invSideInvertedImg) invSideInvertedImg.src = invSrc;

    // Single View
    if (invSingleImg) {
      invSingleImg.src = (currentInvView === 'original') ? origSrc : invSrc;
    }

    // Reset split slider to 50%
    setSplitPercent(50);
  }

  // 5. Interactive Split Slider Logic
  function setSplitPercent(pct) {
    splitPercent = Math.max(0, Math.min(100, pct));
    if (invSplitDivider) {
      invSplitDivider.style.left = `${splitPercent}%`;
    }
    if (invSplitClipped) {
      invSplitClipped.style.clipPath = `inset(0 0 0 ${splitPercent}%)`;
    }
  }

  function handleSplitDrag(clientX) {
    if (!invSplitContainer) return;
    const rect = invSplitContainer.getBoundingClientRect();
    if (rect.width <= 0) return;
    const relX = clientX - rect.left;
    const pct = (relX / rect.width) * 100;
    setSplitPercent(pct);
  }

  if (invSplitDivider && invSplitContainer) {
    invSplitDivider.addEventListener('mousedown', (e) => {
      isDraggingSplit = true;
      e.preventDefault();
    });

    invSplitContainer.addEventListener('mousedown', (e) => {
      isDraggingSplit = true;
      handleSplitDrag(e.clientX);
    });

    window.addEventListener('mousemove', (e) => {
      if (!isDraggingSplit) return;
      handleSplitDrag(e.clientX);
    });

    window.addEventListener('mouseup', () => {
      isDraggingSplit = false;
    });

    // Touch support for tablets & mobile
    invSplitDivider.addEventListener('touchstart', (e) => {
      isDraggingSplit = true;
    }, { passive: true });

    window.addEventListener('touchmove', (e) => {
      if (!isDraggingSplit || !e.touches || !e.touches[0]) return;
      handleSplitDrag(e.touches[0].clientX);
    }, { passive: true });

    window.addEventListener('touchend', () => {
      isDraggingSplit = false;
    });
  }

  // 6. View Tabs Switching (Split, Side-by-Side, Inverted Only, Original Only)
  const viewTabs = [
    { btn: btnTabSplit, view: 'split' },
    { btn: btnTabSide, view: 'side' },
    { btn: btnTabInverted, view: 'inverted' },
    { btn: btnTabOriginal, view: 'original' }
  ];

  viewTabs.forEach(({ btn, view }) => {
    if (!btn) return;
    btn.addEventListener('click', () => {
      viewTabs.forEach((vt) => vt.btn && vt.btn.classList.remove('active'));
      btn.classList.add('active');
      currentInvView = view;
      updateInverterViewMode();
    });
  });

  function updateInverterViewMode() {
    if (!invSplitContainer || !invSideContainer || !invSingleContainer) return;
    invSplitContainer.style.display = 'none';
    invSideContainer.style.display = 'none';
    invSingleContainer.style.display = 'none';

    if (currentInvView === 'split') {
      invSplitContainer.style.display = 'block';
      setSplitPercent(splitPercent);
    } else if (currentInvView === 'side') {
      invSideContainer.style.display = 'flex';
    } else if (currentInvView === 'inverted') {
      invSingleContainer.style.display = 'flex';
      if (inverterData && inverterData.pages[currentInvertIdx]) {
        invSingleImg.src = inverterData.pages[currentInvertIdx].invertedImageUrl;
      }
    } else if (currentInvView === 'original') {
      invSingleContainer.style.display = 'flex';
      if (inverterData && inverterData.pages[currentInvertIdx]) {
        invSingleImg.src = inverterData.pages[currentInvertIdx].originalImageUrl;
      }
    }
  }

  // 7. Page Navigation Controls
  if (btnInvPrevPage) {
    btnInvPrevPage.addEventListener('click', () => {
      if (currentInvertIdx > 0) loadInvertPage(currentInvertIdx - 1);
    });
  }

  if (btnInvNextPage) {
    btnInvNextPage.addEventListener('click', () => {
      if (inverterData && currentInvertIdx < inverterData.pages.length - 1) {
        loadInvertPage(currentInvertIdx + 1);
      }
    });
  }

  // Keyboard navigation when inverter studio is open
  window.addEventListener('keydown', (e) => {
    if (inverterStudioSection && inverterStudioSection.style.display !== 'none') {
      if (e.key === 'ArrowLeft' && currentInvertIdx > 0) {
        loadInvertPage(currentInvertIdx - 1);
      } else if (e.key === 'ArrowRight' && inverterData && currentInvertIdx < inverterData.pages.length - 1) {
        loadInvertPage(currentInvertIdx + 1);
      }
    }
  });

  // Download Single Page PNG
  if (btnDownloadInvPagePng) {
    btnDownloadInvPagePng.addEventListener('click', () => {
      if (!inverterData || !inverterData.pages[currentInvertIdx]) return;
      const page = inverterData.pages[currentInvertIdx];
      const link = document.createElement('a');
      link.href = page.invertedImageUrl;
      link.download = `page-${page.globalPageNumber || page.pageNumber}-${inverterData.mode}.png`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
    });
  }

  // 8. On-The-Fly Mode Switching in Studio
  if (selectInvertModeInline) {
    selectInvertModeInline.addEventListener('change', (e) => {
      const newMode = e.target.value;
      if (!inverterData || (!inverterData.cachedFilePath && (!inverterData.cachedFilePaths || inverterData.cachedFilePaths.length === 0))) {
        if (inverterFileQueue.length > 0) {
          executeInvertProcess({ files: inverterFileQueue.map((e) => e.file), mode: newMode });
        } else {
          executeInvertProcess({ useSample: true, mode: newMode });
        }
        return;
      }

      executeInvertProcess({
        cachedFilePath: inverterData.cachedFilePath,
        cachedFilePaths: inverterData.cachedFilePaths,
        mode: newMode
      });
    });
  }

  // =========================================================================
  // FEATURE 3: YOUTUBE THUMBNAIL TOPIC STUDIO
  // =========================================================================
  const thumbTopicInput = document.getElementById('thumbTopicInput');
  const btnClearTopicInput = document.getElementById('btnClearTopicInput');
  const thumbActiveMiniImg = document.getElementById('thumbActiveMiniImg');
  const thumbActiveCardName = document.getElementById('thumbActiveCardName');
  const thumbActiveClassMeta = document.getElementById('thumbActiveClassMeta');
  const thumbSampleChips = document.getElementById('thumbSampleChips');
  const thumbAlignPills = document.getElementById('thumbAlignPills');
  const chkThumbShowBox = document.getElementById('chkThumbShowBox');
  const thumbSelectedTeacherLabel = document.getElementById('thumbSelectedTeacherLabel');
  const thumbDimsPill = document.getElementById('thumbDimsPill');
  const btnDownloadThumbnail = document.getElementById('btnDownloadThumbnail');
  const thumbnailPreviewCanvas = document.getElementById('thumbnailPreviewCanvas');
  const thumbCanvasPlaceholder = document.getElementById('thumbCanvasPlaceholder');
  const metricFreeArea = document.getElementById('metricFreeArea');
  const metricFontSize = document.getElementById('metricFontSize');
  const metricFilename = document.getElementById('metricFilename');

  let teachersCatalog = [];
  let teachersLoaded = false;
  let selectedTeacher = null;
  let selectedScheduleClass = null;
  let thumbAlign = 'center';
  const teacherImageCache = new Map();
  const teacherRectCache = new Map();

  // Schedule, Calendar & Last Topic Elements
  const scheduleTodaySummary = document.getElementById('scheduleTodaySummary');
  const btnScheduleJumpToday = document.getElementById('btnScheduleJumpToday');
  const btnOpenScheduleModal = document.getElementById('btnOpenScheduleModal');
  const btnToggleScheduleHub = document.getElementById('btnToggleScheduleHub');
  const scheduleHubBody = document.getElementById('scheduleHubBody');
  const btnCalPrevMonth = document.getElementById('btnCalPrevMonth');
  const btnCalNextMonth = document.getElementById('btnCalNextMonth');
  const calMonthLabel = document.getElementById('calMonthLabel');
  const calDaysGrid = document.getElementById('calDaysGrid');
  const agendaDateTitle = document.getElementById('agendaDateTitle');
  const agendaCountPill = document.getElementById('agendaCountPill');
  const agendaClassesList = document.getElementById('agendaClassesList');
  const agendaEmptyState = document.getElementById('agendaEmptyState');
  const rightProgressFill = document.getElementById('rightProgressFill');
  const rightFilterPills = document.getElementById('rightFilterPills');

  let rightListFilter = 'all';

  const thumbLastTopicBanner = document.getElementById('thumbLastTopicBanner');
  const thumbLastTopicValue = document.getElementById('thumbLastTopicValue');
  const thumbLastTopicDate = document.getElementById('thumbLastTopicDate');
  const btnReuseLastTopic = document.getElementById('btnReuseLastTopic');

  // Schedule Modal Elements
  const scheduleModal = document.getElementById('scheduleModal');
  const scheduleModalBackdrop = document.getElementById('scheduleModalBackdrop');
  const scheduleModalTitle = document.getElementById('scheduleModalTitle');
  const btnCloseScheduleModal = document.getElementById('btnCloseScheduleModal');
  const btnCancelScheduleModal = document.getElementById('btnCancelScheduleModal');
  const scheduleForm = document.getElementById('scheduleForm');
  const schedEditId = document.getElementById('schedEditId');
  const schedTeacherInput = document.getElementById('schedTeacherInput');
  const schedTeacherDatalist = document.getElementById('schedTeacherDatalist');
  const schedSubjectInput = document.getElementById('schedSubjectInput');
  const schedBatchesInput = document.getElementById('schedBatchesInput');
  const schedTimeInput = document.getElementById('schedTimeInput');
  const schedDaysGrid = document.getElementById('schedDaysGrid');
  const schedSpecificDateInput = document.getElementById('schedSpecificDateInput');
  const schedCombinedCheck = document.getElementById('schedCombinedCheck');
  const schedFormError = document.getElementById('schedFormError');

  const WEEKDAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const MONTH_NAMES = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];

  let scheduleList = [];
  let teacherTopicsMap = {};
  let dailyStatusDates = {};
  const todayDateObj = new Date();
  let selectedCalDate = new Date(todayDateObj.getFullYear(), todayDateObj.getMonth(), todayDateObj.getDate());
  let calViewYear = selectedCalDate.getFullYear();
  let calViewMonth = selectedCalDate.getMonth();

  function toLocalDateIso(dateObj) {
    const y = dateObj.getFullYear();
    const m = String(dateObj.getMonth() + 1).padStart(2, '0');
    const d = String(dateObj.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  function normalizeTeacherName(name) {
    return String(name || '')
      .toLowerCase()
      .replace(/['’`]/g, '')
      .replace(/\bma\s*am\b/g, 'mam')
      .replace(/\bmaam\b/g, 'mam')
      .replace(/[^a-z0-9]+/g, ' ')
      .trim();
  }

  function editDistance(a, b) {
    const dp = Array.from({ length: a.length + 1 }, () => new Array(b.length + 1).fill(0));
    for (let i = 0; i <= a.length; i++) dp[i][0] = i;
    for (let j = 0; j <= b.length; j++) dp[0][j] = j;
    for (let i = 1; i <= a.length; i++) {
      for (let j = 1; j <= b.length; j++) {
        dp[i][j] = a[i - 1] === b[j - 1]
          ? dp[i - 1][j - 1]
          : 1 + Math.min(dp[i - 1][j], dp[i][j - 1], dp[i - 1][j - 1]);
      }
    }
    return dp[a.length][b.length];
  }

  function matchTeacherByName(name) {
    if (!name || teachersCatalog.length === 0) return null;
    const norm = normalizeTeacherName(name);
    // 1. Exact normalized match
    let found = teachersCatalog.find((t) => normalizeTeacherName(t.name) === norm);
    if (found) return found;

    // 2. Fuzzy match on first token (handles Apurve Sir -> APURV SIR, Sidhnat -> Siddhant, etc.)
    const targetTokens = norm.split(' ');
    let best = null;
    let bestScore = Infinity;
    for (const t of teachersCatalog) {
      const tNorm = normalizeTeacherName(t.name);
      const tTokens = tNorm.split(' ');
      const d = editDistance(targetTokens[0] || '', tTokens[0] || '');
      const fullD = editDistance(norm, tNorm);
      if (d <= 2 && fullD < bestScore) {
        bestScore = fullD;
        best = t;
      }
    }
    return best;
  }

  function getTeacherTopicRecord(teacherOrName) {
    if (!teacherOrName) return null;
    if (typeof teacherOrName === 'object') {
      if (teacherTopicsMap[teacherOrName.id]) return teacherTopicsMap[teacherOrName.id];
      const norm = normalizeTeacherName(teacherOrName.name);
      return Object.values(teacherTopicsMap).find((r) => normalizeTeacherName(r.teacherName) === norm) || null;
    }
    const matched = matchTeacherByName(teacherOrName);
    if (matched && teacherTopicsMap[matched.id]) return teacherTopicsMap[matched.id];
    const norm = normalizeTeacherName(teacherOrName);
    return Object.values(teacherTopicsMap).find((r) => normalizeTeacherName(r.teacherName) === norm) || null;
  }

  function getClassesForDate(dateObj) {
    const dayName = WEEKDAY_NAMES[dateObj.getDay()];
    const isoDate = toLocalDateIso(dateObj);
    return scheduleList
      .filter((cls) => {
        if (cls.specific_date) {
          return cls.specific_date === isoDate;
        }
        return Array.isArray(cls.days) && cls.days.includes(dayName);
      })
      .sort((a, b) => {
        const nameCmp = (a.teacher || '').localeCompare(b.teacher || '', undefined, { sensitivity: 'base' });
        if (nameCmp !== 0) return nameCmp;
        return (a.start_time || '').localeCompare(b.start_time || '');
      });
  }

  function populateTeacherDatalist() {
    if (!schedTeacherDatalist) return;
    schedTeacherDatalist.innerHTML = '';
    teachersCatalog.forEach((t) => {
      const opt = document.createElement('option');
      opt.value = t.name;
      schedTeacherDatalist.appendChild(opt);
    });
  }

  function isClassCreatedOnDate(classId, dateObj) {
    const iso = toLocalDateIso(dateObj);
    return Boolean(dailyStatusDates[iso] && dailyStatusDates[iso][classId]);
  }

  async function toggleClassCreatedStatus(classId, dateObj, explicitValue = null) {
    const iso = toLocalDateIso(dateObj);
    const current = isClassCreatedOnDate(classId, dateObj);
    const nextVal = explicitValue !== null ? Boolean(explicitValue) : !current;
    try {
      const resp = await fetch('/api/daily-status', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ date: iso, classId, created: nextVal })
      });
      const data = await resp.json();
      if (resp.ok && data && data.dates) {
        dailyStatusDates = data.dates;
        renderScheduleTodaySummary();
        renderAgendaForSelectedDate();
      }
    } catch (err) {
      console.error('Failed to update daily thumbnail status:', err);
    }
  }

  function renderScheduleTodaySummary() {
    if (!scheduleTodaySummary) return;
    const classes = getClassesForDate(selectedCalDate);
    const createdCount = classes.filter((c) => isClassCreatedOnDate(c.id, selectedCalDate)).length;
    scheduleTodaySummary.textContent = `${createdCount} / ${classes.length} Created`;
    if (rightProgressFill) {
      const pct = classes.length > 0 ? Math.round((createdCount / classes.length) * 100) : 0;
      rightProgressFill.style.width = `${pct}%`;
    }
  }

  function renderCalendar() {
    if (!calDaysGrid || !calMonthLabel) return;
    calMonthLabel.textContent = `${MONTH_NAMES[calViewMonth]} ${calViewYear}`;
    calDaysGrid.innerHTML = '';

    const firstDay = new Date(calViewYear, calViewMonth, 1).getDay();
    const daysInMonth = new Date(calViewYear, calViewMonth + 1, 0).getDate();
    const todayIso = toLocalDateIso(todayDateObj);
    const selectedIso = toLocalDateIso(selectedCalDate);

    for (let i = 0; i < firstDay; i++) {
      const empty = document.createElement('div');
      empty.className = 'cal-day-cell empty';
      calDaysGrid.appendChild(empty);
    }

    for (let d = 1; d <= daysInMonth; d++) {
      const cellDate = new Date(calViewYear, calViewMonth, d);
      const cellIso = toLocalDateIso(cellDate);
      const count = getClassesForDate(cellDate).length;

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'cal-day-cell';
      if (cellIso === todayIso) btn.classList.add('is-today');
      if (cellIso === selectedIso) btn.classList.add('is-selected');
      btn.setAttribute('data-date', cellIso);

      const numSpan = document.createElement('span');
      numSpan.className = 'cal-day-num';
      numSpan.textContent = String(d);

      const badgeSpan = document.createElement('span');
      badgeSpan.className = count > 0 ? 'cal-day-badge' : 'cal-day-badge none';
      badgeSpan.textContent = count > 0 ? `${count}` : '·';

      btn.appendChild(numSpan);
      btn.appendChild(badgeSpan);
      btn.addEventListener('click', () => {
        selectedCalDate = cellDate;
        renderCalendar();
        renderAgendaForSelectedDate();
      });
      calDaysGrid.appendChild(btn);
    }
  }

  function renderAgendaForSelectedDate() {
    if (!agendaClassesList || !agendaDateTitle || !agendaCountPill) return;
    const allClasses = getClassesForDate(selectedCalDate);
    const dayName = WEEKDAY_NAMES[selectedCalDate.getDay()];
    const isToday = toLocalDateIso(selectedCalDate) === toLocalDateIso(todayDateObj);
    const formatted = `${dayName.slice(0, 3)}, ${selectedCalDate.getDate()} ${MONTH_NAMES[selectedCalDate.getMonth()].slice(0, 3)} ${selectedCalDate.getFullYear()}`;
    agendaDateTitle.textContent = isToday ? `Today · ${formatted}` : formatted;
    agendaCountPill.textContent = `${allClasses.length}`;
    renderScheduleTodaySummary();

    const classes = allClasses.filter((cls) => {
      const done = isClassCreatedOnDate(cls.id, selectedCalDate);
      if (rightListFilter === 'pending') return !done;
      if (rightListFilter === 'created') return done;
      return true;
    });

    agendaClassesList.innerHTML = '';
    if (agendaEmptyState) {
      agendaEmptyState.style.display = classes.length === 0 ? 'flex' : 'none';
    }

    classes.forEach((cls) => {
      const isDone = isClassCreatedOnDate(cls.id, selectedCalDate);
      const isActive = selectedScheduleClass && selectedScheduleClass.id === cls.id;
      const card = document.createElement('div');
      card.className = 'right-teacher-item' + (isActive ? ' active' : '') + (isDone ? ' is-done' : '');
      card.setAttribute('data-class-id', cls.id);

      const topRow = document.createElement('div');
      topRow.className = 'right-item-top';

      const metaLeft = document.createElement('div');
      metaLeft.className = 'right-item-meta';

      const timePill = document.createElement('span');
      timePill.className = 'agenda-time-pill';
      timePill.textContent = cls.display_time || cls.start_time;

      const subjTag = document.createElement('span');
      subjTag.className = 'agenda-subject-tag';
      subjTag.textContent = cls.subject;

      metaLeft.appendChild(timePill);
      metaLeft.appendChild(subjTag);

      const controlsWrap = document.createElement('div');
      controlsWrap.className = 'right-item-controls';

      const doneToggleBtn = document.createElement('button');
      doneToggleBtn.type = 'button';
      doneToggleBtn.className = 'thumb-done-toggle' + (isDone ? ' created' : '');
      doneToggleBtn.title = isDone ? 'Mark as pending for this day' : 'Mark thumbnail as created for this day';
      doneToggleBtn.textContent = isDone ? '✓ Created' : '○ Pending';
      doneToggleBtn.addEventListener('click', async (e) => {
        e.stopPropagation();
        await toggleClassCreatedStatus(cls.id, selectedCalDate);
      });

      const editBtn = document.createElement('button');
      editBtn.type = 'button';
      editBtn.className = 'btn-agenda-mini';
      editBtn.title = 'Edit schedule';
      editBtn.textContent = '✏️';
      editBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        openScheduleModal(cls);
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'btn-agenda-mini del';
      delBtn.title = 'Delete schedule';
      delBtn.textContent = '🗑️';
      delBtn.addEventListener('click', async (e) => {
        e.stopPropagation();
        await deleteScheduleClass(cls.id);
      });

      controlsWrap.appendChild(doneToggleBtn);
      controlsWrap.appendChild(editBtn);
      controlsWrap.appendChild(delBtn);

      topRow.appendChild(metaLeft);
      topRow.appendChild(controlsWrap);

      const teacherRow = document.createElement('div');
      teacherRow.className = 'right-item-teacher-row';
      const tName = document.createElement('span');
      tName.className = 'agenda-teacher-name';
      tName.textContent = cls.teacher;
      teacherRow.appendChild(tName);

      const batchesLine = document.createElement('div');
      batchesLine.className = 'agenda-batches-line';
      if (cls.is_combined) {
        const comb = document.createElement('span');
        comb.className = 'agenda-combined-tag';
        comb.textContent = 'Combined:';
        batchesLine.appendChild(comb);
      }
      batchesLine.appendChild(document.createTextNode((cls.batches || []).join(' • ')));

      card.appendChild(topRow);
      card.appendChild(teacherRow);
      card.appendChild(batchesLine);

      const rec = getTeacherTopicRecord(cls.teacher);
      if (rec && rec.lastTopic) {
        const lastEl = document.createElement('div');
        lastEl.className = 'agenda-last-topic';
        lastEl.textContent = `Last Topic: ${rec.lastTopic}`;
        lastEl.title = `Last Topic: ${rec.lastTopic} (${rec.lastDate || ''})`;
        card.appendChild(lastEl);
      }

      card.addEventListener('click', async () => {
        selectedScheduleClass = cls;
        renderAgendaForSelectedDate();
        const matched = matchTeacherByName(cls.teacher);
        const recForTeacher = getTeacherTopicRecord(matched || cls.teacher);
        if (thumbTopicInput) {
          thumbTopicInput.value = recForTeacher && recForTeacher.lastTopic ? recForTeacher.lastTopic : '';
        }
        if (matched) {
          await selectTeacher(matched);
        } else {
          await renderThumbnailPreview();
        }
        if (thumbTopicInput) thumbTopicInput.focus();
      });

      agendaClassesList.appendChild(card);
    });
  }

  function updateLastTopicBanner() {
    if (!thumbLastTopicBanner || !thumbLastTopicValue || !thumbLastTopicDate) return;
    const rec = getTeacherTopicRecord(selectedTeacher);
    if (!rec || !rec.lastTopic) {
      thumbLastTopicBanner.style.display = 'none';
      return;
    }
    thumbLastTopicValue.textContent = rec.lastTopic;
    thumbLastTopicDate.textContent = rec.lastDate ? `(${rec.lastDate})` : '';
    thumbLastTopicBanner.style.display = 'flex';
  }

  function openScheduleModal(editItem = null) {
    if (!scheduleModal) return;
    if (schedFormError) schedFormError.style.display = 'none';
    if (schedEditId) schedEditId.value = editItem ? editItem.id : '';
    if (scheduleModalTitle) scheduleModalTitle.textContent = editItem ? '✏️ Edit Scheduled Class' : '📅 Schedule Class';

    if (schedTeacherInput) schedTeacherInput.value = editItem ? editItem.teacher : (selectedTeacher ? selectedTeacher.name : '');
    if (schedSubjectInput) schedSubjectInput.value = editItem ? editItem.subject : '';
    if (schedBatchesInput) schedBatchesInput.value = editItem ? (editItem.batches || []).join(', ') : '';
    if (schedTimeInput) schedTimeInput.value = editItem ? editItem.start_time : '16:30';
    if (schedCombinedCheck) schedCombinedCheck.checked = editItem ? Boolean(editItem.is_combined) : false;
    if (schedSpecificDateInput) schedSpecificDateInput.value = editItem && editItem.specific_date ? editItem.specific_date : '';

    if (schedDaysGrid) {
      const selectedDayName = WEEKDAY_NAMES[selectedCalDate.getDay()];
      const activeDays = editItem
        ? new Set(editItem.days || [])
        : new Set(selectedDayName === 'Sunday' ? ['Sunday'] : ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']);
      schedDaysGrid.querySelectorAll('input[type="checkbox"]').forEach((cb) => {
        cb.checked = activeDays.has(cb.value);
      });
    }

    scheduleModal.style.display = 'flex';
  }

  function closeScheduleModal() {
    if (scheduleModal) scheduleModal.style.display = 'none';
  }

  async function deleteScheduleClass(id) {
    try {
      const resp = await fetch(`/api/schedule/${encodeURIComponent(id)}`, { method: 'DELETE' });
      const data = await resp.json();
      if (resp.ok && Array.isArray(data.schedule)) {
        scheduleList = data.schedule;
        if (selectedScheduleClass && selectedScheduleClass.id === id) {
          selectedScheduleClass = null;
        }
        renderScheduleTodaySummary();
        renderCalendar();
        renderAgendaForSelectedDate();
      }
    } catch (err) {
      console.error('Failed to delete schedule class:', err);
    }
  }

  async function loadThumbnailToolData() {
    try {
      const requests = [
        teachersLoaded && teachersCatalog.length > 0
          ? Promise.resolve({ teachers: teachersCatalog })
          : fetch('/api/teachers').then((r) => r.json()),
        fetch('/api/schedule').then((r) => r.json()),
        fetch('/api/teacher-topics').then((r) => r.json()),
        fetch('/api/daily-status').then((r) => r.json())
      ];
      const [teachersRes, schedRes, topicsRes, dailyRes] = await Promise.all(requests);

      teachersCatalog = Array.isArray(teachersRes.teachers) ? teachersRes.teachers : [];
      teachersLoaded = true;
      scheduleList = Array.isArray(schedRes.schedule) ? schedRes.schedule : [];
      teacherTopicsMap = topicsRes && topicsRes.teachers ? topicsRes.teachers : {};
      dailyStatusDates = dailyRes && dailyRes.dates ? dailyRes.dates : {};

      populateTeacherDatalist();
      renderScheduleTodaySummary();
      renderCalendar();
      renderAgendaForSelectedDate();

      if (!selectedTeacher) {
        const todayClasses = getClassesForDate(todayDateObj);
        let initialTeacher = null;
        if (todayClasses.length > 0) {
          initialTeacher = matchTeacherByName(todayClasses[0].teacher);
          selectedScheduleClass = todayClasses[0];
          renderAgendaForSelectedDate();
        }
        if (!initialTeacher && teachersCatalog.length > 0) {
          initialTeacher = teachersCatalog[0];
        }
        if (initialTeacher) {
          const recForInitial = getTeacherTopicRecord(initialTeacher);
          if (thumbTopicInput && !thumbTopicInput.value.trim() && recForInitial && recForInitial.lastTopic) {
            thumbTopicInput.value = recForInitial.lastTopic;
          }
          await selectTeacher(initialTeacher);
        }
      } else {
        updateLastTopicBanner();
      }
    } catch (err) {
      console.error('Failed to load thumbnail studio data:', err);
    }
  }

  async function loadTeachersList() {
    await loadThumbnailToolData();
  }

  function loadTeacherImage(teacher) {
    if (teacherImageCache.has(teacher.imageUrl)) {
      return Promise.resolve(teacherImageCache.get(teacher.imageUrl));
    }
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.crossOrigin = 'anonymous';
      img.onload = () => {
        teacherImageCache.set(teacher.imageUrl, img);
        resolve(img);
      };
      img.onerror = (e) => reject(e);
      img.src = teacher.imageUrl;
    });
  }

  function updateActiveTemplateCard() {
    if (thumbActiveMiniImg) {
      if (selectedTeacher && selectedTeacher.imageUrl) {
        thumbActiveMiniImg.src = selectedTeacher.imageUrl;
        thumbActiveMiniImg.alt = selectedTeacher.name;
        thumbActiveMiniImg.style.display = 'block';
      } else {
        thumbActiveMiniImg.style.display = 'none';
      }
    }
    if (thumbActiveCardName) {
      thumbActiveCardName.textContent = selectedTeacher ? selectedTeacher.name : "Select from Day's Teachers";
    }
    if (thumbActiveClassMeta) {
      if (selectedScheduleClass) {
        const batchesText = (selectedScheduleClass.batches || []).join(', ');
        thumbActiveClassMeta.textContent = `${selectedScheduleClass.display_time || selectedScheduleClass.start_time} · ${selectedScheduleClass.subject} · ${batchesText}`;
      } else {
        thumbActiveClassMeta.textContent = 'Ready for topic entry';
      }
    }
  }

  async function selectTeacher(teacher) {
    selectedTeacher = teacher;
    if (thumbSelectedTeacherLabel) {
      thumbSelectedTeacherLabel.textContent = teacher.name;
    }
    updateActiveTemplateCard();
    updateLastTopicBanner();
    await renderThumbnailPreview();
  }

  async function renderThumbnailPreview() {
    if (!selectedTeacher || !thumbnailPreviewCanvas || !window.ThumbnailLayout) return;

    try {
      const img = await loadTeacherImage(selectedTeacher);
      if (thumbCanvasPlaceholder) thumbCanvasPlaceholder.style.display = 'none';

      const topic = thumbTopicInput ? thumbTopicInput.value : '';
      const cachedRect = teacherRectCache.get(selectedTeacher.imageUrl) || null;
      const showSafeBox = chkThumbShowBox ? chkThumbShowBox.checked : false;

      const result = window.ThumbnailLayout.renderThumbnail(thumbnailPreviewCanvas, img, topic, {
        align: thumbAlign,
        cachedRect,
        showSafeBox
      });

      if (!cachedRect && result.rect) {
        teacherRectCache.set(selectedTeacher.imageUrl, result.rect);
      }

      if (thumbDimsPill) {
        thumbDimsPill.textContent = `${result.width} × ${result.height} · JPG`;
      }
      if (metricFreeArea) {
        metricFreeArea.textContent = `${result.rect.width}×${result.rect.height}px @ (${result.rect.x},${result.rect.y})`;
      }
      if (metricFontSize) {
        const lineCount = result.layout.lines.length;
        metricFontSize.textContent = lineCount > 0
          ? `${result.layout.fontSize}px · ${lineCount} line${lineCount === 1 ? '' : 's'}`
          : 'Enter topic';
      }
      const hasTopic = topic.trim().length > 0;
      const exportName = window.ThumbnailLayout.buildDownloadFilename(topic || selectedTeacher.name);
      if (metricFilename) {
        metricFilename.textContent = exportName;
        metricFilename.title = exportName;
      }
      if (btnDownloadThumbnail) {
        btnDownloadThumbnail.disabled = !selectedTeacher || !hasTopic;
      }
      if (btnClearTopicInput) {
        btnClearTopicInput.style.display = hasTopic ? 'inline-block' : 'none';
      }
    } catch (err) {
      console.error('Failed to render thumbnail:', err);
    }
  }

  if (btnClearTopicInput) {
    btnClearTopicInput.addEventListener('click', () => {
      if (thumbTopicInput) {
        thumbTopicInput.value = '';
        thumbTopicInput.focus();
      }
      renderThumbnailPreview();
    });
  }

  if (rightFilterPills) {
    rightFilterPills.addEventListener('click', (e) => {
      const pill = e.target.closest('.filter-pill');
      if (!pill) return;
      rightFilterPills.querySelectorAll('.filter-pill').forEach((p) => p.classList.remove('active'));
      pill.classList.add('active');
      rightListFilter = pill.getAttribute('data-filter') || 'all';
      renderAgendaForSelectedDate();
    });
  }

  if (thumbTopicInput) {
    thumbTopicInput.addEventListener('input', () => {
      renderThumbnailPreview();
    });
  }

  if (thumbSampleChips) {
    thumbSampleChips.addEventListener('click', (e) => {
      const chip = e.target.closest('.sample-chip');
      if (!chip || !thumbTopicInput) return;
      thumbTopicInput.value = chip.getAttribute('data-topic') || '';
      renderThumbnailPreview();
    });
  }

  if (thumbAlignPills) {
    thumbAlignPills.addEventListener('click', (e) => {
      const pill = e.target.closest('.align-pill');
      if (!pill) return;
      thumbAlignPills.querySelectorAll('.align-pill').forEach((p) => p.classList.remove('active'));
      pill.classList.add('active');
      thumbAlign = pill.getAttribute('data-align') === 'center' ? 'center' : 'left';
      renderThumbnailPreview();
    });
  }

  if (chkThumbShowBox) {
    chkThumbShowBox.addEventListener('change', () => {
      renderThumbnailPreview();
    });
  }

  if (btnDownloadThumbnail) {
    btnDownloadThumbnail.addEventListener('click', async () => {
      if (!selectedTeacher || !window.ThumbnailLayout) return;
      const topic = (thumbTopicInput ? thumbTopicInput.value : '').trim();
      if (!topic) return;

      const img = await loadTeacherImage(selectedTeacher);
      const exportCanvas = document.createElement('canvas');
      const cachedRect = teacherRectCache.get(selectedTeacher.imageUrl) || null;
      window.ThumbnailLayout.renderThumbnail(exportCanvas, img, topic, {
        align: thumbAlign,
        cachedRect,
        showSafeBox: false
      });

      const now = new Date();
      const filename = window.ThumbnailLayout.buildDownloadFilename(topic, now);
      exportCanvas.toBlob((blob) => {
        if (!blob) return;
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = filename;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      }, 'image/jpeg', 0.95);

      // Persist last generated topic per teacher in JSON via backend API
      try {
        const resp = await fetch('/api/teacher-topics', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            teacherId: selectedTeacher.id,
            teacherName: selectedTeacher.name,
            topic,
            classId: selectedScheduleClass ? selectedScheduleClass.id : null,
            subject: selectedScheduleClass ? selectedScheduleClass.subject : null,
            date: toLocalDateIso(now)
          })
        });
        const data = await resp.json();
        if (resp.ok && data && data.teachers) {
          teacherTopicsMap = data.teachers;
          updateLastTopicBanner();
          renderAgendaForSelectedDate();
        }

        // Automatically mark the active scheduled class (or matching day's class) as created
        const dayClasses = getClassesForDate(selectedCalDate);
        let targetCls = null;
        if (selectedScheduleClass) {
          const matchedClsTeacher = matchTeacherByName(selectedScheduleClass.teacher);
          if (matchedClsTeacher && matchedClsTeacher.id === selectedTeacher.id) {
            targetCls = selectedScheduleClass;
          }
        }
        if (!targetCls) {
          targetCls = dayClasses.find((c) => {
            const mt = matchTeacherByName(c.teacher);
            return mt && mt.id === selectedTeacher.id && !isClassCreatedOnDate(c.id, selectedCalDate);
          }) || dayClasses.find((c) => {
            const mt = matchTeacherByName(c.teacher);
            return mt && mt.id === selectedTeacher.id;
          });
        }
        if (targetCls) {
          await toggleClassCreatedStatus(targetCls.id, selectedCalDate, true);
        }
      } catch (err) {
        console.error('Failed to record last teacher topic:', err);
      }
    });
  }

  // Calendar, Agenda & Schedule Modal Event Listeners
  if (btnReuseLastTopic) {
    btnReuseLastTopic.addEventListener('click', () => {
      const rec = getTeacherTopicRecord(selectedTeacher);
      if (rec && rec.lastTopic && thumbTopicInput) {
        thumbTopicInput.value = rec.lastTopic;
        renderThumbnailPreview();
        thumbTopicInput.focus();
      }
    });
  }

  if (btnCalPrevMonth) {
    btnCalPrevMonth.addEventListener('click', () => {
      calViewMonth -= 1;
      if (calViewMonth < 0) {
        calViewMonth = 11;
        calViewYear -= 1;
      }
      renderCalendar();
    });
  }

  if (btnCalNextMonth) {
    btnCalNextMonth.addEventListener('click', () => {
      calViewMonth += 1;
      if (calViewMonth > 11) {
        calViewMonth = 0;
        calViewYear += 1;
      }
      renderCalendar();
    });
  }

  if (btnScheduleJumpToday) {
    btnScheduleJumpToday.addEventListener('click', () => {
      selectedCalDate = new Date(todayDateObj.getFullYear(), todayDateObj.getMonth(), todayDateObj.getDate());
      calViewYear = selectedCalDate.getFullYear();
      calViewMonth = selectedCalDate.getMonth();
      renderCalendar();
      renderAgendaForSelectedDate();
    });
  }

  if (btnToggleScheduleHub && scheduleHubBody) {
    btnToggleScheduleHub.addEventListener('click', () => {
      const isHidden = scheduleHubBody.style.display === 'none';
      scheduleHubBody.style.display = isHidden ? 'block' : 'none';
      btnToggleScheduleHub.textContent = isHidden ? '✕ Calendar' : '🗓️ Calendar';
    });
  }

  if (btnOpenScheduleModal) {
    btnOpenScheduleModal.addEventListener('click', () => openScheduleModal(null));
  }
  if (btnCloseScheduleModal) {
    btnCloseScheduleModal.addEventListener('click', closeScheduleModal);
  }
  if (btnCancelScheduleModal) {
    btnCancelScheduleModal.addEventListener('click', closeScheduleModal);
  }
  if (scheduleModalBackdrop) {
    scheduleModalBackdrop.addEventListener('click', closeScheduleModal);
  }

  if (scheduleForm) {
    scheduleForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      if (schedFormError) schedFormError.style.display = 'none';

      const editId = schedEditId ? schedEditId.value.trim() : '';
      const teacher = schedTeacherInput ? schedTeacherInput.value.trim() : '';
      const subject = schedSubjectInput ? schedSubjectInput.value.trim() : '';
      const batchesRaw = schedBatchesInput ? schedBatchesInput.value.trim() : '';
      const startTime = schedTimeInput ? schedTimeInput.value.trim() : '';
      const specificDate = schedSpecificDateInput ? schedSpecificDateInput.value.trim() : '';
      const isCombined = schedCombinedCheck ? schedCombinedCheck.checked : false;
      const days = schedDaysGrid
        ? Array.from(schedDaysGrid.querySelectorAll('input[type="checkbox"]:checked')).map((cb) => cb.value)
        : [];

      if (days.length === 0 && !specificDate) {
        if (schedFormError) {
          schedFormError.textContent = 'Please select at least one weekly day or enter a specific date.';
          schedFormError.style.display = 'block';
        }
        return;
      }

      const payload = {
        teacher,
        subject,
        batches: batchesRaw.split(',').map((b) => b.trim()).filter(Boolean),
        is_combined: isCombined,
        days,
        start_time: startTime
      };
      if (specificDate) {
        payload.specific_date = specificDate;
      }

      try {
        const url = editId ? `/api/schedule/${encodeURIComponent(editId)}` : '/api/schedule';
        const method = editId ? 'PUT' : 'POST';
        const resp = await fetch(url, {
          method,
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });
        const data = await resp.json();
        if (!resp.ok) {
          if (schedFormError) {
            schedFormError.textContent = data.error || 'Failed to save schedule.';
            schedFormError.style.display = 'block';
          }
          return;
        }
        if (Array.isArray(data.schedule)) {
          scheduleList = data.schedule;
        }
        if (specificDate) {
          const [sy, sm, sd] = specificDate.split('-').map((n) => parseInt(n, 10));
          selectedCalDate = new Date(sy, sm - 1, sd);
          calViewYear = selectedCalDate.getFullYear();
          calViewMonth = selectedCalDate.getMonth();
        }
        closeScheduleModal();
        renderScheduleTodaySummary();
        renderCalendar();
        renderAgendaForSelectedDate();
      } catch (err) {
        if (schedFormError) {
          schedFormError.textContent = 'Network error saving schedule.';
          schedFormError.style.display = 'block';
        }
      }
    });
  }

  if (document.fonts && document.fonts.ready) {
    document.fonts.ready.then(() => {
      if (selectedTeacher && thumbnailSection && thumbnailSection.style.display !== 'none') {
        renderThumbnailPreview();
      }
    });
  }

  // Open Thumbnail Generator or MCQ Slide Generator directly by URL
  if (window.location.pathname === '/thumbnail-generator' || window.location.hash === '#thumbnail-generator') {
    openThumbnailTool(false);
  } else if (window.location.pathname === '/mcq-slide-generator' || window.location.hash === '#mcq-slide-generator') {
    openMcqTool(false);
  }
});
