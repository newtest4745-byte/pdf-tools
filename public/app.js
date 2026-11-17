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

  // ── Home <-> Feature Tools Navigation ──────────────────────
  function openNotesTool() {
    if (homeSection) homeSection.style.display = 'none';
    if (studioSection) studioSection.style.display = 'none';
    if (inverterUploadSection) inverterUploadSection.style.display = 'none';
    if (inverterStudioSection) inverterStudioSection.style.display = 'none';
    if (loadingSection) loadingSection.style.display = 'none';
    if (uploadSection) uploadSection.style.display = 'block';
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function openInverterTool() {
    if (homeSection) homeSection.style.display = 'none';
    if (studioSection) studioSection.style.display = 'none';
    if (uploadSection) uploadSection.style.display = 'none';
    if (inverterStudioSection) inverterStudioSection.style.display = 'none';
    if (loadingSection) loadingSection.style.display = 'none';
    if (inverterUploadSection) inverterUploadSection.style.display = 'block';
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function goToHome() {
    if (uploadSection) uploadSection.style.display = 'none';
    if (studioSection) studioSection.style.display = 'none';
    if (inverterUploadSection) inverterUploadSection.style.display = 'none';
    if (inverterStudioSection) inverterStudioSection.style.display = 'none';
    if (loadingSection) loadingSection.style.display = 'none';
    if (homeSection) homeSection.style.display = 'block';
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

  if (btnBackToHome) {
    btnBackToHome.addEventListener('click', () => {
      goToHome();
    });
  }

  if (btnInverterBackToHome) {
    btnInverterBackToHome.addEventListener('click', () => {
      goToHome();
    });
  }

  if (navbarBrand) {
    navbarBrand.style.cursor = 'pointer';
    navbarBrand.title = 'Back to Home';
    navbarBrand.addEventListener('click', () => {
      goToHome();
    });
  }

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
});
