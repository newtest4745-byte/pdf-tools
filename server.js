const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const os = require('os');
const cors = require('cors');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  ImageRun,
  WidthType,
  AlignmentType,
  BorderStyle,
  VerticalAlign
} = require('docx');
const { processPdf, searchKeywords, findPatternMatches, PATTERNS } = require('./services/pdfDetector');
const { invertPdf, INVERSION_MODES } = require('./services/pdfInverter');
const { createThumbnailStore } = require('./services/thumbnailStore');
const { createMcqSlideGeneratorRouter } = require('./tools/mcqSlideGenerator');

const thumbnailStore = createThumbnailStore(process.env.DATA_DIR || path.join(__dirname, 'data'));
thumbnailStore.ensureDataFiles();

const app = express();
const PORT = process.env.PORT || 3000;

// Directories: Store screenshots and uploads in OS temp directory so the project folder stays clean
const TEMP_BASE_DIR = path.join(os.tmpdir(), 'pdf-notes-tools');
const UPLOADS_DIR = path.join(TEMP_BASE_DIR, 'uploads');
const SCREENSHOTS_DIR = path.join(TEMP_BASE_DIR, 'screenshots');

// Ensure required directories exist in temp storage
[TEMP_BASE_DIR, UPLOADS_DIR, SCREENSHOTS_DIR].forEach((dir) => {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
});

// Configure Multer storage
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, UPLOADS_DIR),
  filename: (req, file, cb) => {
    const uniqueSuffix = `${Date.now()}-${Math.round(Math.random() * 1e6)}`;
    const safeName = file.originalname.replace(/[^a-zA-Z0-9.-]/g, '_');
    cb(null, `${uniqueSuffix}-${safeName}`);
  }
});

const upload = multer({
  storage,
  limits: { fileSize: 250 * 1024 * 1024 }, // 250MB max
  fileFilter: (req, file, cb) => {
    if (file.mimetype === 'application/pdf' || file.originalname.toLowerCase().endsWith('.pdf')) {
      cb(null, true);
    } else {
      cb(new Error('Only PDF files are supported.'));
    }
  }
});

// Middleware
app.use(cors());
app.use(express.json({ limit: '250mb' }));
app.use(express.urlencoded({ extended: true, limit: '250mb' }));
// Serve dynamic screenshots directly from the OS temporary directory so project directory stays clean
app.use('/screenshots', express.static(SCREENSHOTS_DIR));
app.use(express.static(path.join(__dirname, 'public')));

// Explicit view routes
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.get('/views', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.get('/thumbnail-generator', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.get('/mcq-slide-generator', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// Tool routers
app.use(createMcqSlideGeneratorRouter());

// In-memory document store
const processedDocuments = new Map();

/**
 * Health check endpoint
 */
app.get('/api/health', (req, res) => {
  res.json({
    status: 'ok',
    uptime: Math.round(process.uptime()),
    timestamp: new Date().toISOString()
  });
});

/**
 * List available teacher thumbnail templates from public/teachers
 * Filename (without extension) is used as the teacher's name.
 */
app.get('/api/teachers', (req, res) => {
  try {
    const teachersDir = path.join(__dirname, 'public', 'teachers');
    if (!fs.existsSync(teachersDir)) {
      return res.json({ teachers: [] });
    }

    const allowedExts = new Set(['.png', '.jpg', '.jpeg', '.webp']);
    const files = fs.readdirSync(teachersDir, { withFileTypes: true });
    const teachers = files
      .filter((entry) => entry.isFile() && allowedExts.has(path.extname(entry.name).toLowerCase()))
      .map((entry) => {
        const name = path.parse(entry.name).name;
        const id = name.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
        return {
          id,
          name,
          filename: entry.name,
          imageUrl: `/teachers/${encodeURIComponent(entry.name)}`
        };
      })
      .sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));

    res.json({ teachers });
  } catch (err) {
    console.error('Error listing teacher thumbnails:', err);
    res.status(500).json({ error: 'Failed to load teacher thumbnails.' });
  }
});

/**
 * Class Schedule Endpoints (persisted in data/schedule.json)
 */
app.get('/api/schedule', (req, res) => {
  try {
    res.json(thumbnailStore.getSchedule());
  } catch (err) {
    console.error('Error reading schedule:', err);
    res.status(500).json({ error: 'Failed to load class schedule.' });
  }
});

app.post('/api/schedule', (req, res) => {
  try {
    const item = thumbnailStore.addScheduleItem(req.body || {});
    res.status(201).json({ success: true, item, ...thumbnailStore.getSchedule() });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.put('/api/schedule/:id', (req, res) => {
  try {
    const updated = thumbnailStore.updateScheduleItem(req.params.id, req.body || {});
    if (!updated) {
      return res.status(404).json({ error: 'Schedule item not found.' });
    }
    res.json({ success: true, item: updated, ...thumbnailStore.getSchedule() });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.delete('/api/schedule/:id', (req, res) => {
  try {
    const removed = thumbnailStore.deleteScheduleItem(req.params.id);
    if (!removed) {
      return res.status(404).json({ error: 'Schedule item not found.' });
    }
    res.json({ success: true, ...thumbnailStore.getSchedule() });
  } catch (err) {
    res.status(500).json({ error: 'Failed to delete schedule item.' });
  }
});

/**
 * Per-Teacher Last Topic Record Endpoints (persisted in data/teacherTopics.json)
 */
app.get('/api/teacher-topics', (req, res) => {
  try {
    res.json(thumbnailStore.getTeacherTopics());
  } catch (err) {
    console.error('Error reading teacher topics:', err);
    res.status(500).json({ error: 'Failed to load teacher topic records.' });
  }
});

app.post('/api/teacher-topics', (req, res) => {
  try {
    const record = thumbnailStore.recordTeacherTopic(req.body || {});
    res.json({ success: true, record, ...thumbnailStore.getTeacherTopics() });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

/**
 * Daily Thumbnail Creation Status Endpoints (persisted in data/dailyStatus.json)
 */
app.get('/api/daily-status', (req, res) => {
  try {
    res.json(thumbnailStore.getDailyStatus());
  } catch (err) {
    console.error('Error reading daily status:', err);
    res.status(500).json({ error: 'Failed to load daily thumbnail status.' });
  }
});

app.post('/api/daily-status', (req, res) => {
  try {
    const data = thumbnailStore.setDailyStatus(req.body || {});
    res.json({ success: true, ...data });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

/**
 * Upload and process a PDF
 * Form fields:
 * - pdf: PDF file (multipart/form-data)
 * - search: Comma-separated keywords or string
 * - regex: Custom regex expression (optional)
 * - scale: Screenshot scale/DPI (default: 1.5)
 * - desiredWidth: Optional target width in pixels
 * - pages: 'all' or comma-separated list of page numbers (e.g. '1,2')
 */
app.post('/api/process', upload.single('pdf'), async (req, res) => {
  const startTime = Date.now();
  let filePath = null;

  try {
    if (!req.file) {
      return res.status(400).json({ error: 'Please upload a PDF file using field "pdf".' });
    }

    filePath = req.file.path;
    const originalName = req.file.originalname;
    const docId = `doc_${Date.now()}_${Math.random().toString(36).substring(2, 8)}`;
    const docScreenshotsDir = path.join(SCREENSHOTS_DIR, docId);
    fs.mkdirSync(docScreenshotsDir, { recursive: true });

    // Parse options
    const rawSearch = req.body.search || req.query.search || '';
    const keywords = rawSearch
      ? rawSearch.split(',').map((s) => s.trim()).filter(Boolean)
      : [];

    const customRegex = req.body.regex || req.query.regex || null;
    const scale = parseFloat(req.body.scale || req.query.scale || 1.5);
    const desiredWidth = req.body.desiredWidth || req.query.desiredWidth || null;
    const targetPages = req.body.pages || req.query.pages || 'all';
    const margin = req.body.margin !== undefined ? req.body.margin : (req.query.margin !== undefined ? req.query.margin : 3);
    const cropToContent = req.body.cropToContent !== 'false' && req.query.cropToContent !== 'false';
    const smartCrop = req.body.smartCrop !== 'false' && req.query.smartCrop !== 'false';
    const invertColors = req.body.invertColors === 'true' || req.body.invertColors === true || req.query.invertColors === 'true' || req.query.invertColors === true;
    const invertMode = req.body.invertMode || req.query.invertMode || 'print-saver';
    const avoidText = req.body.avoidText || req.query.avoidText || '';
    const avoidRegex = req.body.avoidRegex || req.query.avoidRegex || null;
    const autoAvoidHeadings = req.body.autoAvoidHeadings !== 'false' && req.query.autoAvoidHeadings !== 'false';

    // Read PDF file buffer
    const pdfBuffer = fs.readFileSync(filePath);

    // Run content detection and screenshot generation
    const result = await processPdf(pdfBuffer, {
      keywords,
      customRegex,
      takeScreenshots: true,
      outputDir: docScreenshotsDir,
      urlPrefix: `/screenshots/${docId}`,
      scale,
      desiredWidth,
      targetPages,
      margin,
      cropToContent,
      smartCrop,
      invertColors,
      invertMode,
      avoidText,
      avoidRegex,
      autoAvoidHeadings
    });

    const docRecord = {
      id: docId,
      filename: originalName,
      fileSize: req.file.size,
      processedAt: new Date().toISOString(),
      processingTimeMs: Date.now() - startTime,
      filePath,
      ...result
    };

    processedDocuments.set(docId, docRecord);

    res.json({
      success: true,
      documentId: docId,
      filename: originalName,
      fileSize: req.file.size,
      processingTimeMs: docRecord.processingTimeMs,
      totalPages: result.totalPages,
      metadata: result.metadata,
      detected: result.detected,
      pages: result.pages,
      screenshots: result.screenshots
    });
  } catch (err) {
    console.error('Processing error:', err);
    res.status(500).json({
      success: false,
      error: err.message || 'An error occurred while processing the PDF.'
    });
  }
});

/**
 * Process the built-in sample PDF for instant testing
 */
app.post('/api/process-sample', async (req, res) => {
  const samplePath = path.join(__dirname, 'sample-multipage.pdf');
  if (!fs.existsSync(samplePath)) {
    return res.status(404).json({ error: 'Sample PDF not found.' });
  }

  const startTime = Date.now();
  const docId = `sample_${Date.now()}`;
  const docScreenshotsDir = path.join(SCREENSHOTS_DIR, docId);
  fs.mkdirSync(docScreenshotsDir, { recursive: true });

  const rawSearch = req.body.search || req.query.search || 'revenue, budget, compliance';
  const keywords = rawSearch
    ? rawSearch.split(',').map((s) => s.trim()).filter(Boolean)
    : [];
  const margin = req.body.margin !== undefined ? req.body.margin : (req.query.margin !== undefined ? req.query.margin : 3);
  const cropToContent = req.body.cropToContent !== 'false' && req.query.cropToContent !== 'false';
  const smartCrop = req.body.smartCrop !== 'false' && req.query.smartCrop !== 'false';
  const invertColors = req.body.invertColors === 'true' || req.body.invertColors === true || req.query.invertColors === 'true' || req.query.invertColors === true;
  const invertMode = req.body.invertMode || req.query.invertMode || 'print-saver';
  const avoidText = req.body.avoidText || req.query.avoidText || '';
  const avoidRegex = req.body.avoidRegex || req.query.avoidRegex || null;
  const autoAvoidHeadings = req.body.autoAvoidHeadings !== 'false' && req.query.autoAvoidHeadings !== 'false';

  try {
    const pdfBuffer = fs.readFileSync(samplePath);
    const result = await processPdf(pdfBuffer, {
      keywords,
      takeScreenshots: true,
      outputDir: docScreenshotsDir,
      urlPrefix: `/screenshots/${docId}`,
      scale: 1.5,
      margin,
      cropToContent,
      smartCrop,
      invertColors,
      invertMode,
      avoidText,
      avoidRegex,
      autoAvoidHeadings
    });

    const docRecord = {
      id: docId,
      filename: 'sample-multipage.pdf',
      fileSize: pdfBuffer.length,
      processedAt: new Date().toISOString(),
      processingTimeMs: Date.now() - startTime,
      filePath: samplePath,
      ...result
    };

    processedDocuments.set(docId, docRecord);

    res.json({
      success: true,
      documentId: docId,
      filename: 'sample-multipage.pdf',
      fileSize: pdfBuffer.length,
      processingTimeMs: docRecord.processingTimeMs,
      totalPages: result.totalPages,
      metadata: result.metadata,
      detected: result.detected,
      pages: result.pages,
      screenshots: result.screenshots
    });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

/**
 * Crop a specific page using custom user-resized crop bounds
 */
app.post('/api/crop-page', async (req, res) => {
  const { documentId, pageNumber, cropBounds } = req.body;
  if (!documentId) {
    return res.status(400).json({ error: 'documentId is required.' });
  }
  if (!cropBounds || typeof cropBounds.x !== 'number') {
    return res.status(400).json({ error: 'Valid cropBounds {x, y, width, height} required.' });
  }

  try {
    const fullImgPath = path.join(SCREENSHOTS_DIR, documentId, `page-${pageNumber}.png`);
    if (!fs.existsSync(fullImgPath)) {
      return res.status(404).json({ error: 'Page screenshot not found.' });
    }

    const { loadImage, createCanvas } = require('@napi-rs/canvas');
    const img = await loadImage(fullImgPath);

    const x = Math.max(0, Math.round(cropBounds.x));
    const y = Math.max(0, Math.round(cropBounds.y));
    const w = Math.min(img.width - x, Math.max(10, Math.round(cropBounds.width)));
    const h = Math.min(img.height - y, Math.max(10, Math.round(cropBounds.height)));

    const croppedCanvas = createCanvas(w, h);
    const ctx = croppedCanvas.getContext('2d');
    ctx.drawImage(img, x, y, w, h, 0, 0, w, h);

    const croppedFilename = `page-${pageNumber}-cropped.png`;
    const croppedPath = path.join(SCREENSHOTS_DIR, documentId, croppedFilename);
    const buf = croppedCanvas.toBuffer('image/png');
    fs.writeFileSync(croppedPath, buf);

    const croppedUrl = `/screenshots/${documentId}/${croppedFilename}?t=${Date.now()}`;

    res.json({
      success: true,
      documentId,
      pageNumber,
      url: croppedUrl,
      width: w,
      height: h
    });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

/**
 * Detect new keywords or regex in an already uploaded document
 */
app.post('/api/detect', (req, res) => {
  const { documentId, search, regex } = req.body;
  if (!documentId || !processedDocuments.has(documentId)) {
    return res.status(404).json({ error: 'Document not found or expired.' });
  }

  const doc = processedDocuments.get(documentId);
  const keywords = search ? search.split(',').map((s) => s.trim()).filter(Boolean) : [];

  const kwMatches = [];
  const customMatches = [];

  doc.pages.forEach((p) => {
    if (keywords.length > 0) {
      kwMatches.push(...searchKeywords(p.text, keywords, p.pageNumber));
    }
    if (regex) {
      try {
        const re = new RegExp(regex, 'gi');
        customMatches.push(...findPatternMatches(p.text, re, p.pageNumber));
      } catch (e) {
        // invalid regex handled below
      }
    }
  });

  res.json({
    success: true,
    documentId,
    keywordsSearched: keywords,
    keywordMatches: kwMatches,
    customRegexMatches: customMatches,
    totalHits: kwMatches.length + customMatches.length
  });
});

/**
 * List all processed documents in session
 */
app.get('/api/documents', (req, res) => {
  const list = Array.from(processedDocuments.values()).map((doc) => ({
    id: doc.id,
    filename: doc.filename,
    fileSize: doc.fileSize,
    totalPages: doc.totalPages,
    processedAt: doc.processedAt,
    screenshotsCount: doc.screenshots ? doc.screenshots.length : 0
  }));
  res.json({ documents: list });
});

/**
 * Get details of a single processed document
 */
app.get('/api/documents/:id', (req, res) => {
  const doc = processedDocuments.get(req.params.id);
  if (!doc) {
    return res.status(404).json({ error: 'Document not found.' });
  }
  res.json(doc);
});

/**
 * Download a screenshot for a specific page directly as PNG
 */
app.get('/api/documents/:id/page/:pageNumber/screenshot', (req, res) => {
  const { id, pageNumber } = req.params;
  const filePath = path.join(SCREENSHOTS_DIR, id, `page-${pageNumber}.png`);

  if (!fs.existsSync(filePath)) {
    return res.status(404).json({ error: 'Screenshot not found for specified page.' });
  }

  if (req.query.download === 'true') {
    res.download(filePath, `${id}-page-${pageNumber}.png`);
  } else {
    res.sendFile(filePath);
  }
});

/**
 * Export cropped screenshots into a compact 2-column MS Word (.docx) document
 * Body: { title: string, items: Array<{ pageNumber: number, dataUrl?: string, imageUrl?: string, width?: number, height?: number }> }
 */
app.post('/api/export-docx', async (req, res) => {
  try {
    const { title = 'Document Notes', items = [] } = req.body;

    if (!Array.isArray(items) || items.length === 0) {
      return res.status(400).json({ error: 'No screenshot items provided for Word export.' });
    }

    // Process each item to obtain image buffer
    const processedItems = [];
    for (const item of items) {
      let buf = null;
      if (item.dataUrl && item.dataUrl.includes('base64,')) {
        const b64 = item.dataUrl.split('base64,')[1];
        buf = Buffer.from(b64, 'base64');
      } else if (item.imageUrl) {
        const relPath = item.imageUrl.replace(/^https?:\/\/[^\/]+/, '').replace(/^\//, '');
        const cleanRel = relPath.replace(/^screenshots[\\\/]/, '');
        const screenP = path.join(SCREENSHOTS_DIR, cleanRel);
        const fullP = path.join(__dirname, 'public', relPath);
        if (fs.existsSync(screenP)) {
          buf = fs.readFileSync(screenP);
        } else if (fs.existsSync(fullP)) {
          buf = fs.readFileSync(fullP);
        }
      }

      if (buf) {
        processedItems.push({
          pageNumber: item.pageNumber || (processedItems.length + 1),
          buffer: buf,
          width: item.width || 800,
          height: item.height || 450
        });
      }
    }

    if (processedItems.length === 0) {
      return res.status(400).json({ error: 'Could not extract valid image data from the provided items.' });
    }

    // Generate Word Document with compact 2-column table
    const cellBorder = {
      style: BorderStyle.SINGLE,
      size: 8, // 1pt solid clearly visible border
      color: '374151' // Crisp dark charcoal border
    };

    const COLUMN_WIDTH_PX = 374; // Fits 50% column on 7.9" printable width at 96 DPI
    const MAX_ROW_HEIGHT_PX = 460;

    const rows = [];
    for (let i = 0; i < processedItems.length; i += 2) {
      const item1 = processedItems[i];
      const item2 = processedItems[i + 1];

      // Calculate natural proportional height for item 1
      let h1 = Math.round(((item1.height || 200) / (item1.width || COLUMN_WIDTH_PX)) * COLUMN_WIDTH_PX);
      let finalW1 = COLUMN_WIDTH_PX;
      let finalH1 = Math.min(MAX_ROW_HEIGHT_PX, Math.max(40, h1));

      let finalW2 = COLUMN_WIDTH_PX;
      let finalH2 = 0;

      if (item2) {
        let h2 = Math.round(((item2.height || 200) / (item2.width || COLUMN_WIDTH_PX)) * COLUMN_WIDTH_PX);
        finalH2 = Math.min(MAX_ROW_HEIGHT_PX, Math.max(40, h2));

        // Adjust images to match row height where possible (within ~40% difference)
        const minH = Math.min(finalH1, finalH2);
        const maxH = Math.max(finalH1, finalH2);
        const diffRatio = (maxH - minH) / Math.max(minH, 1);

        if (diffRatio <= 0.40) {
          // Harmonize row height so both images touch the top and bottom borders cleanly
          const targetH = Math.min(MAX_ROW_HEIGHT_PX, maxH);
          finalH1 = targetH;
          finalH2 = targetH;
        } else {
          // If difference is large, gently pull them closer without over-distorting
          const avgH = Math.round((finalH1 + finalH2) / 2);
          finalH1 = Math.min(MAX_ROW_HEIGHT_PX, Math.round(finalH1 * 0.75 + avgH * 0.25));
          finalH2 = Math.min(MAX_ROW_HEIGHT_PX, Math.round(finalH2 * 0.75 + avgH * 0.25));
        }
      }

      function makeCell(item, imgW, imgH) {
        if (!item) {
          return new TableCell({
            width: { size: 50, type: WidthType.PERCENTAGE },
            margins: { top: 0, bottom: 0, left: 0, right: 0 },
            borders: {
              top: cellBorder,
              bottom: cellBorder,
              left: cellBorder,
              right: cellBorder
            },
            children: [new Paragraph({ spacing: { before: 0, after: 0, line: 240 } })]
          });
        }

        return new TableCell({
          width: { size: 50, type: WidthType.PERCENTAGE },
          verticalAlign: VerticalAlign.CENTER,
          margins: { top: 0, bottom: 0, left: 0, right: 0 }, // Zero padding so image touches borders
          borders: {
            top: cellBorder,
            bottom: cellBorder,
            left: cellBorder,
            right: cellBorder
          },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0, line: 240 },
              children: [
                new ImageRun({
                  data: item.buffer,
                  transformation: { width: imgW, height: imgH }
                })
              ]
            })
          ]
        });
      }

      rows.push(new TableRow({
        cantSplit: true,
        children: [makeCell(item1, finalW1, finalH1), makeCell(item2, finalW2, finalH2)]
      }));
    }

    const table = new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: {
        top: cellBorder,
        bottom: cellBorder,
        left: cellBorder,
        right: cellBorder,
        insideHorizontal: cellBorder,
        insideVertical: cellBorder
      },
      rows: rows
    });

    const doc = new Document({
      sections: [{
        properties: {
          page: {
            margin: { top: 432, bottom: 432, left: 432, right: 432 } // 0.3 in margins to maximize print area & save paper
          }
        },
        children: [
          table
        ]
      }]
    });

    const docxBuffer = await Packer.toBuffer(doc);
    const safeFilename = (title || 'document').replace(/[^a-zA-Z0-9_-]/g, '_').replace(/_+/g, '_');

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${safeFilename}-notes.docx"`);
    res.send(docxBuffer);
  } catch (err) {
    console.error('Error exporting DOCX:', err);
    res.status(500).json({ error: 'Failed to generate Word document: ' + err.message });
  }
});

/**
 * PDF Color Inverter: Available preset modes
 */
app.get('/api/inverter-modes', (req, res) => {
  res.json({ modes: INVERSION_MODES });
});

/**
 * PDF Color Inverter: Invert PDF buffer(s) into chosen mode & return converted PDF + page previews
 * Supports single file, multiple files, or cached files
 */
app.post('/api/invert-pdf', upload.array('pdf', 30), async (req, res) => {
  try {
    let pdfInput;
    let originalName = 'document';
    let cachedFilePaths = [];

    if (req.files && req.files.length > 0) {
      pdfInput = req.files.map((f) => ({
        buffer: fs.readFileSync(f.path),
        name: f.originalname
      }));
      cachedFilePaths = req.files.map((f) => f.path);
      originalName = req.files.length === 1
        ? req.files[0].originalname.replace(/\.pdf$/i, '')
        : `combined_${req.files.length}_pdfs`;
    } else if (req.file) {
      pdfInput = [{ buffer: fs.readFileSync(req.file.path), name: req.file.originalname }];
      cachedFilePaths = [req.file.path];
      originalName = req.file.originalname.replace(/\.pdf$/i, '');
    } else if (req.body.cachedFilePaths) {
      let paths = [];
      try {
        paths = Array.isArray(req.body.cachedFilePaths)
          ? req.body.cachedFilePaths
          : JSON.parse(req.body.cachedFilePaths || '[]');
      } catch (e) {
        paths = [req.body.cachedFilePaths];
      }
      const valid = paths.filter((p) => p && fs.existsSync(p));
      if (valid.length > 0) {
        pdfInput = valid.map((p) => ({
          buffer: fs.readFileSync(p),
          name: path.basename(p)
        }));
        cachedFilePaths = valid;
        originalName = req.body.originalName || `combined_${valid.length}_pdfs`;
      }
    } else if (req.body.cachedFilePath && fs.existsSync(req.body.cachedFilePath)) {
      pdfInput = [{ buffer: fs.readFileSync(req.body.cachedFilePath), name: req.body.originalName || 'document.pdf' }];
      cachedFilePaths = [req.body.cachedFilePath];
      originalName = req.body.originalName || 'document';
    } else if (req.body.useSample === 'true' || req.body.useSample === true) {
      const samplePath = path.join(__dirname, 'sample-multipage.pdf');
      pdfInput = [{ buffer: fs.readFileSync(samplePath), name: 'sample-multipage.pdf' }];
      originalName = 'sample-document';
    } else {
      return res.status(400).json({ error: 'No PDF files provided. Please select or upload PDF files.' });
    }

    const mode = req.body.mode || 'smart-dark';
    const scale = parseFloat(req.body.scale) || 1.5;
    const pages = req.body.pages || 'all';

    const safeBaseName = originalName.replace(/[^a-zA-Z0-9_-]/g, '_').replace(/_+/g, '_');
    const outputPdfFilename = `inverted_${safeBaseName}_${mode}_${Date.now()}.pdf`;

    const result = await invertPdf(pdfInput, {
      mode,
      scale,
      targetPages: pages,
      outputDir: SCREENSHOTS_DIR,
      urlPrefix: '/screenshots',
      generatePdf: true,
      outputPdfFilename,
      originalName
    });

    res.json({
      success: true,
      originalName,
      cachedFilePaths,
      cachedFilePath: cachedFilePaths.length === 1 ? cachedFilePaths[0] : null,
      ...result
    });
  } catch (err) {
    console.error('Error in /api/invert-pdf:', err);
    res.status(500).json({ error: 'Failed to invert PDF: ' + err.message });
  }
});

/**
 * PDF Color Inverter: Quick test with sample PDF
 */
app.post('/api/invert-sample', async (req, res) => {
  try {
    const samplePath = path.join(__dirname, 'sample-multipage.pdf');
    if (!fs.existsSync(samplePath)) {
      return res.status(404).json({ error: 'Sample PDF not found.' });
    }

    const pdfBuffer = fs.readFileSync(samplePath);
    const mode = req.body.mode || 'smart-dark';
    const outputPdfFilename = `inverted_sample_${mode}_${Date.now()}.pdf`;

    const result = await invertPdf(pdfBuffer, {
      mode,
      scale: 1.5,
      targetPages: 'all',
      outputDir: SCREENSHOTS_DIR,
      urlPrefix: '/screenshots',
      generatePdf: true,
      outputPdfFilename
    });

    res.json({
      success: true,
      originalName: 'sample-multipage',
      ...result
    });
  } catch (err) {
    console.error('Error in /api/invert-sample:', err);
    res.status(500).json({ error: 'Failed to invert sample PDF: ' + err.message });
  }
});

// Start Server
app.listen(PORT, () => {
  console.log(`====================================================`);
  console.log(` PDF Content Detection & Screenshot Server Running!`);
  console.log(` Access Web Dashboard: http://localhost:${PORT}`);
  console.log(` API Endpoint:        POST http://localhost:${PORT}/api/process`);
  console.log(` Sample Test:         POST http://localhost:${PORT}/api/process-sample`);
  console.log(`====================================================`);
});
