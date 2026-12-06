const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const os = require('os');
const { parseDocxQuestionBank, getImageDimensions, MIME_BY_EXT } = require('./docxParser');
const { parseCsvQuestionBank } = require('./csvParser');
const { buildMcqPresentation, inspectPptxTemplate, addMcqShapesToTemplate } = require('./pptxBuilder');
const { inspectEditableTemplate, applyTemplateEdits } = require('./templateEditor');
const { createMcqLibraryStore } = require('./libraryStore');

const MCQ_UPLOADS_DIR = path.join(os.tmpdir(), 'pdf-notes-tools', 'mcq-uploads');
const MCQ_LIBRARY_DIR =
  process.env.MCQ_LIBRARY_DIR ||
  path.join(process.env.DATA_DIR || path.join(__dirname, '..', '..', 'data'), 'mcq-library');

const ALLOWED_IMAGE_EXTS = new Set(['.png', '.jpg', '.jpeg', '.webp', '.gif']);
const ALLOWED_IMAGE_MIMES = new Set([
  'image/png',
  'image/jpeg',
  'image/jpg',
  'image/webp',
  'image/gif'
]);

function ensureUploadsDir() {
  if (!fs.existsSync(MCQ_UPLOADS_DIR)) {
    fs.mkdirSync(MCQ_UPLOADS_DIR, { recursive: true });
  }
}

const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    ensureUploadsDir();
    cb(null, MCQ_UPLOADS_DIR);
  },
  filename: (req, file, cb) => {
    const uniqueSuffix = `${Date.now()}-${Math.round(Math.random() * 1e6)}`;
    const safeName = (file.originalname || 'file').replace(/[^a-zA-Z0-9.-]/g, '_');
    cb(null, `${uniqueSuffix}-${safeName}`);
  }
});

const MAX_UPLOAD_BYTES = 250 * 1024 * 1024; // 250 MB per uploaded file

const upload = multer({
  storage,
  limits: { fileSize: MAX_UPLOAD_BYTES, fieldSize: 50 * 1024 * 1024, files: 50 },
  fileFilter: (req, file, cb) => {
    const ext = path.extname(file.originalname || '').toLowerCase();
    const allowedMimes = new Set([
      'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'text/csv',
      'application/csv',
      'application/x-csv',
      'text/x-csv',
      'application/vnd.ms-excel',
      'text/plain',
      'application/octet-stream'
    ]);
    if (
      ext === '.pptx' ||
      ext === '.docx' ||
      ext === '.csv' ||
      ALLOWED_IMAGE_EXTS.has(ext) ||
      ALLOWED_IMAGE_MIMES.has(file.mimetype) ||
      allowedMimes.has(file.mimetype)
    ) {
      cb(null, true);
    } else {
      cb(
        new Error(
          'Only .pptx templates, .docx / .csv question banks, and image thumbnails (.png, .jpg, .webp, .gif) are supported.'
        )
      );
    }
  }
});

function cleanupFiles(files) {
  if (!Array.isArray(files)) return;
  for (const file of files) {
    if (file && file.path) {
      try {
        if (fs.existsSync(file.path)) fs.unlinkSync(file.path);
      } catch (err) {
        console.warn('Failed to clean up temp file:', file.path, err.message);
      }
    }
  }
}

function resolveUploadedFiles(files) {
  if (!Array.isArray(files) || files.length === 0) {
    return { pptxFile: null, docxFile: null, docxFiles: [], thumbnailFiles: [] };
  }

  let pptxFile = files.find((f) => {
    const ext = path.extname(f.originalname || '').toLowerCase();
    return ['template', 'pptx', 'templateFile', 'templatePptx'].includes(f.fieldname) || ext === '.pptx';
  });
  if (!pptxFile) {
    pptxFile = files.find((f) => path.extname(f.originalname || '').toLowerCase() === '.pptx') || null;
  }

  const docxFiles = files.filter((f) => {
    if (f === pptxFile) return false;
    const ext = path.extname(f.originalname || '').toLowerCase();
    return (
      ['questions', 'docx', 'csv', 'questionBank', 'questionsDocx', 'questionFiles'].includes(f.fieldname) ||
      ext === '.docx' ||
      ext === '.csv'
    );
  });

  const thumbnailFiles = files.filter((f) => {
    if (f === pptxFile || docxFiles.includes(f)) return false;
    const ext = path.extname(f.originalname || '').toLowerCase();
    return (
      ALLOWED_IMAGE_EXTS.has(ext) ||
      ALLOWED_IMAGE_MIMES.has(f.mimetype) ||
      ['thumbnail', 'thumbnails', 'thumbnailFiles'].includes(f.fieldname)
    );
  });

  return {
    pptxFile,
    docxFile: docxFiles[0] || null,
    docxFiles,
    thumbnailFiles
  };
}

function parseJsonField(rawValue, fallback = {}) {
  if (!rawValue) return fallback;
  try {
    const parsed = typeof rawValue === 'string' ? JSON.parse(rawValue) : rawValue;
    return parsed !== null && typeof parsed === 'object' ? parsed : fallback;
  } catch (_) {
    return fallback;
  }
}

function inferImageExtAndMime(file) {
  let ext = path.extname(file.originalname || '').toLowerCase();
  if (!ALLOWED_IMAGE_EXTS.has(ext)) {
    const mime = String(file.mimetype || '').toLowerCase();
    if (mime.includes('jpeg') || mime.includes('jpg')) ext = '.jpg';
    else if (mime.includes('webp')) ext = '.webp';
    else if (mime.includes('gif')) ext = '.gif';
    else ext = '.png';
  }
  const contentType = MIME_BY_EXT[ext] || file.mimetype || 'image/png';
  return { ext, contentType };
}

function createMcqSlideGeneratorRouter() {
  const router = express.Router();
  const libraryStore = createMcqLibraryStore(MCQ_LIBRARY_DIR);
  const previewCache = new Map();
  const PREVIEW_TTL_MS = 30 * 60 * 1000;
  const MAX_PREVIEW_CACHE = 20;

  function prunePreviewCache() {
    const now = Date.now();
    for (const [key, entry] of previewCache.entries()) {
      if (now - entry.createdAt > PREVIEW_TTL_MS) {
        previewCache.delete(key);
      }
    }
    while (previewCache.size > MAX_PREVIEW_CACHE) {
      const oldestKey = previewCache.keys().next().value;
      if (!oldestKey) break;
      previewCache.delete(oldestKey);
    }
  }

  function makeAssetUrlBuilder(cacheId) {
    return (key) =>
      key ? `/api/tools/preview-mcq-asset/${encodeURIComponent(cacheId)}/${encodeURIComponent(key)}` : null;
  }

  function formatDecorUrls(decor, assetUrl) {
    if (!decor) return null;
    return {
      backgroundColor: decor.backgroundColor,
      backgroundImageUrl: assetUrl(decor.backgroundImageKey),
      decorElements: (decor.decorElements || []).map((d) =>
        d.kind === 'decorImage' ? { ...d, assetUrl: assetUrl(d.assetKey) } : d
      )
    };
  }

  async function buildInspectPayload(pptxBuffer) {
    const info = await inspectPptxTemplate(pptxBuffer);
    prunePreviewCache();
    const inspectId = `insp_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
    previewCache.set(inspectId, {
      assets: info.assets,
      createdAt: Date.now()
    });
    const assetUrl = makeAssetUrlBuilder(inspectId);
    const slides = info.slides.map((s) => ({
      ...s,
      decor: formatDecorUrls(s.decor, assetUrl)
    }));
    return {
      success: true,
      inspectId,
      totalSlides: info.totalSlides,
      slideWidthPt: info.slideWidthPt,
      slideHeightPt: info.slideHeightPt,
      recommendedSlideNumber: info.recommendedSlideNumber,
      slides
    };
  }

  async function resolveTemplateInput(pptxFile, savedTemplateId) {
    if (pptxFile) {
      if (path.extname(pptxFile.originalname || '').toLowerCase() !== '.pptx') {
        const err = new Error('Template file must have a .pptx extension.');
        err.statusCode = 400;
        throw err;
      }
      return {
        pptxBuffer: fs.readFileSync(pptxFile.path),
        originalFilename: pptxFile.originalname || 'presentation.pptx',
        fromSavedId: null
      };
    }

    const templateId = String(savedTemplateId || '').trim();
    if (templateId) {
      const saved = await libraryStore.getTemplate(templateId);
      if (!saved) {
        const err = new Error('Selected saved template was not found.');
        err.statusCode = 404;
        throw err;
      }
      return {
        pptxBuffer: saved.buffer,
        originalFilename: saved.originalFilename || `${saved.name}.pptx`,
        fromSavedId: saved.id,
        savedName: saved.name
      };
    }

    const err = new Error('Please upload a PowerPoint template file (.pptx) or select a saved template.');
    err.statusCode = 400;
    throw err;
  }

  async function resolveThumbnailPlacements(rawPlacements, thumbnailFiles) {
    const placementsInput = Array.isArray(rawPlacements) ? rawPlacements : [];
    const resolved = [];

    if (placementsInput.length > 0) {
      for (const item of placementsInput) {
        if (!item || typeof item !== 'object') continue;
        const position = item.position ?? 'end';

        if (item.source === 'saved' && item.thumbnailId) {
          const savedThumb = await libraryStore.getThumbnail(String(item.thumbnailId));
          if (!savedThumb) {
            const err = new Error(`Saved thumbnail "${item.thumbnailId}" was not found.`);
            err.statusCode = 400;
            throw err;
          }
          resolved.push({
            buffer: savedThumb.buffer,
            ext: savedThumb.ext,
            contentType: savedThumb.contentType,
            natWidthPx: savedThumb.widthPx,
            natHeightPx: savedThumb.heightPx,
            name: item.name || savedThumb.name || savedThumb.originalFilename || 'Thumbnail',
            position
          });
        } else if (item.source === 'upload') {
          let file = null;
          if (Number.isInteger(item.fileIndex) && thumbnailFiles[item.fileIndex]) {
            file = thumbnailFiles[item.fileIndex];
          } else if (item.originalName) {
            file = thumbnailFiles.find((f) => f.originalname === item.originalName) || null;
          }
          if (!file) continue;

          const buffer = fs.readFileSync(file.path);
          const { ext, contentType } = inferImageExtAndMime(file);
          const dims = getImageDimensions(buffer);
          if (item.saveToLibrary) {
            await libraryStore.saveThumbnail({
              name: item.name || path.basename(file.originalname || 'Thumbnail', path.extname(file.originalname || '')),
              originalFilename: file.originalname || `thumbnail${ext}`,
              buffer,
              ext,
              contentType,
              widthPx: dims ? dims.width : 0,
              heightPx: dims ? dims.height : 0
            });
          }
          resolved.push({
            buffer,
            ext,
            contentType,
            natWidthPx: dims ? dims.width : 0,
            natHeightPx: dims ? dims.height : 0,
            name: item.name || file.originalname || 'Thumbnail',
            position
          });
        }
      }
    } else if (thumbnailFiles.length > 0) {
      for (const file of thumbnailFiles) {
        const buffer = fs.readFileSync(file.path);
        const { ext, contentType } = inferImageExtAndMime(file);
        const dims = getImageDimensions(buffer);
        resolved.push({
          buffer,
          ext,
          contentType,
          natWidthPx: dims ? dims.width : 0,
          natHeightPx: dims ? dims.height : 0,
          name: file.originalname || 'Thumbnail',
          position: 'end'
        });
      }
    }

    return resolved;
  }

  function handleUploadAndGenerate(req, res, includePreview) {
    upload.any()(req, res, async (uploadErr) => {
      const uploadedFiles = Array.isArray(req.files) ? req.files : [];

      if (uploadErr) {
        cleanupFiles(uploadedFiles);
        return res.status(400).json({ error: uploadErr.message || 'File upload failed.' });
      }

      try {
        const { pptxFile, docxFiles, thumbnailFiles } = resolveUploadedFiles(uploadedFiles);
        const { pptxBuffer, originalFilename, fromSavedId } = await resolveTemplateInput(
          pptxFile,
          req.body.savedTemplateId
        );

        if (!docxFiles || docxFiles.length === 0) {
          return res.status(400).json({
            error: 'Please upload at least one Word (.docx) or CSV (.csv) question bank file.'
          });
        }

        for (const df of docxFiles) {
          const qExt = path.extname(df.originalname || '').toLowerCase();
          if (qExt !== '.docx' && qExt !== '.csv') {
            return res.status(400).json({
              error: `Question bank file "${df.originalname}" must have a .docx or .csv extension.`
            });
          }
        }

        const rawStart = req.body.startSlideNumber ?? req.query.startSlideNumber;
        const startSlideNumber = Number(rawStart);
        if (!rawStart || !Number.isInteger(startSlideNumber) || startSlideNumber < 1) {
          return res.status(400).json({
            error: 'startSlideNumber must be a valid 1-based positive integer.'
          });
        }

        const rawStartQuestion = req.body.startQuestionNumber ?? req.query.startQuestionNumber;
        let startQuestionNumber = 1;
        if (
          rawStartQuestion !== undefined &&
          rawStartQuestion !== null &&
          String(rawStartQuestion).trim() !== ''
        ) {
          startQuestionNumber = Number(rawStartQuestion);
          if (!Number.isInteger(startQuestionNumber) || startQuestionNumber < 1) {
            return res.status(400).json({
              error: 'startQuestionNumber must be a valid 1-based positive integer.'
            });
          }
        }

        const justifyQuestion =
          req.body.justifyQuestion === 'true' || req.body.justifyQuestion === true;
        const rawQuestionAlign = String(
          req.body.questionAlign || req.query.questionAlign || ''
        )
          .trim()
          .toLowerCase();
        const questionAlign = rawQuestionAlign || (justifyQuestion ? 'justify' : '');

        const autoAddShapes = req.body.autoAddShapes === 'true' || req.body.autoAddShapes === true;
        const shapeConfig = parseJsonField(req.body.shapeConfig, {});
        const fontOverride = parseJsonField(req.body.fontOverride, {});
        const rawThumbPlacements = parseJsonField(req.body.thumbnailPlacements, []);

        const allQuestions = [];
        for (const df of docxFiles) {
          const qExt = path.extname(df.originalname || '').toLowerCase();
          const fileBuffer = fs.readFileSync(df.path);
          const parsed =
            qExt === '.csv' ? parseCsvQuestionBank(fileBuffer) : await parseDocxQuestionBank(fileBuffer);
          for (const q of parsed.questions) {
            allQuestions.push(q);
          }
        }

        const resolvedThumbnailPlacements = await resolveThumbnailPlacements(
          rawThumbPlacements,
          thumbnailFiles
        );

        let newlySavedTemplate = null;
        if ((req.body.saveTemplate === 'true' || req.body.saveTemplate === true) && !fromSavedId) {
          const inspected = await inspectPptxTemplate(pptxBuffer);
          newlySavedTemplate = await libraryStore.saveTemplate({
            name:
              (req.body.templateName || '').trim() ||
              path.basename(originalFilename, path.extname(originalFilename)),
            originalFilename,
            buffer: pptxBuffer,
            totalSlides: inspected.totalSlides,
            recommendedSlideNumber: inspected.recommendedSlideNumber
          });
        }

        const built = await buildMcqPresentation(pptxBuffer, allQuestions, startSlideNumber, {
          includePreview,
          autoAddShapes,
          shapeConfig,
          fontOverride,
          thumbnailPlacements: resolvedThumbnailPlacements,
          startQuestionNumber,
          questionAlign
        });

        const baseName =
          path
            .basename(originalFilename || 'presentation', '.pptx')
            .replace(/[^a-zA-Z0-9_-]/g, '_')
            .replace(/_+/g, '_') || 'mcq';
        const outputFilename = `${baseName}-mcq-slides.pptx`;

        if (includePreview) {
          prunePreviewCache();
          const previewId = `mcq_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
          previewCache.set(previewId, {
            buffer: built.buffer,
            assets: built.previewAssets,
            filename: outputFilename,
            slidesGenerated: built.slidesGenerated,
            totalSlides: built.totalSlides,
            createdAt: Date.now()
          });

          const assetUrl = makeAssetUrlBuilder(previewId);
          const templateDecor = formatDecorUrls(built.templateDecor, assetUrl);

          const mapPreviewSlide = (s) => {
            if (s.kind === 'thumbnail') {
              return {
                ...s,
                assetUrl: assetUrl(s.assetKey)
              };
            }
            if (s.kind === 'template') {
              return {
                ...s,
                decor: formatDecorUrls(s.decor, assetUrl)
              };
            }
            return {
              ...s,
              questionImages: (s.questionImages || []).map((img) => ({
                ...img,
                assetUrl: assetUrl(img.assetKey)
              })),
              options: (s.options || []).map((opt) =>
                opt.kind === 'optionCard' && opt.image
                  ? { ...opt, image: { ...opt.image, assetUrl: assetUrl(opt.image.assetKey) } }
                  : opt
              )
            };
          };

          const slides = (built.previewSlides || []).map(mapPreviewSlide);
          const deckSlides = (built.deckSlides || []).map(mapPreviewSlide);

          return res.json({
            success: true,
            previewId,
            filename: outputFilename,
            startSlideNumber,
            startQuestionNumber,
            questionAlign: questionAlign || 'template',
            slidesGenerated: built.slidesGenerated,
            totalSlides: built.totalSlides,
            slideWidthPt: built.slideWidthPt,
            slideHeightPt: built.slideHeightPt,
            sourceDocxCount: docxFiles.length,
            totalQuestionsMerged: allQuestions.length,
            thumbnailSlidesInserted: resolvedThumbnailPlacements.length,
            savedTemplate: newlySavedTemplate,
            templateDecor,
            slides,
            deckSlides
          });
        }

        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.presentationml.presentation'
        );
        res.setHeader('Content-Disposition', `attachment; filename="${outputFilename}"`);
        res.setHeader('X-MCQ-Slides-Generated', String(built.slidesGenerated));
        res.setHeader('X-MCQ-Total-Slides', String(built.totalSlides));
        res.setHeader('X-MCQ-Docx-Count', String(docxFiles.length));
        res.setHeader('X-MCQ-Total-Questions', String(allQuestions.length));
        res.setHeader(
          'Access-Control-Expose-Headers',
          'Content-Disposition, X-MCQ-Slides-Generated, X-MCQ-Total-Slides, X-MCQ-Docx-Count, X-MCQ-Total-Questions'
        );
        return res.send(built.buffer);
      } catch (err) {
        const status =
          err.statusCode ||
          (/missing required named shape|exceeds the total slide count|No 5-column|No valid question|No tables found|Invalid \.(pptx|docx)|Uploaded \.(docx|csv)|CSV must contain|startSlideNumber|startQuestionNumber|not found|Thumbnail/i.test(
            err.message
          )
            ? 400
            : 500);
        console.error(`Error in ${req.path}:`, err);
        return res.status(status).json({ error: err.message || 'Failed to generate MCQ slides.' });
      } finally {
        cleanupFiles(uploadedFiles);
      }
    });
  }

  // --- Saved Templates CRUD ---
  router.get('/api/tools/mcq-templates', async (req, res) => {
    try {
      const templates = await libraryStore.listTemplates();
      return res.json({ success: true, templates });
    } catch (err) {
      return res.status(500).json({ error: err.message || 'Failed to list templates.' });
    }
  });

  router.post('/api/tools/mcq-templates', (req, res) => {
    upload.any()(req, res, async (uploadErr) => {
      const uploadedFiles = Array.isArray(req.files) ? req.files : [];
      if (uploadErr) {
        cleanupFiles(uploadedFiles);
        return res.status(400).json({ error: uploadErr.message || 'Upload failed.' });
      }
      try {
        const { pptxFile } = resolveUploadedFiles(uploadedFiles);
        if (!pptxFile || path.extname(pptxFile.originalname || '').toLowerCase() !== '.pptx') {
          return res.status(400).json({ error: 'Please upload a valid .pptx template file.' });
        }
        const buffer = fs.readFileSync(pptxFile.path);
        const inspected = await inspectPptxTemplate(buffer);
        const template = await libraryStore.saveTemplate({
          name: (req.body.name || '').trim(),
          originalFilename: pptxFile.originalname || 'template.pptx',
          buffer,
          totalSlides: inspected.totalSlides,
          recommendedSlideNumber: inspected.recommendedSlideNumber
        });
        return res.status(201).json({ success: true, template });
      } catch (err) {
        return res.status(400).json({ error: err.message || 'Failed to save template.' });
      } finally {
        cleanupFiles(uploadedFiles);
      }
    });
  });

  router.post('/api/tools/mcq-templates/:id/inspect', async (req, res) => {
    try {
      const tpl = await libraryStore.getTemplate(req.params.id);
      if (!tpl) {
        return res.status(404).json({ error: 'Saved template not found.' });
      }
      const payload = await buildInspectPayload(tpl.buffer);
      return res.json({
        ...payload,
        template: {
          id: tpl.id,
          name: tpl.name,
          originalFilename: tpl.originalFilename
        }
      });
    } catch (err) {
      return res.status(400).json({ error: err.message || 'Failed to inspect saved template.' });
    }
  });

  router.delete('/api/tools/mcq-templates/:id', async (req, res) => {
    try {
      const deleted = await libraryStore.deleteTemplate(req.params.id);
      if (!deleted) {
        return res.status(404).json({ error: 'Saved template not found.' });
      }
      return res.json({ success: true, deleted: true, id: req.params.id });
    } catch (err) {
      return res.status(500).json({ error: err.message || 'Failed to delete template.' });
    }
  });

  // --- Interactive Template Editor (Prepare/Modify Pages & Text Boxes for Reuse) ---
  router.post('/api/tools/template-editor/inspect', (req, res) => {
    upload.any()(req, res, async (uploadErr) => {
      const uploadedFiles = Array.isArray(req.files) ? req.files : [];
      if (uploadErr) {
        cleanupFiles(uploadedFiles);
        return res.status(400).json({ error: uploadErr.message || 'Upload failed.' });
      }
      try {
        const { pptxFile } = resolveUploadedFiles(uploadedFiles);
        const { pptxBuffer, originalFilename, fromSavedId, savedName } = await resolveTemplateInput(
          pptxFile,
          req.body.savedTemplateId
        );
        const info = await inspectEditableTemplate(pptxBuffer);
        prunePreviewCache();
        const cacheId = `tedit_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
        previewCache.set(cacheId, {
          assets: info.assets,
          createdAt: Date.now()
        });
        const assetUrl = makeAssetUrlBuilder(cacheId);
        const slides = info.slides.map((s) => ({
          ...s,
          decor: formatDecorUrls(s.decor, assetUrl)
        }));
        return res.json({
          success: true,
          savedTemplateId: fromSavedId,
          templateName:
            savedName ||
            path.basename(originalFilename || 'Template', path.extname(originalFilename || '')),
          originalFilename,
          totalSlides: info.totalSlides,
          slideWidthPt: info.slideWidthPt,
          slideHeightPt: info.slideHeightPt,
          slides
        });
      } catch (err) {
        return res.status(err.statusCode || 400).json({
          error: err.message || 'Failed to inspect template for editing.'
        });
      } finally {
        cleanupFiles(uploadedFiles);
      }
    });
  });

  router.post('/api/tools/template-editor/save', (req, res) => {
    upload.any()(req, res, async (uploadErr) => {
      const uploadedFiles = Array.isArray(req.files) ? req.files : [];
      if (uploadErr) {
        cleanupFiles(uploadedFiles);
        return res.status(400).json({ error: uploadErr.message || 'Upload failed.' });
      }
      try {
        const { pptxFile, thumbnailFiles } = resolveUploadedFiles(uploadedFiles);
        const { pptxBuffer, originalFilename, fromSavedId, savedName } = await resolveTemplateInput(
          pptxFile,
          req.body.savedTemplateId
        );
        const slideOps = parseJsonField(req.body.slideOps, []);
        if (!Array.isArray(slideOps) || slideOps.length === 0) {
          return res.status(400).json({ error: 'Template must contain at least 1 slide.' });
        }

        // Resolve any page replaced with a saved or uploaded thumbnail
        for (const op of slideOps) {
          if (!op || op.sourceKind !== 'thumbnail') continue;
          if (op.thumbnailId) {
            const savedThumb = await libraryStore.getThumbnail(String(op.thumbnailId));
            if (!savedThumb) {
              return res.status(400).json({ error: `Saved thumbnail "${op.thumbnailId}" was not found.` });
            }
            op.thumbnail = {
              buffer: savedThumb.buffer,
              ext: savedThumb.ext,
              contentType: savedThumb.contentType,
              natWidthPx: savedThumb.widthPx,
              natHeightPx: savedThumb.heightPx,
              name: op.name || savedThumb.name
            };
          } else if (Number.isInteger(op.fileIndex) && thumbnailFiles[op.fileIndex]) {
            const file = thumbnailFiles[op.fileIndex];
            const buffer = fs.readFileSync(file.path);
            const { ext, contentType } = inferImageExtAndMime(file);
            const dims = getImageDimensions(buffer);
            op.thumbnail = {
              buffer,
              ext,
              contentType,
              natWidthPx: dims ? dims.width : 0,
              natHeightPx: dims ? dims.height : 0,
              name: op.name || file.originalname || 'Thumbnail'
            };
          } else {
            return res.status(400).json({ error: 'Replaced thumbnail page is missing a valid thumbnail image.' });
          }
        }

        const outBuffer = await applyTemplateEdits(pptxBuffer, slideOps);
        const inspected = await inspectPptxTemplate(outBuffer);
        const saveMode = String(req.body.saveMode || (fromSavedId ? 'update' : 'save-as-new'));
        const requestedName = (req.body.templateName || '').trim();
        const fallbackName =
          savedName || path.basename(originalFilename || 'Template', path.extname(originalFilename || ''));

        if (saveMode === 'download') {
          const safeBase =
            (requestedName || fallbackName).replace(/[^a-zA-Z0-9_-]/g, '_').replace(/_+/g, '_') || 'template';
          res.setHeader(
            'Content-Type',
            'application/vnd.openxmlformats-officedocument.presentationml.presentation'
          );
          res.setHeader('Content-Disposition', `attachment; filename="${safeBase}-edited.pptx"`);
          res.setHeader('Access-Control-Expose-Headers', 'Content-Disposition');
          return res.send(outBuffer);
        }

        if (saveMode === 'update' && fromSavedId) {
          const updated = await libraryStore.updateTemplate(fromSavedId, {
            name: requestedName || fallbackName,
            originalFilename,
            buffer: outBuffer,
            totalSlides: inspected.totalSlides,
            recommendedSlideNumber: inspected.recommendedSlideNumber
          });
          if (!updated) {
            return res.status(404).json({ error: 'Saved template not found for update.' });
          }
          return res.json({ success: true, mode: 'updated', template: updated });
        }

        const saved = await libraryStore.saveTemplate({
          name: requestedName || `${fallbackName} (Edited)`,
          originalFilename,
          buffer: outBuffer,
          totalSlides: inspected.totalSlides,
          recommendedSlideNumber: inspected.recommendedSlideNumber
        });
        return res.status(201).json({ success: true, mode: 'saved', template: saved });
      } catch (err) {
        return res.status(err.statusCode || 400).json({
          error: err.message || 'Failed to save edited template.'
        });
      } finally {
        cleanupFiles(uploadedFiles);
      }
    });
  });

  // --- Saved Thumbnails CRUD ---
  const formatThumbnailRecord = (t) => ({
    ...t,
    imageUrl: `/api/tools/mcq-thumbnails/${encodeURIComponent(t.id)}/image`
  });

  router.get('/api/tools/mcq-thumbnails', async (req, res) => {
    try {
      const items = await libraryStore.listThumbnails();
      return res.json({
        success: true,
        thumbnails: items.map(formatThumbnailRecord)
      });
    } catch (err) {
      return res.status(500).json({ error: err.message || 'Failed to list thumbnails.' });
    }
  });

  router.post('/api/tools/mcq-thumbnails', (req, res) => {
    upload.any()(req, res, async (uploadErr) => {
      const uploadedFiles = Array.isArray(req.files) ? req.files : [];
      if (uploadErr) {
        cleanupFiles(uploadedFiles);
        return res.status(400).json({ error: uploadErr.message || 'Upload failed.' });
      }
      try {
        const { thumbnailFiles } = resolveUploadedFiles(uploadedFiles);
        if (!thumbnailFiles || thumbnailFiles.length === 0) {
          return res.status(400).json({
            error: 'Please upload at least one thumbnail image (.png, .jpg, .webp, .gif).'
          });
        }
        const saved = [];
        for (const file of thumbnailFiles) {
          const buffer = fs.readFileSync(file.path);
          const { ext, contentType } = inferImageExtAndMime(file);
          const dims = getImageDimensions(buffer);
          const rec = await libraryStore.saveThumbnail({
            name:
              thumbnailFiles.length === 1 && (req.body.name || '').trim()
                ? req.body.name.trim()
                : path.basename(file.originalname || 'Thumbnail', path.extname(file.originalname || '')),
            originalFilename: file.originalname || `thumbnail${ext}`,
            buffer,
            ext,
            contentType,
            widthPx: dims ? dims.width : 0,
            heightPx: dims ? dims.height : 0
          });
          saved.push(formatThumbnailRecord(rec));
        }
        return res.status(201).json({
          success: true,
          thumbnail: saved[0],
          thumbnails: saved
        });
      } catch (err) {
        return res.status(400).json({ error: err.message || 'Failed to save thumbnail.' });
      } finally {
        cleanupFiles(uploadedFiles);
      }
    });
  });

  router.get('/api/tools/mcq-thumbnails/:id/image', async (req, res) => {
    try {
      const thumb = await libraryStore.getThumbnail(req.params.id);
      if (!thumb) {
        return res.status(404).end();
      }
      res.setHeader('Content-Type', thumb.contentType || 'image/png');
      res.setHeader('Cache-Control', 'private, max-age=3600');
      return res.send(thumb.buffer);
    } catch (_) {
      return res.status(500).end();
    }
  });

  router.delete('/api/tools/mcq-thumbnails/:id', async (req, res) => {
    try {
      const deleted = await libraryStore.deleteThumbnail(req.params.id);
      if (!deleted) {
        return res.status(404).json({ error: 'Saved thumbnail not found.' });
      }
      return res.json({ success: true, deleted: true, id: req.params.id });
    } catch (err) {
      return res.status(500).json({ error: err.message || 'Failed to delete thumbnail.' });
    }
  });

  router.post('/api/tools/inspect-pptx', (req, res) => {
    upload.any()(req, res, async (uploadErr) => {
      const uploadedFiles = Array.isArray(req.files) ? req.files : [];
      if (uploadErr) {
        cleanupFiles(uploadedFiles);
        return res.status(400).json({ error: uploadErr.message || 'Upload failed.' });
      }
      try {
        const { pptxFile } = resolveUploadedFiles(uploadedFiles);
        const { pptxBuffer } = await resolveTemplateInput(pptxFile, req.body.savedTemplateId);
        const payload = await buildInspectPayload(pptxBuffer);
        return res.json(payload);
      } catch (err) {
        return res.status(err.statusCode || 400).json({
          error: err.message || 'Failed to inspect .pptx template.'
        });
      } finally {
        cleanupFiles(uploadedFiles);
      }
    });
  });

  router.post('/api/tools/add-mcq-shapes', (req, res) => {
    upload.any()(req, res, async (uploadErr) => {
      const uploadedFiles = Array.isArray(req.files) ? req.files : [];
      if (uploadErr) {
        cleanupFiles(uploadedFiles);
        return res.status(400).json({ error: uploadErr.message || 'Upload failed.' });
      }
      try {
        const { pptxFile } = resolveUploadedFiles(uploadedFiles);
        const { pptxBuffer, originalFilename } = await resolveTemplateInput(
          pptxFile,
          req.body.savedTemplateId
        );
        const rawSlideNum = req.body.slideNumber ?? req.body.startSlideNumber ?? req.query.slideNumber;
        const slideNumber = Number(rawSlideNum);
        if (!rawSlideNum || !Number.isInteger(slideNumber) || slideNumber < 1) {
          return res.status(400).json({ error: 'slideNumber must be a valid 1-based positive integer.' });
        }
        const shapeConfig = parseJsonField(req.body.shapeConfig, {});

        const result = await addMcqShapesToTemplate(pptxBuffer, slideNumber, shapeConfig);
        const baseName =
          path
            .basename(originalFilename || 'template', '.pptx')
            .replace(/[^a-zA-Z0-9_-]/g, '_')
            .replace(/_+/g, '_') || 'template';

        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.presentationml.presentation'
        );
        res.setHeader('Content-Disposition', `attachment; filename="${baseName}-with-mcq-shapes.pptx"`);
        res.setHeader('X-MCQ-Added-Shapes', result.addedShapes.join(','));
        res.setHeader('Access-Control-Expose-Headers', 'Content-Disposition, X-MCQ-Added-Shapes');
        return res.send(result.buffer);
      } catch (err) {
        return res.status(err.statusCode || 400).json({ error: err.message || 'Failed to add MCQ shapes.' });
      } finally {
        cleanupFiles(uploadedFiles);
      }
    });
  });

  router.post('/api/tools/generate-mcq-slides', (req, res) => {
    handleUploadAndGenerate(req, res, false);
  });

  router.post('/api/tools/preview-mcq-slides', (req, res) => {
    handleUploadAndGenerate(req, res, true);
  });

  router.get('/api/tools/preview-mcq-asset/:previewId/:assetKey', (req, res) => {
    const entry = previewCache.get(req.params.previewId);
    const asset = entry && entry.assets ? entry.assets.get(req.params.assetKey) : null;
    if (!asset) {
      return res.status(404).end();
    }
    res.setHeader('Content-Type', asset.contentType || 'image/png');
    res.setHeader('Cache-Control', 'private, max-age=1800');
    return res.send(asset.buffer);
  });

  router.get('/api/tools/download-mcq-slides/:previewId', (req, res) => {
    prunePreviewCache();
    const entry = previewCache.get(req.params.previewId);
    if (!entry) {
      return res.status(404).json({
        error: 'Preview session expired or not found. Please click Preview & Verify again.'
      });
    }

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    );
    res.setHeader('Content-Disposition', `attachment; filename="${entry.filename}"`);
    res.setHeader('X-MCQ-Slides-Generated', String(entry.slidesGenerated));
    res.setHeader('X-MCQ-Total-Slides', String(entry.totalSlides));
    return res.send(entry.buffer);
  });

  return router;
}

module.exports = {
  createMcqSlideGeneratorRouter
};
