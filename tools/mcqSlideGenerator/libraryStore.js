const fs = require('fs');
const path = require('path');

const SAFE_ID_RE = /^[a-zA-Z0-9_-]+$/;

function createMcqLibraryStore(baseDir) {
  const rootDir = path.resolve(baseDir || path.join(process.cwd(), 'data', 'mcq-library'));
  const templatesDir = path.join(rootDir, 'templates');
  const thumbnailsDir = path.join(rootDir, 'thumbnails');
  const templatesIndexPath = path.join(rootDir, 'templates.json');
  const thumbnailsIndexPath = path.join(rootDir, 'thumbnails.json');

  function ensureInitialized() {
    [rootDir, templatesDir, thumbnailsDir].forEach((dir) => {
      if (!fs.existsSync(dir)) {
        fs.mkdirSync(dir, { recursive: true });
      }
    });
    if (!fs.existsSync(templatesIndexPath)) {
      fs.writeFileSync(templatesIndexPath, '[]', 'utf8');
    }
    if (!fs.existsSync(thumbnailsIndexPath)) {
      fs.writeFileSync(thumbnailsIndexPath, '[]', 'utf8');
    }
  }

  function readJsonArray(filePath) {
    ensureInitialized();
    try {
      const parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
      return Array.isArray(parsed) ? parsed : [];
    } catch (_) {
      return [];
    }
  }

  function writeJsonArray(filePath, items) {
    ensureInitialized();
    const tmpPath = `${filePath}.tmp`;
    fs.writeFileSync(tmpPath, JSON.stringify(items, null, 2), 'utf8');
    fs.renameSync(tmpPath, filePath);
  }

  function sanitizeDisplayName(rawName, fallback) {
    const cleaned = String(rawName || '')
      .replace(/\.[^.]+$/, '')
      .replace(/\s+/g, ' ')
      .trim();
    return cleaned || fallback;
  }

  function listTemplates() {
    const items = readJsonArray(templatesIndexPath);
    return items.filter((item) => item && SAFE_ID_RE.test(item.id) && fs.existsSync(path.join(templatesDir, item.storedFilename)));
  }

  function saveTemplate({ name, originalFilename, buffer, totalSlides, recommendedSlideNumber }) {
    if (!Buffer.isBuffer(buffer) || buffer.length === 0) {
      throw new Error('Template buffer is empty.');
    }
    ensureInitialized();
    const id = `tpl_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    const storedFilename = `${id}.pptx`;
    const storedPath = path.join(templatesDir, storedFilename);
    fs.writeFileSync(storedPath, buffer);

    const record = {
      id,
      name: sanitizeDisplayName(name || originalFilename, 'Template'),
      originalFilename: originalFilename || `${id}.pptx`,
      storedFilename,
      totalSlides: Number(totalSlides) || 1,
      recommendedSlideNumber: Number(recommendedSlideNumber) || 1,
      sizeBytes: buffer.length,
      createdAt: new Date().toISOString()
    };

    const list = listTemplates();
    list.unshift(record);
    writeJsonArray(templatesIndexPath, list);
    return record;
  }

  function getTemplate(id) {
    if (!id || !SAFE_ID_RE.test(id)) return null;
    const item = listTemplates().find((t) => t.id === id);
    if (!item) return null;
    const filePath = path.join(templatesDir, item.storedFilename);
    if (!fs.existsSync(filePath)) return null;
    return {
      ...item,
      buffer: fs.readFileSync(filePath)
    };
  }

  function deleteTemplate(id) {
    if (!id || !SAFE_ID_RE.test(id)) return false;
    const list = listTemplates();
    const idx = list.findIndex((t) => t.id === id);
    if (idx === -1) return false;
    const [removed] = list.splice(idx, 1);
    const filePath = path.join(templatesDir, removed.storedFilename);
    if (fs.existsSync(filePath)) {
      fs.unlinkSync(filePath);
    }
    writeJsonArray(templatesIndexPath, list);
    return true;
  }

  function updateTemplate(id, { name, originalFilename, buffer, totalSlides, recommendedSlideNumber }) {
    if (!id || !SAFE_ID_RE.test(id)) return null;
    if (!Buffer.isBuffer(buffer) || buffer.length === 0) {
      throw new Error('Updated template buffer is empty.');
    }
    const list = listTemplates();
    const idx = list.findIndex((t) => t.id === id);
    if (idx === -1) return null;

    const existing = list[idx];
    const storedPath = path.join(templatesDir, existing.storedFilename);
    fs.writeFileSync(storedPath, buffer);

    const updated = {
      ...existing,
      name: name ? sanitizeDisplayName(name, existing.name) : existing.name,
      originalFilename: originalFilename || existing.originalFilename,
      totalSlides: Number(totalSlides) || existing.totalSlides,
      recommendedSlideNumber: Number(recommendedSlideNumber) || existing.recommendedSlideNumber,
      sizeBytes: buffer.length,
      updatedAt: new Date().toISOString()
    };
    list[idx] = updated;
    writeJsonArray(templatesIndexPath, list);
    return updated;
  }

  function listThumbnails() {
    const items = readJsonArray(thumbnailsIndexPath);
    return items.filter((item) => item && SAFE_ID_RE.test(item.id) && fs.existsSync(path.join(thumbnailsDir, item.storedFilename)));
  }

  function saveThumbnail({ name, originalFilename, buffer, ext, contentType, widthPx, heightPx }) {
    if (!Buffer.isBuffer(buffer) || buffer.length === 0) {
      throw new Error('Thumbnail image buffer is empty.');
    }
    ensureInitialized();
    const cleanExt = String(ext || 'png').toLowerCase().replace(/[^a-z0-9]/g, '') || 'png';
    const id = `thm_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    const storedFilename = `${id}.${cleanExt}`;
    const storedPath = path.join(thumbnailsDir, storedFilename);
    fs.writeFileSync(storedPath, buffer);

    const record = {
      id,
      name: sanitizeDisplayName(name || originalFilename, 'Thumbnail'),
      originalFilename: originalFilename || `${id}.${cleanExt}`,
      storedFilename,
      ext: cleanExt,
      contentType: contentType || 'image/png',
      widthPx: Number(widthPx) || 1280,
      heightPx: Number(heightPx) || 720,
      sizeBytes: buffer.length,
      createdAt: new Date().toISOString()
    };

    const list = listThumbnails();
    list.unshift(record);
    writeJsonArray(thumbnailsIndexPath, list);
    return record;
  }

  function getThumbnail(id) {
    if (!id || !SAFE_ID_RE.test(id)) return null;
    const item = listThumbnails().find((t) => t.id === id);
    if (!item) return null;
    const filePath = path.join(thumbnailsDir, item.storedFilename);
    if (!fs.existsSync(filePath)) return null;
    return {
      ...item,
      buffer: fs.readFileSync(filePath)
    };
  }

  function deleteThumbnail(id) {
    if (!id || !SAFE_ID_RE.test(id)) return false;
    const list = listThumbnails();
    const idx = list.findIndex((t) => t.id === id);
    if (idx === -1) return false;
    const [removed] = list.splice(idx, 1);
    const filePath = path.join(thumbnailsDir, removed.storedFilename);
    if (fs.existsSync(filePath)) {
      fs.unlinkSync(filePath);
    }
    writeJsonArray(thumbnailsIndexPath, list);
    return true;
  }

  return {
    ensureInitialized,
    listTemplates,
    saveTemplate,
    updateTemplate,
    getTemplate,
    deleteTemplate,
    listThumbnails,
    saveThumbnail,
    getThumbnail,
    deleteThumbnail
  };
}

module.exports = {
  createMcqLibraryStore
};
