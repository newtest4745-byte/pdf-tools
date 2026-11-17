const fs = require('fs');
const path = require('path');
const { PDFParse } = require('pdf-parse');
const { createCanvas, loadImage } = require('@napi-rs/canvas');
const { applyColorInversion } = require('./pdfInverter');


/**
 * Built-in Regex patterns for entity detection
 */
const PATTERNS = {
  emails: /\b[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}\b/g,
  urls: /https?:\/\/(?:www\.)?[-a-zA-Z0-9@:%._\+~#=]{1,256}\.[a-zA-Z0-9()]{1,6}\b(?:[-a-zA-Z0-9()@:%_\+.~#?&//=]*)/g,
  phones: /(?:\+?\d{1,3}[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}\b/g,
  currencies: /(?:[\$\€\£\¥\₹]\s?[0-9]+(?:,[0-9]{3})*(?:\.[0-9]{2})?|\b[0-9]+(?:,[0-9]{3})*(?:\.[0-9]{2})?\s?(?:USD|EUR|GBP|INR|CAD|AUD)\b)/g,
  dates: /\b(?:\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{4})\b/gi
};

/**
 * Helper to extract unique matches from text with line context
 */
function findPatternMatches(text, regex, pageNumber) {
  const matches = [];
  const lines = text.split(/\r?\n/);

  lines.forEach((line, lineIndex) => {
    let match;
    const re = new RegExp(regex);
    while ((match = re.exec(line)) !== null) {
      matches.push({
        value: match[0],
        page: pageNumber,
        lineNumber: lineIndex + 1,
        context: line.trim()
      });
      if (!re.global) break;
    }
  });

  return matches;
}

/**
 * Search for specific keywords or phrases in text
 */
function searchKeywords(text, keywords, pageNumber) {
  if (!keywords || !keywords.length) return [];

  const results = [];
  const lines = text.split(/\r?\n/);

  keywords.forEach((keyword) => {
    if (!keyword || !keyword.trim()) return;
    const kw = keyword.trim();
    const escaped = kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(`(${escaped})`, 'gi');

    lines.forEach((line, lineIndex) => {
      let match;
      while ((match = regex.exec(line)) !== null) {
        results.push({
          keyword: kw,
          match: match[0],
          page: pageNumber,
          lineNumber: lineIndex + 1,
          context: line.trim()
        });
      }
    });
  });

  return results;
}

/**
 * Smart Layout Analysis & Content Bounding Box Detection
 *
 * Automatically detects the primary / main content cluster and rejects peripheral
 * outliers (such as corner headers like "2. NEWS" / "3. ADVICE", slide numbers,
 * stray dots, or footers) that inflate the screenshot size without providing core value.
 *
 * @param {Canvas} canvas - Rendered page canvas
 * @param {CanvasRenderingContext2D} ctx - Context of the canvas
 * @param {number} [margin=3] - Target margin in pixels (default: 3px)
 * @param {boolean} [smartFilter=true] - Whether to reject peripheral outliers
 * @returns {Object} { cropX, cropY, cropW, cropH, wasCropped, rejectedBandsCount }
 */
function findMainContentBounds(canvas, ctx, margin = 3, smartFilter = true) {
  const { width, height } = canvas;
  const { data } = ctx.getImageData(0, 0, width, height);

  // Background color from top-left corner
  const bgR = data[0], bgG = data[1], bgB = data[2], bgA = data[3];
  const threshold = 18;

  const isInk = (idx) => {
    if (bgA === 0) return data[idx + 3] > 10;
    return (
      Math.abs(data[idx] - bgR) +
      Math.abs(data[idx + 1] - bgG) +
      Math.abs(data[idx + 2] - bgB) +
      Math.abs(data[idx + 3] - bgA)
    ) > threshold;
  };

  // 1. Calculate row-by-row ink distribution
  const rowInk = new Int32Array(height);
  const rowMinX = new Int32Array(height).fill(width);
  const rowMaxX = new Int32Array(height).fill(-1);

  let totalInk = 0;
  for (let y = 0; y < height; y++) {
    const rowOffset = y * width * 4;
    let count = 0;
    for (let x = 0; x < width; x++) {
      const idx = rowOffset + (x * 4);
      if (isInk(idx)) {
        count++;
        if (x < rowMinX[y]) rowMinX[y] = x;
        if (x > rowMaxX[y]) rowMaxX[y] = x;
      }
    }
    rowInk[y] = count;
    totalInk += count;
  }

  if (totalInk === 0) {
    return { cropX: 0, cropY: 0, cropW: width, cropH: height, wasCropped: false, rejectedBandsCount: 0, rejectedBands: [] };
  }

  // 2. Segment vertical rows into continuous text/content bands (internal gap <= 24px)
  const maxInternalGap = 24;
  const bands = [];
  let inBand = false, bStart = 0, lastY = 0, bPix = 0, bMinX = width, bMaxX = -1;

  for (let y = 0; y < height; y++) {
    if (rowInk[y] >= 3) {
      if (!inBand) { inBand = true; bStart = y; bPix = 0; bMinX = width; bMaxX = -1; }
      lastY = y;
      bPix += rowInk[y];
      bMinX = Math.min(bMinX, rowMinX[y]);
      bMaxX = Math.max(bMaxX, rowMaxX[y]);
    } else if (inBand && (y - lastY > maxInternalGap)) {
      bands.push({
        startY: bStart,
        endY: lastY,
        height: lastY - bStart + 1,
        width: bMaxX - bMinX + 1,
        pixels: bPix,
        minX: bMinX,
        maxX: bMaxX
      });
      inBand = false;
    }
  }
  if (inBand) {
    bands.push({
      startY: bStart,
      endY: lastY,
      height: lastY - bStart + 1,
      width: bMaxX - bMinX + 1,
      pixels: bPix,
      minX: bMinX,
      maxX: bMaxX
    });
  }

  // 3. If smart filtering is disabled, or only 1 band exists, take standard tight crop
  if (!smartFilter || bands.length <= 1) {
    let exactMinX = width, exactMaxX = 0, exactMinY = height, exactMaxY = 0;
    for (const b of bands) {
      exactMinX = Math.min(exactMinX, b.minX);
      exactMaxX = Math.max(exactMaxX, b.maxX);
      exactMinY = Math.min(exactMinY, b.startY);
      exactMaxY = Math.max(exactMaxY, b.endY);
    }
    const m = Math.max(0, parseInt(margin, 10));
    const cropX = Math.max(0, exactMinX - m);
    const cropY = Math.max(0, exactMinY - m);
    const cropW = Math.min(width - cropX, (exactMaxX - exactMinX + 1) + (m * 2));
    const cropH = Math.min(height - cropY, (exactMaxY - exactMinY + 1) + (m * 2));

    return {
      cropX,
      cropY,
      cropW,
      cropH,
      wasCropped: cropW < width - 2 || cropH < height - 2,
      rejectedBandsCount: 0,
      rejectedBands: []
    };
  }

  // 4. Smart Outlier Detection:
  // Automatically identify and reject peripheral headers, slide titles, corner tags, and footers
  // that inflate screenshot dimensions without providing core value (e.g. "2. NEWS", "3. ADVICE", "10. INFORMATION").
  //
  // Criteria for peripheral corner header outlier:
  // - Located near the top (startY < 25% of slide height)
  // - Narrow horizontal span (width < 40% of page width)
  // - Positioned towards left edge (minX < 35% width) or right edge (maxX > 65% width)
  //
  // Criteria for footer outlier:
  // - Located near bottom (startY > 85% of slide height) with narrow width (< 35%) or low pixel mass
  //
  // Criteria for stray noise / specks:
  // - Tiny pixel mass (pixels < 50)
  const rejectedBands = [];
  const candidateBands = [];

  for (let i = 0; i < bands.length; i++) {
    const b = bands[i];
    const isTopCornerHeader = (b.startY < height * 0.25) && (b.width < width * 0.40) && (b.minX < width * 0.35 || b.minX > width * 0.65);
    const isBottomFooter = (b.startY > height * 0.85) && (b.width < width * 0.35 || b.pixels < 3000);
    const isTinyStray = b.pixels < 50;

    if (isTopCornerHeader || isBottomFooter || isTinyStray) {
      rejectedBands.push(b);
    } else {
      candidateBands.push(b);
    }
  }

  // Fallback: If all bands would be rejected, preserve all bands
  const finalBands = candidateBands.length > 0 ? candidateBands : bands;

  // 5. Calculate tight main content bounding box
  const contentMinX = Math.min(...finalBands.map((b) => b.minX));
  const contentMaxX = Math.max(...finalBands.map((b) => b.maxX));
  const contentMinY = Math.min(...finalBands.map((b) => b.startY));
  const contentMaxY = Math.max(...finalBands.map((b) => b.endY));

  const m = Math.max(0, parseInt(margin, 10));
  const cropX = Math.max(0, contentMinX - m);
  const cropY = Math.max(0, contentMinY - m);
  const cropW = Math.min(width - cropX, (contentMaxX - contentMinX + 1) + (m * 2));
  const cropH = Math.min(height - cropY, (contentMaxY - contentMinY + 1) + (m * 2));

  return {
    cropX,
    cropY,
    cropW,
    cropH,
    wasCropped: cropW < width - 2 || cropH < height - 2,
    rejectedBandsCount: rejectedBands.length,
    rejectedBands,
    originalWidth: width,
    originalHeight: height
  };
}

/**
 * Detect content in a PDF buffer and capture screenshots of pages with 3px margin,
 * with layout analysis to isolate the primary content and drop redundant corner headers/outliers.
 * 
 * @param {Buffer} pdfBuffer - Buffer of the PDF file
 * @param {Object} options
 * @param {string[]} [options.keywords] - List of keywords to detect
 * @param {string} [options.customRegex] - Custom regex pattern to match
 * @param {boolean} [options.takeScreenshots=true] - Whether to capture page screenshots
 * @param {string} [options.outputDir] - Directory where screenshots should be saved
 * @param {string} [options.urlPrefix] - URL prefix for generated screenshot paths
 * @param {number} [options.scale=1.5] - DPI scale for screenshots
 * @param {number} [options.desiredWidth] - Desired width of screenshots in pixels
 * @param {number[]|string} [options.targetPages] - Specific pages to screenshot (e.g. [1, 2] or 'all')
 * @param {number|string} [options.margin=3] - Margin around content in pixels (default: 3px)
 * @param {boolean} [options.cropToContent=true] - Whether to auto-crop to content bounding box
 * @param {boolean} [options.smartCrop=true] - Whether to automatically reject isolated redundant headers/outliers
 */
async function processPdf(pdfBuffer, options = {}) {
  const {
    keywords = [],
    customRegex = null,
    takeScreenshots = true,
    outputDir = null,
    urlPrefix = '/screenshots',
    scale = 1.5,
    desiredWidth = null,
    targetPages = 'all',
    margin = 3,
    cropToContent: shouldCrop = true,
    smartCrop = true,
    invertColors = false,
    invertMode = 'print-saver'
  } = options;

  const parser = new PDFParse({ data: pdfBuffer });
  const doc = await parser.load();

  // 1. Extract metadata
  let metadata = {};
  try {
    const rawInfo = await parser.getInfo();
    metadata = {
      pdfVersion: rawInfo?.info?.PDFFormatVersion || 'Unknown',
      title: rawInfo?.info?.Title || null,
      author: rawInfo?.info?.Author || null,
      creator: rawInfo?.info?.Creator || null,
      producer: rawInfo?.info?.Producer || null,
      creationDate: rawInfo?.info?.CreationDate || null,
      modificationDate: rawInfo?.info?.ModDate || null
    };
  } catch (err) {
    console.warn('Warning: Could not extract metadata:', err.message);
  }

  // 2. Extract text per page
  const textResult = await parser.getText();
  const totalPages = doc.numPages || textResult.total || (textResult.pages ? textResult.pages.length : 1);
  const pagesData = [];

  const detected = {
    keywords: [],
    customRegexMatches: [],
    emails: [],
    urls: [],
    phones: [],
    currencies: [],
    dates: []
  };

  const pagesArray = textResult.pages || [];

  pagesArray.forEach((page) => {
    const pageNum = page.num;
    const pageText = page.text || '';

    if (keywords.length > 0) {
      const kwMatches = searchKeywords(pageText, keywords, pageNum);
      detected.keywords.push(...kwMatches);
    }

    if (customRegex) {
      try {
        const re = new RegExp(customRegex, 'gi');
        const customMatches = findPatternMatches(pageText, re, pageNum);
        detected.customRegexMatches.push(...customMatches);
      } catch (e) {
        console.warn('Invalid custom regex provided:', customRegex);
      }
    }

    const emailMatches = findPatternMatches(pageText, PATTERNS.emails, pageNum);
    const urlMatches = findPatternMatches(pageText, PATTERNS.urls, pageNum);
    const phoneMatches = findPatternMatches(pageText, PATTERNS.phones, pageNum);
    const currMatches = findPatternMatches(pageText, PATTERNS.currencies, pageNum);
    const dateMatches = findPatternMatches(pageText, PATTERNS.dates, pageNum);

    detected.emails.push(...emailMatches);
    detected.urls.push(...urlMatches);
    detected.phones.push(...phoneMatches);
    detected.currencies.push(...currMatches);
    detected.dates.push(...dateMatches);

    pagesData.push({
      pageNumber: pageNum,
      text: pageText.trim(),
      charCount: pageText.length,
      wordCount: pageText.trim() ? pageText.trim().split(/\s+/).length : 0,
      screenshotUrl: null,
      screenshotPath: null,
      matches: {
        keywords: detected.keywords.filter((k) => k.page === pageNum),
        emails: emailMatches.map((m) => m.value),
        urls: urlMatches.map((m) => m.value),
        currencies: currMatches.map((m) => m.value),
        dates: dateMatches.map((m) => m.value)
      }
    });
  });

  // 3. Take screenshots with Smart Content Bounding Box & 3px margin
  const screenshots = [];

  if (takeScreenshots) {
    if (outputDir && !fs.existsSync(outputDir)) {
      fs.mkdirSync(outputDir, { recursive: true });
    }

    let pagesToProcess = [];
    if (Array.isArray(targetPages)) {
      pagesToProcess = targetPages;
    } else if (typeof targetPages === 'string' && targetPages !== 'all') {
      pagesToProcess = targetPages
        .split(',')
        .map((s) => parseInt(s.trim(), 10))
        .filter((n) => !isNaN(n) && n > 0 && n <= totalPages);
    } else {
      for (let i = 1; i <= totalPages; i++) pagesToProcess.push(i);
    }

    try {
      for (const pageNum of pagesToProcess) {
        const page = await doc.getPage(pageNum);
        let viewport = page.getViewport({ scale: parseFloat(scale) || 1.5 });
        if (desiredWidth && !isNaN(desiredWidth)) {
          const origVp = page.getViewport({ scale: 1 });
          viewport = page.getViewport({ scale: desiredWidth / origVp.width });
        }

        const canvasItem = doc.canvasFactory.create(viewport.width, viewport.height);
        await page.render({
          canvasContext: canvasItem.context,
          viewport
        }).promise;

        const canvas = canvasItem.canvas;
        const ctx = canvasItem.context;

        // Apply Color Inversion if requested (e.g. Print Saver: Dark slides -> Clean White Paper)
        const shouldInvert = invertColors === true || invertColors === 'true';
        if (shouldInvert) {
          const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
          applyColorInversion(imgData.data, invertMode || 'print-saver', canvas.width, canvas.height);
          ctx.putImageData(imgData, 0, 0);
        }

        // Calculate Smart Content Crop Bounds (3px margin, outlier rejection)
        const effectiveMargin = shouldCrop ? (parseInt(margin, 10) >= 0 ? parseInt(margin, 10) : 3) : null;
        let cropInfo = {
          cropX: 0,
          cropY: 0,
          cropW: viewport.width,
          cropH: viewport.height,
          wasCropped: false,
          rejectedBandsCount: 0
        };

        if (effectiveMargin !== null) {
          cropInfo = findMainContentBounds(canvas, ctx, effectiveMargin, smartCrop !== false && smartCrop !== 'false');
        }

        // Save Full-Resolution Page Image
        const fullBuffer = canvas.toBuffer('image/png');
        const fullFilename = `page-${pageNum}.png`;
        const croppedFilename = `page-${pageNum}-cropped.png`;
        let fullSavedPath = null;
        let fullPublicUrl = null;
        let croppedSavedPath = null;
        let croppedPublicUrl = null;

        if (outputDir) {
          fullSavedPath = path.join(outputDir, fullFilename);
          fs.writeFileSync(fullSavedPath, fullBuffer);
          fullPublicUrl = `${urlPrefix.replace(/\/$/, '')}/${fullFilename}`;

          // Also save default smart cropped version
          if (cropInfo.wasCropped) {
            const croppedCanvas = createCanvas(cropInfo.cropW, cropInfo.cropH);
            const croppedCtx = croppedCanvas.getContext('2d');
            croppedCtx.drawImage(
              canvas,
              cropInfo.cropX,
              cropInfo.cropY,
              cropInfo.cropW,
              cropInfo.cropH,
              0,
              0,
              cropInfo.cropW,
              cropInfo.cropH
            );
            const croppedBuffer = croppedCanvas.toBuffer('image/png');
            croppedSavedPath = path.join(outputDir, croppedFilename);
            fs.writeFileSync(croppedSavedPath, croppedBuffer);
            croppedPublicUrl = `${urlPrefix.replace(/\/$/, '')}/${croppedFilename}`;
          } else {
            croppedSavedPath = fullSavedPath;
            croppedPublicUrl = fullPublicUrl;
          }
        }

        const screenshotInfo = {
          pageNumber: pageNum,
          width: viewport.width,
          height: viewport.height,
          originalWidth: viewport.width,
          originalHeight: viewport.height,
          wasCropped: cropInfo.wasCropped,
          margin: effectiveMargin,
          outliersRejected: cropInfo.rejectedBandsCount || 0,
          scale: viewport.scale,
          filename: fullFilename,
          url: fullPublicUrl,
          fullImageUrl: fullPublicUrl,
          croppedImageUrl: croppedPublicUrl,
          path: fullSavedPath,
          croppedPath: croppedSavedPath,
          sizeBytes: fullBuffer.length,
          isInverted: shouldInvert,
          invertMode: shouldInvert ? (invertMode || 'print-saver') : null,
          cropBounds: {
            x: cropInfo.cropX,
            y: cropInfo.cropY,
            width: cropInfo.cropW,
            height: cropInfo.cropH,
            margin: effectiveMargin,
            wasCropped: cropInfo.wasCropped,
            outliersRejected: cropInfo.rejectedBandsCount || 0
          },
          cropWidth: cropInfo.cropW,
          cropHeight: cropInfo.cropH
        };

        screenshots.push(screenshotInfo);

        const pIndex = pagesData.findIndex((p) => p.pageNumber === pageNum);
        if (pIndex !== -1) {
          pagesData[pIndex].screenshotUrl = fullPublicUrl;
          pagesData[pIndex].screenshotPath = fullSavedPath;
          pagesData[pIndex].croppedScreenshotUrl = croppedPublicUrl;
          pagesData[pIndex].croppedScreenshotPath = croppedSavedPath;
          pagesData[pIndex].cropBounds = screenshotInfo.cropBounds;
        }

        page.cleanup();
      }
    } catch (renderErr) {
      console.error('Screenshot rendering failed:', renderErr);
      throw new Error(`Failed to generate screenshots: ${renderErr.message}`);
    }
  }

  await parser.destroy();

  return {
    totalPages,
    metadata,
    detected: {
      summary: {
        keywordsFound: detected.keywords.length,
        emailsFound: detected.emails.length,
        urlsFound: detected.urls.length,
        phonesFound: detected.phones.length,
        currenciesFound: detected.currencies.length,
        datesFound: detected.dates.length,
        customRegexMatches: detected.customRegexMatches.length
      },
      keywords: detected.keywords,
      emails: [...new Set(detected.emails.map((e) => e.value))],
      urls: [...new Set(detected.urls.map((u) => u.value))],
      phones: [...new Set(detected.phones.map((p) => p.value))],
      currencies: [...new Set(detected.currencies.map((c) => c.value))],
      dates: [...new Set(detected.dates.map((d) => d.value))],
      customRegexMatches: detected.customRegexMatches
    },
    pages: pagesData,
    screenshots
  };
}

module.exports = {
  processPdf,
  findMainContentBounds,
  searchKeywords,
  findPatternMatches,
  PATTERNS
};
