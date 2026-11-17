const fs = require('fs');
const path = require('path');
const { PDFParse } = require('pdf-parse');
const { createCanvas } = require('@napi-rs/canvas');
const { PDFDocument } = require('pdf-lib');

/**
 * Inversion presets configuration
 */
const INVERSION_MODES = {
  'smart-dark': {
    name: 'Smart Dark Mode',
    desc: 'Soft dark background with light text, preserving color accents (diagrams & highlights)',
    badge: '🌙 Night Reading'
  },
  'true-negative': {
    name: 'True Negative (Exact Invert)',
    desc: 'Mathematical RGB color inversion (ideal for blueprints, drawings & technical diagrams)',
    badge: '🔄 Exact Negative'
  },
  'oled-dark': {
    name: 'OLED High Contrast',
    desc: 'Pitch-black background (#000000) with crisp white text for OLED screens & high contrast',
    badge: '⚡ OLED Black'
  },
  'print-saver': {
    name: 'Print-Saver (Dark to White)',
    desc: 'Inverts dark presentation slides into clean white paper with dark text to save printer ink',
    badge: '🖨️ Toner Saver'
  },
  'warm-sepia': {
    name: 'Warm Amber / Sepia Night',
    desc: 'Deep warm espresso background with soothing amber text to reduce eye strain & blue light',
    badge: '☕ Zero Blue Light'
  },
  'grayscale-invert': {
    name: 'Grayscale Invert',
    desc: 'Clean monochromatic inverted grayscale for high-clarity black-and-white reading',
    badge: '📄 B&W High Contrast'
  }
};

/**
 * Convert RGB (0..255) to HSL (h: 0..360, s: 0..1, l: 0..1)
 */
function rgbToHsl(r, g, b) {
  r /= 255;
  g /= 255;
  b /= 255;

  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  const l = (max + min) / 2;

  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case r:
        h = ((g - b) / d + (g < b ? 6 : 0)) * 60;
        break;
      case g:
        h = ((b - r) / d + 2) * 60;
        break;
      case b:
        h = ((r - g) / d + 4) * 60;
        break;
    }
  }

  return [h, s, l];
}

/**
 * Convert HSL (h: 0..360, s: 0..1, l: 0..1) to RGB (0..255)
 */
function hslToRgb(h, s, l) {
  let r, g, b;

  if (s === 0) {
    r = g = b = l; // achromatic
  } else {
    const hue2rgb = (p, q, t) => {
      if (t < 0) t += 1;
      if (t > 1) t -= 1;
      if (t < 1 / 6) return p + (q - p) * 6 * t;
      if (t < 1 / 2) return q;
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
      return p;
    };

    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    const hNorm = h / 360;

    r = hue2rgb(p, q, hNorm + 1 / 3);
    g = hue2rgb(p, q, hNorm);
    b = hue2rgb(p, q, hNorm - 1 / 3);
  }

  return [
    Math.min(255, Math.max(0, Math.round(r * 255))),
    Math.min(255, Math.max(0, Math.round(g * 255))),
    Math.min(255, Math.max(0, Math.round(b * 255)))
  ];
}

/**
 * Detect the dominant background color of a page by sampling its perimeter borders
 * @param {Uint8ClampedArray} data - RGBA buffer
 * @param {number} width - Canvas width in pixels
 * @param {number} height - Canvas height in pixels
 * @returns {Object} { bgR, bgG, bgB, bgLum }
 */
function detectBackgroundColor(data, width, height) {
  if (!width || !height || width <= 0 || height <= 0) {
    return { bgR: 255, bgG: 255, bgB: 255, bgLum: 255 };
  }

  const step = Math.max(1, Math.floor(Math.min(width, height) / 50));
  let rSum = 0, gSum = 0, bSum = 0, count = 0;

  // Sample top and bottom rows
  for (let x = 0; x < width; x += step) {
    const idxTop = x * 4;
    rSum += data[idxTop]; gSum += data[idxTop + 1]; bSum += data[idxTop + 2];
    count++;

    const idxBot = ((height - 1) * width + x) * 4;
    rSum += data[idxBot]; gSum += data[idxBot + 1]; bSum += data[idxBot + 2];
    count++;
  }

  // Sample left and right columns
  for (let y = 0; y < height; y += step) {
    const idxLeft = (y * width) * 4;
    rSum += data[idxLeft]; gSum += data[idxLeft + 1]; bSum += data[idxLeft + 2];
    count++;

    const idxRight = (y * width + (width - 1)) * 4;
    rSum += data[idxRight]; gSum += data[idxRight + 1]; bSum += data[idxRight + 2];
    count++;
  }

  const bgR = Math.round(rSum / count);
  const bgG = Math.round(gSum / count);
  const bgB = Math.round(bSum / count);
  const bgLum = 0.299 * bgR + 0.587 * bgG + 0.114 * bgB;

  return { bgR, bgG, bgB, bgLum };
}

/**
 * Apply color inversion algorithm to image data in-place
 * with background chroma-key noise cleansing to prevent color leakage, halos, and compression ringing
 *
 * @param {Uint8ClampedArray} data - RGBA buffer
 * @param {string} mode - Inversion preset key
 * @param {number} [width=0] - Canvas width
 * @param {number} [height=0] - Canvas height
 */
function applyColorInversion(data, mode = 'smart-dark', width = 0, height = 0) {
  const len = data.length;
  const { bgR, bgG, bgB, bgLum } = detectBackgroundColor(data, width, height);

  switch (mode) {
    case 'true-negative': {
      // Direct mathematical RGB negative with background noise cleansing
      const noiseThreshold = 35;
      for (let i = 0; i < len; i += 4) {
        if (data[i + 3] === 0) continue;
        const r = data[i], g = data[i + 1], b = data[i + 2];
        const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);
        if (dist <= noiseThreshold) {
          // Snap background noise to clean inverted background
          data[i] = 255 - bgR;
          data[i + 1] = 255 - bgG;
          data[i + 2] = 255 - bgB;
        } else {
          data[i] = 255 - r;
          data[i + 1] = 255 - g;
          data[i + 2] = 255 - b;
        }
      }
      break;
    }

    case 'oled-dark': {
      // Pitch black background (#000000) with ultra-high contrast light text & zero color leakage
      const isLightDoc = bgLum >= 150;
      const noiseThreshold = 42;
      const blendRange = 24;

      for (let i = 0; i < len; i += 4) {
        if (data[i + 3] === 0) continue;
        const r = data[i], g = data[i + 1], b = data[i + 2];

        if (isLightDoc) {
          const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);
          if (dist <= noiseThreshold) {
            data[i] = 0;
            data[i + 1] = 0;
            data[i + 2] = 0;
          } else {
            const alpha = Math.min(1.0, (dist - noiseThreshold) / blendRange);
            const lum = 0.299 * r + 0.587 * g + 0.114 * b;
            const chroma = Math.max(r, g, b) - Math.min(r, g, b);

            let fgR, fgG, fgB;
            if (chroma < 26) {
              const targetLum = Math.min(255, Math.round((255 - lum) * 1.15));
              fgR = targetLum;
              fgG = targetLum;
              fgB = targetLum;
            } else {
              const [h, s, l] = rgbToHsl(r, g, b);
              const newL = Math.max(0.7, Math.min(0.92, 1 - l));
              const [nr, ng, nb] = hslToRgb(h, s, newL);
              fgR = nr;
              fgG = ng;
              fgB = nb;
            }

            data[i]     = Math.round(alpha * fgR);
            data[i + 1] = Math.round(alpha * fgG);
            data[i + 2] = Math.round(alpha * fgB);
          }
        } else {
          // Dark doc to OLED: snap background noise to pure #000000
          const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);
          if (dist <= noiseThreshold) {
            data[i] = 0;
            data[i + 1] = 0;
            data[i + 2] = 0;
          }
        }
      }
      break;
    }

    case 'print-saver': {
      // Invert dark background slides into clean white paper with dark text,
      // completely eliminating compression noise rings and leaking pastel halos!
      const isDarkSlide = bgLum < 160;
      const noiseThreshold = 42;
      const blendRange = 24;

      for (let i = 0; i < len; i += 4) {
        if (data[i + 3] === 0) continue;
        const r = data[i], g = data[i + 1], b = data[i + 2];

        if (isDarkSlide) {
          const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);

          if (dist <= noiseThreshold) {
            // Background or JPEG compression ringing noise -> Pure White Paper!
            data[i] = 255;
            data[i + 1] = 255;
            data[i + 2] = 255;
          } else {
            // Actual text/ink
            const alpha = Math.min(1.0, (dist - noiseThreshold) / blendRange);
            const inkLum = 0.299 * r + 0.587 * g + 0.114 * b;
            const chroma = Math.max(r, g, b) - Math.min(r, g, b);

            // Invert text and ink colors against white paper:
            // - Yellow (255, 230, 20) -> Inverted into Deep Royal Blue (0, 25, 235)!
            // - White (255, 255, 255) -> Inverted into Jet Black (0, 0, 0)!
            // - Cyan (0, 220, 255) -> Inverted into Rich Crimson Red (255, 35, 0)!
            // - Green (20, 220, 30) -> Inverted into Rich Violet / Magenta (235, 35, 225)!
            const fgR = 255 - r;
            const fgG = 255 - g;
            const fgB = 255 - b;

            // Smooth anti-aliased blend into pure white paper (255, 255, 255)
            data[i]     = Math.round(255 - alpha * (255 - fgR));
            data[i + 1] = Math.round(255 - alpha * (255 - fgG));
            data[i + 2] = Math.round(255 - alpha * (255 - fgB));
          }
        } else {
          // Already light paper: clean up background noise to pure white paper
          const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);
          if (dist <= 30) {
            data[i] = 255;
            data[i + 1] = 255;
            data[i + 2] = 255;
          }
        }
      }
      break;
    }

    case 'warm-sepia': {
      // Deep dark espresso background (#1A1612) with warm amber parchment text (#F5E1C3)
      const isLightDoc = bgLum >= 150;
      const sepiaBgR = 26, sepiaBgG = 22, sepiaBgB = 18;       // #1A1612 deep warm espresso
      const sepiaTextR = 245, sepiaTextG = 225, sepiaTextB = 195; // #F5E1C3 warm amber parchment
      const noiseThreshold = 40;
      const blendRange = 24;

      for (let i = 0; i < len; i += 4) {
        if (data[i + 3] === 0) continue;
        const r = data[i], g = data[i + 1], b = data[i + 2];

        if (isLightDoc) {
          const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);
          if (dist <= noiseThreshold) {
            data[i] = sepiaBgR;
            data[i + 1] = sepiaBgG;
            data[i + 2] = sepiaBgB;
          } else {
            const alpha = Math.min(1.0, (dist - noiseThreshold) / blendRange);
            const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
            const inv = 1 - lum;

            const fgR = Math.round(sepiaBgR + inv * (sepiaTextR - sepiaBgR));
            const fgG = Math.round(sepiaBgG + inv * (sepiaTextG - sepiaBgG));
            const fgB = Math.round(sepiaBgB + inv * (sepiaTextB - sepiaBgB));

            data[i]     = Math.round(sepiaBgR + alpha * (fgR - sepiaBgR));
            data[i + 1] = Math.round(sepiaBgG + alpha * (fgG - sepiaBgG));
            data[i + 2] = Math.round(sepiaBgB + alpha * (fgB - sepiaBgB));
          }
        } else {
          // If already dark slide, snap background noise to warm espresso
          const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);
          if (dist <= noiseThreshold) {
            data[i] = sepiaBgR;
            data[i + 1] = sepiaBgG;
            data[i + 2] = sepiaBgB;
          } else {
            const alpha = Math.min(1.0, (dist - noiseThreshold) / blendRange);
            const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
            const fgR = Math.round(sepiaBgR + lum * (sepiaTextR - sepiaBgR));
            const fgG = Math.round(sepiaBgG + lum * (sepiaTextG - sepiaBgG));
            const fgB = Math.round(sepiaBgB + lum * (sepiaTextB - sepiaBgB));

            data[i]     = Math.round(sepiaBgR + alpha * (fgR - sepiaBgR));
            data[i + 1] = Math.round(sepiaBgG + alpha * (fgG - sepiaBgG));
            data[i + 2] = Math.round(sepiaBgB + alpha * (fgB - sepiaBgB));
          }
        }
      }
      break;
    }

    case 'grayscale-invert': {
      // Monochromatic inverted grayscale with background noise cleansing
      const noiseThreshold = 35;
      for (let i = 0; i < len; i += 4) {
        if (data[i + 3] === 0) continue;
        const r = data[i], g = data[i + 1], b = data[i + 2];
        const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);

        if (dist <= noiseThreshold) {
          const invBg = Math.round(255 - bgLum);
          data[i] = invBg;
          data[i + 1] = invBg;
          data[i + 2] = invBg;
        } else {
          const lum = 0.299 * r + 0.587 * g + 0.114 * b;
          const inv = 255 - lum;
          data[i] = inv;
          data[i + 1] = inv;
          data[i + 2] = inv;
        }
      }
      break;
    }

    case 'smart-dark':
    default: {
      // Smart Dark Mode: Soft charcoal background (#121418), soft light text (#E2E8F0),
      // preserving color hues (blue, green, red, amber) via HSL lightness inversion & saturation clamping.
      // Background noise thresholding prevents color halos, bleeding, and compression artifacts!
      const isLightDoc = bgLum >= 150;
      const darkBgR = 18, darkBgG = 20, darkBgB = 24; // #121418 soft charcoal
      const noiseThreshold = 42;
      const blendRange = 24;

      for (let i = 0; i < len; i += 4) {
        if (data[i + 3] === 0) continue;
        const r = data[i], g = data[i + 1], b = data[i + 2];

        if (isLightDoc) {
          const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);

          if (dist <= noiseThreshold) {
            // Background or compression ringing -> Pure uniform dark charcoal!
            data[i] = darkBgR;
            data[i + 1] = darkBgG;
            data[i + 2] = darkBgB;
          } else {
            // Actual text/line
            const alpha = Math.min(1.0, (dist - noiseThreshold) / blendRange);
            const lum = 0.299 * r + 0.587 * g + 0.114 * b;
            const chroma = Math.max(r, g, b) - Math.min(r, g, b);

            let fgR, fgG, fgB;
            if (chroma < 26) {
              // Black/dark text -> clean soft white reading text (#E2E8F0)
              const targetLum = Math.min(235, Math.max(30, Math.round(255 - lum)));
              fgR = targetLum;
              fgG = targetLum;
              fgB = targetLum;
            } else {
              // Colored ink (blue links, red warnings, green notes):
              // Boost lightness so it's bright and clear against dark background
              const [h, s, l] = rgbToHsl(r, g, b);
              const newL = Math.max(0.65, Math.min(0.88, 1 - l));
              const newS = Math.min(s, 0.85);
              const [nr, ng, nb] = hslToRgb(h, newS, newL);
              fgR = nr;
              fgG = ng;
              fgB = nb;
            }

            // Smooth anti-aliased blend into dark charcoal background
            data[i]     = Math.round(darkBgR + alpha * (fgR - darkBgR));
            data[i + 1] = Math.round(darkBgG + alpha * (fgG - darkBgG));
            data[i + 2] = Math.round(darkBgB + alpha * (fgB - darkBgB));
          }
        } else {
          // Already dark document: clean up noise to dark background
          const dist = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);
          if (dist <= 30) {
            data[i] = darkBgR;
            data[i + 1] = darkBgG;
            data[i + 2] = darkBgB;
          }
        }
      }
      break;
    }
  }
}

/**
 * Invert a PDF buffer (or array of PDF buffers) and optionally generate page previews and a new Inverted PDF file
 *
 * @param {Buffer|Array<{buffer: Buffer, name?: string}>} pdfInput - Source PDF buffer or array of PDF files
 * @param {Object} options
 * @param {string} [options.mode='smart-dark'] - Inversion preset key
 * @param {number} [options.scale=1.5] - DPI rendering scale
 * @param {number[]|string} [options.targetPages='all'] - Which pages to invert (when single file)
 * @param {string} [options.outputDir] - Directory where page previews and output PDF will be saved
 * @param {string} [options.urlPrefix='/screenshots'] - Public URL prefix for preview images
 * @param {boolean} [options.generatePdf=true] - Whether to generate a new PDF document
 * @param {string} [options.outputPdfFilename] - Custom output PDF filename
 * @returns {Promise<Object>} Inversion result { totalPages, mode, pages, pdfDownloadUrl, pdfBuffer }
 */
async function invertPdf(pdfInput, options = {}) {
  const {
    mode = 'smart-dark',
    scale = 1.5,
    targetPages = 'all',
    outputDir = null,
    urlPrefix = '/screenshots',
    generatePdf = true,
    outputPdfFilename = null
  } = options;

  const validMode = INVERSION_MODES[mode] ? mode : 'smart-dark';

  // Normalize pdfInput into array of file items [{ buffer, name }]
  let filesToProcess = [];
  if (Array.isArray(pdfInput)) {
    filesToProcess = pdfInput.map((item, idx) => {
      if (Buffer.isBuffer(item)) {
        return { buffer: item, name: `file_${idx + 1}.pdf` };
      }
      return item;
    });
  } else if (Buffer.isBuffer(pdfInput)) {
    filesToProcess = [{ buffer: pdfInput, name: options.originalName || 'document.pdf' }];
  } else {
    throw new Error('Invalid input to invertPdf: expected Buffer or Array of files');
  }

  if (outputDir && !fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
  }

  const pagesResult = [];
  let newPdfDoc = null;
  if (generatePdf) {
    newPdfDoc = await PDFDocument.create();
  }

  const sessionPrefix = `inv_${Date.now()}_${Math.random().toString(36).substring(2, 7)}`;

  for (let fileIdx = 0; fileIdx < filesToProcess.length; fileIdx++) {
    const fileItem = filesToProcess[fileIdx];
    const parser = new PDFParse({ data: fileItem.buffer });
    const doc = await parser.load();
    const docTotalPages = doc.numPages || 1;

    // Determine pages to process for this file
    let pagesForThisFile = [];
    if (filesToProcess.length === 1) {
      if (Array.isArray(targetPages)) {
        pagesForThisFile = targetPages;
      } else if (typeof targetPages === 'string' && targetPages !== 'all') {
        pagesForThisFile = targetPages
          .split(',')
          .map((s) => parseInt(s.trim(), 10))
          .filter((n) => !isNaN(n) && n > 0 && n <= docTotalPages);
      } else {
        for (let i = 1; i <= docTotalPages; i++) pagesForThisFile.push(i);
      }
    } else {
      // In multi-file mode, process all pages of each file
      for (let i = 1; i <= docTotalPages; i++) pagesForThisFile.push(i);
    }

    for (const pageNum of pagesForThisFile) {
      const page = await doc.getPage(pageNum);
      const viewport = page.getViewport({ scale: parseFloat(scale) || 1.5 });

      // 1. Render page to Canvas
      const canvasItem = doc.canvasFactory.create(viewport.width, viewport.height);
      await page.render({
        canvasContext: canvasItem.context,
        viewport
      }).promise;

      const canvas = canvasItem.canvas;
      const ctx = canvasItem.context;

      // Save Original Page Preview Image if outputDir provided
      let originalImageUrl = null;
      let originalImagePath = null;
      if (outputDir) {
        const origFilename = `${sessionPrefix}_f${fileIdx + 1}_p${pageNum}_orig.png`;
        originalImagePath = path.join(outputDir, origFilename);
        fs.writeFileSync(originalImagePath, canvas.toBuffer('image/png'));
        originalImageUrl = `${urlPrefix.replace(/\/$/, '')}/${origFilename}`;
      }

      // 2. Clone image data & apply color inversion
      const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
      applyColorInversion(imgData.data, validMode, canvas.width, canvas.height);

      // 3. Draw inverted pixels onto canvas
      const invertedCanvas = createCanvas(canvas.width, canvas.height);
      const invCtx = invertedCanvas.getContext('2d');
      invCtx.putImageData(imgData, 0, 0);

      const invertedPngBuffer = invertedCanvas.toBuffer('image/png');

      // Save Inverted Page Preview Image if outputDir provided
      let invertedImageUrl = null;
      let invertedImagePath = null;
      if (outputDir) {
        const invFilename = `${sessionPrefix}_f${fileIdx + 1}_p${pageNum}_${validMode}.png`;
        invertedImagePath = path.join(outputDir, invFilename);
        fs.writeFileSync(invertedImagePath, invertedPngBuffer);
        invertedImageUrl = `${urlPrefix.replace(/\/$/, '')}/${invFilename}`;
      }

      // 4. Add to output PDF document
      if (newPdfDoc) {
        const embeddedImage = await newPdfDoc.embedPng(invertedPngBuffer);
        const pdfPage = newPdfDoc.addPage([viewport.width, viewport.height]);
        pdfPage.drawImage(embeddedImage, {
          x: 0,
          y: 0,
          width: viewport.width,
          height: viewport.height
        });
      }

      pagesResult.push({
        pageNumber: pageNum,
        globalPageNumber: pagesResult.length + 1,
        fileName: fileItem.name,
        fileIndex: fileIdx + 1,
        width: Math.round(viewport.width),
        height: Math.round(viewport.height),
        originalImageUrl,
        originalImagePath,
        invertedImageUrl,
        invertedImagePath
      });
    }
  }

  // 5. Save generated PDF if requested
  let pdfBytes = null;
  let pdfSavedPath = null;
  let pdfDownloadUrl = null;

  if (newPdfDoc) {
    pdfBytes = await newPdfDoc.save();
    if (outputDir) {
      const pdfFileName = outputPdfFilename || `${sessionPrefix}_inverted_${validMode}.pdf`;
      pdfSavedPath = path.join(outputDir, pdfFileName);
      fs.writeFileSync(pdfSavedPath, pdfBytes);
      pdfDownloadUrl = `${urlPrefix.replace(/\/$/, '')}/${pdfFileName}`;
    }
  }

  return {
    success: true,
    fileCount: filesToProcess.length,
    totalPages: pagesResult.length,
    processedPages: pagesResult.length,
    mode: validMode,
    modeInfo: INVERSION_MODES[validMode],
    pages: pagesResult,
    pdfDownloadUrl,
    pdfSavedPath,
    pdfBytesLength: pdfBytes ? pdfBytes.length : 0
  };
}

module.exports = {
  INVERSION_MODES,
  applyColorInversion,
  rgbToHsl,
  hslToRgb,
  invertPdf
};
