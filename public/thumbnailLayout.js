(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ThumbnailLayout = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /**
   * Detect the dominant background color on the left half of the image
   * using a quantized RGB histogram (bucket size 8).
   */
  function detectLeftBackgroundColor(data, width, height) {
    const buckets = new Map();
    let bestCount = -1;
    let bestColor = [0, 74, 173];
    const step = 4;
    const scanMaxX = Math.floor(width * 0.48);

    for (let y = 0; y < height; y += step) {
      for (let x = 0; x < scanMaxX; x += step) {
        const i = (y * width + x) * 4;
        const r = data[i];
        const g = data[i + 1];
        const b = data[i + 2];
        const key = ((r >> 3) << 10) | ((g >> 3) << 5) | (b >> 3);
        let entry = buckets.get(key);
        if (!entry) {
          entry = { count: 0, r: 0, g: 0, b: 0 };
          buckets.set(key, entry);
        }
        entry.count += 1;
        entry.r += r;
        entry.g += g;
        entry.b += b;

        if (entry.count > bestCount) {
          bestCount = entry.count;
          bestColor = [
            entry.r / entry.count,
            entry.g / entry.count,
            entry.b / entry.count
          ];
        }
      }
    }

    return bestColor;
  }

  /**
   * Detect the largest design-free rectangular area on the left side of a thumbnail.
   * Automatically avoids corner logos, borders, and the right-side teacher portrait/circle.
   */
  function detectLeftFreeArea(ctx, width, height) {
    const imgData = ctx.getImageData(0, 0, width, height);
    const data = imgData.data;
    const [bgR, bgG, bgB] = detectLeftBackgroundColor(data, width, height);

    const cell = 4;
    const gw = Math.floor(width / cell);
    const gh = Math.floor(height / cell);
    const free = new Uint8Array(gw * gh);

    const padX = Math.round(width * 0.042);
    const padY = Math.round(height * 0.07);
    const minGx = Math.ceil(padX / cell);
    const maxGx = Math.floor((width * 0.72) / cell);
    const minGy = Math.ceil(padY / cell);
    const maxGy = Math.floor((height - padY) / cell);
    const colorThresholdSq = 38 * 38;

    for (let gy = minGy; gy < maxGy; gy++) {
      for (let gx = minGx; gx < maxGx; gx++) {
        let occupied = false;
        const baseX = gx * cell;
        const baseY = gy * cell;
        for (let dy = 0; dy < cell && !occupied; dy++) {
          for (let dx = 0; dx < cell; dx++) {
            const idx = ((baseY + dy) * width + (baseX + dx)) * 4;
            const dr = data[idx] - bgR;
            const dg = data[idx + 1] - bgG;
            const db = data[idx + 2] - bgB;
            if (dr * dr + dg * dg + db * db > colorThresholdSq) {
              occupied = true;
              break;
            }
          }
        }
        free[gy * gw + gx] = occupied ? 0 : 1;
      }
    }

    // Dilate occupied pixels by a safety margin so text never touches designs or logos
    const safeCells = Math.max(2, Math.round((Math.min(width, height) * 0.036) / cell));
    const safeFree = new Uint8Array(free);
    for (let gy = minGy; gy < maxGy; gy++) {
      for (let gx = minGx; gx < maxGx; gx++) {
        if (free[gy * gw + gx] === 0) {
          const y0 = Math.max(minGy, gy - safeCells);
          const y1 = Math.min(maxGy - 1, gy + safeCells);
          const x0 = Math.max(minGx, gx - safeCells);
          const x1 = Math.min(maxGx - 1, gx + safeCells);
          for (let ny = y0; ny <= y1; ny++) {
            for (let nx = x0; nx <= x1; nx++) {
              safeFree[ny * gw + nx] = 0;
            }
          }
        }
      }
    }

    // Stack-based maximal empty rectangle search across rows
    const heights = new Int32Array(gw);
    let bestScore = -1;
    let bestRect = {
      x: padX,
      y: padY,
      width: Math.round(width * 0.42),
      height: height - padY * 2
    };

    for (let gy = minGy; gy < maxGy; gy++) {
      for (let gx = minGx; gx < maxGx; gx++) {
        heights[gx] = safeFree[gy * gw + gx] ? heights[gx] + 1 : 0;
      }

      const stack = [];
      for (let gx = minGx; gx <= maxGx; gx++) {
        const currH = gx < maxGx ? heights[gx] : 0;
        let start = gx;
        while (stack.length > 0 && stack[stack.length - 1].h > currH) {
          const top = stack.pop();
          const rw = (gx - top.x) * cell;
          const rh = top.h * cell;
          const rx = top.x * cell;
          const ry = (gy + 1 - top.h) * cell;

          if (rw >= width * 0.25 && rh >= height * 0.32) {
            const leftBonus = rx <= padX + 40 ? 1.15 : 0.85;
            const centerY = ry + rh / 2;
            const centerDist = Math.abs(centerY - height * 0.5) / height;
            const score = rw * rh * leftBonus * (1 - centerDist * 0.25);
            if (score > bestScore) {
              bestScore = score;
              bestRect = { x: rx, y: ry, width: rw, height: rh };
            }
          }
          start = top.x;
        }
        stack.push({ x: start, h: currH });
      }
    }

    return {
      ...bestRect,
      bgColor: [Math.round(bgR), Math.round(bgG), Math.round(bgB)]
    };
  }

  /**
   * Wrap a single paragraph of words greedily, then balance line widths
   * if multiple lines are produced so there are no awkward orphan words.
   */
  function wrapParagraph(ctx, paragraphText, maxWidth) {
    const words = paragraphText.trim().split(/\s+/).filter(Boolean);
    if (words.length === 0) return [];

    // Ensure no single word overflows maxWidth
    for (let i = 0; i < words.length; i++) {
      if (ctx.measureText(words[i]).width > maxWidth) {
        return null;
      }
    }

    // Greedy wrap first to get minimum line count
    const greedyLines = [];
    let current = words[0];
    for (let i = 1; i < words.length; i++) {
      const candidate = current + ' ' + words[i];
      if (ctx.measureText(candidate).width <= maxWidth) {
        current = candidate;
      } else {
        greedyLines.push(current);
        current = words[i];
      }
    }
    greedyLines.push(current);

    const targetLines = greedyLines.length;
    if (targetLines <= 1 || words.length <= 2) {
      return greedyLines;
    }

    // Dynamic programming to balance line widths for the exact minimum line count
    const n = words.length;
    const prefix = new Array(n);
    for (let i = 0; i < n; i++) {
      let line = '';
      prefix[i] = new Array(n).fill(Infinity);
      for (let j = i; j < n; j++) {
        line = j === i ? words[j] : line + ' ' + words[j];
        const w = ctx.measureText(line).width;
        if (w <= maxWidth) {
          prefix[i][j] = w;
        } else {
          break;
        }
      }
    }

    // dp[k][i] = min raggedness splitting words[0..i-1] into k lines
    const dp = Array.from({ length: targetLines + 1 }, () => new Array(n + 1).fill(Infinity));
    const split = Array.from({ length: targetLines + 1 }, () => new Array(n + 1).fill(-1));
    dp[0][0] = 0;

    for (let k = 1; k <= targetLines; k++) {
      for (let i = k; i <= n; i++) {
        for (let p = k - 1; p < i; p++) {
          const w = prefix[p][i - 1];
          if (w === Infinity || dp[k - 1][p] === Infinity) continue;
          const slack = maxWidth - w;
          const cost = dp[k - 1][p] + slack * slack;
          if (cost < dp[k][i]) {
            dp[k][i] = cost;
            split[k][i] = p;
          }
        }
      }
    }

    if (dp[targetLines][n] === Infinity) {
      return greedyLines;
    }

    const balanced = [];
    let idx = n;
    for (let k = targetLines; k >= 1; k--) {
      const prev = split[k][idx];
      balanced.unshift(words.slice(prev, idx).join(' '));
      idx = prev;
    }
    return balanced;
  }

  /**
   * Wrap multi-paragraph topic text into lines that fit maxWidth.
   * Returns null if any word cannot fit within maxWidth at current font.
   */
  function wrapTopicText(ctx, text, maxWidth) {
    const paragraphs = text.split(/\r?\n/);
    const allLines = [];
    for (let i = 0; i < paragraphs.length; i++) {
      const p = paragraphs[i].trim();
      if (!p) continue;
      const wrapped = wrapParagraph(ctx, p, maxWidth);
      if (!wrapped) return null;
      allLines.push(...wrapped);
    }
    return allLines;
  }

  /**
   * Calculate the optimal uppercase font size, wrapped lines, and vertical-center
   * placement inside the detected left free area.
   */
  function calculateTextLayout(ctx, rawTopic, rect, imageWidth, imageHeight, options = {}) {
    const uppercaseTopic = (rawTopic || '').trim().toUpperCase();
    const fontFamily = options.fontFamily || "'Montserrat', 'Poppins', 'Segoe UI', 'Arial Black', sans-serif";
    const fontWeight = options.fontWeight || '900';
    const align = options.align === 'left' ? 'left' : 'center';
    const lineHeightRatio = options.lineHeightRatio || 1.16;

    if (!uppercaseTopic) {
      return {
        text: '',
        lines: [],
        fontSize: 64,
        lineHeight: 64 * lineHeightRatio,
        blockHeight: 0,
        drawX: align === 'center' ? rect.x + rect.width / 2 : rect.x,
        blockTopY: imageHeight / 2,
        align,
        fontFamily,
        fontWeight
      };
    }

    const minFont = Math.max(18, Math.round(imageHeight * 0.025));
    const maxFont = Math.min(
      128,
      Math.round(rect.height * 0.28),
      Math.round(rect.width * 0.26)
    );

    let low = minFont;
    let high = Math.max(minFont, maxFont);
    let bestSize = minFont;
    let bestLines = null;

    while (low <= high) {
      const mid = Math.floor((low + high) / 2);
      ctx.font = `${fontWeight} ${mid}px ${fontFamily}`;
      const lines = wrapTopicText(ctx, uppercaseTopic, rect.width);

      if (lines && lines.length > 0) {
        const lineHeight = mid * lineHeightRatio;
        const blockHeight = (lines.length - 1) * lineHeight + mid;
        if (blockHeight <= rect.height) {
          bestSize = mid;
          bestLines = lines;
          low = mid + 1;
          continue;
        }
      }
      high = mid - 1;
    }

    // Fallback if even minFont overflows on an extremely long single unbroken token
    ctx.font = `${fontWeight} ${bestSize}px ${fontFamily}`;
    if (!bestLines) {
      const words = uppercaseTopic.split(/\s+/).filter(Boolean);
      bestLines = words.length ? words : [uppercaseTopic];
    }

    const lineHeight = bestSize * lineHeightRatio;
    const blockHeight = (bestLines.length - 1) * lineHeight + bestSize;

    // Align vertically to the left-center of the page, clamped inside the design-free rect
    const idealTopY = (imageHeight - blockHeight) / 2;
    const minTopY = rect.y;
    const maxTopY = Math.max(rect.y, rect.y + rect.height - blockHeight);
    const blockTopY = Math.max(minTopY, Math.min(maxTopY, idealTopY));

    const drawX = align === 'center' ? rect.x + rect.width / 2 : rect.x;

    return {
      text: uppercaseTopic,
      lines: bestLines,
      fontSize: bestSize,
      lineHeight,
      blockHeight,
      drawX,
      blockTopY,
      align,
      fontFamily,
      fontWeight
    };
  }

  /**
   * Render the thumbnail image + auto-fitted uppercase white topic onto a canvas.
   */
  function renderThumbnail(canvas, image, rawTopic, options = {}) {
    const width = image.width || image.naturalWidth;
    const height = image.height || image.naturalHeight;
    canvas.width = width;
    canvas.height = height;

    const ctx = canvas.getContext('2d');
    ctx.clearRect(0, 0, width, height);
    ctx.drawImage(image, 0, 0, width, height);

    const rect = options.cachedRect || detectLeftFreeArea(ctx, width, height);
    const layout = calculateTextLayout(ctx, rawTopic, rect, width, height, options);

    if (options.showSafeBox) {
      ctx.save();
      ctx.strokeStyle = 'rgba(56, 189, 248, 0.85)';
      ctx.fillStyle = 'rgba(56, 189, 248, 0.10)';
      ctx.lineWidth = 3;
      ctx.setLineDash([10, 6]);
      ctx.fillRect(rect.x, rect.y, rect.width, rect.height);
      ctx.strokeRect(rect.x, rect.y, rect.width, rect.height);
      ctx.restore();
    }

    if (layout.lines.length > 0) {
      ctx.save();
      ctx.font = `${layout.fontWeight} ${layout.fontSize}px ${layout.fontFamily}`;
      ctx.fillStyle = '#FFFFFF';
      ctx.textAlign = layout.align;
      ctx.textBaseline = 'top';
      ctx.shadowColor = 'rgba(0, 0, 0, 0.38)';
      ctx.shadowBlur = Math.max(8, Math.round(layout.fontSize * 0.16));
      ctx.shadowOffsetX = 0;
      ctx.shadowOffsetY = Math.max(2, Math.round(layout.fontSize * 0.06));

      for (let i = 0; i < layout.lines.length; i++) {
        const y = layout.blockTopY + i * layout.lineHeight;
        ctx.fillText(layout.lines[i], layout.drawX, y);
      }
      ctx.restore();
    }

    return {
      rect,
      layout,
      width,
      height
    };
  }

  /**
   * Format output JPG filename using uppercase topic name and YYYY-MM-DD local date.
   */
  function buildDownloadFilename(rawTopic, dateObj) {
    const d = dateObj || new Date();
    const yyyy = d.getFullYear();
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    const dateStr = `${yyyy}-${mm}-${dd}`;

    const cleanTopic = (rawTopic || 'THUMBNAIL')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '') || 'THUMBNAIL';

    return `${cleanTopic}_${dateStr}.jpg`;
  }

  return {
    detectLeftFreeArea,
    calculateTextLayout,
    renderThumbnail,
    buildDownloadFilename
  };
}));
