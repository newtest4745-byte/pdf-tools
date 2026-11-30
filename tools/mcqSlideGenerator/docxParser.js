const JSZip = require('jszip');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');

const EMU_PER_PT = 12700;

const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS_M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const NS_V = 'urn:schemas-microsoft-com:vml';

const MIME_BY_EXT = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  tif: 'image/tiff',
  tiff: 'image/tiff'
};

/**
 * Normalize dash and space quirks in text runs and math text nodes.
 * - Converts Unicode minus (\u2212) to ASCII hyphen-minus ('-')
 * - Converts non-breaking / thin / zero-width spaces to regular spaces
 * - Collapses repeated horizontal spaces while keeping single leading/trailing spaces intact
 */
function normalizeText(raw) {
  if (!raw) return '';
  return raw
    .replace(/\r/g, '')
    .replace(/\u2212/g, '-')
    .replace(/[\u00A0\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200A\u202F\u205F]/g, ' ')
    .replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u2064\u00AD\uFEFF]/g, '')
    .replace(/[ \t]+/g, ' ');
}

function getLocalName(node) {
  return node && (node.localName || (node.nodeName ? node.nodeName.split(':').pop() : ''));
}

function getAttr(el, localName, nsUri) {
  if (!el || typeof el.getAttribute !== 'function') return '';
  if (nsUri && typeof el.getAttributeNS === 'function') {
    const nsVal = el.getAttributeNS(nsUri, localName);
    if (nsVal) return nsVal;
  }
  if (el.attributes) {
    for (let i = 0; i < el.attributes.length; i++) {
      const attr = el.attributes[i];
      const attrLocal = attr.localName || attr.name.split(':').pop();
      if (attrLocal === localName && (!nsUri || !attr.namespaceURI || attr.namespaceURI === nsUri)) {
        return attr.value;
      }
    }
  }
  return '';
}

function findFirstByLocalName(root, targetLocalName) {
  if (!root || !root.childNodes) return null;
  for (let i = 0; i < root.childNodes.length; i++) {
    const child = root.childNodes[i];
    if (child.nodeType !== 1) continue;
    if (getLocalName(child) === targetLocalName) return child;
    const nested = findFirstByLocalName(child, targetLocalName);
    if (nested) return nested;
  }
  return null;
}

/**
 * Extract intrinsic pixel width & height from PNG, JPEG, GIF, BMP, or WebP buffers.
 */
function getImageDimensions(buffer) {
  if (!Buffer.isBuffer(buffer) || buffer.length < 12) return null;

  // PNG
  if (
    buffer.length >= 24 &&
    buffer[0] === 0x89 &&
    buffer[1] === 0x50 &&
    buffer[2] === 0x4e &&
    buffer[3] === 0x47
  ) {
    const width = buffer.readUInt32BE(16);
    const height = buffer.readUInt32BE(20);
    if (width > 0 && height > 0) return { width, height };
  }

  // GIF
  if (buffer.length >= 10 && buffer.toString('ascii', 0, 3) === 'GIF') {
    const width = buffer.readUInt16LE(6);
    const height = buffer.readUInt16LE(8);
    if (width > 0 && height > 0) return { width, height };
  }

  // BMP
  if (buffer.length >= 26 && buffer[0] === 0x42 && buffer[1] === 0x4d) {
    const width = Math.abs(buffer.readInt32LE(18));
    const height = Math.abs(buffer.readInt32LE(22));
    if (width > 0 && height > 0) return { width, height };
  }

  // JPEG
  if (buffer.length >= 4 && buffer[0] === 0xff && buffer[1] === 0xd8) {
    let offset = 2;
    while (offset + 4 < buffer.length) {
      if (buffer[offset] !== 0xff) {
        offset++;
        continue;
      }
      while (offset < buffer.length && buffer[offset] === 0xff) offset++;
      if (offset >= buffer.length) break;
      const marker = buffer[offset++];
      if (marker === 0xd8 || marker === 0xd9 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        continue;
      }
      if (offset + 2 > buffer.length) break;
      const segLen = buffer.readUInt16BE(offset);
      if (segLen < 2) break;
      const isSof =
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf);
      if (isSof && offset + 7 < buffer.length) {
        const height = buffer.readUInt16BE(offset + 3);
        const width = buffer.readUInt16BE(offset + 5);
        if (width > 0 && height > 0) return { width, height };
      }
      offset += segLen;
    }
  }

  // WebP
  if (
    buffer.length >= 30 &&
    buffer.toString('ascii', 0, 4) === 'RIFF' &&
    buffer.toString('ascii', 8, 12) === 'WEBP'
  ) {
    const chunk = buffer.toString('ascii', 12, 16);
    if (chunk === 'VP8X' && buffer.length >= 30) {
      const width = 1 + (buffer[24] | (buffer[25] << 8) | (buffer[26] << 16));
      const height = 1 + (buffer[27] | (buffer[28] << 8) | (buffer[29] << 16));
      return { width, height };
    }
    if (chunk === 'VP8 ' && buffer.length >= 30) {
      const width = buffer.readUInt16LE(26) & 0x3fff;
      const height = buffer.readUInt16LE(28) & 0x3fff;
      if (width > 0 && height > 0) return { width, height };
    }
    if (chunk === 'VP8L' && buffer.length >= 25) {
      const b0 = buffer[21];
      const b1 = buffer[22];
      const b2 = buffer[23];
      const b3 = buffer[24];
      const width = 1 + (b0 | ((b1 & 0x3f) << 8));
      const height = 1 + (((b1 & 0xc0) >> 6) | (b2 << 2) | ((b3 & 0x0f) << 10));
      return { width, height };
    }
  }

  return null;
}

/**
 * Normalize all <m:t> nodes inside an <m:oMath> subtree in-place before serializing.
 */
function normalizeOMathSubtree(node) {
  if (!node) return;
  if (node.nodeType === 1 && node.namespaceURI === NS_M && getLocalName(node) === 't') {
    for (let i = 0; i < node.childNodes.length; i++) {
      const ch = node.childNodes[i];
      if (ch.nodeType === 3 || ch.nodeType === 4) {
        ch.nodeValue = normalizeText(ch.nodeValue);
      }
    }
    return;
  }
  if (node.childNodes) {
    for (let i = 0; i < node.childNodes.length; i++) {
      normalizeOMathSubtree(node.childNodes[i]);
    }
  }
}

/**
 * Parse word/_rels/document.xml.rels to map rId -> zip path in .docx
 */
async function parseDocumentRels(zip) {
  const relMap = new Map();
  const relsFile = zip.file('word/_rels/document.xml.rels');
  if (!relsFile) return relMap;

  const relsXml = await relsFile.async('string');
  const doc = new DOMParser().parseFromString(relsXml, 'text/xml');
  const rels = doc.getElementsByTagName('Relationship');
  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i];
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    const targetMode = rel.getAttribute('TargetMode');
    if (!id || !target || targetMode === 'External') continue;

    let normalized;
    if (target.startsWith('/')) {
      normalized = target.slice(1);
    } else if (target.startsWith('../')) {
      normalized = target.replace(/^(\.\.\/)+/, '');
    } else {
      normalized = `word/${target}`;
    }
    relMap.set(id, normalized);
  }
  return relMap;
}

/**
 * Extract an image record from zip by rId and optional EMU extent.
 */
async function extractImageByRelId(zip, relMap, rId, extentCxEmu, extentCyEmu) {
  if (!rId || !relMap.has(rId)) return null;
  const zipPath = relMap.get(rId);
  const entry = zip.file(zipPath);
  if (!entry) return null;

  const buffer = await entry.async('nodebuffer');
  const rawExt = (zipPath.split('.').pop() || 'png').toLowerCase();
  const ext = MIME_BY_EXT[rawExt] ? rawExt : 'png';
  const dims = getImageDimensions(buffer);

  const extentWidthPt = extentCxEmu > 0 ? extentCxEmu / EMU_PER_PT : null;
  const extentHeightPt = extentCyEmu > 0 ? extentCyEmu / EMU_PER_PT : null;

  // Fallback to 96 DPI (0.75 pt/px) if Word extent is missing
  const natWidthPx = dims ? dims.width : (extentWidthPt ? Math.round(extentWidthPt / 0.75) : 200);
  const natHeightPx = dims ? dims.height : (extentHeightPt ? Math.round(extentHeightPt / 0.75) : 150);

  const widthPt = extentWidthPt || natWidthPx * 0.75;
  const heightPt = extentHeightPt || natHeightPx * 0.75;

  return {
    rId,
    sourcePath: zipPath,
    ext,
    contentType: MIME_BY_EXT[ext] || 'image/png',
    buffer,
    natWidthPx,
    natHeightPx,
    widthPt,
    heightPt
  };
}

/**
 * Coalesce adjacent text runs, normalize horizontal whitespace, and trim paragraph edges.
 */
function finalizeParagraphRuns(runs) {
  const merged = [];
  for (const run of runs) {
    if (run.type === 'text') {
      if (!run.text) continue;
      const prev = merged[merged.length - 1];
      if (prev && prev.type === 'text' && (prev.vertAlign || null) === (run.vertAlign || null)) {
        prev.text = normalizeText(prev.text + run.text);
      } else {
        merged.push({ ...run, text: normalizeText(run.text) });
      }
    } else {
      merged.push(run);
    }
  }

  // Trim leading spaces at start of paragraph
  while (merged.length > 0 && merged[0].type === 'text') {
    merged[0].text = merged[0].text.replace(/^ +/, '');
    if (!merged[0].text) {
      merged.shift();
    } else {
      break;
    }
  }

  // Trim trailing spaces at end of paragraph
  while (merged.length > 0 && merged[merged.length - 1].type === 'text') {
    const last = merged[merged.length - 1];
    last.text = last.text.replace(/ +$/, '');
    if (!last.text) {
      merged.pop();
    } else {
      break;
    }
  }

  return merged;
}

/**
 * Parse all paragraphs and embedded images inside a <w:tc> table cell in document order.
 */
async function parseTableCell(tcNode, zip, relMap, serializer) {
  const paragraphs = [];
  const images = [];

  // Collect <w:p> nodes inside <w:tc> (including inside <w:sdt>/<w:sdtContent>)
  const pNodes = [];
  function collectParagraphs(container) {
    if (!container || !container.childNodes) return;
    for (let i = 0; i < container.childNodes.length; i++) {
      const ch = container.childNodes[i];
      if (ch.nodeType !== 1) continue;
      const local = getLocalName(ch);
      if (ch.namespaceURI === NS_W && local === 'p') {
        pNodes.push(ch);
      } else if (local === 'sdt' || local === 'sdtContent') {
        collectParagraphs(ch);
      }
    }
  }
  collectParagraphs(tcNode);

  for (const pNode of pNodes) {
    let currentRuns = [];

    const flushParagraph = () => {
      const finalized = finalizeParagraphRuns(currentRuns);
      if (finalized.length > 0) {
        paragraphs.push({ runs: finalized });
      }
      currentRuns = [];
    };

    async function walkRunChildren(runNode, vertAlign) {
      if (!runNode || !runNode.childNodes) return;
      for (let i = 0; i < runNode.childNodes.length; i++) {
        const ch = runNode.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const local = getLocalName(ch);

        if (ch.namespaceURI === NS_MC && local === 'AlternateContent') {
          const choice = findFirstByLocalName(ch, 'Choice');
          const fallback = findFirstByLocalName(ch, 'Fallback');
          const chosen = choice || fallback;
          if (chosen) await walkRunChildren(chosen, vertAlign);
          continue;
        }

        if (ch.namespaceURI === NS_W && local === 't') {
          const txt = ch.textContent || '';
          if (txt) {
            currentRuns.push({ type: 'text', text: txt, vertAlign });
          }
        } else if (ch.namespaceURI === NS_W && local === 'noBreakHyphen') {
          currentRuns.push({ type: 'text', text: '-', vertAlign });
        } else if (ch.namespaceURI === NS_W && local === 'tab') {
          currentRuns.push({ type: 'text', text: ' ', vertAlign });
        } else if (ch.namespaceURI === NS_W && (local === 'br' || local === 'cr')) {
          flushParagraph();
        } else if (ch.namespaceURI === NS_W && local === 'drawing') {
          const blip = findFirstByLocalName(ch, 'blip');
          const rId = blip ? getAttr(blip, 'embed', NS_R) : '';
          const extent = findFirstByLocalName(ch, 'extent');
          const cx = extent ? parseInt(extent.getAttribute('cx') || '0', 10) : 0;
          const cy = extent ? parseInt(extent.getAttribute('cy') || '0', 10) : 0;
          const img = await extractImageByRelId(zip, relMap, rId, cx, cy);
          if (img) images.push(img);
        } else if (ch.namespaceURI === NS_W && local === 'pict') {
          const imagedata = findFirstByLocalName(ch, 'imagedata');
          const rId = imagedata ? (getAttr(imagedata, 'id', NS_R) || imagedata.getAttribute('r:id') || '') : '';
          const img = await extractImageByRelId(zip, relMap, rId, 0, 0);
          if (img) images.push(img);
        }
      }
    }

    async function walkParagraphChildren(container) {
      if (!container || !container.childNodes) return;
      for (let i = 0; i < container.childNodes.length; i++) {
        const ch = container.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const local = getLocalName(ch);

        // Skip deleted tracked changes or paragraph properties
        if (ch.namespaceURI === NS_W && (local === 'pPr' || local === 'del' || local === 'moveFrom')) {
          continue;
        }

        if (ch.namespaceURI === NS_MC && local === 'AlternateContent') {
          const choice = findFirstByLocalName(ch, 'Choice');
          const fallback = findFirstByLocalName(ch, 'Fallback');
          const chosen = choice || fallback;
          if (chosen) await walkParagraphChildren(chosen);
          continue;
        }

        if (ch.namespaceURI === NS_W && local === 'r') {
          let vertAlign = null;
          const rPr = findFirstByLocalName(ch, 'rPr');
          if (rPr) {
            const va = findFirstByLocalName(rPr, 'vertAlign');
            const val = va ? getAttr(va, 'val', NS_W) : '';
            if (val === 'superscript' || val === 'subscript') {
              vertAlign = val;
            }
          }
          await walkRunChildren(ch, vertAlign);
        } else if (ch.namespaceURI === NS_M && local === 'oMath') {
          const clone = ch.cloneNode(true);
          normalizeOMathSubtree(clone);
          currentRuns.push({
            type: 'math',
            ommlXml: serializer.serializeToString(clone)
          });
        } else if (ch.namespaceURI === NS_M && local === 'oMathPara') {
          for (let j = 0; j < ch.childNodes.length; j++) {
            const sub = ch.childNodes[j];
            if (sub.nodeType === 1 && sub.namespaceURI === NS_M && getLocalName(sub) === 'oMath') {
              const clone = sub.cloneNode(true);
              normalizeOMathSubtree(clone);
              currentRuns.push({
                type: 'math',
                ommlXml: serializer.serializeToString(clone)
              });
            }
          }
        } else if (
          local === 'hyperlink' ||
          local === 'ins' ||
          local === 'smartTag' ||
          local === 'sdt' ||
          local === 'sdtContent' ||
          local === 'fldSimple'
        ) {
          await walkParagraphChildren(ch);
        }
      }
    }

    await walkParagraphChildren(pNode);
    flushParagraph();
  }

  const hasContent = paragraphs.length > 0 || images.length > 0;
  return { paragraphs, images, hasContent };
}

function getCellPlainTextPreview(cell) {
  return cell.paragraphs
    .map((p) => p.runs.map((r) => (r.type === 'text' ? r.text : '[MATH]')).join(''))
    .join(' ')
    .trim();
}

function isHeaderRow(cells) {
  if (cells.length < 5) return false;
  const col0 = getCellPlainTextPreview(cells[0]).toLowerCase().trim();
  const col1 = getCellPlainTextPreview(cells[1]).toLowerCase().trim();
  const col2 = getCellPlainTextPreview(cells[2]).toLowerCase().trim();

  const looksLikeQuestionHeader =
    /^(?:q(?:ues(?:tion)?)?s?\.?(?:\s*(?:no\.?|text))?|s\.?\s*no\.?|sr\.?\s*no\.?)$/.test(col0);
  const looksLikeOptionHeader =
    /^(?:opt(?:ion)?s?(?:\s*[a-e1-5])?|[a1])$/.test(col1) &&
    /^(?:opt(?:ion)?s?(?:\s*[a-e1-5])?|[b2])$/.test(col2);

  return looksLikeQuestionHeader && looksLikeOptionHeader;
}

/**
 * Strip a regex prefix from the start of the first text run in a cell's paragraphs,
 * and prepend a canonical prefix (e.g. "1. " or "A) ").
 */
function applyLeadingPrefix(paragraphs, stripRegex, newPrefix) {
  const cloned = paragraphs.map((p) => ({
    runs: p.runs.map((r) => ({ ...r }))
  }));

  if (cloned.length > 0 && cloned[0].runs.length > 0 && cloned[0].runs[0].type === 'text') {
    let firstText = cloned[0].runs[0].text;
    firstText = firstText.replace(stripRegex, '').replace(/^ +/, '');
    if (firstText) {
      cloned[0].runs[0].text = firstText;
    } else {
      cloned[0].runs.shift();
      if (cloned[0].runs.length === 0) {
        cloned.shift();
      }
    }
  }

  if (newPrefix) {
    if (cloned.length === 0) {
      cloned.push({ runs: [{ type: 'text', text: newPrefix.trimEnd(), vertAlign: null }] });
    } else if (cloned[0].runs.length > 0 && cloned[0].runs[0].type === 'text' && !cloned[0].runs[0].vertAlign) {
      cloned[0].runs[0].text = newPrefix + cloned[0].runs[0].text;
    } else {
      cloned[0].runs.unshift({ type: 'text', text: newPrefix, vertAlign: null });
    }
  }

  return cloned;
}

const QUESTION_NUMBER_STRIP_RE = /^\s*(?:Q(?:ues(?:tion)?)?\.?\s*\d+\s*[\.\):\-]?|\(\s*\d+\s*\)|\d+\s*[\.\):])\s*/i;
const OPTION_PREFIX_STRIP_RE = /^\s*(?:\(\s*[a-eA-E1-5]\s*\)|[a-eA-E1-5]\s*[\.\)])\s*/;

/**
 * Parse a .docx question bank containing a 5-column or 6-column table.
 *
 * @param {Buffer} docxBuffer
 * @returns {Promise<{ questions: Array, stats: { tablesFound: number, rowsExtracted: number } }>}
 */
async function parseDocxQuestionBank(docxBuffer) {
  if (!Buffer.isBuffer(docxBuffer) || docxBuffer.length === 0) {
    throw new Error('Uploaded .docx file is empty.');
  }

  let zip;
  try {
    zip = await JSZip.loadAsync(docxBuffer);
  } catch (err) {
    throw new Error(`Invalid .docx archive: ${err.message}`);
  }

  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    throw new Error('Invalid .docx file: word/document.xml not found.');
  }

  const docXml = await docEntry.async('string');
  const doc = new DOMParser().parseFromString(docXml, 'text/xml');
  const serializer = new XMLSerializer();
  const relMap = await parseDocumentRels(zip);

  const body = findFirstByLocalName(doc.documentElement, 'body') || doc.documentElement;
  const tables = [];
  for (let i = 0; i < body.childNodes.length; i++) {
    const ch = body.childNodes[i];
    if (ch.nodeType === 1 && ch.namespaceURI === NS_W && getLocalName(ch) === 'tbl') {
      tables.push(ch);
    }
  }

  if (tables.length === 0) {
    throw new Error('No tables found in the uploaded .docx file. Expected a 5-column or 6-column question table.');
  }

  const questions = [];
  let candidateTables = 0;

  for (const tbl of tables) {
    const rows = [];
    for (let i = 0; i < tbl.childNodes.length; i++) {
      const ch = tbl.childNodes[i];
      if (ch.nodeType === 1 && ch.namespaceURI === NS_W && getLocalName(ch) === 'tr') {
        rows.push(ch);
      }
    }
    if (rows.length === 0) continue;

    // Check whether this table is a 5- or 6-column table
    let maxCols = 0;
    const rowCellsList = [];
    for (const tr of rows) {
      const tcs = [];
      for (let j = 0; j < tr.childNodes.length; j++) {
        const ch = tr.childNodes[j];
        if (ch.nodeType === 1 && ch.namespaceURI === NS_W && getLocalName(ch) === 'tc') {
          tcs.push(ch);
        }
      }
      if (tcs.length > maxCols) maxCols = tcs.length;
      rowCellsList.push(tcs);
    }

    if (maxCols < 5) continue;
    candidateTables++;

    for (let rIdx = 0; rIdx < rowCellsList.length; rIdx++) {
      const tcs = rowCellsList[rIdx];
      if (tcs.length < 5) continue; // skip merged banner rows

      const parsedCells = [];
      const colLimit = Math.min(tcs.length, 6);
      for (let c = 0; c < colLimit; c++) {
        parsedCells.push(await parseTableCell(tcs[c], zip, relMap, serializer));
      }

      if (rIdx === 0 && isHeaderRow(parsedCells)) {
        continue;
      }

      const qCell = parsedCells[0];
      const optCells = parsedCells.slice(1, 5);
      const opt5Cell = parsedCells.length >= 6 && parsedCells[5].hasContent ? parsedCells[5] : null;

      // Skip blank rows
      if (!qCell.hasContent && optCells.every((o) => !o.hasContent) && !opt5Cell) {
        continue;
      }
      if (!qCell.hasContent) {
        continue;
      }

      const allOptions = opt5Cell ? [...optCells, opt5Cell] : optCells;
      const hasImageOptions = allOptions.some((o) => o.images.length > 0);

      questions.push({
        question: qCell,
        options: allOptions,
        hasImageOptions
      });
    }
  }

  if (candidateTables === 0) {
    throw new Error('No 5-column or 6-column question table found in the uploaded .docx file.');
  }

  if (questions.length === 0) {
    throw new Error('No valid question rows found in the .docx question table.');
  }

  return {
    questions,
    stats: {
      tablesFound: candidateTables,
      rowsExtracted: questions.length
    }
  };
}

module.exports = {
  parseDocxQuestionBank,
  applyLeadingPrefix,
  normalizeText,
  getImageDimensions,
  MIME_BY_EXT,
  QUESTION_NUMBER_STRIP_RE,
  OPTION_PREFIX_STRIP_RE
};
