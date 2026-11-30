const JSZip = require('jszip');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const {
  parseThemeColorMap,
  resolveColorNode,
  extractRPrVisualStyle,
  extractTemplateDecor
} = require('./previewHelper');
const { buildThumbnailSlideXml } = require('./pptxBuilder');

const EMU_PER_PT = 12700;
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_XML = 'http://www.w3.org/XML/1998/namespace';
const NS_REL_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_TYPE_SLIDE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
const REL_TYPE_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const CT_SLIDE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';

function localName(node) {
  return node && (node.localName || (node.nodeName ? node.nodeName.split(':').pop() : ''));
}

function findDirectChild(parent, targetLocal) {
  if (!parent || !parent.childNodes) return null;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const ch = parent.childNodes[i];
    if (ch.nodeType === 1 && localName(ch) === targetLocal) return ch;
  }
  return null;
}

function findDirectChildren(parent, targetLocal) {
  const res = [];
  if (!parent || !parent.childNodes) return res;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const ch = parent.childNodes[i];
    if (ch.nodeType === 1 && localName(ch) === targetLocal) res.push(ch);
  }
  return res;
}

function normalizeZipPath(baseDir, target) {
  if (!target) return '';
  if (target.startsWith('/')) return target.slice(1);
  const parts = (baseDir ? baseDir.split('/') : []).concat(target.split('/'));
  const stack = [];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') stack.pop();
    else stack.push(part);
  }
  return stack.join('/');
}

function getRelIdAttr(node) {
  return node.getAttributeNS(NS_R, 'id') || node.getAttribute('r:id') || '';
}

function extractParagraphPlainText(pNode) {
  const parts = [];
  const children = pNode.childNodes || [];
  for (let i = 0; i < children.length; i++) {
    const ch = children[i];
    if (ch.nodeType !== 1) continue;
    const ln = localName(ch);
    if (ln === 'r' || ln === 'fld') {
      const tNodes = ch.getElementsByTagNameNS(NS_A, 't');
      for (let j = 0; j < tNodes.length; j++) {
        parts.push(tNodes[j].textContent || '');
      }
    } else if (ln === 'br') {
      parts.push('\n');
    } else if (ln === 'm') {
      parts.push(ch.textContent || '');
    }
  }
  return parts.join('');
}

function extractShapeBoundsPt(spNode) {
  const spPr = findDirectChild(spNode, 'spPr');
  const xfrm = spPr ? findDirectChild(spPr, 'xfrm') : null;
  if (!xfrm) return null;
  const off = findDirectChild(xfrm, 'off');
  const ext = findDirectChild(xfrm, 'ext');
  if (!off || !ext) return null;
  return {
    leftPt: parseInt(off.getAttribute('x') || '0', 10) / EMU_PER_PT,
    topPt: parseInt(off.getAttribute('y') || '0', 10) / EMU_PER_PT,
    widthPt: parseInt(ext.getAttribute('cx') || '0', 10) / EMU_PER_PT,
    heightPt: parseInt(ext.getAttribute('cy') || '0', 10) / EMU_PER_PT
  };
}

function getMaxShapeIdOnSlide(slideDoc) {
  let maxId = 1;
  const nodes = slideDoc.getElementsByTagName('*');
  for (let i = 0; i < nodes.length; i++) {
    if (localName(nodes[i]) === 'cNvPr') {
      const v = parseInt(nodes[i].getAttribute('id') || '0', 10);
      if (Number.isFinite(v) && v > maxId) maxId = v;
    }
  }
  return maxId;
}

/**
 * Extract editable metadata, slide decor, and every text box for all slides in a .pptx template.
 */
async function inspectEditableTemplate(pptxBuffer) {
  if (!Buffer.isBuffer(pptxBuffer) || pptxBuffer.length === 0) {
    throw new Error('Template .pptx buffer is empty.');
  }
  const zip = await JSZip.loadAsync(pptxBuffer);
  const parser = new DOMParser();

  const presEntry = zip.file('ppt/presentation.xml');
  const presRelsEntry = zip.file('ppt/_rels/presentation.xml.rels');
  if (!presEntry || !presRelsEntry) {
    throw new Error('Invalid .pptx structure: missing presentation.xml or presentation.xml.rels.');
  }

  const presDoc = parser.parseFromString(await presEntry.async('string'), 'text/xml');
  const presRelsDoc = parser.parseFromString(await presRelsEntry.async('string'), 'text/xml');
  const sldSz = findFirstDescendantSafe(presDoc.documentElement, 'sldSz');
  const slideWidthPt = sldSz ? parseInt(sldSz.getAttribute('cx') || '0', 10) / EMU_PER_PT : 960;
  const slideHeightPt = sldSz ? parseInt(sldSz.getAttribute('cy') || '0', 10) / EMU_PER_PT : 540;

  const sldIdLst = findFirstDescendantSafe(presDoc.documentElement, 'sldIdLst');
  const sldIds = sldIdLst ? findDirectChildren(sldIdLst, 'sldId') : [];

  const relMap = new Map();
  for (const rel of findDirectChildren(presRelsDoc.documentElement, 'Relationship')) {
    relMap.set(rel.getAttribute('Id') || '', normalizeZipPath('ppt', rel.getAttribute('Target')));
  }

  const themeMap = await parseThemeColorMap(zip);
  const assets = new Map();
  let assetSeq = 0;
  const registerAsset = (buffer, contentType) => {
    const key = `te_${++assetSeq}`;
    assets.set(key, { buffer, contentType });
    return key;
  };

  const slides = [];
  for (let idx = 0; idx < sldIds.length; idx++) {
    const rId = getRelIdAttr(sldIds[idx]);
    const slidePath = relMap.get(rId);
    let decor = { backgroundColor: '#FFFFFF', backgroundImageKey: null, decorElements: [] };
    const textBoxes = [];

    if (slidePath && zip.file(slidePath)) {
      const slideXml = await zip.file(slidePath).async('string');
      const baseName = slidePath.split('/').pop();
      const relsPath = `ppt/slides/_rels/${baseName}.rels`;
      const slideRelsXml = zip.file(relsPath) ? await zip.file(relsPath).async('string') : '';

      decor = await extractTemplateDecor(zip, slideXml, slideRelsXml, themeMap, registerAsset);

      const slideDoc = parser.parseFromString(slideXml, 'text/xml');
      const spTree = findFirstDescendantSafe(slideDoc.documentElement, 'spTree');
      if (spTree) {
        const spNodes = findDirectChildren(spTree, 'sp');
        spNodes.forEach((sp, spIndex) => {
          const nvSpPr = findDirectChild(sp, 'nvSpPr');
          const cNvPr = nvSpPr ? findDirectChild(nvSpPr, 'cNvPr') : null;
          const cNvSpPr = nvSpPr ? findDirectChild(nvSpPr, 'cNvSpPr') : null;
          const shapeName = cNvPr ? cNvPr.getAttribute('name') || `Shape ${spIndex + 1}` : `Shape ${spIndex + 1}`;
          const isTxBoxAttr = cNvSpPr && cNvSpPr.getAttribute('txBox') === '1';

          const txBody = findDirectChild(sp, 'txBody');
          if (!txBody) return;

          const bounds = extractShapeBoundsPt(sp);
          if (!bounds || bounds.widthPt <= 0 || bounds.heightPt <= 0) return;

          const paras = findDirectChildren(txBody, 'p');
          const paraTexts = paras.map(extractParagraphPlainText);
          const fullText = paraTexts.join('\n');
          const isMcqShape = /^MCQ_(Question|Option\d)$/i.test(shapeName);

          if (!fullText.trim() && !isMcqShape && !isTxBoxAttr && !/text|title|sub/i.test(shapeName)) {
            return;
          }

          let firstRPr = null;
          let firstPPr = null;
          for (const p of paras) {
            if (!firstPPr) firstPPr = findDirectChild(p, 'pPr');
            const firstR = findDirectChild(p, 'r');
            if (firstR) {
              firstRPr = findDirectChild(firstR, 'rPr');
              if (firstRPr) break;
            }
            if (!firstRPr) {
              firstRPr = findDirectChild(p, 'endParaRPr');
            }
          }

          const style = extractRPrVisualStyle(firstRPr, firstPPr, themeMap);
          const uAttr = firstRPr ? firstRPr.getAttribute('u') : null;
          style.underline = Boolean(uAttr && uAttr !== 'none');

          const spPr = findDirectChild(sp, 'spPr');
          const spSolidFill = spPr ? findDirectChild(spPr, 'solidFill') : null;
          const fillColor = spSolidFill ? resolveColorNode(spSolidFill, themeMap, null) : null;

          textBoxes.push({
            spIndex,
            shapeName,
            leftPt: Number(bounds.leftPt.toFixed(1)),
            topPt: Number(bounds.topPt.toFixed(1)),
            widthPt: Number(bounds.widthPt.toFixed(1)),
            heightPt: Number(bounds.heightPt.toFixed(1)),
            style,
            fillColor,
            text: fullText,
            isMcqShape
          });
        });
      }
    }

    slides.push({
      sourceKind: 'original',
      sourceSlideIndex: idx,
      slideNumber: idx + 1,
      slideWidthPt,
      slideHeightPt,
      decor,
      textBoxes
    });
  }

  return {
    totalSlides: slides.length,
    slideWidthPt,
    slideHeightPt,
    slides,
    assets
  };
}

function findFirstDescendantSafe(root, targetLocal) {
  if (!root || !root.childNodes) return null;
  for (let i = 0; i < root.childNodes.length; i++) {
    const ch = root.childNodes[i];
    if (ch.nodeType !== 1) continue;
    if (localName(ch) === targetLocal) return ch;
    const nested = findFirstDescendantSafe(ch, targetLocal);
    if (nested) return nested;
  }
  return null;
}

function normalizeHex(hex) {
  const clean = String(hex || '').replace(/[^a-fA-F0-9]/g, '').toUpperCase();
  if (/^[A-F0-9]{6}$/.test(clean)) return clean;
  if (/^[A-F0-9]{3}$/.test(clean)) {
    return clean
      .split('')
      .map((c) => c + c)
      .join('');
  }
  return null;
}

function setNodeHexSolidFill(slideDoc, rPrNode, hex6) {
  const val = normalizeHex(hex6);
  if (!val) return;
  for (const tag of ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']) {
    for (const ch of findDirectChildren(rPrNode, tag)) {
      rPrNode.removeChild(ch);
    }
  }
  const fill = slideDoc.createElementNS(NS_A, 'a:solidFill');
  const srgb = slideDoc.createElementNS(NS_A, 'a:srgbClr');
  srgb.setAttribute('val', val);
  fill.appendChild(srgb);

  // Maintain DrawingML child order in <a:rPr>: <a:ln> -> <a:solidFill> -> <a:effectLst> -> <a:latin>...
  let anchor = null;
  for (let i = 0; i < rPrNode.childNodes.length; i++) {
    const ch = rPrNode.childNodes[i];
    if (ch.nodeType !== 1) continue;
    if (['effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym'].includes(localName(ch))) {
      anchor = ch;
      break;
    }
  }
  if (anchor) rPrNode.insertBefore(fill, anchor);
  else rPrNode.appendChild(fill);
}

function setNodeFontFamily(slideDoc, rPrNode, fontFamily) {
  const clean = String(fontFamily || '').trim();
  if (!clean) return;
  for (const tag of ['latin', 'ea', 'cs']) {
    let el = findDirectChild(rPrNode, tag);
    if (!el) {
      el = slideDoc.createElementNS(NS_A, `a:${tag}`);
      const extLst = findDirectChild(rPrNode, 'extLst');
      if (extLst) rPrNode.insertBefore(el, extLst);
      else rPrNode.appendChild(el);
    }
    el.setAttribute('typeface', clean);
  }
}

function applyFormattingToRPr(slideDoc, rPrNode, edit) {
  if (!rPrNode || !edit || typeof edit !== 'object') return;
  if (Number.isFinite(Number(edit.fontSizePt)) && Number(edit.fontSizePt) >= 6) {
    rPrNode.setAttribute('sz', String(Math.round(Number(edit.fontSizePt) * 100)));
  }
  if (typeof edit.bold === 'boolean') {
    rPrNode.setAttribute('b', edit.bold ? '1' : '0');
  }
  if (typeof edit.italic === 'boolean') {
    rPrNode.setAttribute('i', edit.italic ? '1' : '0');
  }
  if (typeof edit.underline === 'boolean') {
    rPrNode.setAttribute('u', edit.underline ? 'sng' : 'none');
  }
  if (edit.color) {
    setNodeHexSolidFill(slideDoc, rPrNode, edit.color);
  }
  if (edit.fontFamily) {
    setNodeFontFamily(slideDoc, rPrNode, edit.fontFamily);
  }
}

function applySpPrGeometryAndFill(slideDoc, spNode, edit) {
  if (!spNode || !edit || typeof edit !== 'object') return;
  let spPr = findDirectChild(spNode, 'spPr');
  if (!spPr) {
    spPr = slideDoc.createElementNS(NS_P, 'p:spPr');
    const txBody = findDirectChild(spNode, 'txBody');
    if (txBody) spNode.insertBefore(spPr, txBody);
    else spNode.appendChild(spPr);
  }

  const hasGeom =
    Number.isFinite(Number(edit.leftPt)) ||
    Number.isFinite(Number(edit.topPt)) ||
    Number.isFinite(Number(edit.widthPt)) ||
    Number.isFinite(Number(edit.heightPt));

  if (hasGeom) {
    let xfrm = findDirectChild(spPr, 'xfrm');
    if (!xfrm) {
      xfrm = slideDoc.createElementNS(NS_A, 'a:xfrm');
      spPr.insertBefore(xfrm, spPr.firstChild);
    }
    let off = findDirectChild(xfrm, 'off');
    if (!off) {
      off = slideDoc.createElementNS(NS_A, 'a:off');
      xfrm.insertBefore(off, xfrm.firstChild);
    }
    let ext = findDirectChild(xfrm, 'ext');
    if (!ext) {
      ext = slideDoc.createElementNS(NS_A, 'a:ext');
      xfrm.appendChild(ext);
    }
    if (Number.isFinite(Number(edit.leftPt))) {
      off.setAttribute('x', String(Math.round(Number(edit.leftPt) * EMU_PER_PT)));
    }
    if (Number.isFinite(Number(edit.topPt))) {
      off.setAttribute('y', String(Math.round(Number(edit.topPt) * EMU_PER_PT)));
    }
    if (Number.isFinite(Number(edit.widthPt)) && Number(edit.widthPt) > 0) {
      ext.setAttribute('cx', String(Math.round(Number(edit.widthPt) * EMU_PER_PT)));
    }
    if (Number.isFinite(Number(edit.heightPt)) && Number(edit.heightPt) > 0) {
      ext.setAttribute('cy', String(Math.round(Number(edit.heightPt) * EMU_PER_PT)));
    }
  }

  if (edit.fillColor !== undefined) {
    for (const tag of ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']) {
      for (const ch of findDirectChildren(spPr, tag)) {
        spPr.removeChild(ch);
      }
    }
    let fillEl = null;
    if (edit.fillColor === 'none' || edit.fillColor === null || edit.fillColor === '') {
      fillEl = slideDoc.createElementNS(NS_A, 'a:noFill');
    } else {
      const hex6 = normalizeHex(edit.fillColor);
      if (hex6) {
        fillEl = slideDoc.createElementNS(NS_A, 'a:solidFill');
        const rgb = slideDoc.createElementNS(NS_A, 'a:srgbClr');
        rgb.setAttribute('val', hex6);
        fillEl.appendChild(rgb);
      }
    }
    if (fillEl) {
      // Insert fill after xfrm & geometry, before ln/effectLst/scene3d
      let anchor = null;
      for (let i = 0; i < spPr.childNodes.length; i++) {
        const ch = spPr.childNodes[i];
        if (ch.nodeType !== 1) continue;
        if (['ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(localName(ch))) {
          anchor = ch;
          break;
        }
      }
      if (anchor) spPr.insertBefore(fillEl, anchor);
      else spPr.appendChild(fillEl);
    }
  }
}

/**
 * Update a <p:sp>'s text, typography, alignment, fill color, and position/size while preserving untouched style.
 */
function applyTextEditToShapeNode(slideDoc, spNode, editInput) {
  const edit = typeof editInput === 'object' && editInput !== null ? editInput : { text: editInput };
  applySpPrGeometryAndFill(slideDoc, spNode, edit);

  let txBody = findDirectChild(spNode, 'txBody');
  if (!txBody) {
    txBody = slideDoc.createElementNS(NS_P, 'p:txBody');
    const bodyPr = slideDoc.createElementNS(NS_A, 'a:bodyPr');
    const lstStyle = slideDoc.createElementNS(NS_A, 'a:lstStyle');
    txBody.appendChild(bodyPr);
    txBody.appendChild(lstStyle);
    spNode.appendChild(txBody);
  }

  const algnCode =
    edit.align === 'center'
      ? 'ctr'
      : edit.align === 'right'
        ? 'r'
        : edit.align === 'justify'
          ? 'just'
          : edit.align === 'left'
            ? 'l'
            : null;

  const origParas = findDirectChildren(txBody, 'p');
  const templates = origParas.map((p) => {
    const pPr = findDirectChild(p, 'pPr');
    const r = findDirectChild(p, 'r');
    const rPr = r ? findDirectChild(r, 'rPr') : null;
    const endParaRPr = findDirectChild(p, 'endParaRPr');
    return {
      pPr: pPr ? pPr.cloneNode(true) : null,
      rPr: rPr ? rPr.cloneNode(true) : endParaRPr ? renameRPrTag(slideDoc, endParaRPr, 'a:rPr') : null,
      endParaRPr: endParaRPr ? endParaRPr.cloneNode(true) : null
    };
  });

  for (const oldP of origParas) {
    txBody.removeChild(oldP);
  }

  const lines = String(edit.text ?? '').split(/\r?\n/);
  lines.forEach((line, idx) => {
    const tpl = templates.length > 0 ? templates[Math.min(idx, templates.length - 1)] : null;
    const pEl = slideDoc.createElementNS(NS_A, 'a:p');

    let pPr = tpl && tpl.pPr ? tpl.pPr.cloneNode(true) : null;
    if (!pPr && algnCode) {
      pPr = slideDoc.createElementNS(NS_A, 'a:pPr');
    }
    if (pPr && algnCode) {
      pPr.setAttribute('algn', algnCode);
    }
    if (pPr) pEl.appendChild(pPr);

    if (line.length > 0) {
      const rEl = slideDoc.createElementNS(NS_A, 'a:r');
      const rPr =
        tpl && tpl.rPr
          ? tpl.rPr.cloneNode(true)
          : (() => {
              const d = slideDoc.createElementNS(NS_A, 'a:rPr');
              d.setAttribute('lang', 'en-US');
              return d;
            })();
      applyFormattingToRPr(slideDoc, rPr, edit);
      rEl.appendChild(rPr);

      const tEl = slideDoc.createElementNS(NS_A, 'a:t');
      if (/^\s|\s$/.test(line)) {
        tEl.setAttributeNS(NS_XML, 'xml:space', 'preserve');
      }
      tEl.appendChild(slideDoc.createTextNode(line));
      rEl.appendChild(tEl);
      pEl.appendChild(rEl);
    }

    const endPr =
      tpl && tpl.endParaRPr
        ? tpl.endParaRPr.cloneNode(true)
        : tpl && tpl.rPr
          ? renameRPrTag(slideDoc, tpl.rPr, 'a:endParaRPr')
          : (() => {
              const d = slideDoc.createElementNS(NS_A, 'a:endParaRPr');
              d.setAttribute('lang', 'en-US');
              return d;
            })();
    applyFormattingToRPr(slideDoc, endPr, edit);
    pEl.appendChild(endPr);

    txBody.appendChild(pEl);
  });
}

function renameRPrTag(slideDoc, srcNode, targetTagName) {
  const dst = slideDoc.createElementNS(NS_A, targetTagName);
  if (srcNode.attributes) {
    for (let i = 0; i < srcNode.attributes.length; i++) {
      const a = srcNode.attributes[i];
      dst.setAttribute(a.name, a.value);
    }
  }
  for (const ch of Array.from(srcNode.childNodes || [])) {
    dst.appendChild(ch.cloneNode(true));
  }
  return dst;
}

function buildEditableTitleShape(slideDoc, shapeId, shapeName, leftPt, topPt, widthPt, heightPt, text) {
  const offX = Math.round(leftPt * EMU_PER_PT);
  const offY = Math.round(topPt * EMU_PER_PT);
  const extCx = Math.round(widthPt * EMU_PER_PT);
  const extCy = Math.round(heightPt * EMU_PER_PT);

  const sp = slideDoc.createElementNS(NS_P, 'p:sp');
  sp.innerHTML = '';

  const nvSpPr = slideDoc.createElementNS(NS_P, 'p:nvSpPr');
  const cNvPr = slideDoc.createElementNS(NS_P, 'p:cNvPr');
  cNvPr.setAttribute('id', String(shapeId));
  cNvPr.setAttribute('name', shapeName);
  const cNvSpPr = slideDoc.createElementNS(NS_P, 'p:cNvSpPr');
  cNvSpPr.setAttribute('txBox', '1');
  const nvPr = slideDoc.createElementNS(NS_P, 'p:nvPr');
  nvSpPr.appendChild(cNvPr);
  nvSpPr.appendChild(cNvSpPr);
  nvSpPr.appendChild(nvPr);

  const spPr = slideDoc.createElementNS(NS_P, 'p:spPr');
  const xfrm = slideDoc.createElementNS(NS_A, 'a:xfrm');
  const off = slideDoc.createElementNS(NS_A, 'a:off');
  off.setAttribute('x', String(offX));
  off.setAttribute('y', String(offY));
  const ext = slideDoc.createElementNS(NS_A, 'a:ext');
  ext.setAttribute('cx', String(extCx));
  ext.setAttribute('cy', String(extCy));
  xfrm.appendChild(off);
  xfrm.appendChild(ext);
  const prstGeom = slideDoc.createElementNS(NS_A, 'a:prstGeom');
  prstGeom.setAttribute('prst', 'rect');
  prstGeom.appendChild(slideDoc.createElementNS(NS_A, 'a:avLst'));
  spPr.appendChild(xfrm);
  spPr.appendChild(prstGeom);
  spPr.appendChild(slideDoc.createElementNS(NS_A, 'a:noFill'));

  const txBody = slideDoc.createElementNS(NS_P, 'p:txBody');
  const bodyPr = slideDoc.createElementNS(NS_A, 'a:bodyPr');
  bodyPr.setAttribute('wrap', 'square');
  bodyPr.setAttribute('anchor', 'ctr');
  txBody.appendChild(bodyPr);
  txBody.appendChild(slideDoc.createElementNS(NS_A, 'a:lstStyle'));

  const pEl = slideDoc.createElementNS(NS_A, 'a:p');
  const pPr = slideDoc.createElementNS(NS_A, 'a:pPr');
  pPr.setAttribute('algn', 'ctr');
  pEl.appendChild(pPr);

  const lines = String(text || 'Slide Title').split(/\r?\n/);
  const rPr = slideDoc.createElementNS(NS_A, 'a:rPr');
  rPr.setAttribute('lang', 'en-US');
  rPr.setAttribute('sz', '3600');
  rPr.setAttribute('b', '1');
  const fill = slideDoc.createElementNS(NS_A, 'a:solidFill');
  const rgb = slideDoc.createElementNS(NS_A, 'a:srgbClr');
  rgb.setAttribute('val', 'FFFFFF');
  fill.appendChild(rgb);
  rPr.appendChild(fill);
  const latin = slideDoc.createElementNS(NS_A, 'a:latin');
  latin.setAttribute('typeface', 'Cambria');
  rPr.appendChild(latin);

  if (lines[0]) {
    const rEl = slideDoc.createElementNS(NS_A, 'a:r');
    rEl.appendChild(rPr.cloneNode(true));
    const tEl = slideDoc.createElementNS(NS_A, 'a:t');
    tEl.appendChild(slideDoc.createTextNode(lines[0]));
    rEl.appendChild(tEl);
    pEl.appendChild(rEl);
  }
  txBody.appendChild(pEl);

  sp.appendChild(nvSpPr);
  sp.appendChild(spPr);
  sp.appendChild(txBody);
  applyTextEditToShapeNode(slideDoc, sp, text || 'Slide Title');
  return sp;
}

/**
 * Rebuild a .pptx template applying slide additions, duplicates, removals, reordering, and textbox edits.
 */
async function applyTemplateEdits(pptxBuffer, slideOps) {
  if (!Buffer.isBuffer(pptxBuffer) || pptxBuffer.length === 0) {
    throw new Error('Template .pptx buffer is empty.');
  }
  if (!Array.isArray(slideOps) || slideOps.length === 0) {
    throw new Error('Template must contain at least 1 slide.');
  }

  const zip = await JSZip.loadAsync(pptxBuffer);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const presEntry = zip.file('ppt/presentation.xml');
  const presRelsEntry = zip.file('ppt/_rels/presentation.xml.rels');
  const ctEntry = zip.file('[Content_Types].xml');
  if (!presEntry || !presRelsEntry || !ctEntry) {
    throw new Error('Invalid .pptx structure.');
  }

  const presDoc = parser.parseFromString(await presEntry.async('string'), 'text/xml');
  const presRelsDoc = parser.parseFromString(await presRelsEntry.async('string'), 'text/xml');
  const ctDoc = parser.parseFromString(await ctEntry.async('string'), 'text/xml');

  const sldSz = findFirstDescendantSafe(presDoc.documentElement, 'sldSz');
  const slideWidthPt = sldSz ? parseInt(sldSz.getAttribute('cx') || '0', 10) / EMU_PER_PT : 960;
  const slideHeightPt = sldSz ? parseInt(sldSz.getAttribute('cy') || '0', 10) / EMU_PER_PT : 540;

  const sldIdLst = findFirstDescendantSafe(presDoc.documentElement, 'sldIdLst');
  if (!sldIdLst) throw new Error('Missing sldIdLst in presentation.xml.');
  const origSldIds = findDirectChildren(sldIdLst, 'sldId');

  const relTargetById = new Map();
  let maxPresRelNum = 0;
  for (const rel of findDirectChildren(presRelsDoc.documentElement, 'Relationship')) {
    const id = rel.getAttribute('Id') || '';
    const m = /^rId(\d+)$/.exec(id);
    if (m) maxPresRelNum = Math.max(maxPresRelNum, parseInt(m[1], 10));
    relTargetById.set(id, normalizeZipPath('ppt', rel.getAttribute('Target')));
  }

  // Snapshot original slides before replacing slide files cleanly
  const origSlides = [];
  for (const sldIdNode of origSldIds) {
    const rId = getRelIdAttr(sldIdNode);
    const slidePath = relTargetById.get(rId);
    if (!slidePath || !zip.file(slidePath)) continue;
    const baseName = slidePath.split('/').pop();
    const relsPath = `ppt/slides/_rels/${baseName}.rels`;
    origSlides.push({
      xml: await zip.file(slidePath).async('string'),
      relsXml: zip.file(relsPath)
        ? await zip.file(relsPath).async('string')
        : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_REL_PKG}"></Relationships>`
    });
  }

  if (origSlides.length === 0) {
    throw new Error('No slides found in source .pptx template.');
  }

  // Remove old slide files, slide rels, sldId entries, slide relationships, and Content_Types overrides
  const oldSlidePaths = [];
  zip.forEach((relPath) => {
    if (/^ppt\/slides\/slide\d+\.xml$/i.test(relPath) || /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(relPath)) {
      oldSlidePaths.push(relPath);
    }
  });
  for (const p of oldSlidePaths) {
    zip.remove(p);
  }
  for (const sldIdNode of origSldIds) {
    sldIdLst.removeChild(sldIdNode);
  }
  for (const rel of findDirectChildren(presRelsDoc.documentElement, 'Relationship')) {
    if ((rel.getAttribute('Type') || '').endsWith('/slide')) {
      presRelsDoc.documentElement.removeChild(rel);
    }
  }
  for (const ov of findDirectChildren(ctDoc.documentElement, 'Override')) {
    const partName = ov.getAttribute('PartName') || '';
    if (/^\/ppt\/slides\/slide\d+\.xml$/i.test(partName)) {
      ctDoc.documentElement.removeChild(ov);
    }
  }

  // Track existing extensions & base slideLayout for thumbnail replacement slides
  const existingExtensions = new Set();
  for (const def of findDirectChildren(ctDoc.documentElement, 'Default')) {
    const ext = (def.getAttribute('Extension') || '').toLowerCase();
    if (ext) existingExtensions.add(ext);
  }
  let defaultSlideLayoutTarget = '../slideLayouts/slideLayout1.xml';
  if (origSlides[0]?.relsXml) {
    const firstRelsDoc = parser.parseFromString(origSlides[0].relsXml, 'text/xml');
    for (const rel of findDirectChildren(firstRelsDoc.documentElement, 'Relationship')) {
      if ((rel.getAttribute('Type') || '').endsWith('/slideLayout')) {
        defaultSlideLayoutTarget = rel.getAttribute('Target') || defaultSlideLayoutTarget;
        break;
      }
    }
  }

  // Emit final slides sequentially as slide1.xml .. slideN.xml
  let nextSldIdVal = 256;
  let thumbMediaSeq = 1;
  for (let i = 0; i < slideOps.length; i++) {
    const op = slideOps[i] || {};
    const outSlideNum = i + 1;

    let slideDoc;
    let relsDoc;

    if (op.sourceKind === 'thumbnail' && op.thumbnail && Buffer.isBuffer(op.thumbnail.buffer)) {
      const thm = op.thumbnail;
      const cleanExt = String(thm.ext || 'png').replace(/^\./, '').toLowerCase() || 'png';
      const contentType =
        thm.contentType || `image/${cleanExt === 'jpg' ? 'jpeg' : cleanExt}`;

      if (!existingExtensions.has(cleanExt)) {
        existingExtensions.add(cleanExt);
        const defEl = ctDoc.createElementNS(NS_CT, 'Default');
        defEl.setAttribute('Extension', cleanExt);
        defEl.setAttribute('ContentType', contentType);
        ctDoc.documentElement.appendChild(defEl);
      }

      const mediaFilename = `tpl_thumb_${Date.now()}_${thumbMediaSeq++}.${cleanExt}`;
      zip.file(`ppt/media/${mediaFilename}`, thm.buffer);

      const thumbLayout = buildThumbnailSlideXml(
        slideWidthPt,
        slideHeightPt,
        'rId2',
        thm.natWidthPx,
        thm.natHeightPx,
        thm.name
      );
      slideDoc = parser.parseFromString(thumbLayout.xml, 'text/xml');
      relsDoc = parser.parseFromString(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_REL_PKG}">\n  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="${defaultSlideLayoutTarget}"/>\n  <Relationship Id="rId2" Type="${REL_TYPE_IMAGE}" Target="../media/${mediaFilename}"/>\n</Relationships>`,
        'text/xml'
      );
    } else {
      const srcIdx = Math.max(
        0,
        Math.min(
          origSlides.length - 1,
          Number(op.sourceKind === 'blank' ? op.baseSlideIndex : op.sourceSlideIndex) || 0
        )
      );
      const src = origSlides[srcIdx];

      slideDoc = parser.parseFromString(src.xml, 'text/xml');
      relsDoc = parser.parseFromString(src.relsXml, 'text/xml');

      // Strip notesSlide rels so cloned slides remain valid
      for (const rel of findDirectChildren(relsDoc.documentElement, 'Relationship')) {
        if ((rel.getAttribute('Type') || '').endsWith('/notesSlide')) {
          relsDoc.documentElement.removeChild(rel);
        }
      }
    }

    const spTree = findFirstDescendantSafe(slideDoc.documentElement, 'spTree');
    let maxId = getMaxShapeIdOnSlide(slideDoc);

    if (op.sourceKind === 'blank' && spTree) {
      for (const sp of findDirectChildren(spTree, 'sp')) {
        spTree.removeChild(sp);
      }
      const titleBox = buildEditableTitleShape(
        slideDoc,
        ++maxId,
        'Slide_Title',
        Number.isFinite(Number(op.leftPt)) ? Number(op.leftPt) : slideWidthPt * 0.1,
        Number.isFinite(Number(op.topPt)) ? Number(op.topPt) : slideHeightPt * 0.25,
        Number.isFinite(Number(op.widthPt)) ? Number(op.widthPt) : slideWidthPt * 0.8,
        Number.isFinite(Number(op.heightPt)) ? Number(op.heightPt) : slideHeightPt * 0.45,
        op.text || 'New Slide Title'
      );
      applyTextEditToShapeNode(slideDoc, titleBox, op);
      spTree.appendChild(titleBox);
    } else if (op.sourceKind !== 'thumbnail' && spTree && Array.isArray(op.textEdits) && op.textEdits.length > 0) {
      const spNodes = findDirectChildren(spTree, 'sp');
      for (const edit of op.textEdits) {
        if (!edit || !Number.isInteger(edit.spIndex) || !spNodes[edit.spIndex]) continue;
        if (edit.deleted) {
          spTree.removeChild(spNodes[edit.spIndex]);
        } else {
          applyTextEditToShapeNode(slideDoc, spNodes[edit.spIndex], edit);
        }
      }
    }

    if (spTree && Array.isArray(op.addedBoxes) && op.addedBoxes.length > 0) {
      for (let bIdx = 0; bIdx < op.addedBoxes.length; bIdx++) {
        const box = op.addedBoxes[bIdx];
        if (!box || box.deleted) continue;
        const leftPt = Number.isFinite(Number(box.leftPt)) ? Number(box.leftPt) : slideWidthPt * 0.15;
        const topPt = Number.isFinite(Number(box.topPt)) ? Number(box.topPt) : slideHeightPt * 0.2;
        const widthPt = Number.isFinite(Number(box.widthPt)) ? Number(box.widthPt) : slideWidthPt * 0.7;
        const heightPt = Number.isFinite(Number(box.heightPt)) ? Number(box.heightPt) : 80;
        const newSp = buildEditableTitleShape(
          slideDoc,
          ++maxId,
          box.shapeName || `TextBox_${bIdx + 1}`,
          leftPt,
          topPt,
          widthPt,
          heightPt,
          box.text || 'New Text'
        );
        applyTextEditToShapeNode(slideDoc, newSp, box);
        spTree.appendChild(newSp);
      }
    }

    const slideZipPath = `ppt/slides/slide${outSlideNum}.xml`;
    const slideRelsZipPath = `ppt/slides/_rels/slide${outSlideNum}.xml.rels`;
    zip.file(slideZipPath, serializer.serializeToString(slideDoc));
    zip.file(slideRelsZipPath, serializer.serializeToString(relsDoc));

    const ctOverride = ctDoc.createElementNS(NS_CT, 'Override');
    ctOverride.setAttribute('PartName', `/${slideZipPath}`);
    ctOverride.setAttribute('ContentType', CT_SLIDE);
    ctDoc.documentElement.appendChild(ctOverride);

    const newRelId = `rId${++maxPresRelNum}`;
    const relEl = presRelsDoc.createElementNS(NS_REL_PKG, 'Relationship');
    relEl.setAttribute('Id', newRelId);
    relEl.setAttribute('Type', REL_TYPE_SLIDE);
    relEl.setAttribute('Target', `slides/slide${outSlideNum}.xml`);
    presRelsDoc.documentElement.appendChild(relEl);

    const sldIdEl = presDoc.createElementNS(NS_P, 'p:sldId');
    sldIdEl.setAttribute('id', String(nextSldIdVal++));
    sldIdEl.setAttributeNS(NS_R, 'r:id', newRelId);
    sldIdLst.appendChild(sldIdEl);
  }

  zip.file('ppt/presentation.xml', serializer.serializeToString(presDoc));
  zip.file('ppt/_rels/presentation.xml.rels', serializer.serializeToString(presRelsDoc));
  zip.file('[Content_Types].xml', serializer.serializeToString(ctDoc));

  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 }
  });
}

module.exports = {
  inspectEditableTemplate,
  applyTemplateEdits
};
