const JSZip = require('jszip');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const {
  applyLeadingPrefix,
  QUESTION_NUMBER_STRIP_RE,
  OPTION_PREFIX_STRIP_RE
} = require('./docxParser');
const {
  parseThemeColorMap,
  extractRPrVisualStyle,
  extractTemplateDecor,
  buildPreviewParagraphs
} = require('./previewHelper');

const EMU_PER_PT = 12700;
const BOX_GAP_PT = 0;
const QUESTION_IMG_MAX_H_PT = 110;
const QUESTION_IMG_PAD_PT = 4;
const OPTION_CARD_GAP_PT = 12;
const OPTION_CARD_HEIGHT_PT = 86;
const OPTION_CARD_PAD_PT = 4; // 86 - 4 - 4 = 78 pt max image height
const OPTION_LABEL_GAP_PT = 4;
const OPTION_LABEL_HEIGHT_PT = 24;
const MAX_SLIDE_HEIGHT_RATIO = 0.90;
const MIN_FONT_SIZE_PT = 20;
const DEFAULT_FONT_SIZE_PT = 24;
const DEFAULT_LINE_HEIGHT_MULT = 1.25;

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
const NS_M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const NS_XML = 'http://www.w3.org/XML/1998/namespace';
const NS_REL_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';

const REL_TYPE_SLIDE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
const REL_TYPE_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const CT_SLIDE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';

const OPTION_LETTERS = ['A', 'B', 'C', 'D', 'E'];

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

function findFirstDescendant(parent, targetLocal) {
  if (!parent || !parent.childNodes) return null;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const ch = parent.childNodes[i];
    if (ch.nodeType !== 1) continue;
    if (localName(ch) === targetLocal) return ch;
    const nested = findFirstDescendant(ch, targetLocal);
    if (nested) return nested;
  }
  return null;
}

function getRelIdAttr(el) {
  if (!el) return '';
  if (typeof el.getAttributeNS === 'function') {
    const nsVal = el.getAttributeNS(NS_R, 'id');
    if (nsVal) return nsVal;
  }
  return el.getAttribute('r:id') || '';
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

/**
 * Find named <p:sp> shapes inside a slide's <p:spTree> (including inside <p:grpSp>).
 */
function findNamedShapes(spTree) {
  const map = new Map();
  function walk(container) {
    if (!container || !container.childNodes) return;
    for (let i = 0; i < container.childNodes.length; i++) {
      const ch = container.childNodes[i];
      if (ch.nodeType !== 1) continue;
      const ln = localName(ch);
      if (ln === 'sp') {
        const nvSpPr = findDirectChild(ch, 'nvSpPr');
        const cNvPr = nvSpPr ? findDirectChild(nvSpPr, 'cNvPr') : null;
        const name = cNvPr ? cNvPr.getAttribute('name') : '';
        if (name && !map.has(name)) {
          map.set(name, ch);
        }
      } else if (ln === 'grpSp') {
        walk(ch);
      }
    }
  }
  walk(spTree);
  return map;
}

/**
 * Find the highest cNvPr id currently in use on a slide so new shapes/pics get unique IDs.
 */
function getMaxShapeId(slideDoc) {
  let maxId = 1;
  const all = slideDoc.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    if (localName(el) === 'cNvPr') {
      const val = parseInt(el.getAttribute('id') || '0', 10);
      if (Number.isFinite(val) && val > maxId) maxId = val;
    }
  }
  return maxId;
}

/**
 * Extract geometry, margins, paragraph properties, and run properties from a template <p:sp>.
 */
function extractShapeInfo(spNode, slideDoc) {
  const spPr = findDirectChild(spNode, 'spPr');
  const xfrm = spPr ? findDirectChild(spPr, 'xfrm') : null;
  const off = xfrm ? findDirectChild(xfrm, 'off') : null;
  const ext = xfrm ? findDirectChild(xfrm, 'ext') : null;

  const leftPt = off ? parseInt(off.getAttribute('x') || '0', 10) / EMU_PER_PT : 40;
  const topPt = off ? parseInt(off.getAttribute('y') || '0', 10) / EMU_PER_PT : 40;
  const widthPt = ext ? parseInt(ext.getAttribute('cx') || '0', 10) / EMU_PER_PT : 880;
  const heightPt = ext ? parseInt(ext.getAttribute('cy') || '0', 10) / EMU_PER_PT : 80;

  const txBody = findDirectChild(spNode, 'txBody');
  const bodyPr = txBody ? findDirectChild(txBody, 'bodyPr') : null;

  // PowerPoint default text box insets: 0.1" (91440 EMU = 7.2pt) L/R, 0.05" (45720 EMU = 3.6pt) T/B
  const parseInset = (attr, fallbackPt) => {
    if (!bodyPr) return fallbackPt;
    const raw = bodyPr.getAttribute(attr);
    if (raw === null || raw === '') return fallbackPt;
    const val = parseInt(raw, 10);
    return Number.isFinite(val) ? val / EMU_PER_PT : fallbackPt;
  };

  const marginLeft = parseInset('lIns', 7.2);
  const marginRight = parseInset('rIns', 7.2);
  const marginTop = parseInset('tIns', 3.6);
  const marginBottom = parseInset('bIns', 3.6);

  const lstStyle = txBody ? findDirectChild(txBody, 'lstStyle') : null;
  const lvl1pPr = lstStyle ? findDirectChild(lstStyle, 'lvl1pPr') : null;
  const firstP = txBody ? findDirectChild(txBody, 'p') : null;
  const firstPPr = firstP ? findDirectChild(firstP, 'pPr') : null;
  const firstR = firstP ? findDirectChild(firstP, 'r') : null;
  const firstRPr = firstR ? findDirectChild(firstR, 'rPr') : null;
  const endParaRPr = firstP ? findDirectChild(firstP, 'endParaRPr') : null;
  const defRPrFromP = firstPPr ? findDirectChild(firstPPr, 'defRPr') : null;
  const defRPrFromLst = lvl1pPr ? findDirectChild(lvl1pPr, 'defRPr') : null;

  const chosenRPr = firstRPr || endParaRPr || defRPrFromP || defRPrFromLst;
  let rPrTemplate;
  if (chosenRPr) {
    rPrTemplate = chosenRPr.cloneNode(true);
  } else {
    rPrTemplate = slideDoc.createElementNS(NS_A, 'a:rPr');
    rPrTemplate.setAttribute('lang', 'en-US');
    rPrTemplate.setAttribute('sz', String(DEFAULT_FONT_SIZE_PT * 100));
  }

  // If rPrTemplate lacks solidFill, check <p:style><a:fontRef> for color fallback
  if (!findDirectChild(rPrTemplate, 'solidFill') && !findDirectChild(rPrTemplate, 'noFill')) {
    const spStyle = findDirectChild(spNode, 'style');
    const fontRef = spStyle ? findDirectChild(spStyle, 'fontRef') : null;
    if (fontRef) {
      const schemeClr = findDirectChild(fontRef, 'schemeClr');
      const srgbClr = findDirectChild(fontRef, 'srgbClr');
      const colorChild = schemeClr || srgbClr;
      if (colorChild) {
        const fill = slideDoc.createElementNS(NS_A, 'a:solidFill');
        fill.appendChild(colorChild.cloneNode(true));
        const anchor =
          findDirectChild(rPrTemplate, 'effectLst') ||
          findDirectChild(rPrTemplate, 'latin') ||
          findDirectChild(rPrTemplate, 'ea') ||
          findDirectChild(rPrTemplate, 'cs');
        if (anchor) {
          rPrTemplate.insertBefore(fill, anchor);
        } else {
          rPrTemplate.appendChild(fill);
        }
      }
    }
  }

  const rawSz = rPrTemplate.getAttribute('sz');
  const fontSizePt = rawSz ? parseInt(rawSz, 10) / 100 : DEFAULT_FONT_SIZE_PT;
  const isBold = rPrTemplate.getAttribute('b') === '1';

  const chosenPPr = firstPPr || lvl1pPr;
  const pPrTemplate = chosenPPr ? chosenPPr.cloneNode(true) : null;

  // Determine line spacing multiplier
  let lineSpacingMult = DEFAULT_LINE_HEIGHT_MULT;
  if (pPrTemplate) {
    const lnSpc = findDirectChild(pPrTemplate, 'lnSpc');
    const spcPct = lnSpc ? findDirectChild(lnSpc, 'spcPct') : null;
    if (spcPct) {
      const pctVal = parseInt(spcPct.getAttribute('val') || '0', 10);
      if (pctVal > 0) lineSpacingMult = Math.max(DEFAULT_LINE_HEIGHT_MULT, (pctVal / 100000) * 1.15);
    }
  }

  return {
    leftPt,
    topPt,
    widthPt,
    heightPt,
    marginLeft,
    marginRight,
    marginTop,
    marginBottom,
    fontSizePt: Number.isFinite(fontSizePt) && fontSizePt > 0 ? fontSizePt : DEFAULT_FONT_SIZE_PT,
    isBold,
    lineSpacingMult,
    rPrTemplate,
    pPrTemplate
  };
}

/**
 * Estimate width (pt) and height multiplier of a single character at fontSizePt.
 */
function charWidthPt(ch, fontSizePt, isBold) {
  if (ch === ' ') return fontSizePt * 0.28;
  const boldMul = isBold ? 1.10 : 1.0;
  if ("ilIjtfr.,:;!|'`()[]1".includes(ch)) return fontSizePt * 0.34 * boldMul;
  if ('WMmwOQG@%'.includes(ch)) return fontSizePt * 0.80 * boldMul;
  if (ch >= 'A' && ch <= 'Z') return fontSizePt * 0.65 * boldMul;
  if (ch >= '0' && ch <= '9') return fontSizePt * 0.56 * boldMul;
  return fontSizePt * 0.54 * boldMul;
}

/**
 * Estimate inline width (pt) and height multiplier for an OMML <m:oMath> XML fragment.
 */
function estimateOMathMetrics(ommlXml, fontSizePt, isBold) {
  const doc = new DOMParser().parseFromString(ommlXml, 'text/xml');
  const root = doc.documentElement;

  function measure(node) {
    if (!node || node.nodeType !== 1) return { w: 0, hMult: 1.0 };
    const ln = localName(node);

    if (ln === 't') {
      const txt = node.textContent || '';
      let w = 0;
      for (let i = 0; i < txt.length; i++) {
        w += charWidthPt(txt[i], fontSizePt, isBold);
      }
      return { w, hMult: 1.0 };
    }

    if (ln === 'f') {
      const num = findDirectChild(node, 'num');
      const den = findDirectChild(node, 'den');
      const nm = num ? measure(num) : { w: fontSizePt, hMult: 1.0 };
      const dn = den ? measure(den) : { w: fontSizePt, hMult: 1.0 };
      return {
        w: Math.max(nm.w, dn.w) + fontSizePt * 0.35,
        hMult: Math.max(1.9, nm.hMult + dn.hMult * 0.85)
      };
    }

    if (ln === 'rad') {
      const deg = findDirectChild(node, 'deg');
      const e = findDirectChild(node, 'e');
      const em = e ? measure(e) : { w: fontSizePt, hMult: 1.0 };
      const degHasContent = deg && (deg.textContent || '').trim().length > 0;
      return {
        w: em.w + fontSizePt * (degHasContent ? 0.85 : 0.65),
        hMult: Math.max(1.3, em.hMult + 0.15)
      };
    }

    if (ln === 'sSup' || ln === 'sSub' || ln === 'sSubSup') {
      const e = findDirectChild(node, 'e');
      const sup = findDirectChild(node, 'sup');
      const sub = findDirectChild(node, 'sub');
      const em = e ? measure(e) : { w: fontSizePt, hMult: 1.0 };
      const supM = sup ? measure(sup) : { w: 0, hMult: 0 };
      const subM = sub ? measure(sub) : { w: 0, hMult: 0 };
      return {
        w: em.w + Math.max(supM.w, subM.w) * 0.72,
        hMult: Math.max(1.25, em.hMult + 0.25)
      };
    }

    if (ln === 'nary') {
      const e = findDirectChild(node, 'e');
      const em = e ? measure(e) : { w: fontSizePt, hMult: 1.0 };
      return {
        w: em.w + fontSizePt * 1.1,
        hMult: Math.max(1.75, em.hMult + 0.35)
      };
    }

    if (ln === 'm') {
      const mrs = findDirectChildren(node, 'mr');
      let maxRowW = 0;
      let totalH = 0;
      for (const mr of mrs) {
        const es = findDirectChildren(mr, 'e');
        let rowW = 0;
        let rowH = 1.0;
        for (const e of es) {
          const m = measure(e);
          rowW += m.w + fontSizePt * 0.5;
          if (m.hMult > rowH) rowH = m.hMult;
        }
        if (rowW > maxRowW) maxRowW = rowW;
        totalH += rowH * 1.15;
      }
      return { w: maxRowW, hMult: Math.max(1.5, totalH) };
    }

    if (ln === 'd') {
      const es = findDirectChildren(node, 'e');
      let w = fontSizePt * 0.7;
      let hMult = 1.0;
      for (const e of es) {
        const m = measure(e);
        w += m.w;
        if (m.hMult > hMult) hMult = m.hMult;
      }
      return { w, hMult };
    }

    // Skip *Pr nodes
    if (ln.endsWith('Pr')) return { w: 0, hMult: 1.0 };

    let totalW = 0;
    let maxH = 1.0;
    for (let i = 0; i < node.childNodes.length; i++) {
      const m = measure(node.childNodes[i]);
      totalW += m.w;
      if (m.hMult > maxH) maxH = m.hMult;
    }
    return { w: totalW, hMult: maxH };
  }

  return measure(root);
}

/**
 * Measure total fitted shape height (pt) for paragraphs inside shapeInfo at fontSizePt.
 * Follows: marginTop + boundHeight + marginBottom, minimum marginTop + fontSize * 1.25 + marginBottom.
 */
function measureShapeHeightPt(shapeInfo, paragraphs, fontSizePt) {
  const contentWidthPt = Math.max(20, shapeInfo.widthPt - shapeInfo.marginLeft - shapeInfo.marginRight);
  const baseLineHeight = fontSizePt * shapeInfo.lineSpacingMult;
  const minBoundHeight = fontSizePt * DEFAULT_LINE_HEIGHT_MULT;

  if (!paragraphs || paragraphs.length === 0) {
    return shapeInfo.marginTop + minBoundHeight + shapeInfo.marginBottom;
  }

  let boundHeight = 0;

  for (const para of paragraphs) {
    // Tokenize paragraph into wrappable inline chunks
    const tokens = [];
    for (const run of para.runs) {
      if (run.type === 'text') {
        const scale = run.vertAlign ? 0.7 : 1.0;
        const parts = run.text.split(/( +)/);
        for (const part of parts) {
          if (!part) continue;
          let w = 0;
          for (let i = 0; i < part.length; i++) {
            w += charWidthPt(part[i], fontSizePt * scale, shapeInfo.isBold);
          }
          tokens.push({
            isSpace: /^ +$/.test(part),
            w: w * 1.08,
            hMult: 1.0
          });
        }
      } else if (run.type === 'math') {
        const m = estimateOMathMetrics(run.ommlXml, fontSizePt, shapeInfo.isBold);
        tokens.push({
          isSpace: false,
          w: m.w * 1.06,
          hMult: m.hMult
        });
      }
    }

    if (tokens.length === 0) {
      boundHeight += baseLineHeight;
      continue;
    }

    let lineW = 0;
    let lineHMult = 1.0;
    let linesInPara = 0;

    for (const tok of tokens) {
      if (lineW === 0 && tok.isSpace) continue; // skip leading space on wrapped line
      if (lineW > 0 && lineW + tok.w > contentWidthPt) {
        boundHeight += baseLineHeight * lineHMult;
        linesInPara++;
        lineW = tok.isSpace ? 0 : tok.w;
        lineHMult = tok.isSpace ? 1.0 : tok.hMult;
      } else {
        lineW += tok.w;
        if (tok.hMult > lineHMult) lineHMult = tok.hMult;
      }
    }

    if (lineW > 0 || linesInPara === 0) {
      boundHeight += baseLineHeight * lineHMult;
    }
  }

  boundHeight = Math.max(boundHeight, minBoundHeight);
  return shapeInfo.marginTop + boundHeight + shapeInfo.marginBottom;
}

/**
 * Set <a:xfrm> position and size on a shape or pic in points.
 */
function setShapeGeometry(node, leftPt, topPt, widthPt, heightPt) {
  const spPr = findDirectChild(node, 'spPr');
  if (!spPr) return;
  const xfrm = findDirectChild(spPr, 'xfrm');
  if (!xfrm) return;
  const off = findDirectChild(xfrm, 'off');
  const ext = findDirectChild(xfrm, 'ext');
  if (off) {
    if (leftPt !== null && leftPt !== undefined) off.setAttribute('x', String(Math.round(leftPt * EMU_PER_PT)));
    if (topPt !== null && topPt !== undefined) off.setAttribute('y', String(Math.round(topPt * EMU_PER_PT)));
  }
  if (ext) {
    if (widthPt !== null && widthPt !== undefined) ext.setAttribute('cx', String(Math.round(widthPt * EMU_PER_PT)));
    if (heightPt !== null && heightPt !== undefined) ext.setAttribute('cy', String(Math.round(heightPt * EMU_PER_PT)));
  }
}

/**
 * Create a DrawingML <a:rPr> cloned from templateRPr with explicit sz, optional math font, and no Word attrs.
 */
function buildDrawingRPr(slideDoc, templateRPr, fontSizePt, { forceMathFont = false, forceBold = null, vertAlign = null } = {}) {
  const rPr = templateRPr.cloneNode(true);
  rPr.setAttribute('sz', String(Math.round(fontSizePt * 100)));
  if (!rPr.getAttribute('lang')) rPr.setAttribute('lang', 'en-US');

  if (forceBold === true) {
    rPr.setAttribute('b', '1');
  } else if (forceBold === false) {
    rPr.removeAttribute('b');
  }

  if (vertAlign === 'superscript') {
    rPr.setAttribute('baseline', '30000');
  } else if (vertAlign === 'subscript') {
    rPr.setAttribute('baseline', '-25000');
  }

  if (forceMathFont) {
    // Strip italic on container rPr so OMML's own m:rPr / math italic rules apply cleanly
    rPr.removeAttribute('i');
    for (const tag of ['latin', 'ea', 'cs']) {
      const existing = findDirectChild(rPr, tag);
      if (existing) rPr.removeChild(existing);
    }
    const latin = slideDoc.createElementNS(NS_A, 'a:latin');
    latin.setAttribute('typeface', 'Cambria Math');
    rPr.appendChild(latin);
  }

  return rPr;
}

/**
 * Convert an OMML <m:oMath> XML fragment for PowerPoint DrawingML (<a14:m> containing <m:oMath>),
 * replacing Word <w:rPr> with DrawingML <a:rPr> matching template size and color.
 */
function buildA14MathElement(slideDoc, ommlXml, templateRPr, fontSizePt) {
  const parsed = new DOMParser().parseFromString(ommlXml, 'text/xml');
  const imported = slideDoc.importNode(parsed.documentElement, true);

  function transformOMathNode(node) {
    if (!node || node.nodeType !== 1) return;

    // Remove any w:* attributes
    if (node.attributes) {
      const toRemove = [];
      for (let i = 0; i < node.attributes.length; i++) {
        const attr = node.attributes[i];
        if (attr.name.startsWith('w:') || (attr.namespaceURI && attr.namespaceURI.includes('wordprocessingml'))) {
          toRemove.push(attr.name);
        }
      }
      for (const name of toRemove) node.removeAttribute(name);
    }

    const ln = localName(node);

    // Strip any Word <w:rPr>
    const children = Array.from(node.childNodes || []);
    for (const ch of children) {
      if (ch.nodeType === 1 && localName(ch) === 'rPr' && (ch.nodeName.startsWith('w:') || (ch.namespaceURI && ch.namespaceURI.includes('wordprocessingml')))) {
        node.removeChild(ch);
      }
    }

    if (ln === 't' && node.namespaceURI === NS_M) {
      const txt = node.textContent || '';
      if (/^\s|\s$/.test(txt)) {
        node.setAttributeNS(NS_XML, 'xml:space', 'preserve');
      }
      return;
    }

    if (ln === 'r' && node.namespaceURI === NS_M) {
      // Remove any existing a:rPr before inserting normalized one
      for (const ch of Array.from(node.childNodes || [])) {
        if (ch.nodeType === 1 && localName(ch) === 'rPr' && ch.namespaceURI === NS_A) {
          node.removeChild(ch);
        }
      }
      const aRPr = buildDrawingRPr(slideDoc, templateRPr, fontSizePt, { forceMathFont: true });
      const mT = findDirectChild(node, 't');
      if (mT) {
        node.insertBefore(aRPr, mT);
        const txt = mT.textContent || '';
        if (/^\s|\s$/.test(txt)) {
          mT.setAttributeNS(NS_XML, 'xml:space', 'preserve');
        }
      } else {
        node.appendChild(aRPr);
      }
      return;
    }

    const isOMathArgEmpty = (argNode) => {
      if (!argNode) return true;
      const cleanedText = (argNode.textContent || '')
        .replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u2064\u00AD\uFEFF]/g, '')
        .trim();
      if (cleanedText !== '') return false;
      // Even if empty structural wrappers (<m:box/>, <m:phant/>, <m:r><m:t/></m:r>) exist,
      // an arg with zero visible text and no glyph-bearing math operator is empty.
      const glyphTags = new Set(['nary', 'bar', 'acc', 'rad', 'f', 'm', 'eqArr']);
      const descendants = argNode.getElementsByTagName('*');
      for (let i = 0; i < descendants.length; i++) {
        const desc = descendants[i];
        if (glyphTags.has(localName(desc))) {
          // Only treat as non-empty if it itself contains non-empty content
          const subText = (desc.textContent || '')
            .replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u2064\u00AD\uFEFF]/g, '')
            .trim();
          if (subText !== '') return false;
        }
      }
      return true;
    };

    const setOMathOnOff = (prNode, tagName) => {
      let el = findDirectChild(prNode, tagName);
      if (!el) {
        el = slideDoc.createElementNS(NS_M, `m:${tagName}`);
        const ctrl = findDirectChild(prNode, 'ctrlPr');
        if (ctrl) prNode.insertBefore(el, ctrl);
        else prNode.appendChild(el);
      }
      el.removeAttribute('val');
      el.removeAttributeNS(NS_M, 'val');
      el.setAttributeNS(NS_M, 'm:val', 'on');
    };

    if (ln === 'rad' && node.namespaceURI === NS_M) {
      const deg = findDirectChild(node, 'deg');
      const degIsEmpty = isOMathArgEmpty(deg);
      let radPr = findDirectChild(node, 'radPr');
      if (!radPr) {
        radPr = slideDoc.createElementNS(NS_M, 'm:radPr');
        node.insertBefore(radPr, node.firstChild);
      } else if (radPr !== node.firstChild) {
        node.insertBefore(radPr, node.firstChild);
      }
      if (degIsEmpty) {
        if (deg) {
          while (deg.firstChild) deg.removeChild(deg.firstChild);
        }
        setOMathOnOff(radPr, 'degHide');
      }
    }

    if (ln === 'nary' && node.namespaceURI === NS_M) {
      const sub = findDirectChild(node, 'sub');
      const sup = findDirectChild(node, 'sup');
      const subEmpty = isOMathArgEmpty(sub);
      const supEmpty = isOMathArgEmpty(sup);
      let naryPr = findDirectChild(node, 'naryPr');
      if (!naryPr && (subEmpty || supEmpty)) {
        naryPr = slideDoc.createElementNS(NS_M, 'm:naryPr');
        node.insertBefore(naryPr, node.firstChild);
      } else if (naryPr && naryPr !== node.firstChild) {
        node.insertBefore(naryPr, node.firstChild);
      }
      if (naryPr) {
        if (subEmpty) {
          if (sub) while (sub.firstChild) sub.removeChild(sub.firstChild);
          setOMathOnOff(naryPr, 'subHide');
        }
        if (supEmpty) {
          if (sup) while (sup.firstChild) sup.removeChild(sup.firstChild);
          setOMathOnOff(naryPr, 'supHide');
        }
      }
    }

    // Ensure *Pr exists on core structural OMML nodes so ctrlPr sets exact font size & color
    if (
      node.namespaceURI === NS_M &&
      ['f', 'sSup', 'sSub', 'sSubSup', 'd'].includes(ln)
    ) {
      const prName = `${ln}Pr`;
      if (!findDirectChild(node, prName)) {
        const prEl = slideDoc.createElementNS(NS_M, `m:${prName}`);
        node.insertBefore(prEl, node.firstChild);
      }
    }

    if (ln === 'ctrlPr' && node.namespaceURI === NS_M) {
      while (node.firstChild) node.removeChild(node.firstChild);
      node.appendChild(buildDrawingRPr(slideDoc, templateRPr, fontSizePt, { forceMathFont: true }));
      return;
    }

    // Add <m:ctrlPr> inside *Pr elements if absent so fraction bars/radicals match fontSizePt & color
    if (
      node.namespaceURI === NS_M &&
      ['fPr', 'radPr', 'sSupPr', 'sSubPr', 'sSubSupPr', 'dPr', 'naryPr', 'accPr', 'barPr', 'limLowPr', 'limUppPr'].includes(ln)
    ) {
      const existingCtrl = findDirectChild(node, 'ctrlPr');
      if (!existingCtrl) {
        const ctrlPr = slideDoc.createElementNS(NS_M, 'm:ctrlPr');
        ctrlPr.appendChild(buildDrawingRPr(slideDoc, templateRPr, fontSizePt, { forceMathFont: true }));
        node.appendChild(ctrlPr);
      }
    }

    for (const ch of Array.from(node.childNodes || [])) {
      transformOMathNode(ch);
    }
  }

  transformOMathNode(imported);

  const a14m = slideDoc.createElementNS(NS_A14, 'a14:m');
  a14m.appendChild(imported);
  return a14m;
}

/**
 * Populate a shape's <p:txBody> with paragraphs of <a:r> and <a14:m> runs using template formatting.
 */
function populateShapeTextBody(spNode, shapeInfo, paragraphs, fontSizePt, slideDoc) {
  let txBody = findDirectChild(spNode, 'txBody');
  if (!txBody) {
    txBody = slideDoc.createElementNS(NS_P, 'p:txBody');
    spNode.appendChild(txBody);
  }

  let bodyPr = findDirectChild(txBody, 'bodyPr');
  if (!bodyPr) {
    bodyPr = slideDoc.createElementNS(NS_A, 'a:bodyPr');
    txBody.insertBefore(bodyPr, txBody.firstChild);
  }

  // Disable PowerPoint auto-shrink so calculated fontSizePt & box height stay exact
  for (const ch of Array.from(bodyPr.childNodes || [])) {
    if (ch.nodeType === 1 && ['normAutofit', 'spAutoFit', 'noAutofit'].includes(localName(ch))) {
      bodyPr.removeChild(ch);
    }
  }
  bodyPr.appendChild(slideDoc.createElementNS(NS_A, 'a:noAutofit'));
  if (!bodyPr.getAttribute('wrap')) bodyPr.setAttribute('wrap', 'square');

  // Remove old paragraphs
  for (const oldP of findDirectChildren(txBody, 'p')) {
    txBody.removeChild(oldP);
  }

  const listToRender = paragraphs && paragraphs.length > 0 ? paragraphs : [{ runs: [] }];

  for (const para of listToRender) {
    const pEl = slideDoc.createElementNS(NS_A, 'a:p');

    if (shapeInfo.pPrTemplate) {
      const pPr = shapeInfo.pPrTemplate.cloneNode(true);
      const defRPr = findDirectChild(pPr, 'defRPr');
      if (defRPr) {
        defRPr.setAttribute('sz', String(Math.round(fontSizePt * 100)));
      }
      pEl.appendChild(pPr);
    }

    for (const run of para.runs) {
      if (run.type === 'text') {
        const rEl = slideDoc.createElementNS(NS_A, 'a:r');
        const rPr = buildDrawingRPr(slideDoc, shapeInfo.rPrTemplate, fontSizePt, {
          vertAlign: run.vertAlign
        });
        const tEl = slideDoc.createElementNS(NS_A, 'a:t');
        if (/^\s|\s$/.test(run.text)) {
          tEl.setAttributeNS(NS_XML, 'xml:space', 'preserve');
        }
        tEl.appendChild(slideDoc.createTextNode(run.text));
        rEl.appendChild(rPr);
        rEl.appendChild(tEl);
        pEl.appendChild(rEl);
      } else if (run.type === 'math') {
        const a14m = buildA14MathElement(slideDoc, run.ommlXml, shapeInfo.rPrTemplate, fontSizePt);
        pEl.appendChild(a14m);
      }
    }

    const endPara = buildDrawingRPr(slideDoc, shapeInfo.rPrTemplate, fontSizePt);
    // Rename cloned <a:rPr> to <a:endParaRPr>
    const endParaRPr = slideDoc.createElementNS(NS_A, 'a:endParaRPr');
    if (endPara.attributes) {
      for (let i = 0; i < endPara.attributes.length; i++) {
        const attr = endPara.attributes[i];
        endParaRPr.setAttribute(attr.name, attr.value);
      }
    }
    for (const ch of Array.from(endPara.childNodes || [])) {
      endParaRPr.appendChild(ch.cloneNode(true));
    }
    pEl.appendChild(endParaRPr);

    txBody.appendChild(pEl);
  }
}

/**
 * Collapse an unused or replaced option shape (height = 0, empty text).
 */
function collapseShape(spNode, slideDoc) {
  setShapeGeometry(spNode, null, null, null, 0);
  const txBody = findDirectChild(spNode, 'txBody');
  if (!txBody) return;
  for (const oldP of findDirectChildren(txBody, 'p')) {
    txBody.removeChild(oldP);
  }
  const pEl = slideDoc.createElementNS(NS_A, 'a:p');
  const endPara = slideDoc.createElementNS(NS_A, 'a:endParaRPr');
  endPara.setAttribute('lang', 'en-US');
  pEl.appendChild(endPara);
  txBody.appendChild(pEl);
}

/**
 * Create a <p:pic> element for an embedded image.
 */
function createPictureElement(slideDoc, id, name, rId, leftPt, topPt, widthPt, heightPt) {
  const pic = slideDoc.createElementNS(NS_P, 'p:pic');

  const nvPicPr = slideDoc.createElementNS(NS_P, 'p:nvPicPr');
  const cNvPr = slideDoc.createElementNS(NS_P, 'p:cNvPr');
  cNvPr.setAttribute('id', String(id));
  cNvPr.setAttribute('name', name);
  const cNvPicPr = slideDoc.createElementNS(NS_P, 'p:cNvPicPr');
  const picLocks = slideDoc.createElementNS(NS_A, 'a:picLocks');
  picLocks.setAttribute('noChangeAspect', '1');
  cNvPicPr.appendChild(picLocks);
  const nvPr = slideDoc.createElementNS(NS_P, 'p:nvPr');
  nvPicPr.appendChild(cNvPr);
  nvPicPr.appendChild(cNvPicPr);
  nvPicPr.appendChild(nvPr);

  const blipFill = slideDoc.createElementNS(NS_P, 'p:blipFill');
  const blip = slideDoc.createElementNS(NS_A, 'a:blip');
  blip.setAttributeNS(NS_R, 'r:embed', rId);
  const stretch = slideDoc.createElementNS(NS_A, 'a:stretch');
  stretch.appendChild(slideDoc.createElementNS(NS_A, 'a:fillRect'));
  blipFill.appendChild(blip);
  blipFill.appendChild(stretch);

  const spPr = slideDoc.createElementNS(NS_P, 'p:spPr');
  const xfrm = slideDoc.createElementNS(NS_A, 'a:xfrm');
  const off = slideDoc.createElementNS(NS_A, 'a:off');
  off.setAttribute('x', String(Math.round(leftPt * EMU_PER_PT)));
  off.setAttribute('y', String(Math.round(topPt * EMU_PER_PT)));
  const ext = slideDoc.createElementNS(NS_A, 'a:ext');
  ext.setAttribute('cx', String(Math.round(widthPt * EMU_PER_PT)));
  ext.setAttribute('cy', String(Math.round(heightPt * EMU_PER_PT)));
  xfrm.appendChild(off);
  xfrm.appendChild(ext);

  const prstGeom = slideDoc.createElementNS(NS_A, 'a:prstGeom');
  prstGeom.setAttribute('prst', 'rect');
  prstGeom.appendChild(slideDoc.createElementNS(NS_A, 'a:avLst'));

  spPr.appendChild(xfrm);
  spPr.appendChild(prstGeom);

  pic.appendChild(nvPicPr);
  pic.appendChild(blipFill);
  pic.appendChild(spPr);
  return pic;
}

/**
 * Create a white card rectangle (#FFFFFF fill, 1 pt #D2D7DC border).
 */
function createOptionCardElement(slideDoc, id, name, leftPt, topPt, widthPt, heightPt) {
  const sp = slideDoc.createElementNS(NS_P, 'p:sp');

  const nvSpPr = slideDoc.createElementNS(NS_P, 'p:nvSpPr');
  const cNvPr = slideDoc.createElementNS(NS_P, 'p:cNvPr');
  cNvPr.setAttribute('id', String(id));
  cNvPr.setAttribute('name', name);
  nvSpPr.appendChild(cNvPr);
  nvSpPr.appendChild(slideDoc.createElementNS(NS_P, 'p:cNvSpPr'));
  nvSpPr.appendChild(slideDoc.createElementNS(NS_P, 'p:nvPr'));

  const spPr = slideDoc.createElementNS(NS_P, 'p:spPr');
  const xfrm = slideDoc.createElementNS(NS_A, 'a:xfrm');
  const off = slideDoc.createElementNS(NS_A, 'a:off');
  off.setAttribute('x', String(Math.round(leftPt * EMU_PER_PT)));
  off.setAttribute('y', String(Math.round(topPt * EMU_PER_PT)));
  const ext = slideDoc.createElementNS(NS_A, 'a:ext');
  ext.setAttribute('cx', String(Math.round(widthPt * EMU_PER_PT)));
  ext.setAttribute('cy', String(Math.round(heightPt * EMU_PER_PT)));
  xfrm.appendChild(off);
  xfrm.appendChild(ext);

  const prstGeom = slideDoc.createElementNS(NS_A, 'a:prstGeom');
  prstGeom.setAttribute('prst', 'rect');
  prstGeom.appendChild(slideDoc.createElementNS(NS_A, 'a:avLst'));

  const solidFill = slideDoc.createElementNS(NS_A, 'a:solidFill');
  const fillColor = slideDoc.createElementNS(NS_A, 'a:srgbClr');
  fillColor.setAttribute('val', 'FFFFFF');
  solidFill.appendChild(fillColor);

  const ln = slideDoc.createElementNS(NS_A, 'a:ln');
  ln.setAttribute('w', String(EMU_PER_PT)); // 1 pt
  const lnFill = slideDoc.createElementNS(NS_A, 'a:solidFill');
  const lnColor = slideDoc.createElementNS(NS_A, 'a:srgbClr');
  lnColor.setAttribute('val', 'D2D7DC');
  lnFill.appendChild(lnColor);
  ln.appendChild(lnFill);

  spPr.appendChild(xfrm);
  spPr.appendChild(prstGeom);
  spPr.appendChild(solidFill);
  spPr.appendChild(ln);
  spPr.appendChild(slideDoc.createElementNS(NS_A, 'a:effectLst'));

  const txBody = slideDoc.createElementNS(NS_P, 'p:txBody');
  const bodyPr = slideDoc.createElementNS(NS_A, 'a:bodyPr');
  bodyPr.setAttribute('rtlCol', '0');
  bodyPr.setAttribute('anchor', 'ctr');
  txBody.appendChild(bodyPr);
  txBody.appendChild(slideDoc.createElementNS(NS_A, 'a:lstStyle'));
  const pEl = slideDoc.createElementNS(NS_A, 'a:p');
  const endPara = slideDoc.createElementNS(NS_A, 'a:endParaRPr');
  endPara.setAttribute('lang', 'en-US');
  pEl.appendChild(endPara);
  txBody.appendChild(pEl);

  sp.appendChild(nvSpPr);
  sp.appendChild(spPr);
  sp.appendChild(txBody);
  return sp;
}

/**
 * Create a centered option letter label ("A".."E") matching question font family, bold, color, and size.
 */
function createOptionLabelElement(slideDoc, id, name, letter, leftPt, topPt, widthPt, heightPt, questionShapeInfo, fontSizePt) {
  const sp = slideDoc.createElementNS(NS_P, 'p:sp');

  const nvSpPr = slideDoc.createElementNS(NS_P, 'p:nvSpPr');
  const cNvPr = slideDoc.createElementNS(NS_P, 'p:cNvPr');
  cNvPr.setAttribute('id', String(id));
  cNvPr.setAttribute('name', name);
  const cNvSpPr = slideDoc.createElementNS(NS_P, 'p:cNvSpPr');
  cNvSpPr.setAttribute('txBox', '1');
  nvSpPr.appendChild(cNvPr);
  nvSpPr.appendChild(cNvSpPr);
  nvSpPr.appendChild(slideDoc.createElementNS(NS_P, 'p:nvPr'));

  const spPr = slideDoc.createElementNS(NS_P, 'p:spPr');
  const xfrm = slideDoc.createElementNS(NS_A, 'a:xfrm');
  const off = slideDoc.createElementNS(NS_A, 'a:off');
  off.setAttribute('x', String(Math.round(leftPt * EMU_PER_PT)));
  off.setAttribute('y', String(Math.round(topPt * EMU_PER_PT)));
  const ext = slideDoc.createElementNS(NS_A, 'a:ext');
  ext.setAttribute('cx', String(Math.round(widthPt * EMU_PER_PT)));
  ext.setAttribute('cy', String(Math.round(heightPt * EMU_PER_PT)));
  xfrm.appendChild(off);
  xfrm.appendChild(ext);

  const prstGeom = slideDoc.createElementNS(NS_A, 'a:prstGeom');
  prstGeom.setAttribute('prst', 'rect');
  prstGeom.appendChild(slideDoc.createElementNS(NS_A, 'a:avLst'));

  spPr.appendChild(xfrm);
  spPr.appendChild(prstGeom);
  spPr.appendChild(slideDoc.createElementNS(NS_A, 'a:noFill'));
  const ln = slideDoc.createElementNS(NS_A, 'a:ln');
  ln.appendChild(slideDoc.createElementNS(NS_A, 'a:noFill'));
  spPr.appendChild(ln);

  const txBody = slideDoc.createElementNS(NS_P, 'p:txBody');
  const bodyPr = slideDoc.createElementNS(NS_A, 'a:bodyPr');
  bodyPr.setAttribute('wrap', 'square');
  bodyPr.setAttribute('lIns', '0');
  bodyPr.setAttribute('rIns', '0');
  bodyPr.setAttribute('tIns', '0');
  bodyPr.setAttribute('bIns', '0');
  bodyPr.setAttribute('anchor', 'ctr');
  bodyPr.appendChild(slideDoc.createElementNS(NS_A, 'a:noAutofit'));

  txBody.appendChild(bodyPr);
  txBody.appendChild(slideDoc.createElementNS(NS_A, 'a:lstStyle'));

  const pEl = slideDoc.createElementNS(NS_A, 'a:p');
  const pPr = slideDoc.createElementNS(NS_A, 'a:pPr');
  pPr.setAttribute('algn', 'ctr');
  pEl.appendChild(pPr);

  const rEl = slideDoc.createElementNS(NS_A, 'a:r');
  const rPr = buildDrawingRPr(slideDoc, questionShapeInfo.rPrTemplate, fontSizePt, { forceBold: true });
  const tEl = slideDoc.createElementNS(NS_A, 'a:t');
  tEl.appendChild(slideDoc.createTextNode(letter));
  rEl.appendChild(rPr);
  rEl.appendChild(tEl);
  pEl.appendChild(rEl);

  const endPara = slideDoc.createElementNS(NS_A, 'a:endParaRPr');
  endPara.setAttribute('lang', 'en-US');
  endPara.setAttribute('sz', String(Math.round(fontSizePt * 100)));
  pEl.appendChild(endPara);

  txBody.appendChild(pEl);

  sp.appendChild(nvSpPr);
  sp.appendChild(spPr);
  sp.appendChild(txBody);
  return sp;
}

/**
 * Fit an image inside (maxW, maxH) preserving aspect ratio.
 */
function fitImageAspect(img, maxW, maxH, allowUpscale = false) {
  const aspectW = img.natWidthPx > 0 ? img.natWidthPx : img.widthPt;
  const aspectH = img.natHeightPx > 0 ? img.natHeightPx : img.heightPt;
  if (!aspectW || !aspectH) {
    return { w: Math.min(maxW, 120), h: Math.min(maxH, 80) };
  }

  let w = img.widthPt;
  let h = w * (aspectH / aspectW);

  const scale = Math.min(maxW / w, maxH / h);
  if (allowUpscale || scale < 1) {
    w *= scale;
    h *= scale;
  }
  return { w, h };
}

/**
 * Create a clean transparent <p:sp> MCQ textbox shape with custom geometry and text styling.
 */
function createMcqTextBoxShape(slideDoc, id, name, leftPt, topPt, widthPt, heightPt, opts = {}) {
  const fontPt = Number(opts.fontPt) > 0 ? Number(opts.fontPt) : DEFAULT_FONT_SIZE_PT;
  const colorHex = String(opts.color || 'FFFFFF').replace('#', '').toUpperCase() || 'FFFFFF';
  const fontFamily = String(opts.fontFamily || 'Arial').trim() || 'Arial';
  const bold = Boolean(opts.bold);
  const placeholder = opts.placeholder || name;

  const sp = slideDoc.createElementNS(NS_P, 'p:sp');

  const nvSpPr = slideDoc.createElementNS(NS_P, 'p:nvSpPr');
  const cNvPr = slideDoc.createElementNS(NS_P, 'p:cNvPr');
  cNvPr.setAttribute('id', String(id));
  cNvPr.setAttribute('name', name);
  const cNvSpPr = slideDoc.createElementNS(NS_P, 'p:cNvSpPr');
  cNvSpPr.setAttribute('txBox', '1');
  nvSpPr.appendChild(cNvPr);
  nvSpPr.appendChild(cNvSpPr);
  nvSpPr.appendChild(slideDoc.createElementNS(NS_P, 'p:nvPr'));

  const spPr = slideDoc.createElementNS(NS_P, 'p:spPr');
  const xfrm = slideDoc.createElementNS(NS_A, 'a:xfrm');
  const off = slideDoc.createElementNS(NS_A, 'a:off');
  off.setAttribute('x', String(Math.round(leftPt * EMU_PER_PT)));
  off.setAttribute('y', String(Math.round(topPt * EMU_PER_PT)));
  const ext = slideDoc.createElementNS(NS_A, 'a:ext');
  ext.setAttribute('cx', String(Math.round(widthPt * EMU_PER_PT)));
  ext.setAttribute('cy', String(Math.round(heightPt * EMU_PER_PT)));
  xfrm.appendChild(off);
  xfrm.appendChild(ext);

  const prstGeom = slideDoc.createElementNS(NS_A, 'a:prstGeom');
  prstGeom.setAttribute('prst', 'rect');
  prstGeom.appendChild(slideDoc.createElementNS(NS_A, 'a:avLst'));

  spPr.appendChild(xfrm);
  spPr.appendChild(prstGeom);
  spPr.appendChild(slideDoc.createElementNS(NS_A, 'a:noFill'));
  const ln = slideDoc.createElementNS(NS_A, 'a:ln');
  ln.appendChild(slideDoc.createElementNS(NS_A, 'a:noFill'));
  spPr.appendChild(ln);

  const txBody = slideDoc.createElementNS(NS_P, 'p:txBody');
  const bodyPr = slideDoc.createElementNS(NS_A, 'a:bodyPr');
  bodyPr.setAttribute('wrap', 'square');
  bodyPr.setAttribute('lIns', '91440');
  bodyPr.setAttribute('rIns', '91440');
  bodyPr.setAttribute('tIns', '45720');
  bodyPr.setAttribute('bIns', '45720');
  bodyPr.appendChild(slideDoc.createElementNS(NS_A, 'a:noAutofit'));
  txBody.appendChild(bodyPr);
  txBody.appendChild(slideDoc.createElementNS(NS_A, 'a:lstStyle'));

  const pEl = slideDoc.createElementNS(NS_A, 'a:p');
  const pPr = slideDoc.createElementNS(NS_A, 'a:pPr');
  pPr.setAttribute('algn', 'l');
  pEl.appendChild(pPr);

  const rEl = slideDoc.createElementNS(NS_A, 'a:r');
  const rPr = slideDoc.createElementNS(NS_A, 'a:rPr');
  rPr.setAttribute('lang', 'en-US');
  rPr.setAttribute('sz', String(Math.round(fontPt * 100)));
  if (bold) rPr.setAttribute('b', '1');
  const solidFill = slideDoc.createElementNS(NS_A, 'a:solidFill');
  const srgbClr = slideDoc.createElementNS(NS_A, 'a:srgbClr');
  srgbClr.setAttribute('val', colorHex);
  solidFill.appendChild(srgbClr);
  rPr.appendChild(solidFill);
  const latin = slideDoc.createElementNS(NS_A, 'a:latin');
  latin.setAttribute('typeface', fontFamily);
  rPr.appendChild(latin);

  const tEl = slideDoc.createElementNS(NS_A, 'a:t');
  tEl.appendChild(slideDoc.createTextNode(placeholder));
  rEl.appendChild(rPr);
  rEl.appendChild(tEl);
  pEl.appendChild(rEl);

  const endPara = slideDoc.createElementNS(NS_A, 'a:endParaRPr');
  endPara.setAttribute('lang', 'en-US');
  endPara.setAttribute('sz', String(Math.round(fontPt * 100)));
  pEl.appendChild(endPara);

  txBody.appendChild(pEl);

  sp.appendChild(nvSpPr);
  sp.appendChild(spPr);
  sp.appendChild(txBody);
  return sp;
}

/**
 * Apply font family and/or size override onto a shapeInfo's cloned rPrTemplate.
 */
function applyFontOverrideToShapeInfo(slideDoc, shapeInfo, fontFamily, fontSizeOverridePt) {
  if (!shapeInfo || !shapeInfo.rPrTemplate) return;
  if (fontFamily && String(fontFamily).trim()) {
    const cleanFamily = String(fontFamily).trim();
    const rPr = shapeInfo.rPrTemplate;
    for (const tag of ['latin', 'ea', 'cs']) {
      const existing = findDirectChild(rPr, tag);
      if (existing) rPr.removeChild(existing);
    }
    const anchor =
      findDirectChild(rPr, 'sym') ||
      findDirectChild(rPr, 'hlinkClick') ||
      findDirectChild(rPr, 'hlinkMouseOver') ||
      findDirectChild(rPr, 'rtl') ||
      findDirectChild(rPr, 'extLst');
    for (const tag of ['latin', 'ea', 'cs']) {
      const el = slideDoc.createElementNS(NS_A, `a:${tag}`);
      el.setAttribute('typeface', cleanFamily);
      if (anchor) rPr.insertBefore(el, anchor);
      else rPr.appendChild(el);
    }
  }
  const sz = Number(fontSizeOverridePt);
  if (Number.isFinite(sz) && sz >= 10 && sz <= 96) {
    shapeInfo.fontSizePt = sz;
    shapeInfo.rPrTemplate.setAttribute('sz', String(Math.round(sz * 100)));
  }
}

/**
 * Apply paragraph horizontal alignment (e.g. 'justify', 'left', 'center', 'right')
 * onto shapeInfo's pPrTemplate, creating/normalizing an <a:pPr> element if needed.
 */
function applyQuestionAlignToShapeInfo(slideDoc, shapeInfo, questionAlign) {
  if (!shapeInfo || !questionAlign) return;
  const algnMap = {
    left: 'l',
    l: 'l',
    center: 'ctr',
    ctr: 'ctr',
    right: 'r',
    r: 'r',
    justify: 'just',
    just: 'just'
  };
  const algnCode = algnMap[String(questionAlign).trim().toLowerCase()];
  if (!algnCode) return;

  if (!shapeInfo.pPrTemplate || localName(shapeInfo.pPrTemplate) !== 'pPr') {
    const pPr = slideDoc.createElementNS(NS_A, 'a:pPr');
    if (shapeInfo.pPrTemplate) {
      if (shapeInfo.pPrTemplate.attributes) {
        for (let i = 0; i < shapeInfo.pPrTemplate.attributes.length; i++) {
          const attr = shapeInfo.pPrTemplate.attributes[i];
          pPr.setAttribute(attr.name, attr.value);
        }
      }
      for (const ch of Array.from(shapeInfo.pPrTemplate.childNodes || [])) {
        pPr.appendChild(ch.cloneNode(true));
      }
    }
    shapeInfo.pPrTemplate = pPr;
  }

  shapeInfo.pPrTemplate.setAttribute('algn', algnCode);
}

/**
 * Create a clean full-bleed / aspect-fitted thumbnail slide XML (<p:sld showMasterSp="0">).
 */
function buildThumbnailSlideXml(slideWidthPt, slideHeightPt, imageRelId, natWidthPx, natHeightPx, name) {
  const slideCx = Math.round(slideWidthPt * EMU_PER_PT);
  const slideCy = Math.round(slideHeightPt * EMU_PER_PT);
  const w = natWidthPx > 0 ? natWidthPx : slideWidthPt;
  const h = natHeightPx > 0 ? natHeightPx : slideHeightPt;
  const imgAspect = w / h;
  const slideAspect = slideWidthPt / slideHeightPt;

  let picLeft = 0;
  let picTop = 0;
  let picW = slideWidthPt;
  let picH = slideHeightPt;

  if (Math.abs(imgAspect - slideAspect) / slideAspect > 0.025) {
    const scale = Math.min(slideWidthPt / w, slideHeightPt / h);
    picW = w * scale;
    picH = h * scale;
    picLeft = (slideWidthPt - picW) / 2;
    picTop = (slideHeightPt - picH) / 2;
  }

  const offX = Math.round(picLeft * EMU_PER_PT);
  const offY = Math.round(picTop * EMU_PER_PT);
  const extCx = Math.round(picW * EMU_PER_PT);
  const extCy = Math.round(picH * EMU_PER_PT);
  const safeName = String(name || 'Thumbnail')
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

  return {
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" showMasterSp="0">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${slideCx}" cy="${slideCy}"/><a:chOff x="0" y="0"/><a:chExt cx="${slideCx}" cy="${slideCy}"/></a:xfrm></p:grpSpPr>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="2" name="Thumbnail_${safeName}"/>
          <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="${imageRelId}"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`,
    bounds: { leftPt: picLeft, topPt: picTop, widthPt: picW, heightPt: picH }
  };
}

/**
 * Add any missing MCQ shapes (MCQ_Question, MCQ_Option1..4, optional MCQ_Option5) onto slideDoc.
 */
function ensureMcqShapesOnSlide(slideDoc, slideWidthPt, slideHeightPt, shapeConfig = {}) {
  const spTree = findFirstDescendant(slideDoc.documentElement, 'spTree');
  if (!spTree) throw new Error('Slide has no <p:spTree>.');

  const existing = findNamedShapes(spTree);
  let nextId = getMaxShapeId(slideDoc) + 1;

  const leftPct = Math.max(0, Math.min(80, Number(shapeConfig.leftPct ?? 6)));
  const topPct = Math.max(0, Math.min(80, Number(shapeConfig.topPct ?? 14)));
  const widthPct = Math.max(15, Math.min(100 - leftPct, Number(shapeConfig.widthPct ?? 88)));

  const leftPt = slideWidthPt * (leftPct / 100);
  const topPt = slideHeightPt * (topPct / 100);
  const widthPt = slideWidthPt * (widthPct / 100);

  const qFontPt = Math.max(12, Math.min(72, Number(shapeConfig.qFontPt ?? 26)));
  const optFontPt = Math.max(12, Math.min(72, Number(shapeConfig.optFontPt ?? 24)));
  const qColor = shapeConfig.qColor || '#FFFFFF';
  const optColor = shapeConfig.optColor || '#FFFFFF';
  const fontFamily = shapeConfig.fontFamily || 'Cambria';
  const qBold = shapeConfig.qBold !== false;
  const optBold = Boolean(shapeConfig.optBold);
  const includeOption5 = Boolean(shapeConfig.includeOption5);

  const qHeightPt = Math.max(60, qFontPt * 2.8);
  const optHeightPt = Math.max(36, optFontPt * 1.6);

  const added = [];
  if (!existing.has('MCQ_Question')) {
    spTree.appendChild(
      createMcqTextBoxShape(slideDoc, nextId++, 'MCQ_Question', leftPt, topPt, widthPt, qHeightPt, {
        fontPt: qFontPt,
        color: qColor,
        fontFamily,
        bold: qBold,
        placeholder: '1. Question text'
      })
    );
    added.push('MCQ_Question');
  }

  let optTop = topPt + qHeightPt + 8;
  const optionCount = includeOption5 ? 5 : 4;
  for (let i = 1; i <= optionCount; i++) {
    const name = `MCQ_Option${i}`;
    if (!existing.has(name)) {
      spTree.appendChild(
        createMcqTextBoxShape(slideDoc, nextId++, name, leftPt, optTop, widthPt, optHeightPt, {
          fontPt: optFontPt,
          color: optColor,
          fontFamily,
          bold: optBold,
          placeholder: `${OPTION_LETTERS[i - 1]}) Option ${i}`
        })
      );
      added.push(name);
    }
    optTop += optHeightPt;
  }

  return added;
}

/**
 * Build a generated .pptx by duplicating startSlideNumber for each parsed question.
 *
 * @param {Buffer} pptxBuffer
 * @param {Array} questions
 * @param {number} startSlideNumber (1-based)
 * @returns {Promise<{ buffer: Buffer, slidesGenerated: number, totalSlides: number }>}
 */
async function buildMcqPresentation(pptxBuffer, questions, startSlideNumber, options = {}) {
  const includePreview = Boolean(options && options.includePreview);
  const autoAddShapes = Boolean(options && options.autoAddShapes);
  const shapeConfig = (options && options.shapeConfig) || {};
  const fontOverride = (options && options.fontOverride) || {};
  const rawStartQ = options && options.startQuestionNumber;
  const startQuestionNumber =
    rawStartQ !== undefined && rawStartQ !== null && String(rawStartQ).trim() !== ''
      ? Number(rawStartQ)
      : 1;
  const rawQuestionAlign = String((options && options.questionAlign) || '').trim().toLowerCase();
  const questionAlign =
    rawQuestionAlign || (options && options.justifyQuestion ? 'justify' : '');
  const thumbnailPlacements = Array.isArray(options && options.thumbnailPlacements)
    ? options.thumbnailPlacements
    : [];
  if (!Buffer.isBuffer(pptxBuffer) || pptxBuffer.length === 0) {
    throw new Error('Uploaded .pptx template file is empty.');
  }
  if (!Number.isInteger(startSlideNumber) || startSlideNumber < 1) {
    throw new Error('startSlideNumber must be a positive integer (>= 1).');
  }
  if (!Number.isInteger(startQuestionNumber) || startQuestionNumber < 1) {
    throw new Error('startQuestionNumber must be a positive integer (>= 1).');
  }
  if (!Array.isArray(questions) || questions.length === 0) {
    throw new Error('No questions provided to generate slides.');
  }

  let zip;
  try {
    zip = await JSZip.loadAsync(pptxBuffer);
  } catch (err) {
    throw new Error(`Invalid .pptx archive: ${err.message}`);
  }

  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const presEntry = zip.file('ppt/presentation.xml');
  const presRelsEntry = zip.file('ppt/_rels/presentation.xml.rels');
  const contentTypesEntry = zip.file('[Content_Types].xml');
  if (!presEntry || !presRelsEntry || !contentTypesEntry) {
    throw new Error('Invalid .pptx structure: missing presentation.xml, presentation.xml.rels, or [Content_Types].xml.');
  }

  const presDoc = parser.parseFromString(await presEntry.async('string'), 'text/xml');
  const presRelsDoc = parser.parseFromString(await presRelsEntry.async('string'), 'text/xml');
  const ctDoc = parser.parseFromString(await contentTypesEntry.async('string'), 'text/xml');

  // Slide size
  const sldSz = findFirstDescendant(presDoc.documentElement, 'sldSz');
  const slideWidthPt = sldSz ? parseInt(sldSz.getAttribute('cx') || '0', 10) / EMU_PER_PT : 960;
  const slideHeightPt = sldSz ? parseInt(sldSz.getAttribute('cy') || '0', 10) / EMU_PER_PT : 540;
  const maxSlideBottomPt = slideHeightPt * MAX_SLIDE_HEIGHT_RATIO;

  // Locate slide list and target template slide
  const sldIdLst = findFirstDescendant(presDoc.documentElement, 'sldIdLst');
  if (!sldIdLst) {
    throw new Error('Invalid .pptx presentation.xml: missing sldIdLst.');
  }
  const sldIds = findDirectChildren(sldIdLst, 'sldId');
  if (startSlideNumber > sldIds.length) {
    throw new Error(
      `startSlideNumber (${startSlideNumber}) exceeds the total slide count (${sldIds.length}) in the template.`
    );
  }

  const targetSldIdNode = sldIds[startSlideNumber - 1];
  const targetPresRelId = getRelIdAttr(targetSldIdNode);

  // Map presentation rels
  const presRelElements = findDirectChildren(presRelsDoc.documentElement, 'Relationship');
  let templateSlideZipPath = '';
  let maxPresRelNum = 0;
  for (const rel of presRelElements) {
    const id = rel.getAttribute('Id') || '';
    const numMatch = /^rId(\d+)$/.exec(id);
    if (numMatch) maxPresRelNum = Math.max(maxPresRelNum, parseInt(numMatch[1], 10));
    if (id === targetPresRelId) {
      templateSlideZipPath = normalizeZipPath('ppt', rel.getAttribute('Target'));
    }
  }

  if (!templateSlideZipPath || !zip.file(templateSlideZipPath)) {
    throw new Error(`Could not resolve slide file for startSlideNumber=${startSlideNumber}.`);
  }

  let templateSlideXml = await zip.file(templateSlideZipPath).async('string');
  const templateSlideBaseName = templateSlideZipPath.split('/').pop();
  const templateSlideRelsPath = `ppt/slides/_rels/${templateSlideBaseName}.rels`;
  const templateSlideRelsXml = zip.file(templateSlideRelsPath)
    ? await zip.file(templateSlideRelsPath).async('string')
    : `<Relationships xmlns="${NS_REL_PKG}"></Relationships>`;

  // Validate (or auto-add) required named shapes on the template slide
  const probeDoc = parser.parseFromString(templateSlideXml, 'text/xml');
  const probeSpTree = findFirstDescendant(probeDoc.documentElement, 'spTree');
  if (!probeSpTree) {
    throw new Error(`Template slide ${startSlideNumber} has no <p:spTree>.`);
  }
  if (autoAddShapes) {
    const addedShapes = ensureMcqShapesOnSlide(probeDoc, slideWidthPt, slideHeightPt, shapeConfig);
    if (addedShapes.length > 0) {
      templateSlideXml = serializer.serializeToString(probeDoc);
    }
  }
  const probeShapes = findNamedShapes(probeSpTree);
  const requiredNames = ['MCQ_Question', 'MCQ_Option1', 'MCQ_Option2', 'MCQ_Option3', 'MCQ_Option4'];
  const missingNames = requiredNames.filter((n) => !probeShapes.has(n));
  if (missingNames.length > 0) {
    throw new Error(
      `Template slide ${startSlideNumber} is missing required named shape(s): ${missingNames.join(', ')}.`
    );
  }

  // Find max slide number, max sldId, and existing media filenames
  let maxSlideFileNum = 0;
  zip.forEach((relPath) => {
    const m = /^ppt\/slides\/slide(\d+)\.xml$/i.exec(relPath);
    if (m) maxSlideFileNum = Math.max(maxSlideFileNum, parseInt(m[1], 10));
  });

  let maxSldId = 255;
  for (const s of sldIds) {
    const idVal = parseInt(s.getAttribute('id') || '0', 10);
    if (Number.isFinite(idVal) && idVal > maxSldId) maxSldId = idVal;
  }

  // Track Content_Types Default extensions so added images never corrupt PowerPoint
  const existingExtensions = new Set();
  for (const def of findDirectChildren(ctDoc.documentElement, 'Default')) {
    const ext = (def.getAttribute('Extension') || '').toLowerCase();
    if (ext) existingExtensions.add(ext);
  }

  let mediaCounter = 1;
  while (
    zip.file(`ppt/media/mcq_img_${mediaCounter}.png`) ||
    zip.file(`ppt/media/mcq_img_${mediaCounter}.jpg`) ||
    zip.file(`ppt/media/mcq_img_${mediaCounter}.jpeg`)
  ) {
    mediaCounter++;
  }

  let insertAnchor = targetSldIdNode;
  let themeMap = null;
  let templateDecor = null;
  const previewSlides = [];
  const previewBySldIdEl = new Map();
  const previewAssets = new Map();
  let previewAssetSeq = 0;

  const registerPreviewAsset = (buffer, contentType) => {
    const key = `asset_${++previewAssetSeq}`;
    previewAssets.set(key, { buffer, contentType });
    return key;
  };

  if (includePreview) {
    themeMap = await parseThemeColorMap(zip);
    templateDecor = await extractTemplateDecor(
      zip,
      templateSlideXml,
      templateSlideRelsXml,
      themeMap,
      registerPreviewAsset
    );
  }

  for (let qIdx = 0; qIdx < questions.length; qIdx++) {
    const qData = questions[qIdx];
    const qNum = startQuestionNumber + qIdx;

    const slideDoc = parser.parseFromString(templateSlideXml, 'text/xml');
    const rootEl = slideDoc.documentElement;
    if (!rootEl.getAttribute('xmlns:a14')) rootEl.setAttribute('xmlns:a14', NS_A14);
    if (!rootEl.getAttribute('xmlns:m')) rootEl.setAttribute('xmlns:m', NS_M);
    if (!rootEl.getAttribute('xmlns:r')) rootEl.setAttribute('xmlns:r', NS_R);

    const spTree = findFirstDescendant(rootEl, 'spTree');
    const shapesMap = findNamedShapes(spTree);

    const qSp = shapesMap.get('MCQ_Question');
    const optSps = [
      shapesMap.get('MCQ_Option1'),
      shapesMap.get('MCQ_Option2'),
      shapesMap.get('MCQ_Option3'),
      shapesMap.get('MCQ_Option4')
    ];
    const opt5Sp = shapesMap.get('MCQ_Option5') || null;

    const qInfo = extractShapeInfo(qSp, slideDoc);
    const optInfos = optSps.map((sp) => extractShapeInfo(sp, slideDoc));
    const opt5Info = opt5Sp ? extractShapeInfo(opt5Sp, slideDoc) : null;

    if (fontOverride.fontFamily || fontOverride.qFontPt || fontOverride.optFontPt) {
      applyFontOverrideToShapeInfo(slideDoc, qInfo, fontOverride.fontFamily, fontOverride.qFontPt);
      optInfos.forEach((info) =>
        applyFontOverrideToShapeInfo(slideDoc, info, fontOverride.fontFamily, fontOverride.optFontPt)
      );
      if (opt5Info) {
        applyFontOverrideToShapeInfo(slideDoc, opt5Info, fontOverride.fontFamily, fontOverride.optFontPt);
      }
    }
    if (questionAlign) {
      applyQuestionAlignToShapeInfo(slideDoc, qInfo, questionAlign);
    }

    // Prepare question & option paragraphs with numbering / prefixes
    const qParagraphs = applyLeadingPrefix(
      qData.question.paragraphs,
      QUESTION_NUMBER_STRIP_RE,
      `${qNum}. `
    );

    const hasImageOptions = qData.hasImageOptions;
    const hasAnyOptionContent = qData.options.some((o) => o.hasContent);
    const optionCount = hasAnyOptionContent ? qData.options.length : 0; // 0 if descriptive question with blank option cells

    // Prepare text option paragraphs when not using horizontal image option cards
    let textOptionBoxes = [];
    if (!hasImageOptions && hasAnyOptionContent) {
      const prefixedOptions = qData.options.map((opt, idx) =>
        applyLeadingPrefix(opt.paragraphs, OPTION_PREFIX_STRIP_RE, `${OPTION_LETTERS[idx]}) `)
      );

      if (optionCount === 5 && !opt5Sp) {
        // Append 5th option onto MCQ_Option4 on a new line
        textOptionBoxes = [
          { sp: optSps[0], info: optInfos[0], paragraphs: prefixedOptions[0] },
          { sp: optSps[1], info: optInfos[1], paragraphs: prefixedOptions[1] },
          { sp: optSps[2], info: optInfos[2], paragraphs: prefixedOptions[2] },
          {
            sp: optSps[3],
            info: optInfos[3],
            paragraphs: [...prefixedOptions[3], ...prefixedOptions[4]]
          }
        ];
      } else {
        textOptionBoxes = prefixedOptions.map((paras, idx) => ({
          sp: idx < 4 ? optSps[idx] : opt5Sp,
          info: idx < 4 ? optInfos[idx] : opt5Info,
          paragraphs: paras
        }));
      }
    }

    // Prepare question images geometry (independent of font size, stacked below MCQ_Question)
    const qImagesLayout = qData.question.images.map((img) => {
      const { w, h } = fitImageAspect(img, qInfo.widthPt, QUESTION_IMG_MAX_H_PT, false);
      return { img, w, h };
    });

    // 90% slide height floor guard loop
    let qFontPt = qInfo.fontSizePt;
    let optFontPt = optInfos[0].fontSizePt;
    let layoutResult = null;

    while (true) {
      const qHeightPt = measureShapeHeightPt(qInfo, qParagraphs, qFontPt);
      let curY = qInfo.topPt + qHeightPt;

      // Stack question images below MCQ_Question with 4 pt vertical padding
      const placedQImages = [];
      for (const item of qImagesLayout) {
        const imgTop = curY + QUESTION_IMG_PAD_PT;
        placedQImages.push({
          img: item.img,
          leftPt: qInfo.leftPt,
          topPt: imgTop,
          widthPt: item.w,
          heightPt: item.h
        });
        curY = imgTop + item.h + QUESTION_IMG_PAD_PT;
      }

      let bottomEdgePt = curY;
      const placedTextOptions = [];
      const placedOptionCards = [];

      if (hasImageOptions) {
        const cardRowTop = placedQImages.length > 0 ? curY : curY + QUESTION_IMG_PAD_PT;
        const slotWidth =
          (qInfo.widthPt - OPTION_CARD_GAP_PT * (optionCount - 1)) / optionCount;

        for (let i = 0; i < optionCount; i++) {
          const slotLeft = qInfo.leftPt + i * (slotWidth + OPTION_CARD_GAP_PT);
          const optCell = qData.options[i];
          const optImg = optCell.images[0] || null;
          let picLayout = null;
          if (optImg) {
            const innerW = Math.max(10, slotWidth - OPTION_CARD_PAD_PT * 2);
            const innerH = OPTION_CARD_HEIGHT_PT - OPTION_CARD_PAD_PT * 2; // 78 pt
            const { w, h } = fitImageAspect(optImg, innerW, innerH, true);
            picLayout = {
              img: optImg,
              leftPt: slotLeft + (slotWidth - w) / 2,
              topPt: cardRowTop + (OPTION_CARD_HEIGHT_PT - h) / 2,
              widthPt: w,
              heightPt: h
            };
          }

          const labelTop = cardRowTop + OPTION_CARD_HEIGHT_PT + OPTION_LABEL_GAP_PT;
          placedOptionCards.push({
            letter: OPTION_LETTERS[i],
            slotLeft,
            cardRowTop,
            slotWidth,
            picLayout,
            labelTop
          });
          bottomEdgePt = Math.max(bottomEdgePt, labelTop + OPTION_LABEL_HEIGHT_PT);
        }
      } else {
        // Zero-gap vertical stacking for text options
        for (const box of textOptionBoxes) {
          const optTop = curY + BOX_GAP_PT;
          const optHeight = measureShapeHeightPt(box.info, box.paragraphs, optFontPt);
          placedTextOptions.push({
            sp: box.sp,
            info: box.info,
            paragraphs: box.paragraphs,
            topPt: optTop,
            heightPt: optHeight
          });
          curY = optTop + optHeight;
        }
        bottomEdgePt = curY;
      }

      layoutResult = {
        qHeightPt,
        placedQImages,
        placedTextOptions,
        placedOptionCards,
        bottomEdgePt
      };

      if (bottomEdgePt <= maxSlideBottomPt) {
        break;
      }

      const canStepQ = qFontPt > MIN_FONT_SIZE_PT;
      const canStepOpt = optFontPt > MIN_FONT_SIZE_PT;
      if (!canStepQ && !canStepOpt) {
        break;
      }

      if (canStepQ) qFontPt = Math.max(MIN_FONT_SIZE_PT, qFontPt - 1);
      if (canStepOpt) optFontPt = Math.max(MIN_FONT_SIZE_PT, optFontPt - 1);
    }

    // Apply layout & content to MCQ_Question
    setShapeGeometry(qSp, null, qInfo.topPt, null, layoutResult.qHeightPt);
    populateShapeTextBody(qSp, qInfo, qParagraphs, qFontPt, slideDoc);

    // Prepare slide .rels for this duplicated slide
    const slideRelsDoc = parser.parseFromString(templateSlideRelsXml, 'text/xml');
    const relsRoot = slideRelsDoc.documentElement;
    // Strip notesSlide relationships so duplicated slides don't share one notesSlide
    for (const rel of findDirectChildren(relsRoot, 'Relationship')) {
      const type = rel.getAttribute('Type') || '';
      if (type.endsWith('/notesSlide')) {
        relsRoot.removeChild(rel);
      }
    }

    let maxSlideRelNum = 0;
    for (const rel of findDirectChildren(relsRoot, 'Relationship')) {
      const m = /^rId(\d+)$/.exec(rel.getAttribute('Id') || '');
      if (m) maxSlideRelNum = Math.max(maxSlideRelNum, parseInt(m[1], 10));
    }

    const addSlideImage = (img) => {
      const mediaFilename = `mcq_img_${mediaCounter++}.${img.ext}`;
      const mediaZipPath = `ppt/media/${mediaFilename}`;
      zip.file(mediaZipPath, img.buffer);

      if (!existingExtensions.has(img.ext)) {
        existingExtensions.add(img.ext);
        const defEl = ctDoc.createElementNS(NS_CT, 'Default');
        defEl.setAttribute('Extension', img.ext);
        defEl.setAttribute('ContentType', img.contentType);
        ctDoc.documentElement.appendChild(defEl);
      }

      const relId = `rId${++maxSlideRelNum}`;
      const relEl = slideRelsDoc.createElementNS(NS_REL_PKG, 'Relationship');
      relEl.setAttribute('Id', relId);
      relEl.setAttribute('Type', REL_TYPE_IMAGE);
      relEl.setAttribute('Target', `../media/${mediaFilename}`);
      relsRoot.appendChild(relEl);
      return relId;
    };

    let nextShapeId = getMaxShapeId(slideDoc) + 1;

    // Place question images
    for (let i = 0; i < layoutResult.placedQImages.length; i++) {
      const item = layoutResult.placedQImages[i];
      const rId = addSlideImage(item.img);
      const picEl = createPictureElement(
        slideDoc,
        nextShapeId++,
        `MCQ_Question_Image_${i + 1}`,
        rId,
        item.leftPt,
        item.topPt,
        item.widthPt,
        item.heightPt
      );
      spTree.appendChild(picEl);
    }

    if (hasImageOptions) {
      // Collapse MCQ_Option1..MCQ_Option5
      for (const sp of optSps) collapseShape(sp, slideDoc);
      if (opt5Sp) collapseShape(opt5Sp, slideDoc);

      for (let i = 0; i < layoutResult.placedOptionCards.length; i++) {
        const card = layoutResult.placedOptionCards[i];
        const cardEl = createOptionCardElement(
          slideDoc,
          nextShapeId++,
          `MCQ_OptionCard_${i + 1}`,
          card.slotLeft,
          card.cardRowTop,
          card.slotWidth,
          OPTION_CARD_HEIGHT_PT
        );
        spTree.appendChild(cardEl);

        if (card.picLayout) {
          const rId = addSlideImage(card.picLayout.img);
          const picEl = createPictureElement(
            slideDoc,
            nextShapeId++,
            `MCQ_OptionImage_${i + 1}`,
            rId,
            card.picLayout.leftPt,
            card.picLayout.topPt,
            card.picLayout.widthPt,
            card.picLayout.heightPt
          );
          spTree.appendChild(picEl);
        }

        const labelEl = createOptionLabelElement(
          slideDoc,
          nextShapeId++,
          `MCQ_OptionLabel_${i + 1}`,
          card.letter,
          card.slotLeft,
          card.labelTop,
          card.slotWidth,
          OPTION_LABEL_HEIGHT_PT,
          qInfo,
          qFontPt
        );
        spTree.appendChild(labelEl);
      }
    } else if (!hasAnyOptionContent) {
      // Descriptive / optionless row: collapse all option shapes cleanly
      for (const sp of optSps) collapseShape(sp, slideDoc);
      if (opt5Sp) collapseShape(opt5Sp, slideDoc);
    } else {
      // Apply text options
      for (const box of layoutResult.placedTextOptions) {
        setShapeGeometry(box.sp, null, box.topPt, null, box.heightPt);
        populateShapeTextBody(box.sp, box.info, box.paragraphs, optFontPt, slideDoc);
      }
      if (opt5Sp && optionCount < 5) {
        collapseShape(opt5Sp, slideDoc);
      }
    }

    // Write new slide XML and .rels into zip
    const newSlideNum = ++maxSlideFileNum;
    const newSlideZipPath = `ppt/slides/slide${newSlideNum}.xml`;
    const newSlideRelsZipPath = `ppt/slides/_rels/slide${newSlideNum}.xml.rels`;
    zip.file(newSlideZipPath, serializer.serializeToString(slideDoc));
    zip.file(newSlideRelsZipPath, serializer.serializeToString(slideRelsDoc));

    // Register in [Content_Types].xml
    const ctOverride = ctDoc.createElementNS(NS_CT, 'Override');
    ctOverride.setAttribute('PartName', `/ppt/slides/slide${newSlideNum}.xml`);
    ctOverride.setAttribute('ContentType', CT_SLIDE);
    ctDoc.documentElement.appendChild(ctOverride);

    // Register in ppt/_rels/presentation.xml.rels
    const newPresRelId = `rId${++maxPresRelNum}`;
    const presRelEl = presRelsDoc.createElementNS(NS_REL_PKG, 'Relationship');
    presRelEl.setAttribute('Id', newPresRelId);
    presRelEl.setAttribute('Type', REL_TYPE_SLIDE);
    presRelEl.setAttribute('Target', `slides/slide${newSlideNum}.xml`);
    presRelsDoc.documentElement.appendChild(presRelEl);

    // Insert <p:sldId> sequentially right after startSlideNumber
    const newSldIdEl = presDoc.createElementNS(NS_P, 'p:sldId');
    newSldIdEl.setAttribute('id', String(++maxSldId));
    newSldIdEl.setAttributeNS(NS_R, 'r:id', newPresRelId);
    if (insertAnchor.nextSibling) {
      sldIdLst.insertBefore(newSldIdEl, insertAnchor.nextSibling);
    } else {
      sldIdLst.appendChild(newSldIdEl);
    }
    insertAnchor = newSldIdEl;

    if (includePreview) {
      const qStyle = extractRPrVisualStyle(qInfo.rPrTemplate, qInfo.pPrTemplate, themeMap);
      const qBoxPreview = {
        kind: 'question',
        name: 'MCQ_Question',
        leftPt: qInfo.leftPt,
        topPt: qInfo.topPt,
        widthPt: qInfo.widthPt,
        heightPt: layoutResult.qHeightPt,
        marginsPt: {
          left: qInfo.marginLeft,
          right: qInfo.marginRight,
          top: qInfo.marginTop,
          bottom: qInfo.marginBottom
        },
        style: { ...qStyle, fontSizePt: qFontPt },
        paragraphs: buildPreviewParagraphs(qParagraphs)
      };

      const qImagesPreview = layoutResult.placedQImages.map((item, idx) => {
        if (!item.img._previewAssetKey) {
          item.img._previewAssetKey = registerPreviewAsset(item.img.buffer, item.img.contentType);
        }
        return {
          kind: 'questionImage',
          name: `MCQ_Question_Image_${idx + 1}`,
          leftPt: item.leftPt,
          topPt: item.topPt,
          widthPt: item.widthPt,
          heightPt: item.heightPt,
          assetKey: item.img._previewAssetKey
        };
      });

      let optionPreviewItems = [];
      if (hasImageOptions) {
        optionPreviewItems = layoutResult.placedOptionCards.map((card, idx) => {
          let imageObj = null;
          if (card.picLayout) {
            if (!card.picLayout.img._previewAssetKey) {
              card.picLayout.img._previewAssetKey = registerPreviewAsset(
                card.picLayout.img.buffer,
                card.picLayout.img.contentType
              );
            }
            imageObj = {
              leftPt: card.picLayout.leftPt,
              topPt: card.picLayout.topPt,
              widthPt: card.picLayout.widthPt,
              heightPt: card.picLayout.heightPt,
              assetKey: card.picLayout.img._previewAssetKey
            };
          }
          return {
            kind: 'optionCard',
            letter: card.letter,
            cardName: `MCQ_OptionCard_${idx + 1}`,
            leftPt: card.slotLeft,
            topPt: card.cardRowTop,
            widthPt: card.slotWidth,
            heightPt: OPTION_CARD_HEIGHT_PT,
            image: imageObj,
            label: {
              leftPt: card.slotLeft,
              topPt: card.labelTop,
              widthPt: card.slotWidth,
              heightPt: OPTION_LABEL_HEIGHT_PT,
              style: { ...qStyle, bold: true, align: 'center', fontSizePt: qFontPt }
            }
          };
        });
      } else {
        optionPreviewItems = layoutResult.placedTextOptions.map((box, idx) => {
          const oStyle = extractRPrVisualStyle(box.info.rPrTemplate, box.info.pPrTemplate, themeMap);
          return {
            kind: 'optionText',
            name: `MCQ_Option${idx + 1}`,
            leftPt: box.info.leftPt,
            topPt: box.topPt,
            widthPt: box.info.widthPt,
            heightPt: box.heightPt,
            marginsPt: {
              left: box.info.marginLeft,
              right: box.info.marginRight,
              top: box.info.marginTop,
              bottom: box.info.marginBottom
            },
            style: { ...oStyle, fontSizePt: optFontPt },
            paragraphs: buildPreviewParagraphs(box.paragraphs)
          };
        });
      }

      const mathCount = [qParagraphs, ...qData.options.map((o) => o.paragraphs)]
        .flat()
        .reduce((acc, p) => acc + p.runs.filter((r) => r.type === 'math').length, 0);

      const previewObj = {
        kind: 'question',
        questionNumber: qNum,
        slidePosition: startSlideNumber + qIdx + 1,
        slideWidthPt,
        slideHeightPt,
        questionBox: qBoxPreview,
        questionImages: qImagesPreview,
        options: optionPreviewItems,
        metrics: {
          qFontPt,
          optFontPt,
          bottomEdgePt: Number(layoutResult.bottomEdgePt.toFixed(1)),
          maxAllowedBottomPt: Number(maxSlideBottomPt.toFixed(1)),
          heightRatioPct: Number(((layoutResult.bottomEdgePt / slideHeightPt) * 100).toFixed(1)),
          withinLimit: layoutResult.bottomEdgePt <= maxSlideBottomPt + 0.01,
          hasImageOptions,
          optionCount,
          questionImageCount: qImagesPreview.length,
          mathCount
        }
      };
      previewSlides.push(previewObj);
      previewBySldIdEl.set(newSldIdEl, previewObj);
    }
  }

  // Insert any requested thumbnail slides at their exact target positions
  if (thumbnailPlacements.length > 0) {
    // Resolve a slideLayout relationship target for valid thumbnail slides
    let slideLayoutTarget = '../slideLayouts/slideLayout1.xml';
    const tplRelsDoc = parser.parseFromString(templateSlideRelsXml, 'text/xml');
    for (const rel of findDirectChildren(tplRelsDoc.documentElement, 'Relationship')) {
      if ((rel.getAttribute('Type') || '').endsWith('/slideLayout')) {
        slideLayoutTarget = rel.getAttribute('Target');
        break;
      }
    }

    const resolvePositionNum = (pos) => {
      if (pos === 'start') return 1;
      if (pos === 'before-questions') return startSlideNumber + 1;
      if (pos === 'after-questions') return startSlideNumber + questions.length + 1;
      if (pos === 'end' || pos === undefined || pos === null || pos === '') return Number.MAX_SAFE_INTEGER;
      const parsedPos = Number(pos);
      return Number.isInteger(parsedPos) && parsedPos >= 1 ? parsedPos : Number.MAX_SAFE_INTEGER;
    };

    const sortedThumbs = thumbnailPlacements
      .map((item, idx) => ({ item, idx, posNum: resolvePositionNum(item.position) }))
      .sort((a, b) => (a.posNum !== b.posNum ? a.posNum - b.posNum : a.idx - b.idx));

    for (const entry of sortedThumbs) {
      const thm = entry.item;
      if (!thm || !Buffer.isBuffer(thm.buffer) || thm.buffer.length === 0) continue;
      const cleanExt = String(thm.ext || 'png').toLowerCase();
      const contentType = thm.contentType || `image/${cleanExt === 'jpg' ? 'jpeg' : cleanExt}`;
      const mediaFilename = `mcq_thumb_${mediaCounter++}.${cleanExt}`;
      zip.file(`ppt/media/${mediaFilename}`, thm.buffer);

      if (!existingExtensions.has(cleanExt)) {
        existingExtensions.add(cleanExt);
        const defEl = ctDoc.createElementNS(NS_CT, 'Default');
        defEl.setAttribute('Extension', cleanExt);
        defEl.setAttribute('ContentType', contentType);
        ctDoc.documentElement.appendChild(defEl);
      }

      const thumbLayout = buildThumbnailSlideXml(
        slideWidthPt,
        slideHeightPt,
        'rId2',
        thm.natWidthPx,
        thm.natHeightPx,
        thm.name
      );

      const thumbSlideNum = ++maxSlideFileNum;
      zip.file(`ppt/slides/slide${thumbSlideNum}.xml`, thumbLayout.xml);
      zip.file(
        `ppt/slides/_rels/slide${thumbSlideNum}.xml.rels`,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_REL_PKG}">\n  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="${slideLayoutTarget}"/>\n  <Relationship Id="rId2" Type="${REL_TYPE_IMAGE}" Target="../media/${mediaFilename}"/>\n</Relationships>`
      );

      const ctOverride = ctDoc.createElementNS(NS_CT, 'Override');
      ctOverride.setAttribute('PartName', `/ppt/slides/slide${thumbSlideNum}.xml`);
      ctOverride.setAttribute('ContentType', CT_SLIDE);
      ctDoc.documentElement.appendChild(ctOverride);

      const newPresRelId = `rId${++maxPresRelNum}`;
      const presRelEl = presRelsDoc.createElementNS(NS_REL_PKG, 'Relationship');
      presRelEl.setAttribute('Id', newPresRelId);
      presRelEl.setAttribute('Type', REL_TYPE_SLIDE);
      presRelEl.setAttribute('Target', `slides/slide${thumbSlideNum}.xml`);
      presRelsDoc.documentElement.appendChild(presRelEl);

      const thumbSldIdEl = presDoc.createElementNS(NS_P, 'p:sldId');
      thumbSldIdEl.setAttribute('id', String(++maxSldId));
      thumbSldIdEl.setAttributeNS(NS_R, 'r:id', newPresRelId);

      const currentSldIds = findDirectChildren(sldIdLst, 'sldId');
      const insertIdx =
        entry.posNum === Number.MAX_SAFE_INTEGER
          ? currentSldIds.length
          : Math.max(0, Math.min(currentSldIds.length, entry.posNum - 1));
      if (insertIdx >= currentSldIds.length) {
        sldIdLst.appendChild(thumbSldIdEl);
      } else {
        sldIdLst.insertBefore(thumbSldIdEl, currentSldIds[insertIdx]);
      }

      if (includePreview) {
        const assetKey = registerPreviewAsset(thm.buffer, contentType);
        previewBySldIdEl.set(thumbSldIdEl, {
          kind: 'thumbnail',
          name: thm.name || 'Thumbnail Slide',
          slidePosition: insertIdx + 1,
          slideWidthPt,
          slideHeightPt,
          assetKey,
          bounds: thumbLayout.bounds,
          metrics: {
            isThumbnail: true,
            widthPx: thm.natWidthPx || 1280,
            heightPx: thm.natHeightPx || 720
          }
        });
      }
    }
  }

  const finalSldIds = findDirectChildren(sldIdLst, 'sldId');
  let finalPreviewSlides = previewSlides;
  let deckSlides = [];
  if (includePreview) {
    finalPreviewSlides = [];
    const relTargetById = new Map();
    for (const rel of findDirectChildren(presRelsDoc.documentElement, 'Relationship')) {
      relTargetById.set(rel.getAttribute('Id') || '', normalizeZipPath('ppt', rel.getAttribute('Target')));
    }

    for (let idx = 0; idx < finalSldIds.length; idx++) {
      const el = finalSldIds[idx];
      const pObj = previewBySldIdEl.get(el);
      if (pObj) {
        pObj.slidePosition = idx + 1;
        finalPreviewSlides.push(pObj);
        deckSlides.push(pObj);
      } else {
        const rId = getRelIdAttr(el);
        const slidePath = relTargetById.get(rId);
        let decor = { backgroundColor: '#FFFFFF', backgroundImageKey: null, decorElements: [] };
        let titlePreview = '';
        if (slidePath && zip.file(slidePath)) {
          const sXml = await zip.file(slidePath).async('string');
          const sBase = slidePath.split('/').pop();
          const sRelsPath = `ppt/slides/_rels/${sBase}.rels`;
          const sRelsXml = zip.file(sRelsPath) ? await zip.file(sRelsPath).async('string') : '';
          decor = await extractTemplateDecor(zip, sXml, sRelsXml, themeMap, registerPreviewAsset);

          const sDoc = parser.parseFromString(sXml, 'text/xml');
          const tNodes = sDoc.getElementsByTagNameNS(NS_A, 't');
          const snippets = [];
          for (let t = 0; t < tNodes.length; t++) {
            const txt = (tNodes[t].textContent || '').trim();
            if (txt) snippets.push(txt);
            if (snippets.join(' ').length >= 50) break;
          }
          titlePreview = snippets.join(' ').slice(0, 50);
        }
        deckSlides.push({
          kind: 'template',
          name: titlePreview || `Slide ${idx + 1}`,
          slidePosition: idx + 1,
          slideWidthPt,
          slideHeightPt,
          decor
        });
      }
    }
  }

  zip.file('ppt/presentation.xml', serializer.serializeToString(presDoc));
  zip.file('ppt/_rels/presentation.xml.rels', serializer.serializeToString(presRelsDoc));
  zip.file('[Content_Types].xml', serializer.serializeToString(ctDoc));

  const outBuffer = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 }
  });

  return {
    buffer: outBuffer,
    slidesGenerated: finalPreviewSlides.length || questions.length + thumbnailPlacements.length,
    totalSlides: finalSldIds.length,
    slideWidthPt,
    slideHeightPt,
    ...(includePreview
      ? { templateDecor, previewAssets, previewSlides: finalPreviewSlides, deckSlides }
      : {})
  };
}

/**
 * Inspect a .pptx template to list slides, detect MCQ shapes, and recommend startSlideNumber.
 */
async function inspectPptxTemplate(pptxBuffer) {
  if (!Buffer.isBuffer(pptxBuffer) || pptxBuffer.length === 0) {
    throw new Error('Uploaded .pptx template file is empty.');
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
  const sldSz = findFirstDescendant(presDoc.documentElement, 'sldSz');
  const slideWidthPt = sldSz ? parseInt(sldSz.getAttribute('cx') || '0', 10) / EMU_PER_PT : 960;
  const slideHeightPt = sldSz ? parseInt(sldSz.getAttribute('cy') || '0', 10) / EMU_PER_PT : 540;

  const sldIdLst = findFirstDescendant(presDoc.documentElement, 'sldIdLst');
  const sldIds = sldIdLst ? findDirectChildren(sldIdLst, 'sldId') : [];

  const relMap = new Map();
  for (const rel of findDirectChildren(presRelsDoc.documentElement, 'Relationship')) {
    relMap.set(rel.getAttribute('Id') || '', normalizeZipPath('ppt', rel.getAttribute('Target')));
  }

  const themeMap = await parseThemeColorMap(zip);
  const assets = new Map();
  let assetSeq = 0;
  const registerAsset = (buffer, contentType) => {
    const key = `insp_${++assetSeq}`;
    assets.set(key, { buffer, contentType });
    return key;
  };

  const requiredNames = ['MCQ_Question', 'MCQ_Option1', 'MCQ_Option2', 'MCQ_Option3', 'MCQ_Option4'];
  const slides = [];

  for (let idx = 0; idx < sldIds.length; idx++) {
    const rId = getRelIdAttr(sldIds[idx]);
    const slidePath = relMap.get(rId);
    let hasMcqShapes = false;
    let hasOption5 = false;
    let missingShapes = [...requiredNames];
    let titlePreview = '';
    let decor = { backgroundColor: '#FFFFFF', backgroundImageKey: null, decorElements: [] };
    let existingMcqBox = null;

    if (slidePath && zip.file(slidePath)) {
      const slideXml = await zip.file(slidePath).async('string');
      const baseName = slidePath.split('/').pop();
      const relsPath = `ppt/slides/_rels/${baseName}.rels`;
      const slideRelsXml = zip.file(relsPath) ? await zip.file(relsPath).async('string') : '';

      const slideDoc = parser.parseFromString(slideXml, 'text/xml');
      const spTree = findFirstDescendant(slideDoc.documentElement, 'spTree');
      if (spTree) {
        const named = findNamedShapes(spTree);
        missingShapes = requiredNames.filter((n) => !named.has(n));
        hasMcqShapes = missingShapes.length === 0;
        hasOption5 = named.has('MCQ_Option5');

        if (named.has('MCQ_Question')) {
          const qi = extractShapeInfo(named.get('MCQ_Question'), slideDoc);
          existingMcqBox = {
            leftPct: Number(((qi.leftPt / slideWidthPt) * 100).toFixed(1)),
            topPct: Number(((qi.topPt / slideHeightPt) * 100).toFixed(1)),
            widthPct: Number(((qi.widthPt / slideWidthPt) * 100).toFixed(1)),
            qFontPt: qi.fontSizePt
          };
        }

        const tNodes = slideDoc.getElementsByTagNameNS(NS_A, 't');
        const snippets = [];
        for (let t = 0; t < tNodes.length; t++) {
          const txt = (tNodes[t].textContent || '').trim();
          if (txt) snippets.push(txt);
          if (snippets.join(' ').length >= 60) break;
        }
        titlePreview = snippets.join(' ').slice(0, 60);
      }

      decor = await extractTemplateDecor(zip, slideXml, slideRelsXml, themeMap, registerAsset);
    }

    slides.push({
      slideNumber: idx + 1,
      hasMcqShapes,
      hasOption5,
      missingShapes,
      isLastSlide: idx === sldIds.length - 1,
      isSecondToLastSlide: sldIds.length >= 2 && idx === sldIds.length - 2,
      titlePreview,
      existingMcqBox,
      decor
    });
  }

  // Prefer the last non-final slide that has MCQ shapes (commonly the second-to-last slide before Thank You)
  const nonLastMcq = slides.filter((s) => s.hasMcqShapes && !s.isLastSlide);
  const nonThankYouMcq = slides.filter((s) => s.hasMcqShapes && !/thank/i.test(s.titlePreview || ''));
  const recommendedSlideNumber =
    nonLastMcq.length > 0
      ? nonLastMcq[nonLastMcq.length - 1].slideNumber
      : nonThankYouMcq.length > 0
        ? nonThankYouMcq[0].slideNumber
        : Math.max(1, slides.length >= 2 ? slides.length - 1 : 1);

  return {
    totalSlides: slides.length,
    slideWidthPt,
    slideHeightPt,
    recommendedSlideNumber,
    slides,
    assets
  };
}

/**
 * Add missing MCQ shapes permanently to a target slide in a .pptx template and return the updated .pptx buffer.
 */
async function addMcqShapesToTemplate(pptxBuffer, slideNumber, shapeConfig = {}) {
  if (!Buffer.isBuffer(pptxBuffer) || pptxBuffer.length === 0) {
    throw new Error('Uploaded .pptx template file is empty.');
  }
  if (!Number.isInteger(slideNumber) || slideNumber < 1) {
    throw new Error('slideNumber must be a positive integer (>= 1).');
  }

  const zip = await JSZip.loadAsync(pptxBuffer);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const presEntry = zip.file('ppt/presentation.xml');
  const presRelsEntry = zip.file('ppt/_rels/presentation.xml.rels');
  if (!presEntry || !presRelsEntry) {
    throw new Error('Invalid .pptx structure: missing presentation.xml or presentation.xml.rels.');
  }

  const presDoc = parser.parseFromString(await presEntry.async('string'), 'text/xml');
  const presRelsDoc = parser.parseFromString(await presRelsEntry.async('string'), 'text/xml');

  const sldSz = findFirstDescendant(presDoc.documentElement, 'sldSz');
  const slideWidthPt = sldSz ? parseInt(sldSz.getAttribute('cx') || '0', 10) / EMU_PER_PT : 960;
  const slideHeightPt = sldSz ? parseInt(sldSz.getAttribute('cy') || '0', 10) / EMU_PER_PT : 540;

  const sldIdLst = findFirstDescendant(presDoc.documentElement, 'sldIdLst');
  const sldIds = sldIdLst ? findDirectChildren(sldIdLst, 'sldId') : [];
  if (slideNumber > sldIds.length) {
    throw new Error(`slideNumber (${slideNumber}) exceeds total slide count (${sldIds.length}).`);
  }

  const targetRelId = getRelIdAttr(sldIds[slideNumber - 1]);
  let slideZipPath = '';
  for (const rel of findDirectChildren(presRelsDoc.documentElement, 'Relationship')) {
    if (rel.getAttribute('Id') === targetRelId) {
      slideZipPath = normalizeZipPath('ppt', rel.getAttribute('Target'));
      break;
    }
  }
  if (!slideZipPath || !zip.file(slideZipPath)) {
    throw new Error(`Could not resolve slide file for slideNumber=${slideNumber}.`);
  }

  const slideDoc = parser.parseFromString(await zip.file(slideZipPath).async('string'), 'text/xml');
  const addedShapes = ensureMcqShapesOnSlide(slideDoc, slideWidthPt, slideHeightPt, shapeConfig);
  zip.file(slideZipPath, serializer.serializeToString(slideDoc));

  const outBuffer = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 }
  });

  return { buffer: outBuffer, addedShapes, slideNumber, totalSlides: sldIds.length };
}

module.exports = {
  buildMcqPresentation,
  buildThumbnailSlideXml,
  inspectPptxTemplate,
  addMcqShapesToTemplate,
  ensureMcqShapesOnSlide,
  measureShapeHeightPt,
  estimateOMathMetrics,
  EMU_PER_PT,
  BOX_GAP_PT,
  MAX_SLIDE_HEIGHT_RATIO,
  MIN_FONT_SIZE_PT
};
