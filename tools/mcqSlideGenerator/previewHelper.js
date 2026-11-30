const { DOMParser } = require('@xmldom/xmldom');

const EMU_PER_PT = 12700;

const MIME_BY_EXT = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml'
};

function ln(node) {
  return node && (node.localName || (node.nodeName ? node.nodeName.split(':').pop() : ''));
}

function directChild(parent, name) {
  if (!parent || !parent.childNodes) return null;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const ch = parent.childNodes[i];
    if (ch.nodeType === 1 && ln(ch) === name) return ch;
  }
  return null;
}

function directChildren(parent, name) {
  const out = [];
  if (!parent || !parent.childNodes) return out;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const ch = parent.childNodes[i];
    if (ch.nodeType === 1 && ln(ch) === name) out.push(ch);
  }
  return out;
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Convert an OMML <m:oMath> XML fragment into clean browser-renderable MathML.
 */
function ommlToMathMl(ommlXml) {
  const doc = new DOMParser().parseFromString(ommlXml, 'text/xml');
  const root = doc.documentElement;

  function renderRunText(text) {
    const trimmed = text.trim();
    if (!trimmed) return '<mspace width="0.25em"/>';
    if (/^\d+(?:\.\d+)?$/.test(trimmed)) return `<mn>${escapeHtml(text)}</mn>`;
    if (/^[+\-−=<>≤≥≠×÷±·•/|(),.;:%]+$/.test(trimmed)) return `<mo>${escapeHtml(text)}</mo>`;
    if (trimmed.length === 1 && /[a-zA-Zα-ωΑ-Ωπθ]/.test(trimmed)) return `<mi>${escapeHtml(text)}</mi>`;
    return `<mtext>${escapeHtml(text)}</mtext>`;
  }

  function convertNode(node) {
    if (!node || node.nodeType !== 1) return '';
    const name = ln(node);
    if (name.endsWith('Pr')) return '';

    if (name === 'oMath') {
      return Array.from(node.childNodes || []).map(convertNode).join('');
    }

    if (name === 'r') {
      const tNode = directChild(node, 't');
      const txt = tNode ? tNode.textContent || '' : '';
      return renderRunText(txt);
    }

    if (name === 'f') {
      const fPr = directChild(node, 'fPr');
      const typeEl = fPr ? directChild(fPr, 'type') : null;
      const fracType = typeEl ? (typeEl.getAttribute('m:val') || typeEl.getAttribute('val') || '') : '';
      const num = directChild(node, 'num');
      const den = directChild(node, 'den');
      const numHtml = num ? Array.from(num.childNodes || []).map(convertNode).join('') : '';
      const denHtml = den ? Array.from(den.childNodes || []).map(convertNode).join('') : '';
      if (fracType === 'lin') {
        return `<mrow><mrow>${numHtml}</mrow><mo>/</mo><mrow>${denHtml}</mrow></mrow>`;
      }
      return `<mfrac><mrow>${numHtml}</mrow><mrow>${denHtml}</mrow></mfrac>`;
    }

    if (name === 'rad') {
      const deg = directChild(node, 'deg');
      const e = directChild(node, 'e');
      const degHtml = deg ? Array.from(deg.childNodes || []).map(convertNode).join('') : '';
      const eHtml = e ? Array.from(e.childNodes || []).map(convertNode).join('') : '';
      const degText = deg ? (deg.textContent || '').trim() : '';
      if (degText) {
        return `<mroot><mrow>${eHtml}</mrow><mrow>${degHtml}</mrow></mroot>`;
      }
      return `<msqrt><mrow>${eHtml}</mrow></msqrt>`;
    }

    if (name === 'sSup') {
      const e = directChild(node, 'e');
      const sup = directChild(node, 'sup');
      const eHtml = e ? Array.from(e.childNodes || []).map(convertNode).join('') : '';
      const supHtml = sup ? Array.from(sup.childNodes || []).map(convertNode).join('') : '';
      return `<msup><mrow>${eHtml}</mrow><mrow>${supHtml}</mrow></msup>`;
    }

    if (name === 'sSub') {
      const e = directChild(node, 'e');
      const sub = directChild(node, 'sub');
      const eHtml = e ? Array.from(e.childNodes || []).map(convertNode).join('') : '';
      const subHtml = sub ? Array.from(sub.childNodes || []).map(convertNode).join('') : '';
      return `<msub><mrow>${eHtml}</mrow><mrow>${subHtml}</mrow></msub>`;
    }

    if (name === 'sSubSup') {
      const e = directChild(node, 'e');
      const sub = directChild(node, 'sub');
      const sup = directChild(node, 'sup');
      const eHtml = e ? Array.from(e.childNodes || []).map(convertNode).join('') : '';
      const subHtml = sub ? Array.from(sub.childNodes || []).map(convertNode).join('') : '';
      const supHtml = sup ? Array.from(sup.childNodes || []).map(convertNode).join('') : '';
      return `<msubsup><mrow>${eHtml}</mrow><mrow>${subHtml}</mrow><mrow>${supHtml}</mrow></msubsup>`;
    }

    if (name === 'd') {
      const dPr = directChild(node, 'dPr');
      const begEl = dPr ? directChild(dPr, 'begChr') : null;
      const endEl = dPr ? directChild(dPr, 'endChr') : null;
      const beg = begEl ? (begEl.getAttribute('m:val') || begEl.getAttribute('val') || '(') : '(';
      const end = endEl ? (endEl.getAttribute('m:val') || endEl.getAttribute('val') || ')') : ')';
      const inner = directChildren(node, 'e')
        .map((e) => `<mrow>${Array.from(e.childNodes || []).map(convertNode).join('')}</mrow>`)
        .join('<mo>,</mo>');
      return `<mrow>${beg ? `<mo>${escapeHtml(beg)}</mo>` : ''}${inner}${end ? `<mo>${escapeHtml(end)}</mo>` : ''}</mrow>`;
    }

    if (name === 'nary') {
      const naryPr = directChild(node, 'naryPr');
      const chrEl = naryPr ? directChild(naryPr, 'chr') : null;
      const op = chrEl ? (chrEl.getAttribute('m:val') || chrEl.getAttribute('val') || '∫') : '∫';
      const sub = directChild(node, 'sub');
      const sup = directChild(node, 'sup');
      const e = directChild(node, 'e');
      const subHtml = sub ? Array.from(sub.childNodes || []).map(convertNode).join('') : '';
      const supHtml = sup ? Array.from(sup.childNodes || []).map(convertNode).join('') : '';
      const eHtml = e ? Array.from(e.childNodes || []).map(convertNode).join('') : '';
      let base = `<mo>${escapeHtml(op)}</mo>`;
      if (subHtml && supHtml) {
        base = `<msubsup>${base}<mrow>${subHtml}</mrow><mrow>${supHtml}</mrow></msubsup>`;
      } else if (subHtml) {
        base = `<msub>${base}<mrow>${subHtml}</mrow></msub>`;
      } else if (supHtml) {
        base = `<msup>${base}<mrow>${supHtml}</mrow></msup>`;
      }
      return `<mrow>${base}<mrow>${eHtml}</mrow></mrow>`;
    }

    if (name === 'm') {
      const rows = directChildren(node, 'mr')
        .map((mr) => {
          const cells = directChildren(mr, 'e')
            .map((e) => `<mtd>${Array.from(e.childNodes || []).map(convertNode).join('')}</mtd>`)
            .join('');
          return `<mtr>${cells}</mtr>`;
        })
        .join('');
      return `<mtable>${rows}</mtable>`;
    }

    if (name === 'limLow') {
      const e = directChild(node, 'e');
      const lim = directChild(node, 'lim');
      return `<munder><mrow>${e ? Array.from(e.childNodes || []).map(convertNode).join('') : ''}</mrow><mrow>${lim ? Array.from(lim.childNodes || []).map(convertNode).join('') : ''}</mrow></munder>`;
    }

    if (name === 'limUpp') {
      const e = directChild(node, 'e');
      const lim = directChild(node, 'lim');
      return `<mover><mrow>${e ? Array.from(e.childNodes || []).map(convertNode).join('') : ''}</mrow><mrow>${lim ? Array.from(lim.childNodes || []).map(convertNode).join('') : ''}</mrow></mover>`;
    }

    if (name === 'bar' || name === 'acc') {
      const e = directChild(node, 'e');
      const pr = directChild(node, `${name}Pr`);
      const chrEl = pr ? directChild(pr, 'chr') : null;
      const chr = chrEl ? (chrEl.getAttribute('m:val') || chrEl.getAttribute('val') || '¯') : '¯';
      return `<mover><mrow>${e ? Array.from(e.childNodes || []).map(convertNode).join('') : ''}</mrow><mo>${escapeHtml(chr)}</mo></mover>`;
    }

    if (name === 'func') {
      const fName = directChild(node, 'fName');
      const e = directChild(node, 'e');
      return `<mrow><mrow>${fName ? Array.from(fName.childNodes || []).map(convertNode).join('') : ''}</mrow><mrow>${e ? Array.from(e.childNodes || []).map(convertNode).join('') : ''}</mrow></mrow>`;
    }

    return Array.from(node.childNodes || []).map(convertNode).join('');
  }

  return `<math xmlns="http://www.w3.org/1998/Math/MathML" display="inline">${convertNode(root)}</math>`;
}

/**
 * Parse basic theme color scheme from ppt/theme/theme1.xml so schemeClr resolves nicely in preview.
 */
async function parseThemeColorMap(zip) {
  const map = {
    dk1: '#000000',
    lt1: '#FFFFFF',
    dk2: '#1F2937',
    lt2: '#F3F4F6',
    tx1: '#000000',
    tx2: '#1F2937',
    bg1: '#FFFFFF',
    bg2: '#F3F4F6',
    accent1: '#3B82F6',
    accent2: '#EF4444',
    accent3: '#10B981',
    accent4: '#8B5CF6',
    accent5: '#06B6D4',
    accent6: '#F59E0B'
  };

  const themeFile = zip.file('ppt/theme/theme1.xml');
  if (!themeFile) return map;

  try {
    const doc = new DOMParser().parseFromString(await themeFile.async('string'), 'text/xml');
    const clrScheme = doc.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'clrScheme')[0];
    if (!clrScheme) return map;
    for (let i = 0; i < clrScheme.childNodes.length; i++) {
      const ch = clrScheme.childNodes[i];
      if (ch.nodeType !== 1) continue;
      const key = ln(ch);
      const srgb = directChild(ch, 'srgbClr');
      const sysClr = directChild(ch, 'sysClr');
      const val = srgb
        ? srgb.getAttribute('val')
        : sysClr
          ? (sysClr.getAttribute('lastClr') || sysClr.getAttribute('val'))
          : '';
      if (val && /^[0-9a-fA-F]{6}$/.test(val)) {
        map[key] = `#${val}`;
      }
    }
    map.tx1 = map.dk1;
    map.tx2 = map.dk2;
    map.bg1 = map.lt1;
    map.bg2 = map.lt2;
  } catch (_) {}

  return map;
}

function resolveColorNode(fillContainer, themeMap, fallback = null) {
  if (!fillContainer) return fallback;
  const srgb = directChild(fillContainer, 'srgbClr');
  if (srgb) {
    const val = srgb.getAttribute('val');
    if (val && /^[0-9a-fA-F]{6}$/.test(val)) return `#${val}`;
  }
  const scheme = directChild(fillContainer, 'schemeClr');
  if (scheme) {
    const val = scheme.getAttribute('val');
    if (val && themeMap[val]) return themeMap[val];
  }
  return fallback;
}

function extractRPrVisualStyle(rPrNode, pPrNode, themeMap) {
  const fontPtRaw = rPrNode ? rPrNode.getAttribute('sz') : '';
  const fontSizePt = fontPtRaw ? parseInt(fontPtRaw, 10) / 100 : 24;
  const bold = rPrNode ? rPrNode.getAttribute('b') === '1' : false;
  const italic = rPrNode ? rPrNode.getAttribute('i') === '1' : false;
  const latin = rPrNode ? directChild(rPrNode, 'latin') : null;
  const fontFamily = (latin && latin.getAttribute('typeface')) || 'Arial, sans-serif';
  const solidFill = rPrNode ? directChild(rPrNode, 'solidFill') : null;
  const color = resolveColorNode(solidFill, themeMap, '#111827');
  const algnRaw = pPrNode ? pPrNode.getAttribute('algn') : 'l';
  const align = algnRaw === 'ctr' ? 'center' : algnRaw === 'r' ? 'right' : algnRaw === 'just' ? 'justify' : 'left';
  return { fontSizePt, bold, italic, fontFamily, color, align };
}

/**
 * Extract template slide background and decorative non-MCQ shapes/images for realistic visual preview.
 */
async function extractTemplateDecor(zip, slideXml, slideRelsXml, themeMap, registerAsset) {
  const parser = new DOMParser();
  const slideDoc = parser.parseFromString(slideXml, 'text/xml');

  function buildRelMap(relsXml, baseDir) {
    const map = new Map();
    if (!relsXml) return map;
    const rDoc = parser.parseFromString(relsXml, 'text/xml');
    const rels = rDoc.getElementsByTagName('Relationship');
    for (let i = 0; i < rels.length; i++) {
      const id = rels[i].getAttribute('Id');
      const target = rels[i].getAttribute('Target');
      const type = rels[i].getAttribute('Type') || '';
      if (!id || !target) continue;
      let normalized;
      if (target.startsWith('/')) {
        normalized = target.slice(1);
      } else {
        const parts = (baseDir ? baseDir.split('/') : []).concat(target.split('/'));
        const stack = [];
        for (const p of parts) {
          if (!p || p === '.') continue;
          if (p === '..') stack.pop();
          else stack.push(p);
        }
        normalized = stack.join('/');
      }
      map.set(id, { zipPath: normalized, type });
    }
    return map;
  }

  const assetCacheByZipPath = new Map();
  async function readImageAssetKeyFromZipPath(zipPath) {
    if (!zipPath) return null;
    if (assetCacheByZipPath.has(zipPath)) return assetCacheByZipPath.get(zipPath);
    const entry = zip.file(zipPath);
    if (!entry) return null;
    const ext = (zipPath.split('.').pop() || 'png').toLowerCase();
    const mime = MIME_BY_EXT[ext] || 'image/png';
    const buf = await entry.async('nodebuffer');
    const key = registerAsset(buf, mime);
    assetCacheByZipPath.set(zipPath, key);
    return key;
  }

  const slideRelMap = buildRelMap(slideRelsXml, 'ppt/slides');

  // Resolve slideLayout and slideMaster for inherited background & decorative elements
  let layoutDoc = null;
  let layoutRelMap = new Map();
  let masterDoc = null;
  let masterRelMap = new Map();

  for (const rel of slideRelMap.values()) {
    if (rel.type.endsWith('/slideLayout') && zip.file(rel.zipPath)) {
      layoutDoc = parser.parseFromString(await zip.file(rel.zipPath).async('string'), 'text/xml');
      const lBase = rel.zipPath.split('/').pop();
      const lDir = rel.zipPath.split('/').slice(0, -1).join('/');
      const lRelsPath = `${lDir}/_rels/${lBase}.rels`;
      if (zip.file(lRelsPath)) {
        layoutRelMap = buildRelMap(await zip.file(lRelsPath).async('string'), lDir);
        for (const lRel of layoutRelMap.values()) {
          if (lRel.type.endsWith('/slideMaster') && zip.file(lRel.zipPath)) {
            masterDoc = parser.parseFromString(await zip.file(lRel.zipPath).async('string'), 'text/xml');
            const mBase = lRel.zipPath.split('/').pop();
            const mDir = lRel.zipPath.split('/').slice(0, -1).join('/');
            const mRelsPath = `${mDir}/_rels/${mBase}.rels`;
            if (zip.file(mRelsPath)) {
              masterRelMap = buildRelMap(await zip.file(mRelsPath).async('string'), mDir);
            }
            break;
          }
        }
      }
      break;
    }
  }

  let backgroundColor = '#FFFFFF';
  let backgroundImageKey = null;

  async function tryExtractBg(docNode, relMap) {
    if (!docNode) return false;
    const cSld = directChild(docNode.documentElement, 'cSld');
    const bg = cSld ? directChild(cSld, 'bg') : null;
    if (!bg) return false;
    const bgPr = directChild(bg, 'bgPr');
    if (bgPr) {
      const solidFill = directChild(bgPr, 'solidFill');
      if (solidFill) backgroundColor = resolveColorNode(solidFill, themeMap, backgroundColor);
      const blipFill = directChild(bgPr, 'blipFill');
      const blip = blipFill ? directChild(blipFill, 'blip') : null;
      if (blip) {
        const rId =
          blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') ||
          blip.getAttribute('r:embed');
        const target = rId && relMap.get(rId) ? relMap.get(rId).zipPath : null;
        if (target) backgroundImageKey = await readImageAssetKeyFromZipPath(target);
      }
      return true;
    }
    const bgRef = directChild(bg, 'bgRef');
    if (bgRef) {
      backgroundColor = resolveColorNode(bgRef, themeMap, backgroundColor);
      return true;
    }
    return false;
  }

  if (!(await tryExtractBg(slideDoc, slideRelMap))) {
    if (!(await tryExtractBg(layoutDoc, layoutRelMap))) {
      await tryExtractBg(masterDoc, masterRelMap);
    }
  }

  const mcqNames = new Set(['MCQ_Question', 'MCQ_Option1', 'MCQ_Option2', 'MCQ_Option3', 'MCQ_Option4', 'MCQ_Option5']);
  const decorElements = [];

  async function collectDecorFromDoc(docNode, relMap, skipPlaceholders) {
    if (!docNode) return;
    const cSld = directChild(docNode.documentElement, 'cSld');
    const spTree = cSld ? directChild(cSld, 'spTree') : null;
    if (!spTree) return;

    for (let i = 0; i < spTree.childNodes.length; i++) {
      const ch = spTree.childNodes[i];
      if (ch.nodeType !== 1) continue;
      const nodeName = ln(ch);

      if (nodeName === 'sp') {
        const nvSpPr = directChild(ch, 'nvSpPr');
        const cNvPr = nvSpPr ? directChild(nvSpPr, 'cNvPr') : null;
        const nvPr = nvSpPr ? directChild(nvSpPr, 'nvPr') : null;
        if (skipPlaceholders && nvPr && directChild(nvPr, 'ph')) continue;
        const name = cNvPr ? cNvPr.getAttribute('name') : '';
        if (mcqNames.has(name)) continue;

        const spPr = directChild(ch, 'spPr');
        const xfrm = spPr ? directChild(spPr, 'xfrm') : null;
        const off = xfrm ? directChild(xfrm, 'off') : null;
        const ext = xfrm ? directChild(xfrm, 'ext') : null;
        if (!off || !ext) continue;

        const leftPt = parseInt(off.getAttribute('x') || '0', 10) / EMU_PER_PT;
        const topPt = parseInt(off.getAttribute('y') || '0', 10) / EMU_PER_PT;
        const widthPt = parseInt(ext.getAttribute('cx') || '0', 10) / EMU_PER_PT;
        const heightPt = parseInt(ext.getAttribute('cy') || '0', 10) / EMU_PER_PT;
        const solidFill = spPr ? directChild(spPr, 'solidFill') : null;
        const fillColor = resolveColorNode(solidFill, themeMap, null);

        const txBody = directChild(ch, 'txBody');
        let text = '';
        let textStyle = null;
        if (txBody) {
          const p = directChild(txBody, 'p');
          const pPr = p ? directChild(p, 'pPr') : null;
          const r = p ? directChild(p, 'r') : null;
          const rPr = r ? directChild(r, 'rPr') : null;
          textStyle = extractRPrVisualStyle(rPr, pPr, themeMap);
          const tNodes = txBody.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 't');
          for (let j = 0; j < tNodes.length; j++) text += tNodes[j].textContent || '';
        }

        if (!fillColor && !text) continue;
        decorElements.push({
          kind: 'decorShape',
          name,
          leftPt,
          topPt,
          widthPt,
          heightPt,
          fillColor,
          text,
          textStyle
        });
      } else if (nodeName === 'pic') {
        const spPr = directChild(ch, 'spPr');
        const xfrm = spPr ? directChild(spPr, 'xfrm') : null;
        const off = xfrm ? directChild(xfrm, 'off') : null;
        const ext = xfrm ? directChild(xfrm, 'ext') : null;
        const blipFill = directChild(ch, 'blipFill');
        const blip = blipFill ? directChild(blipFill, 'blip') : null;
        if (!off || !ext || !blip) continue;
        const rId =
          blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') ||
          blip.getAttribute('r:embed');
        const target = rId && relMap.get(rId) ? relMap.get(rId).zipPath : null;
        const assetKey = target ? await readImageAssetKeyFromZipPath(target) : null;
        if (!assetKey) continue;
        decorElements.push({
          kind: 'decorImage',
          leftPt: parseInt(off.getAttribute('x') || '0', 10) / EMU_PER_PT,
          topPt: parseInt(off.getAttribute('y') || '0', 10) / EMU_PER_PT,
          widthPt: parseInt(ext.getAttribute('cx') || '0', 10) / EMU_PER_PT,
          heightPt: parseInt(ext.getAttribute('cy') || '0', 10) / EMU_PER_PT,
          assetKey
        });
      }
    }
  }

  const showMasterSp = slideDoc.documentElement.getAttribute('showMasterSp');
  if (showMasterSp !== '0') {
    await collectDecorFromDoc(masterDoc, masterRelMap, true);
    await collectDecorFromDoc(layoutDoc, layoutRelMap, true);
  }
  await collectDecorFromDoc(slideDoc, slideRelMap, false);

  return { backgroundColor, backgroundImageKey, decorElements };
}

function buildPreviewParagraphs(paragraphs) {
  return (paragraphs || []).map((p) => ({
    runs: (p.runs || []).map((r) => {
      if (r.type === 'math') {
        return { type: 'math', mathMl: ommlToMathMl(r.ommlXml) };
      }
      return { type: 'text', text: r.text, vertAlign: r.vertAlign || null };
    })
  }));
}

module.exports = {
  ommlToMathMl,
  parseThemeColorMap,
  resolveColorNode,
  extractRPrVisualStyle,
  extractTemplateDecor,
  buildPreviewParagraphs
};
