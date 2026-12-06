const assert = require('assert');
const http = require('http');
const fs = require('fs');
const os = require('os');
const path = require('path');
const express = require('express');
const JSZip = require('jszip');
const { DOMParser } = require('@xmldom/xmldom');

const { parseDocxQuestionBank } = require('../tools/mcqSlideGenerator/docxParser');
const { parseCsvQuestionBank } = require('../tools/mcqSlideGenerator/csvParser');
const { buildMcqPresentation, EMU_PER_PT } = require('../tools/mcqSlideGenerator/pptxBuilder');
const { createMcqSlideGeneratorRouter } = require('../tools/mcqSlideGenerator/route');

// Minimal valid 20x10 RGBA PNG buffer
function createTestPng(width = 200, height = 100) {
  const zlib = require('zlib');
  function crc32(buf) {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) {
      c ^= buf[i];
      for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (c & 1 ? 0xedb88320 : 0);
    }
    return (c ^ 0xffffffff) >>> 0;
  }
  function chunk(type, data) {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length, 0);
    const typeBuf = Buffer.from(type, 'ascii');
    const crcBuf = Buffer.alloc(4);
    crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
    return Buffer.concat([len, typeBuf, data, crcBuf]);
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  const rowSize = 1 + width * 4;
  const raw = Buffer.alloc(rowSize * height, 0xff);
  for (let y = 0; y < height; y++) raw[y * rowSize] = 0; // filter none
  const idat = zlib.deflateSync(raw);
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', idat),
    chunk('IEND', Buffer.alloc(0))
  ]);
}

function makeShapeXml(id, name, leftPt, topPt, widthPt, heightPt, fontPt = 28, colorHex = 'FFFFFF', fontName = 'Montserrat', bold = true) {
  const x = Math.round(leftPt * EMU_PER_PT);
  const y = Math.round(topPt * EMU_PER_PT);
  const cx = Math.round(widthPt * EMU_PER_PT);
  const cy = Math.round(heightPt * EMU_PER_PT);
  const sz = Math.round(fontPt * 100);
  const bAttr = bold ? ' b="1"' : '';
  return `<p:sp>
    <p:nvSpPr>
      <p:cNvPr id="${id}" name="${name}"/>
      <p:cNvSpPr txBox="1"/>
      <p:nvPr/>
    </p:nvSpPr>
    <p:spPr>
      <a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    </p:spPr>
    <p:txBody>
      <a:bodyPr wrap="square" lIns="91440" rIns="91440" tIns="45720" bIns="45720"><a:normAutofit/></a:bodyPr>
      <a:lstStyle/>
      <a:p>
        <a:pPr algn="l"/>
        <a:r>
          <a:rPr lang="en-US" sz="${sz}"${bAttr}>
            <a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill>
            <a:latin typeface="${fontName}"/>
          </a:rPr>
          <a:t>Placeholder</a:t>
        </a:r>
      </a:p>
    </p:txBody>
  </p:sp>`;
}

async function createSamplePptx({ includeOption5 = false } = {}) {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
  );

  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId1"/>
    <p:sldId id="257" r:id="rId2"/>
    <p:sldId id="258" r:id="rId3"/>
  </p:sldIdLst>
  <p:sldSz cx="${960 * EMU_PER_PT}" cy="${540 * EMU_PER_PT}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`
  );

  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
</Relationships>`
  );

  const simpleSlide = (title) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      ${makeShapeXml(2, 'Title', 40, 40, 880, 60, 32, 'FFFFFF', 'Arial', true).replace('Placeholder', title)}
    </p:spTree>
  </p:cSld>
</p:sld>`;

  const opt5Xml = includeOption5
    ? makeShapeXml(7, 'MCQ_Option5', 50, 340, 860, 45, 24, 'FFE066', 'Calibri', false)
    : '';

  const mcqSlide = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="101828"/></a:solidFill></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      ${makeShapeXml(10, 'Watermark_Banner', 0, 0, 960, 30, 14, '94A3B8', 'Arial', true).replace('Placeholder', 'ACADEMY BANNER')}
      ${makeShapeXml(2, 'MCQ_Question', 50, 50, 860, 80, 28, 'FFFFFF', 'Montserrat', true)}
      ${makeShapeXml(3, 'MCQ_Option1', 50, 140, 860, 45, 24, 'FFE066', 'Calibri', false)}
      ${makeShapeXml(4, 'MCQ_Option2', 50, 190, 860, 45, 24, 'FFE066', 'Calibri', false)}
      ${makeShapeXml(5, 'MCQ_Option3', 50, 240, 860, 45, 24, 'FFE066', 'Calibri', false)}
      ${makeShapeXml(6, 'MCQ_Option4', 50, 290, 860, 45, 24, 'FFE066', 'Calibri', false)}
      ${opt5Xml}
    </p:spTree>
  </p:cSld>
</p:sld>`;

  zip.file('ppt/slides/slide1.xml', simpleSlide('Cover Slide'));
  zip.file('ppt/slides/slide2.xml', mcqSlide);
  zip.file('ppt/slides/slide3.xml', simpleSlide('Thank You Slide'));

  const emptyRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
</Relationships>`;
  zip.file('ppt/slides/_rels/slide2.xml.rels', emptyRels);

  return zip.generateAsync({ type: 'nodebuffer' });
}

async function createSampleDocx() {
  const zip = new JSZip();
  const qPng = createTestPng(400, 200);
  const optPng = createTestPng(180, 120);

  zip.file('word/media/image1.png', qPng);
  zip.file('word/media/image2.png', optPng);

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.png"/>
</Relationships>`
  );

  const oMathFrac = `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <m:f>
      <m:fPr><m:ctrlPr><w:rPr><w:sz w:val="24"/></w:rPr></m:ctrlPr></m:fPr>
      <m:num><m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>x\u22121</m:t></m:r></m:num>
      <m:den><m:rad><m:deg><m:box><m:e><m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>\u200B\u2060</m:t></m:r></m:e></m:box></m:deg><m:e><m:r><m:t>2</m:t></m:r></m:e></m:rad></m:den>
    </m:f>
  </m:oMath>`;

  const drawingXml = (rId, cxPt, cyPt) => `<w:r>
    <w:drawing>
      <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
        <wp:extent cx="${cxPt * EMU_PER_PT}" cy="${cyPt * EMU_PER_PT}"/>
        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${rId}"/></pic:blipFill>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  </w:r>`;

  const longText =
    'Q.3 Consider a very long physics and mathematics comprehension question designed specifically to overflow ninety percent of the vertical slide height when rendered at twenty eight point font size, ' +
    'requiring the floor guard loop to step down both the question and option font sizes by one point per pass until the lowest bottom edge fits within ninety percent of the slide height or reaches the twenty point floor. ' +
    'Evaluate all conditions carefully across every sub-clause in this multi-line problem statement before choosing the right option.';

  const cell = (inner) => `<w:tc>${inner}</w:tc>`;
  const p = (inner) => `<w:p>${inner}</w:p>`;
  const r = (txt) => `<w:r><w:t xml:space="preserve">${txt}</w:t></w:r>`;

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:body>
    <w:tbl>
      <w:tr>
        ${cell(p(r('Question')))}
        ${cell(p(r('Option 1')))}
        ${cell(p(r('Option 2')))}
        ${cell(p(r('Option 3')))}
        ${cell(p(r('Option 4')))}
        ${cell(p(r('Option 5')))}
      </w:tr>
      <!-- Row 1: Math + Question Image + 5 Text Options -->
      <w:tr>
        ${cell(
          p(r('1.  Find\u00A0value of ') + oMathFrac + r(' \u2212  3.') + drawingXml('rId10', 400, 200))
        )}
        ${cell(p(r('(1) 5')))}
        ${cell(p(r('(a) 10')))}
        ${cell(p(r('C) 15')))}
        ${cell(p(r('D. 20')))}
        ${cell(p(r('(e) None of these')))}
      </w:tr>
      <!-- Row 2: Image Options (4 options with images) -->
      <w:tr>
        ${cell(p(r('1) Identify the correct diagram:')))}
        ${cell(p(drawingXml('rId11', 180, 120)))}
        ${cell(p(drawingXml('rId11', 180, 120)))}
        ${cell(p(drawingXml('rId11', 180, 120)))}
        ${cell(p(drawingXml('rId11', 180, 120)))}
        ${cell(p(''))}
      </w:tr>
      <!-- Row 3: Overflow test for 90% floor guard -->
      <w:tr>
        ${cell(p(r(longText)))}
        ${cell(p(r('A) First very long option that spans multiple lines to test zero-gap stacking and ninety percent slide height enforcement cleanly.')))}
        ${cell(p(r('B) Second very long option that spans multiple lines to test zero-gap stacking and ninety percent slide height enforcement cleanly.')))}
        ${cell(p(r('C) Third very long option that spans multiple lines to test zero-gap stacking and ninety percent slide height enforcement cleanly.')))}
        ${cell(p(r('D) Fourth very long option that spans multiple lines to test zero-gap stacking and ninety percent slide height enforcement cleanly.')))}
        ${cell(p(''))}
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`;

  zip.file('word/document.xml', docXml);
  return zip.generateAsync({ type: 'nodebuffer' });
}

function getSlideShapes(slideDoc) {
  const map = new Map();
  const cNvPrs = slideDoc.getElementsByTagNameNS('http://schemas.openxmlformats.org/presentationml/2006/main', 'cNvPr');
  for (let i = 0; i < cNvPrs.length; i++) {
    const cNvPr = cNvPrs[i];
    const name = cNvPr.getAttribute('name');
    if (name) map.set(name, cNvPr.parentNode.parentNode);
  }
  return map;
}

function getBoxBoundsPt(shapeNode) {
  const off = shapeNode.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'off')[0];
  const ext = shapeNode.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'ext')[0];
  return {
    left: parseInt(off.getAttribute('x'), 10) / EMU_PER_PT,
    top: parseInt(off.getAttribute('y'), 10) / EMU_PER_PT,
    width: parseInt(ext.getAttribute('cx'), 10) / EMU_PER_PT,
    height: parseInt(ext.getAttribute('cy'), 10) / EMU_PER_PT
  };
}

function getShapeText(shapeNode) {
  const ts = shapeNode.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 't');
  let out = '';
  for (let i = 0; i < ts.length; i++) out += ts[i].textContent;
  return out;
}

function getFirstFontSizePt(shapeNode) {
  const rPr = shapeNode.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'rPr')[0];
  return parseInt(rPr.getAttribute('sz'), 10) / 100;
}

async function runTests() {
  console.log('--- Running MCQ Slide Generator Tests ---');

  const docxBuffer = await createSampleDocx();
  const parsed = await parseDocxQuestionBank(docxBuffer);
  assert.strictEqual(parsed.questions.length, 3, 'Should parse 3 valid question rows (skipping header row)');
  assert.strictEqual(parsed.questions[0].options.length, 5, 'Row 1 should have 5 options');
  assert.strictEqual(parsed.questions[1].hasImageOptions, true, 'Row 2 should detect image options');
  assert.strictEqual(parsed.questions[1].options.length, 4, 'Row 2 should have 4 options');
  assert.strictEqual(parsed.questions[0].question.images.length, 1, 'Row 1 should extract 1 question image');
  console.log('✓ Test 1 passed: docxParser extracted questions, math, images, and 5th option cleanly');

  // Test 2: Build presentation starting at slide 2 (without MCQ_Option5 -> append 5th onto Option4)
  const pptxBuffer = await createSamplePptx({ includeOption5: false });
  const built = await buildMcqPresentation(pptxBuffer, parsed.questions, 2);
  assert.strictEqual(built.slidesGenerated, 3);
  assert.strictEqual(built.totalSlides, 6);

  const outZip = await JSZip.loadAsync(built.buffer);
  const parser = new DOMParser();
  const presDoc = parser.parseFromString(await outZip.file('ppt/presentation.xml').async('string'), 'text/xml');
  const presRelsDoc = parser.parseFromString(await outZip.file('ppt/_rels/presentation.xml.rels').async('string'), 'text/xml');

  const sldIds = Array.from(presDoc.getElementsByTagNameNS('http://schemas.openxmlformats.org/presentationml/2006/main', 'sldId'));
  assert.strictEqual(sldIds.length, 6, 'Presentation should have 6 total slides');

  const relTargetById = new Map();
  const presRels = presRelsDoc.getElementsByTagName('Relationship');
  for (let i = 0; i < presRels.length; i++) {
    relTargetById.set(presRels[i].getAttribute('Id'), presRels[i].getAttribute('Target'));
  }

  // Slide order: slide1, slide2 (template), slide4 (Q1), slide5 (Q2), slide6 (Q3), slide3 (Thank You)
  const orderedTargets = sldIds.map((s) =>
    relTargetById.get(s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'))
  );
  assert.deepStrictEqual(orderedTargets, [
    'slides/slide1.xml',
    'slides/slide2.xml',
    'slides/slide4.xml',
    'slides/slide5.xml',
    'slides/slide6.xml',
    'slides/slide3.xml'
  ]);
  console.log('✓ Test 2 passed: Slides inserted sequentially right after startSlideNumber');

  // Verify Q1 slide (slide4.xml): OMML math, normalization, question image, 5th option appended to Option4, zero-gap stacking
  const q1Doc = parser.parseFromString(await outZip.file('ppt/slides/slide4.xml').async('string'), 'text/xml');
  const q1Shapes = getSlideShapes(q1Doc);
  assert(q1Shapes.has('Watermark_Banner'), 'Background/banner shape preserved');

  const q1Text = getShapeText(q1Shapes.get('MCQ_Question'));
  assert(q1Text.startsWith('1. Find value of '), `Expected normalized Q1 prefix, got: "${q1Text}"`);
  assert(q1Text.includes(' - 3.'), `Expected normalized minus & spacing, got: "${q1Text}"`);

  const a14Math = q1Shapes.get('MCQ_Question').getElementsByTagNameNS('http://schemas.microsoft.com/office/drawing/2010/main', 'm');
  assert.strictEqual(a14Math.length, 1, 'Q1 should contain native <a14:m> math');
  const innerOMath = a14Math[0].getElementsByTagNameNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'oMath');
  assert.strictEqual(innerOMath.length, 1, '<a14:m> should contain <m:oMath>');
  assert.strictEqual(
    innerOMath[0].getElementsByTagNameNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'rPr').length,
    0,
    'Word <w:rPr> must be converted/stripped inside <m:oMath>'
  );
  assert(
    innerOMath[0].getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'rPr').length >= 1,
    'DrawingML <a:rPr> should be injected inside <m:oMath>'
  );
  const radDegHide = innerOMath[0].getElementsByTagNameNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'degHide');
  assert.strictEqual(radDegHide.length, 1, 'Empty <m:deg> radical must have <m:degHide m:val="on"/> so PowerPoint does not render dotted placeholder');
  assert.strictEqual(radDegHide[0].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'val'), 'on');
  const radDeg = innerOMath[0].getElementsByTagNameNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'deg')[0];
  assert.strictEqual(radDeg.childNodes.length, 0, 'Empty <m:deg> should have empty runs/boxes stripped');

  // Question image bounds: left == MCQ_Question.Left, height <= 110pt, 4pt padding below MCQ_Question
  const q1Box = getBoxBoundsPt(q1Shapes.get('MCQ_Question'));
  const q1ImgBox = getBoxBoundsPt(q1Shapes.get('MCQ_Question_Image_1'));
  assert.strictEqual(Math.round(q1ImgBox.left), Math.round(q1Box.left));
  assert(q1ImgBox.height <= 110.01, `Question image height (${q1ImgBox.height}) must be <= 110pt`);
  assert(Math.abs(q1ImgBox.top - (q1Box.top + q1Box.height + 4)) < 0.1, '4pt padding above question image');

  const opt1Box = getBoxBoundsPt(q1Shapes.get('MCQ_Option1'));
  const opt2Box = getBoxBoundsPt(q1Shapes.get('MCQ_Option2'));
  assert(Math.abs(opt1Box.top - (q1ImgBox.top + q1ImgBox.height + 4)) < 0.1, 'Option 1 starts below question image + 4pt pad');
  assert(Math.abs(opt2Box.top - (opt1Box.top + opt1Box.height)) < 0.1, 'Zero-gap stacking between Option 1 and Option 2');

  assert.strictEqual(getShapeText(q1Shapes.get('MCQ_Option1')), 'A) 5');
  assert.strictEqual(getShapeText(q1Shapes.get('MCQ_Option2')), 'B) 10');
  assert.strictEqual(getShapeText(q1Shapes.get('MCQ_Option3')), 'C) 15');
  const opt4Paragraphs = q1Shapes.get('MCQ_Option4').getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'p');
  assert.strictEqual(opt4Paragraphs.length, 2, '5th option should append onto MCQ_Option4 on a new line');
  assert.strictEqual(getShapeText(q1Shapes.get('MCQ_Option4')), 'D) 20E) None of these');
  console.log('✓ Test 3 passed: OMML math, image placement, prefixes, 5th-option fallback, zero-gap stacking');

  // Verify Q2 slide (slide5.xml): Image Options horizontal card row
  const q2Doc = parser.parseFromString(await outZip.file('ppt/slides/slide5.xml').async('string'), 'text/xml');
  const q2Shapes = getSlideShapes(q2Doc);
  assert.strictEqual(getBoxBoundsPt(q2Shapes.get('MCQ_Option1')).height, 0, 'MCQ_Option1 collapsed');
  assert.strictEqual(getShapeText(q2Shapes.get('MCQ_Option1')), '', 'MCQ_Option1 text cleared');

  const card1 = getBoxBoundsPt(q2Shapes.get('MCQ_OptionCard_1'));
  const card2 = getBoxBoundsPt(q2Shapes.get('MCQ_OptionCard_2'));
  const label1 = getBoxBoundsPt(q2Shapes.get('MCQ_OptionLabel_1'));
  const img1 = getBoxBoundsPt(q2Shapes.get('MCQ_OptionImage_1'));
  const expectedSlotW = (860 - 12 * 3) / 4;
  assert(Math.abs(card1.width - expectedSlotW) < 0.1, 'Card width matches slot formula');
  assert(Math.abs(card1.height - 86) < 0.1, 'Card height is 86 pt');
  assert(Math.abs((card2.left - (card1.left + card1.width)) - 12) < 0.1, '12 pt gap between cards');
  assert(img1.height <= 78.01, 'Option image height <= 78 pt');
  assert(Math.abs((label1.top - (card1.top + 86)) - 4) < 0.1, 'Label is 4 pt below card');
  assert(Math.abs(label1.height - 24) < 0.1, 'Label box is 24 pt tall');
  assert.strictEqual(getShapeText(q2Shapes.get('MCQ_OptionLabel_1')), 'A');
  assert.strictEqual(getShapeText(q2Shapes.get('MCQ_OptionLabel_4')), 'D');
  console.log('✓ Test 4 passed: Image options collapse vertical boxes and render horizontal cards & labels');

  // Verify Q3 slide (slide6.xml): 90% slide height floor guard (540 * 0.90 = 486 pt), min 20 pt
  const q3Doc = parser.parseFromString(await outZip.file('ppt/slides/slide6.xml').async('string'), 'text/xml');
  const q3Shapes = getSlideShapes(q3Doc);
  const q3FontPt = getFirstFontSizePt(q3Shapes.get('MCQ_Question'));
  const q3OptFontPt = getFirstFontSizePt(q3Shapes.get('MCQ_Option1'));
  const q3Opt4Box = getBoxBoundsPt(q3Shapes.get('MCQ_Option4'));
  assert(q3FontPt < 28 && q3FontPt >= 20, `Question font stepped down cleanly (${q3FontPt}pt >= 20pt)`);
  assert(q3OptFontPt < 24 && q3OptFontPt >= 20, `Option font stepped down cleanly (${q3OptFontPt}pt >= 20pt)`);
  assert(
    q3Opt4Box.top + q3Opt4Box.height <= 540 * 0.90 + 0.5 || (q3FontPt === 20 && q3OptFontPt === 20),
    'Bottom edge within 90% slide height or at 20pt floor'
  );
  console.log(`✓ Test 5 passed: 90% floor guard stepped fonts down to Q=${q3FontPt}pt, Opt=${q3OptFontPt}pt`);

  // Verify slide2 notesSlide rel was stripped on duplicated slides, and [Content_Types] has png
  const q1Rels = await outZip.file('ppt/slides/_rels/slide4.xml.rels').async('string');
  assert(!q1Rels.includes('notesSlide'), 'notesSlide rel should not be shared across duplicated slides');
  assert(q1Rels.includes('../media/mcq_img_'), 'Slide .rels should register extracted media');
  const ctXml = await outZip.file('[Content_Types].xml').async('string');
  assert(ctXml.includes('Extension="png"'), '[Content_Types].xml should include png Default');

  // Test 5b: Template WITH MCQ_Option5
  const pptxWith5Buffer = await createSamplePptx({ includeOption5: true });
  const builtWith5 = await buildMcqPresentation(pptxWith5Buffer, parsed.questions, 2);
  const out5Zip = await JSZip.loadAsync(builtWith5.buffer);
  const q1With5Doc = parser.parseFromString(await out5Zip.file('ppt/slides/slide4.xml').async('string'), 'text/xml');
  const q1With5Shapes = getSlideShapes(q1With5Doc);
  assert.strictEqual(getShapeText(q1With5Shapes.get('MCQ_Option4')), 'D) 20');
  assert.strictEqual(getShapeText(q1With5Shapes.get('MCQ_Option5')), 'E) None of these');
  const q3With5Doc = parser.parseFromString(await out5Zip.file('ppt/slides/slide6.xml').async('string'), 'text/xml');
  const q3With5Shapes = getSlideShapes(q3With5Doc);
  assert.strictEqual(getBoxBoundsPt(q3With5Shapes.get('MCQ_Option5')).height, 0, 'Unused MCQ_Option5 should collapse to height 0');
  assert.strictEqual(getShapeText(q3With5Shapes.get('MCQ_Option5')), '', 'Unused MCQ_Option5 should have empty text');
  console.log('✓ Test 5b passed: Optional MCQ_Option5 populated when 5 options exist and collapsed when unused');

  // Test 6: End-to-end HTTP POST /api/tools/generate-mcq-slides
  const app = express();
  app.use(createMcqSlideGeneratorRouter());
  const server = http.createServer(app);
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const port = server.address().port;

  try {
    const formData = new FormData();
    formData.append('template', new Blob([pptxBuffer]), 'sample-template.pptx');
    formData.append('questions', new Blob([docxBuffer]), 'sample-questions.docx');
    formData.append('startSlideNumber', '2');

    const resp = await fetch(`http://127.0.0.1:${port}/api/tools/generate-mcq-slides`, {
      method: 'POST',
      body: formData
    });
    assert.strictEqual(resp.status, 200, 'HTTP endpoint should return 200');
    assert.strictEqual(resp.headers.get('x-mcq-slides-generated'), '3');
    assert.strictEqual(resp.headers.get('x-mcq-total-slides'), '6');
    const respBuf = Buffer.from(await resp.arrayBuffer());
    const respZip = await JSZip.loadAsync(respBuf);
    assert(respZip.file('ppt/slides/slide6.xml'), 'Downloaded pptx should contain generated slides');

    // Verify temp directory was cleaned up
    const mcqTmpDir = path.join(os.tmpdir(), 'pdf-notes-tools', 'mcq-uploads');
    const leftover = fs.existsSync(mcqTmpDir) ? fs.readdirSync(mcqTmpDir) : [];
    assert.strictEqual(leftover.length, 0, `Temp upload files should be cleaned up, found: ${leftover}`);
    console.log('✓ Test 6 passed: Live HTTP POST /api/tools/generate-mcq-slides + temp file cleanup');

    // Negative validation check: missing shape / out-of-range startSlideNumber
    const badForm = new FormData();
    badForm.append('template', new Blob([pptxBuffer]), 'sample-template.pptx');
    badForm.append('questions', new Blob([docxBuffer]), 'sample-questions.docx');
    badForm.append('startSlideNumber', '99');
    const badResp = await fetch(`http://127.0.0.1:${port}/api/tools/generate-mcq-slides`, {
      method: 'POST',
      body: badForm
    });
    assert.strictEqual(badResp.status, 400, 'Out-of-range startSlideNumber should return 400');
    console.log('✓ Test 7 passed: Validation errors return clean HTTP 400');

    // Test 8: Visual Preview + Cached Download flow
    const prevForm = new FormData();
    prevForm.append('template', new Blob([pptxBuffer]), 'sample-template.pptx');
    prevForm.append('questions', new Blob([docxBuffer]), 'sample-questions.docx');
    prevForm.append('startSlideNumber', '2');

    const prevResp = await fetch(`http://127.0.0.1:${port}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: prevForm
    });
    assert.strictEqual(prevResp.status, 200, 'Preview endpoint should return 200');
    const prevData = await prevResp.json();
    assert.strictEqual(prevData.success, true);
    assert.strictEqual(prevData.slidesGenerated, 3);
    assert.strictEqual(prevData.slides.length, 3);
    assert.strictEqual(prevData.templateDecor.backgroundColor, '#101828');
    assert(
      prevData.templateDecor.decorElements.some((d) => d.name === 'Watermark_Banner'),
      'Preview should include decorative template shapes'
    );
    const q1MathRun = prevData.slides[0].questionBox.paragraphs[0].runs.find((r) => r.type === 'math');
    assert(q1MathRun && q1MathRun.mathMl.includes('<mfrac>') && q1MathRun.mathMl.includes('<msqrt>'), 'Preview MathML should include stacked fraction & radical');
    assert(prevData.slides[0].questionImages[0].assetUrl.startsWith('/api/tools/preview-mcq-asset/'), 'Question image should be served via asset URL');
    const assetResp = await fetch(`http://127.0.0.1:${port}${prevData.slides[0].questionImages[0].assetUrl}`);
    assert.strictEqual(assetResp.status, 200, 'Preview asset endpoint should return 200');
    assert.strictEqual(prevData.slides[1].metrics.hasImageOptions, true);
    assert.strictEqual(prevData.slides[1].options.length, 4);

    // Download using previewId
    const dlResp = await fetch(`http://127.0.0.1:${port}/api/tools/download-mcq-slides/${encodeURIComponent(prevData.previewId)}`);
    assert.strictEqual(dlResp.status, 200, 'Cached preview download should return 200');
    const dlBuf = Buffer.from(await dlResp.arrayBuffer());
    const dlZip = await JSZip.loadAsync(dlBuf);
    assert(dlZip.file('ppt/slides/slide6.xml'), 'Downloaded pptx from previewId should contain generated slides');

    const missingDlResp = await fetch(`http://127.0.0.1:${port}/api/tools/download-mcq-slides/nonexistent_id`);
    assert.strictEqual(missingDlResp.status, 404, 'Missing previewId should return 404');
    console.log('✓ Test 8 passed: Visual preview JSON (MathML, decor, metrics) + cached download flow');

    // Test 9: Template inspection endpoint
    const inspectForm = new FormData();
    inspectForm.append('template', new Blob([pptxBuffer]), 'sample-template.pptx');
    const inspectResp = await fetch(`http://127.0.0.1:${port}/api/tools/inspect-pptx`, {
      method: 'POST',
      body: inspectForm
    });
    assert.strictEqual(inspectResp.status, 200);
    const inspectData = await inspectResp.json();
    assert.strictEqual(inspectData.totalSlides, 3);
    assert.strictEqual(inspectData.recommendedSlideNumber, 2);
    assert.strictEqual(inspectData.slides[1].hasMcqShapes, true);
    assert.strictEqual(inspectData.slides[1].isSecondToLastSlide, true);
    assert.strictEqual(inspectData.slides[1].decor.backgroundColor, '#101828');
    assert(inspectData.slides[1].decor.decorElements.some((d) => d.name === 'Watermark_Banner'));
    assert.strictEqual(inspectData.slides[2].isLastSlide, true);
    console.log('✓ Test 9 passed: POST /api/tools/inspect-pptx identifies MCQ slide & second-to-last recommendation');

    // Test 10: Auto-add missing shapes on a blank slide (slide 1) + save template with shapes
    const autoForm = new FormData();
    autoForm.append('template', new Blob([pptxBuffer]), 'sample-template.pptx');
    autoForm.append('questions', new Blob([docxBuffer]), 'sample-questions.docx');
    autoForm.append('startSlideNumber', '1');
    autoForm.append('autoAddShapes', 'true');
    autoForm.append(
      'shapeConfig',
      JSON.stringify({
        leftPct: 10,
        topPct: 18,
        widthPct: 80,
        qFontPt: 26,
        optFontPt: 22,
        qColor: '#FFFFFF',
        optColor: '#FFE066',
        fontFamily: 'Arial',
        qBold: true,
        optBold: false
      })
    );
    const autoPrevResp = await fetch(`http://127.0.0.1:${port}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: autoForm
    });
    assert.strictEqual(autoPrevResp.status, 200, 'autoAddShapes preview should succeed on slide 1');
    const autoPrevData = await autoPrevResp.json();
    assert.strictEqual(autoPrevData.slidesGenerated, 3);
    assert.strictEqual(autoPrevData.slides[0].questionBox.style.color, '#FFFFFF');

    const saveTplForm = new FormData();
    saveTplForm.append('template', new Blob([pptxBuffer]), 'sample-template.pptx');
    saveTplForm.append('slideNumber', '1');
    saveTplForm.append('shapeConfig', JSON.stringify({ includeOption5: true }));
    const saveTplResp = await fetch(`http://127.0.0.1:${port}/api/tools/add-mcq-shapes`, {
      method: 'POST',
      body: saveTplForm
    });
    assert.strictEqual(saveTplResp.status, 200, 'add-mcq-shapes should return 200');
    assert(saveTplResp.headers.get('x-mcq-added-shapes').includes('MCQ_Option5'));
    const updatedTplBuf = Buffer.from(await saveTplResp.arrayBuffer());

    const reInspectForm = new FormData();
    reInspectForm.append('template', new Blob([updatedTplBuf]), 'updated.pptx');
    const reInspectResp = await fetch(`http://127.0.0.1:${port}/api/tools/inspect-pptx`, {
      method: 'POST',
      body: reInspectForm
    });
    const reInspectData = await reInspectResp.json();
    assert.strictEqual(reInspectData.slides[0].hasMcqShapes, true);
    assert.strictEqual(reInspectData.slides[0].hasOption5, true);
    console.log('✓ Test 10 passed: autoAddShapes + POST /api/tools/add-mcq-shapes work on slides missing shapes');

    // Test 11: Descriptive question row (all 4 option cells blank) collapses MCQ_Option1..4 cleanly
    const descQuestion = [{
      question: { paragraphs: [{ runs: [{ type: 'text', text: '1. Find the ratio of their capitals.' }] }], images: [] },
      options: [0, 1, 2, 3].map(() => ({ paragraphs: [], images: [], hasContent: false })),
      hasImageOptions: false
    }];
    const descBuilt = await buildMcqPresentation(pptxBuffer, descQuestion, 2, { includePreview: true });
    const descZip = await JSZip.loadAsync(descBuilt.buffer);
    const descSlideDoc = parser.parseFromString(await descZip.file('ppt/slides/slide4.xml').async('string'), 'text/xml');
    const descShapes = getSlideShapes(descSlideDoc);
    assert.strictEqual(getBoxBoundsPt(descShapes.get('MCQ_Option1')).height, 0, 'Empty option 1 should collapse');
    assert.strictEqual(getShapeText(descShapes.get('MCQ_Option1')), '', 'Empty option 1 should not emit stray A)');
    assert.strictEqual(descBuilt.previewSlides[0].options.length, 0, 'Preview should omit blank options');
    console.log('✓ Test 11 passed: Descriptive rows with empty options collapse MCQ_Option1..4 without stray A)-D)');
  } finally {
    await new Promise((resolve) => server.close(resolve));
  }

  console.log('\nALL MCQ SLIDE GENERATOR TESTS PASSED! ✓');
}

async function runSavedLibraryAndMultiFeatureTests() {
  console.log('--- Running Saved Library, Multi-DOCX, Font & Thumbnail Tests ---');
  const os = require('os');
  const fs = require('fs');
  const tempLibDir = fs.mkdtempSync(path.join(os.tmpdir(), 'mcq-lib-test-'));
  const prevLibDir = process.env.MCQ_LIBRARY_DIR;
  process.env.MCQ_LIBRARY_DIR = tempLibDir;

  // Clear cached route module only if needed? No, createMcqSlideGeneratorRouter reads MCQ_LIBRARY_DIR?
  // Wait: MCQ_LIBRARY_DIR is evaluated at require() time in route.js, so let's also pass via fresh test or verify!
  // Let's check: createMcqLibraryStore is directly testable too, and we can reload route.js cleanly with tempLibDir!
  delete require.cache[require.resolve('../tools/mcqSlideGenerator/route')];
  const { createMcqSlideGeneratorRouter: createIsolatedRouter } = require('../tools/mcqSlideGenerator/route');

  const app = express();
  app.use(createIsolatedRouter());
  const server = app.listen(0, '127.0.0.1');
  await new Promise((resolve) => server.once('listening', resolve));
  const { port } = server.address();
  const baseUrl = `http://127.0.0.1:${port}`;

  try {
    const pptxBuf = await createSamplePptx();
    const docxBuf = await createSampleDocx();
    const parsedDoc = await parseDocxQuestionBank(docxBuf);
    const qPerDocx = parsedDoc.questions.length;
    assert(qPerDocx >= 1, 'Sample docx must have at least 1 question');

    const thumbPng1 = createTestPng(1280, 720);
    const thumbPng2 = createTestPng(600, 600);

    // Test 12: Saved Template Library CRUD & Reuse
    const tplSaveFd = new FormData();
    tplSaveFd.append('name', 'My Reusable Deck');
    tplSaveFd.append(
      'template',
      new Blob([pptxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      }),
      'reusable-template.pptx'
    );
    const saveTplRes = await fetch(`${baseUrl}/api/tools/mcq-templates`, {
      method: 'POST',
      body: tplSaveFd
    });
    assert.strictEqual(saveTplRes.status, 201);
    const saveTplJson = await saveTplRes.json();
    assert(saveTplJson.template && saveTplJson.template.id, 'Saved template should return id');
    assert.strictEqual(saveTplJson.template.name, 'My Reusable Deck');
    assert.strictEqual(saveTplJson.template.totalSlides, 3);
    const savedTplId = saveTplJson.template.id;

    const listTplRes = await fetch(`${baseUrl}/api/tools/mcq-templates`);
    assert.strictEqual(listTplRes.status, 200);
    const listTplJson = await listTplRes.json();
    assert.strictEqual(listTplJson.templates.length, 1);

    const inspSavedRes = await fetch(`${baseUrl}/api/tools/mcq-templates/${savedTplId}/inspect`, {
      method: 'POST'
    });
    assert.strictEqual(inspSavedRes.status, 200);
    const inspSavedJson = await inspSavedRes.json();
    assert.strictEqual(inspSavedJson.totalSlides, 3);

    // Reuse savedTemplateId without uploading any .pptx file!
    const reuseFd = new FormData();
    reuseFd.append('savedTemplateId', savedTplId);
    reuseFd.append(
      'questions',
      new Blob([docxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }),
      'bank.docx'
    );
    reuseFd.append('startSlideNumber', '2');
    const reuseRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: reuseFd
    });
    assert.strictEqual(reuseRes.status, 200);
    const reuseJson = await reuseRes.json();
    assert.strictEqual(reuseJson.slidesGenerated, qPerDocx);
    assert.strictEqual(reuseJson.totalSlides, 3 + qPerDocx);
    console.log('✓ Test 12 passed: Saved templates CRUD, inspect & reuse by savedTemplateId work cleanly');

    // Test 13: Thumbnails CRUD + Insert at multiple positions (start, exact #2, end) + remove
    const thumbFd = new FormData();
    thumbFd.append('thumbnails', new Blob([thumbPng1], { type: 'image/png' }), 'intro-banner.png');
    thumbFd.append('thumbnails', new Blob([thumbPng2], { type: 'image/png' }), 'outro-square.png');
    const uploadThumbRes = await fetch(`${baseUrl}/api/tools/mcq-thumbnails`, {
      method: 'POST',
      body: thumbFd
    });
    assert.strictEqual(uploadThumbRes.status, 201);
    const uploadThumbJson = await uploadThumbRes.json();
    assert.strictEqual(uploadThumbJson.thumbnails.length, 2);
    const t1 = uploadThumbJson.thumbnails[0];
    const t2 = uploadThumbJson.thumbnails[1];
    assert.strictEqual(t1.widthPx, 1280);
    assert.strictEqual(t1.heightPx, 720);

    const imgGetRes = await fetch(`${baseUrl}${t1.imageUrl}`);
    assert.strictEqual(imgGetRes.status, 200);
    assert.strictEqual(imgGetRes.headers.get('content-type'), 'image/png');

    // Place t1 at 'start' (Slide 1), t2 at exact slide 2, and t2 at 'end' (Last Slide)
    const placements = [
      { source: 'saved', thumbnailId: t1.id, name: 'Start Banner', position: 'start' },
      { source: 'saved', thumbnailId: t2.id, name: 'Mid Insert', position: 2 },
      { source: 'saved', thumbnailId: t2.id, name: 'End Banner', position: 'end' }
    ];
    const thumbGenFd = new FormData();
    thumbGenFd.append('savedTemplateId', savedTplId);
    thumbGenFd.append(
      'questions',
      new Blob([docxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }),
      'qbank.docx'
    );
    thumbGenFd.append('startSlideNumber', '2');
    thumbGenFd.append('thumbnailPlacements', JSON.stringify(placements));

    const thumbPrevRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: thumbGenFd
    });
    assert.strictEqual(thumbPrevRes.status, 200);
    const thumbPrevJson = await thumbPrevRes.json();
    const expectedTotalWith3Thumbs = 3 + qPerDocx + 3;
    assert.strictEqual(thumbPrevJson.totalSlides, expectedTotalWith3Thumbs);
    assert.strictEqual(thumbPrevJson.thumbnailSlidesInserted, 3);

    const thumbSlidesInPreview = thumbPrevJson.slides.filter((s) => s.kind === 'thumbnail');
    assert.strictEqual(thumbSlidesInPreview.length, 3);
    assert.strictEqual(thumbSlidesInPreview[0].slidePosition, 1);
    assert.strictEqual(thumbSlidesInPreview[0].name, 'Start Banner');
    assert.strictEqual(thumbSlidesInPreview[1].slidePosition, 2);
    assert.strictEqual(thumbSlidesInPreview[1].name, 'Mid Insert');
    assert.strictEqual(thumbSlidesInPreview[2].slidePosition, expectedTotalWith3Thumbs);
    assert.strictEqual(thumbSlidesInPreview[2].name, 'End Banner');

    // PowerPoint full-deck view includes all template + thumbnail + question slides in order
    assert(Array.isArray(thumbPrevJson.deckSlides), 'deckSlides should be present in preview response');
    assert.strictEqual(thumbPrevJson.deckSlides.length, expectedTotalWith3Thumbs);
    assert(thumbPrevJson.deckSlides.some((s) => s.kind === 'template'));
    assert(thumbPrevJson.deckSlides.some((s) => s.kind === 'question'));
    assert(thumbPrevJson.deckSlides.some((s) => s.kind === 'thumbnail'));
    assert.deepStrictEqual(
      thumbPrevJson.deckSlides.map((s) => s.slidePosition),
      Array.from({ length: expectedTotalWith3Thumbs }, (_, i) => i + 1)
    );

    // Download resulting PPTX and verify slide count + thumbnail XML + background
    const dlThumbRes = await fetch(`${baseUrl}/api/tools/download-mcq-slides/${thumbPrevJson.previewId}`);
    assert.strictEqual(dlThumbRes.status, 200);
    const dlThumbZip = await JSZip.loadAsync(Buffer.from(await dlThumbRes.arrayBuffer()));
    const presXml = await dlThumbZip.file('ppt/presentation.xml').async('string');
    const presDoc = new DOMParser().parseFromString(presXml, 'application/xml');
    const sldIds = presDoc.getElementsByTagName('p:sldId');
    assert.strictEqual(sldIds.length, expectedTotalWith3Thumbs);

    // Check Slide 1 target XML has black bg + p:pic
    const presRelsXml = await dlThumbZip.file('ppt/_rels/presentation.xml.rels').async('string');
    const presRelsDoc = new DOMParser().parseFromString(presRelsXml, 'application/xml');
    const firstSlideRid = sldIds[0].getAttribute('r:id');
    let firstSlideTarget = '';
    const relEls = presRelsDoc.getElementsByTagName('Relationship');
    for (let i = 0; i < relEls.length; i++) {
      if (relEls[i].getAttribute('Id') === firstSlideRid) {
        firstSlideTarget = `ppt/${relEls[i].getAttribute('Target').replace(/^\/?ppt\//, '')}`;
      }
    }
    const slide1Xml = await dlThumbZip.file(firstSlideTarget).async('string');
    assert(slide1Xml.includes('val="000000"'), 'Thumbnail slide should have black background');
    assert(slide1Xml.includes('<p:pic>'), 'Thumbnail slide should contain a picture element');

    // Remove Mid & End thumbnails (keep only 1 thumbnail) and confirm count decreases by 2
    const reducedFd = new FormData();
    reducedFd.append('savedTemplateId', savedTplId);
    reducedFd.append(
      'questions',
      new Blob([docxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }),
      'qbank.docx'
    );
    reducedFd.append('startSlideNumber', '2');
    reducedFd.append('thumbnailPlacements', JSON.stringify([placements[0]]));
    const reducedRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: reducedFd
    });
    assert.strictEqual(reducedRes.status, 200);
    const reducedJson = await reducedRes.json();
    assert.strictEqual(reducedJson.totalSlides, expectedTotalWith3Thumbs - 2);
    console.log('✓ Test 13 passed: Thumbnails upload, reuse, flexible positions (start/exact/end) & removal work');

    // Test 14 + 15: Multi-.docx sequential merge + Font override (keeping Cambria Math inside math runs)
    const multiFd = new FormData();
    multiFd.append('savedTemplateId', savedTplId);
    multiFd.append(
      'questions',
      new Blob([docxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }),
      'part1.docx'
    );
    multiFd.append(
      'questions',
      new Blob([docxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }),
      'part2.docx'
    );
    multiFd.append('startSlideNumber', '2');
    multiFd.append(
      'fontOverride',
      JSON.stringify({ fontFamily: 'Montserrat', qFontPt: 26, optFontPt: 22 })
    );

    const multiPrevRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: multiFd
    });
    assert.strictEqual(multiPrevRes.status, 200);
    const multiPrevJson = await multiPrevRes.json();
    assert.strictEqual(multiPrevJson.sourceDocxCount, 2);
    assert.strictEqual(multiPrevJson.totalQuestionsMerged, qPerDocx * 2);
    assert.strictEqual(multiPrevJson.slidesGenerated, qPerDocx * 2);
    const qSlides = multiPrevJson.slides.filter((s) => s.kind === 'question');
    assert.strictEqual(qSlides.length, qPerDocx * 2);
    assert.deepStrictEqual(
      qSlides.map((s) => s.questionNumber),
      Array.from({ length: qPerDocx * 2 }, (_, i) => i + 1)
    );
    assert.strictEqual(qSlides[0].questionBox.style.fontFamily, 'Montserrat');
    assert(qSlides[0].metrics.qFontPt <= 26, 'qFontPt override respected');

    // Download and verify PPTX XML font override vs Cambria Math
    const dlMultiRes = await fetch(`${baseUrl}/api/tools/download-mcq-slides/${multiPrevJson.previewId}`);
    assert.strictEqual(dlMultiRes.status, 200);
    const dlMultiZip = await JSZip.loadAsync(Buffer.from(await dlMultiRes.arrayBuffer()));
    const slideFiles = Object.keys(dlMultiZip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n));
    let foundMontserrat = false;
    let foundCambriaMath = false;
    for (const sf of slideFiles) {
      const xml = await dlMultiZip.file(sf).async('string');
      if (xml.includes('typeface="Montserrat"')) foundMontserrat = true;
      if (xml.includes('<m:r>') && xml.includes('typeface="Cambria Math"')) foundCambriaMath = true;
    }
    assert(foundMontserrat, 'Generated slides must apply Montserrat font override');
    assert(foundCambriaMath, 'OMML math runs must retain Cambria Math font');
    console.log('✓ Test 14 passed: Multiple .docx files merged sequentially into one .pptx');
    console.log('✓ Test 15 passed: Font override applied cleanly while preserving Cambria Math in OMML');

    // Test 17: Interactive Template Editor (inspect text boxes, add/duplicate/remove pages, update saved template)
    const teInspFd = new FormData();
    teInspFd.append('savedTemplateId', savedTplId);
    const teInspRes = await fetch(`${baseUrl}/api/tools/template-editor/inspect`, {
      method: 'POST',
      body: teInspFd
    });
    assert.strictEqual(teInspRes.status, 200);
    const teInspJson = await teInspRes.json();
    assert.strictEqual(teInspJson.totalSlides, 3);
    assert(teInspJson.slides[0].textBoxes.length >= 1, 'Slide 1 should expose editable text boxes');
    const slide1FirstBox = teInspJson.slides[0].textBoxes[0];

    // Edit Slide 1 textbox (text + font + size + color + fill + B/I/U + align + position), add a new textbox,
    // duplicate Slide 2, remove Slide 3, add a Blank slide
    const slideOps = [
      {
        sourceKind: 'original',
        sourceSlideIndex: 0,
        textEdits: [
          {
            spIndex: slide1FirstBox.spIndex,
            text: 'Updated Intro Header',
            fontFamily: 'Georgia',
            fontSizePt: 40,
            color: '#FFE066',
            fillColor: '#1E293B',
            bold: true,
            italic: true,
            underline: true,
            align: 'center',
            leftPt: 80,
            topPt: 50,
            widthPt: 700,
            heightPt: 90
          }
        ],
        addedBoxes: [
          {
            shapeName: 'CustomBanner',
            text: 'Extra Subtitle Box',
            fontFamily: 'Arial',
            fontSizePt: 22,
            color: '#10B981',
            fillColor: 'none',
            leftPt: 100,
            topPt: 200,
            widthPt: 500,
            heightPt: 60
          }
        ]
      },
      { sourceKind: 'original', sourceSlideIndex: 1, textEdits: [] },
      { sourceKind: 'original', sourceSlideIndex: 1, textEdits: [] },
      { sourceKind: 'blank', baseSlideIndex: 0, text: 'Custom Section' }
    ];
    const teSaveFd = new FormData();
    teSaveFd.append('savedTemplateId', savedTplId);
    teSaveFd.append('saveMode', 'update');
    teSaveFd.append('templateName', 'Edited Reusable Deck');
    teSaveFd.append('slideOps', JSON.stringify(slideOps));

    const teSaveRes = await fetch(`${baseUrl}/api/tools/template-editor/save`, {
      method: 'POST',
      body: teSaveFd
    });
    assert.strictEqual(teSaveRes.status, 200);
    const teSaveJson = await teSaveRes.json();
    assert.strictEqual(teSaveJson.mode, 'updated');
    assert.strictEqual(teSaveJson.template.name, 'Edited Reusable Deck');
    assert.strictEqual(teSaveJson.template.totalSlides, 4);

    // Re-inspect updated saved template and verify edits + new box + styling + new page + deleted page
    const teReInspFd = new FormData();
    teReInspFd.append('savedTemplateId', savedTplId);
    const teReInspJson = await (
      await fetch(`${baseUrl}/api/tools/template-editor/inspect`, {
        method: 'POST',
        body: teReInspFd
      })
    ).json();
    assert.strictEqual(teReInspJson.totalSlides, 4);
    const editedBox = teReInspJson.slides[0].textBoxes[0];
    assert.strictEqual(editedBox.text, 'Updated Intro Header');
    assert.strictEqual(editedBox.style.fontFamily, 'Georgia');
    assert.strictEqual(editedBox.style.fontSizePt, 40);
    assert.strictEqual(editedBox.style.color, '#FFE066');
    assert.strictEqual(editedBox.fillColor, '#1E293B');
    assert.strictEqual(editedBox.style.bold, true);
    assert.strictEqual(editedBox.style.italic, true);
    assert.strictEqual(editedBox.style.underline, true);
    assert.strictEqual(editedBox.style.align, 'center');
    assert.strictEqual(editedBox.leftPt, 80);

    const addedBox = teReInspJson.slides[0].textBoxes.find((b) => b.shapeName === 'CustomBanner');
    assert(addedBox, 'Added CustomBanner textbox should persist on slide 1');
    assert.strictEqual(addedBox.text, 'Extra Subtitle Box');
    assert.strictEqual(addedBox.style.color, '#10B981');

    // Verify deleting a box works cleanly
    const delBoxSaveFd = new FormData();
    delBoxSaveFd.append('savedTemplateId', savedTplId);
    delBoxSaveFd.append('saveMode', 'update');
    delBoxSaveFd.append(
      'slideOps',
      JSON.stringify([
        {
          sourceKind: 'original',
          sourceSlideIndex: 0,
          textEdits: [{ spIndex: addedBox.spIndex, deleted: true }]
        },
        { sourceKind: 'original', sourceSlideIndex: 1, textEdits: [] },
        { sourceKind: 'original', sourceSlideIndex: 2, textEdits: [] },
        { sourceKind: 'original', sourceSlideIndex: 3, textEdits: [] }
      ])
    );
    const delBoxRes = await fetch(`${baseUrl}/api/tools/template-editor/save`, {
      method: 'POST',
      body: delBoxSaveFd
    });
    assert.strictEqual(delBoxRes.status, 200);
    const afterBoxDelFd = new FormData();
    afterBoxDelFd.append('savedTemplateId', savedTplId);
    const afterBoxDelJson = await (
      await fetch(`${baseUrl}/api/tools/template-editor/inspect`, {
        method: 'POST',
        body: afterBoxDelFd
      })
    ).json();
    assert(
      !afterBoxDelJson.slides[0].textBoxes.some((b) => b.shapeName === 'CustomBanner'),
      'Deleted CustomBanner textbox should be removed'
    );

    assert.strictEqual(teReInspJson.slides[3].textBoxes[0].text, 'Custom Section');
    assert(!JSON.stringify(teReInspJson.slides).includes('Thank You'), 'Removed slide 3 must not remain');

    // Test 18: Replace template pages with saved or uploaded thumbnails cleanly
    const replacePageFd = new FormData();
    replacePageFd.append('savedTemplateId', savedTplId);
    replacePageFd.append('saveMode', 'update');
    replacePageFd.append('thumbnails', new Blob([thumbPng1], { type: 'image/png' }), 'direct-replace.png');
    replacePageFd.append(
      'slideOps',
      JSON.stringify([
        { sourceKind: 'thumbnail', thumbnailId: t2.id, name: 'SavedThumbPage1' },
        { sourceKind: 'original', sourceSlideIndex: 1, textEdits: [] },
        { sourceKind: 'original', sourceSlideIndex: 2, textEdits: [] },
        { sourceKind: 'thumbnail', fileIndex: 0, name: 'UploadedThumbPage4' }
      ])
    );
    const replacePageRes = await fetch(`${baseUrl}/api/tools/template-editor/save`, {
      method: 'POST',
      body: replacePageFd
    });
    assert.strictEqual(replacePageRes.status, 200);
    const replacePageJson = await replacePageRes.json();
    assert.strictEqual(replacePageJson.template.totalSlides, 4);

    const checkReplacedFd = new FormData();
    checkReplacedFd.append('savedTemplateId', savedTplId);
    const checkReplacedJson = await (
      await fetch(`${baseUrl}/api/tools/template-editor/inspect`, {
        method: 'POST',
        body: checkReplacedFd
      })
    ).json();
    assert.strictEqual(checkReplacedJson.totalSlides, 4);
    assert.strictEqual(checkReplacedJson.slides[0].decor.backgroundColor, '#000000');
    assert(checkReplacedJson.slides[0].decor.decorElements.some((d) => d.kind === 'decorImage'));
    assert.strictEqual(checkReplacedJson.slides[3].decor.backgroundColor, '#000000');
    assert(checkReplacedJson.slides[3].decor.decorElements.some((d) => d.kind === 'decorImage'));
    console.log('✓ Test 18 passed: Replaced template pages with saved & uploaded thumbnails cleanly');

    // Verify updated saved template still generates MCQ slides cleanly on slide 2
    const postEditGenFd = new FormData();
    postEditGenFd.append('savedTemplateId', savedTplId);
    postEditGenFd.append(
      'questions',
      new Blob([docxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }),
      'post-edit.docx'
    );
    postEditGenFd.append('startSlideNumber', '2');
    const postEditPrevRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: postEditGenFd
    });
    assert.strictEqual(postEditPrevRes.status, 200);
    const postEditPrevJson = await postEditPrevRes.json();
    assert.strictEqual(postEditPrevJson.totalSlides, 4 + qPerDocx);
    console.log('✓ Test 17 passed: Template Editor adds/removes pages, edits text boxes & saves reusable template');

    // Test 19: Custom startQuestionNumber + justifyQuestion alignment
    const customQFd = new FormData();
    customQFd.append('savedTemplateId', savedTplId);
    customQFd.append(
      'questions',
      new Blob([docxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }),
      'custom-start.docx'
    );
    customQFd.append('startSlideNumber', '2');
    customQFd.append('startQuestionNumber', '61');
    customQFd.append('justifyQuestion', 'true');

    const customQPrevRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: customQFd
    });
    assert.strictEqual(customQPrevRes.status, 200);
    const customQPrevJson = await customQPrevRes.json();
    assert.strictEqual(customQPrevJson.startQuestionNumber, 61);
    assert.strictEqual(customQPrevJson.questionAlign, 'justify');
    const customQSlides = customQPrevJson.slides.filter((s) => s.kind === 'question');
    assert.strictEqual(customQSlides.length, qPerDocx);
    assert.deepStrictEqual(
      customQSlides.map((s) => s.questionNumber),
      Array.from({ length: qPerDocx }, (_, i) => 61 + i)
    );
    assert.strictEqual(customQSlides[0].slidePosition, 3);
    assert.strictEqual(customQSlides[0].questionBox.style.align, 'justify');
    assert(
      customQSlides[0].questionBox.paragraphs[0].runs[0].text.startsWith('61. '),
      'First generated question should start with "61. "'
    );

    const customDlRes = await fetch(`${baseUrl}/api/tools/download-mcq-slides/${customQPrevJson.previewId}`);
    assert.strictEqual(customDlRes.status, 200);
    const customDlZip = await JSZip.loadAsync(Buffer.from(await customDlRes.arrayBuffer()));
    let found61Prefix = false;
    let foundJustifyXml = false;
    const customSlideFiles = Object.keys(customDlZip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n));
    for (const sf of customSlideFiles) {
      const xml = await customDlZip.file(sf).async('string');
      if (xml.includes('61. ') && xml.includes('MCQ_Question')) found61Prefix = true;
      if (xml.includes('algn="just"') && xml.includes('MCQ_Question')) foundJustifyXml = true;
    }
    assert(found61Prefix, 'Generated PPTX slide XML must contain "61. " numbering');
    assert(foundJustifyXml, 'Generated PPTX slide XML must set algn="just" on MCQ_Question');

    // Invalid startQuestionNumber -> 400
    const badStartQFd = new FormData();
    badStartQFd.append('savedTemplateId', savedTplId);
    badStartQFd.append(
      'questions',
      new Blob([docxBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }),
      'bad-start.docx'
    );
    badStartQFd.append('startSlideNumber', '2');
    badStartQFd.append('startQuestionNumber', '0');
    const badStartQRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: badStartQFd
    });
    assert.strictEqual(badStartQRes.status, 400);
    console.log('✓ Test 19 passed: Custom startQuestionNumber & justifyQuestion apply to PPTX XML and preview');

    // Test 20: CSV upload (4-option quoted CSV + 5-option CSV on both 4-opt & 5-opt templates)
    const sample4OptCsv = [
      '\uFEFFQuestion,Option1,Option2,Option3,Option4',
      '"In each of the following questions, select the one which is different from other three alternatives.",ABZY,BCYX,CDVW,DEVU',
      '"In the following questions, find the odd sequence of number pair from the given alternatives.","1, 2, 4, 8","2, 6, 10, 14","3, 9, 15, 21","7, 21, 35, 49"'
    ].join('\r\n');
    const parsed4Csv = parseCsvQuestionBank(Buffer.from(sample4OptCsv, 'utf8'));
    assert.strictEqual(parsed4Csv.questions.length, 2);
    assert.strictEqual(parsed4Csv.questions[1].options.length, 4);
    assert.strictEqual(parsed4Csv.questions[1].options[0].paragraphs[0].runs[0].text, '1, 2, 4, 8');

    const sample5OptCsv = [
      'Question,Option1,Option2,Option3,Option4,Option5',
      '"Select the fifth-option question from banking exam.",Alpha,Beta,Gamma,Delta,None of these',
      '"Mixed row with only four options here.",10,20,30,40,'
    ].join('\n');
    const parsed5Csv = parseCsvQuestionBank(Buffer.from(sample5OptCsv, 'utf8'));
    assert.strictEqual(parsed5Csv.questions.length, 2);
    assert.strictEqual(parsed5Csv.questions[0].options.length, 5);
    assert.strictEqual(parsed5Csv.questions[0].options[4].paragraphs[0].runs[0].text, 'None of these');
    assert.strictEqual(parsed5Csv.questions[1].options.length, 4);

    // Upload CSV to live preview endpoint against 5-option template (and 4-option template fallback)
    const pptx5OptBuf = await createSamplePptx({ includeOption5: true });
    const csvFd = new FormData();
    csvFd.append(
      'template',
      new Blob([pptx5OptBuf], {
        type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      }),
      'five-opt-tpl.pptx'
    );
    csvFd.append('questions', new Blob([sample4OptCsv], { type: 'text/csv' }), 'four-opt.csv');
    csvFd.append('questions', new Blob([sample5OptCsv], { type: 'text/csv' }), 'five-opt.csv');
    csvFd.append('startSlideNumber', '2');

    const csvPrevRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: csvFd
    });
    assert.strictEqual(csvPrevRes.status, 200);
    const csvPrevJson = await csvPrevRes.json();
    const csvQSlides = csvPrevJson.slides.filter((s) => s.kind === 'question');
    assert.strictEqual(csvQSlides.length, 4);
    // Question 2 from 4-opt CSV keeps quoted commas intact
    assert.strictEqual(csvQSlides[1].options[0].paragraphs[0].runs[0].text, 'A) 1, 2, 4, 8');
    // Question 3 from 5-opt CSV populates MCQ_Option5 on 5-option template
    assert.strictEqual(csvQSlides[2].options.length, 5);
    assert.strictEqual(csvQSlides[2].options[4].name, 'MCQ_Option5');
    assert.strictEqual(csvQSlides[2].options[4].paragraphs[0].runs[0].text, 'E) None of these');
    // Question 4 (mixed 4-option row) collapses Option5 cleanly
    assert.strictEqual(csvQSlides[3].options.length, 4);

    // Also test 5-option CSV on 4-option template (savedTplId has no MCQ_Option5 -> appends E) into MCQ_Option4)
    const csv4TplFd = new FormData();
    csv4TplFd.append('savedTemplateId', savedTplId);
    csv4TplFd.append('questions', new Blob([sample5OptCsv], { type: 'text/csv' }), 'five-opt.csv');
    csv4TplFd.append('startSlideNumber', '2');
    const csv4TplRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: csv4TplFd
    });
    assert.strictEqual(csv4TplRes.status, 200);
    const csv4TplJson = await csv4TplRes.json();
    const csv4TplQSlides = csv4TplJson.slides.filter((s) => s.kind === 'question');
    assert.strictEqual(csv4TplQSlides[0].options.length, 4);
    assert.strictEqual(csv4TplQSlides[0].options[3].paragraphs.length, 2);
    assert.strictEqual(csv4TplQSlides[0].options[3].paragraphs[1].runs[0].text, 'E) None of these');

    // Bad CSV (< 5 columns) -> 400
    const badCsvFd = new FormData();
    badCsvFd.append('savedTemplateId', savedTplId);
    badCsvFd.append('questions', new Blob(['Col1,Col2\nFoo,Bar\n'], { type: 'text/csv' }), 'bad.csv');
    badCsvFd.append('startSlideNumber', '2');
    const badCsvRes = await fetch(`${baseUrl}/api/tools/preview-mcq-slides`, {
      method: 'POST',
      body: badCsvFd
    });
    assert.strictEqual(badCsvRes.status, 400);
    console.log('✓ Test 20 passed: CSV question banks (4-option, 5-option, quoted commas, validation) work cleanly');

    // Delete CRUD cleanup checks
    const delThumbRes = await fetch(`${baseUrl}/api/tools/mcq-thumbnails/${t1.id}`, { method: 'DELETE' });
    assert.strictEqual(delThumbRes.status, 200);
    const deletedThumbImgRes = await fetch(`${baseUrl}${t1.imageUrl}`);
    assert.strictEqual(deletedThumbImgRes.status, 404);

    const delTplRes = await fetch(`${baseUrl}/api/tools/mcq-templates/${savedTplId}`, { method: 'DELETE' });
    assert.strictEqual(delTplRes.status, 200);
    const listAfterDel = await (await fetch(`${baseUrl}/api/tools/mcq-templates`)).json();
    assert.strictEqual(listAfterDel.templates.length, 0);
    console.log('✓ Test 16 passed: Saved template and thumbnail DELETE endpoints remove entries cleanly');
    console.log('\nALL NEW MCQ LIBRARY & MULTI-FEATURE TESTS PASSED! ✓');
  } finally {
    server.close();
    if (prevLibDir === undefined) delete process.env.MCQ_LIBRARY_DIR;
    else process.env.MCQ_LIBRARY_DIR = prevLibDir;
    fs.rmSync(tempLibDir, { recursive: true, force: true });
  }
}

runTests()
  .then(runSavedLibraryAndMultiFeatureTests)
  .catch((err) => {
    console.error('MCQ Test failed:', err);
    process.exit(1);
  });
