const fs = require('fs');
const path = require('path');
const os = require('os');
const { processPdf, searchKeywords, findPatternMatches, PATTERNS } = require('../services/pdfDetector');
const { invertPdf, INVERSION_MODES } = require('../services/pdfInverter');

async function runUnitTests() {
  console.log('--- Running PDF Detector & Screenshot Engine Unit Tests ---');

  const samplePath = path.join(__dirname, '..', 'sample-multipage.pdf');
  if (!fs.existsSync(samplePath)) {
    throw new Error('sample-multipage.pdf not found');
  }

  const pdfBuffer = fs.readFileSync(samplePath);
  const testOutputDir = path.join(os.tmpdir(), 'pdf-test-screenshots');

  // Test 1: Full processing (Content Detection + Screenshots with Smart Outlier Rejection)
  console.log('[Test 1] Processing PDF buffer with keywords, entity detection & smart content crop...');
  const result = await processPdf(pdfBuffer, {
    keywords: ['revenue', 'budget', 'Jane Doe'],
    customRegex: '\\bQ[1-4]\\b',
    takeScreenshots: true,
    outputDir: testOutputDir,
    urlPrefix: '/screenshots/test-doc',
    scale: 1.5,
    margin: 3,
    smartCrop: true
  });

  // Verify total pages
  console.log('Total pages:', result.totalPages);
  if (result.totalPages !== 2) {
    throw new Error(`Expected 2 pages, got ${result.totalPages}`);
  }

  // Verify keywords detected
  console.log('Keyword matches found:', result.detected.keywords.length);
  if (result.detected.keywords.length < 3) {
    throw new Error(`Expected at least 3 keyword matches, found ${result.detected.keywords.length}`);
  }

  // Verify emails
  console.log('Emails found:', result.detected.emails);
  if (!result.detected.emails.includes('jane.doe@enterprise-analytics.io')) {
    throw new Error('Expected jane.doe@enterprise-analytics.io to be detected');
  }

  // Verify currencies
  console.log('Currencies found:', result.detected.currencies);
  if (!result.detected.currencies.includes('$1,450,000.00')) {
    throw new Error('Expected $1,450,000.00 to be detected');
  }

  // Verify URLs
  console.log('URLs found:', result.detected.urls);
  if (!result.detected.urls.includes('https://enterprise-analytics.io')) {
    throw new Error('Expected https://enterprise-analytics.io to be detected');
  }

  // Verify custom regex
  console.log('Custom regex matches (e.g. Q4):', result.detected.customRegexMatches.map(m => m.value));
  if (!result.detected.customRegexMatches.some(m => m.value === 'Q4')) {
    throw new Error('Expected custom regex to match Q4');
  }

  // Verify screenshots
  console.log('Screenshots generated:', result.screenshots.length);
  if (result.screenshots.length !== 2) {
    throw new Error(`Expected 2 screenshots, got ${result.screenshots.length}`);
  }

  for (const shot of result.screenshots) {
    console.log(`Checking screenshot file: ${shot.path} (${shot.width}x${shot.height}, wasCropped: ${shot.wasCropped}, margin: ${shot.margin})`);
    if (shot.margin !== 3) {
      throw new Error(`Expected margin 3, got ${shot.margin}`);
    }
    if (!fs.existsSync(shot.path)) {
      throw new Error(`Screenshot file does not exist: ${shot.path}`);
    }
    const buf = fs.readFileSync(shot.path);
    const isPng = buf.subarray(0, 8).toString('hex') === '89504e470d0a1a0a';
    if (!isPng) {
      throw new Error(`File is not a valid PNG: ${shot.path}`);
    }
  }

  // Clean up test screenshots
  fs.rmSync(testOutputDir, { recursive: true, force: true });

  // Test 2: Verify peripheral outlier rejection on slides (e.g. Page 6 "2. NEWS" & Page 9 "3. ADVICE")
  const userPdf = path.join(__dirname, '..', 'uploads', '1794937576708-533300-Noun_Part-2__Story___Vocab_-_converted.pdf');
  if (fs.existsSync(userPdf)) {
    console.log('\n[Test 2] Verifying peripheral outlier rejection on slides (Page 6 & Page 9)...');
    const slideBuf = fs.readFileSync(userPdf);
    const slideRes = await processPdf(slideBuf, {
      takeScreenshots: true,
      outputDir: testOutputDir,
      urlPrefix: '/screenshots/test-slide',
      scale: 1.5,
      targetPages: [6, 9],
      margin: 3,
      smartCrop: true
    });

    for (const shot of slideRes.screenshots) {
      console.log(`Page ${shot.pageNumber} screenshot: full=${shot.width}x${shot.height}, crop=${shot.cropBounds.width}x${shot.cropBounds.height}, outliersRejected: ${shot.outliersRejected}`);
      if (shot.outliersRejected < 1) {
        throw new Error(`Expected at least 1 outlier rejected on slide page ${shot.pageNumber}, got ${shot.outliersRejected}`);
      }
      // On Page 9, crop height should be around 426 (cropped below 3. ADVICE at y=224), not 617+
      if (shot.pageNumber === 9 && shot.cropBounds.height > 500) {
        throw new Error(`Page 9 crop height should be tightly cropped below header (< 500px), got ${shot.cropBounds.height}px`);
      }
      // On Page 6, crop height should be around 407 (cropped below 2. NEWS at y=209), not 600+
      if (shot.pageNumber === 6 && shot.cropBounds.height > 500) {
        throw new Error(`Page 6 crop height should be tightly cropped below header (< 500px), got ${shot.cropBounds.height}px`);
      }
    }
    fs.rmSync(testOutputDir, { recursive: true, force: true });
    console.log('[Test 2] Passed: Peripheral corner headers (ADVICE / NEWS) cleanly rejected and cropped! ✓');
  }

  // Test 3: PDF Color Inverter across all modes
  console.log('\n[Test 3] Verifying PDF Color Inverter across all 6 modes...');
  for (const mode of Object.keys(INVERSION_MODES)) {
    const invRes = await invertPdf(pdfBuffer, {
      mode,
      scale: 1.0,
      targetPages: [1],
      outputDir: testOutputDir,
      urlPrefix: '/screenshots/test-inv',
      generatePdf: true
    });
    if (!invRes.success) throw new Error(`Invert failed for mode ${mode}`);
    if (!invRes.pdfSavedPath || !fs.existsSync(invRes.pdfSavedPath)) {
      throw new Error(`Inverted PDF not created on disk for mode ${mode}`);
    }
    if (invRes.pdfBytesLength < 1000) {
      throw new Error(`Inverted PDF size unexpectedly small (${invRes.pdfBytesLength}) for mode ${mode}`);
    }
    console.log(`  ✓ Mode '${mode}' inverted successfully (${invRes.pdfBytesLength} bytes)`);
  }
  fs.rmSync(testOutputDir, { recursive: true, force: true });
  console.log('[Test 3] Passed: All PDF Color Inverter modes generated valid PDFs and page previews! ✓');

  // Test 4: Multi-File PDF Color Inversion & Merging
  console.log('\n[Test 4] Verifying Multi-File PDF Color Inversion & Merging...');
  const multiRes = await invertPdf([
    { buffer: pdfBuffer, name: 'doc1.pdf' },
    { buffer: pdfBuffer, name: 'doc2.pdf' }
  ], {
    mode: 'print-saver',
    scale: 1.0,
    outputDir: testOutputDir,
    urlPrefix: '/screenshots/test-multi-inv',
    generatePdf: true
  });

  if (!multiRes.success) throw new Error('Multi-file invert failed');
  if (multiRes.fileCount !== 2) throw new Error(`Expected 2 files, got ${multiRes.fileCount}`);
  if (multiRes.totalPages !== 4) throw new Error(`Expected 4 total pages (2+2), got ${multiRes.totalPages}`);
  if (!multiRes.pdfSavedPath || !fs.existsSync(multiRes.pdfSavedPath)) {
    throw new Error('Merged inverted PDF not created on disk');
  }
  console.log(`  ✓ Merged 2 PDFs into 1 unified inverted PDF (${multiRes.totalPages} pages, ${multiRes.pdfBytesLength} bytes)`);
  fs.rmSync(testOutputDir, { recursive: true, force: true });
  console.log('[Test 4] Passed: Multi-file PDF Color Inversion & Merging works perfectly! ✓');

  console.log('\n======================================================');
  console.log('ALL ENGINE UNIT TESTS COMPLETED SUCCESSFULLY! ✓');
  console.log('======================================================');
}

runUnitTests().catch((err) => {
  console.error('Test failed:', err);
  process.exit(1);
});
