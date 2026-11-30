const fs = require('fs');
const path = require('path');
const os = require('os');
const http = require('http');
const { spawn } = require('child_process');
const { createCanvas, loadImage } = require('@napi-rs/canvas');
const ThumbnailLayout = require('../public/thumbnailLayout');

function httpRequestJson(url, method = 'GET', payload = null) {
  return new Promise((resolve, reject) => {
    const parsed = new URL(url);
    const bodyStr = payload ? JSON.stringify(payload) : null;
    const req = http.request({
      hostname: parsed.hostname,
      port: parsed.port,
      path: parsed.pathname + parsed.search,
      method,
      headers: bodyStr ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(bodyStr) } : {}
    }, (res) => {
      let body = '';
      res.on('data', (chunk) => { body += chunk; });
      res.on('end', () => {
        try {
          resolve({ status: res.statusCode, data: JSON.parse(body) });
        } catch (e) {
          resolve({ status: res.statusCode, data: body });
        }
      });
    });
    req.on('error', reject);
    if (bodyStr) req.write(bodyStr);
    req.end();
  });
}

function httpGetJson(url) {
  return httpRequestJson(url, 'GET', null);
}

async function runThumbnailTests() {
  console.log('--- Running YouTube Thumbnail Topic Studio Tests ---');

  const teachersDir = path.join(__dirname, '..', 'public', 'teachers');
  const teacherFiles = fs.readdirSync(teachersDir).filter((f) => /\.(png|jpe?g|webp)$/i.test(f));
  if (teacherFiles.length !== 9) {
    throw new Error(`Expected 9 teacher thumbnails in public/teachers, found ${teacherFiles.length}`);
  }

  const sampleTopics = [
    'Percentage Part 1',
    'Indian Polity & Constitution Marathon',
    'Trigonometry',
    'Complete Modern History of India for All Competitive Exams'
  ];

  // 1. Test free-area detection and text layout across all 9 teacher thumbnails
  for (const file of teacherFiles) {
    const img = await loadImage(path.join(teachersDir, file));
    const canvas = createCanvas(img.width, img.height);
    for (const align of ['left', 'center']) {
      for (const topic of sampleTopics) {
        const res = ThumbnailLayout.renderThumbnail(canvas, img, topic, {
          align,
          fontFamily: 'Segoe UI, Arial Black, sans-serif'
        });

        if (!res.rect || res.rect.width < img.width * 0.35 || res.rect.height < img.height * 0.5) {
          throw new Error(`Invalid free area for ${file}: ${JSON.stringify(res.rect)}`);
        }
        if (res.layout.text !== topic.toUpperCase()) {
          throw new Error(`Topic was not converted to uppercase for ${file}`);
        }
        if (res.layout.blockTopY < res.rect.y || res.layout.blockTopY + res.layout.blockHeight > res.rect.y + res.rect.height + 1) {
          throw new Error(`Text overflowed vertically for ${file} ("${topic}")`);
        }
        if (res.layout.fontSize < 18 || res.layout.fontSize > 128) {
          throw new Error(`Font size out of expected bounds (${res.layout.fontSize}) for ${file}`);
        }

        const jpgBuf = canvas.toBuffer('image/jpeg', 92);
        if (jpgBuf[0] !== 0xFF || jpgBuf[1] !== 0xD8) {
          throw new Error(`Generated output is not a valid JPEG for ${file}`);
        }
      }
    }
    console.log(`  ✓ ${file} passed free-area & layout tests (left + center, 4 sample topics)`);
  }

  // 1b. Verify default alignment (when options.align is omitted) is 'center'
  const firstImg = await loadImage(path.join(teachersDir, teacherFiles[0]));
  const defaultCanvas = createCanvas(firstImg.width, firstImg.height);
  const defaultRes = ThumbnailLayout.renderThumbnail(defaultCanvas, firstImg, 'Percentage Part 1', {
    fontFamily: 'Segoe UI, Arial Black, sans-serif'
  });
  if (defaultRes.layout.align !== 'center') {
    throw new Error(`Expected default align to be 'center', got '${defaultRes.layout.align}'`);
  }
  console.log('  ✓ Default alignment verified: center');

  // 2. Test filename generation with topic + date
  const testDate = new Date(2026, 10, 25);
  const fname = ThumbnailLayout.buildDownloadFilename('Profit & Loss Part 1', testDate);
  if (fname !== 'PROFIT_LOSS_PART_1_2026-11-25.jpg') {
    throw new Error(`Unexpected filename: ${fname}`);
  }
  console.log(`  ✓ Export filename verified: ${fname}`);

  // 3. Test live Express server endpoints on ephemeral port with isolated temp DATA_DIR
  const testPort = 3199;
  const tempDataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'thumb-data-'));
  const serverProc = spawn(process.execPath, ['server.js'], {
    cwd: path.join(__dirname, '..'),
    env: { ...process.env, PORT: String(testPort), DATA_DIR: tempDataDir },
    stdio: ['ignore', 'pipe', 'pipe']
  });

  try {
    await new Promise((resolve, reject) => {
      const timeout = setTimeout(() => reject(new Error('Server startup timed out')), 8000);
      serverProc.stdout.on('data', (chunk) => {
        if (chunk.toString().includes(`http://localhost:${testPort}`)) {
          clearTimeout(timeout);
          resolve();
        }
      });
      serverProc.stderr.on('data', (chunk) => {
        const msg = chunk.toString();
        if (msg.toLowerCase().includes('error')) {
          clearTimeout(timeout);
          reject(new Error(msg));
        }
      });
    });

    const teachersRes = await httpGetJson(`http://localhost:${testPort}/api/teachers`);
    if (teachersRes.status !== 200 || !Array.isArray(teachersRes.data.teachers) || teachersRes.data.teachers.length !== 9) {
      throw new Error(`Unexpected /api/teachers response: ${JSON.stringify(teachersRes)}`);
    }
    console.log(`  ✓ GET /api/teachers returned ${teachersRes.data.teachers.length} mapped teachers`);

    const routeRes = await httpGetJson(`http://localhost:${testPort}/thumbnail-generator`);
    if (routeRes.status !== 200 || typeof routeRes.data !== 'string' || !routeRes.data.includes('thumbnailSection')) {
      throw new Error('GET /thumbnail-generator did not return expected HTML page');
    }
    console.log('  ✓ GET /thumbnail-generator serves dedicated tool HTML');

    // Verify every teacher's imageUrl is served with HTTP 200
    for (const t of teachersRes.data.teachers) {
      const imgStatus = await new Promise((resolve, reject) => {
        http.get(`http://localhost:${testPort}${t.imageUrl}`, (res) => {
          res.resume();
          resolve(res.statusCode);
        }).on('error', reject);
      });
      if (imgStatus !== 200) {
        throw new Error(`Failed to fetch ${t.imageUrl}: HTTP ${imgStatus}`);
      }
    }
    console.log('  ✓ All 9 teacher image URLs served with HTTP 200');

    // 4. Test Schedule JSON API (GET seeded 13 items, POST add, PUT update, DELETE remove)
    const schedGet = await httpGetJson(`http://localhost:${testPort}/api/schedule`);
    if (schedGet.status !== 200 || !Array.isArray(schedGet.data.schedule) || schedGet.data.schedule.length !== 13) {
      throw new Error(`Expected 13 seeded schedule items, got ${JSON.stringify(schedGet)}`);
    }
    console.log(`  ✓ GET /api/schedule returned ${schedGet.data.schedule.length} seeded classes`);

    const schedPost = await httpRequestJson(`http://localhost:${testPort}/api/schedule`, 'POST', {
      teacher: 'SIDHNAT SIR',
      subject: 'Reasoning',
      batches: ['Class 9th'],
      days: ['Sunday'],
      start_time: '11:00'
    });
    if (schedPost.status !== 201 || !schedPost.data.item || schedPost.data.item.id !== 'CLS_14') {
      throw new Error(`POST /api/schedule failed: ${JSON.stringify(schedPost)}`);
    }
    console.log(`  ✓ POST /api/schedule created ${schedPost.data.item.id} (${schedPost.data.item.display_time})`);

    const schedPut = await httpRequestJson(`http://localhost:${testPort}/api/schedule/CLS_14`, 'PUT', {
      teacher: 'SIDHNAT SIR',
      subject: 'Reasoning Special',
      batches: ['Class 9th', 'Class 6th'],
      days: ['Sunday'],
      start_time: '12:00'
    });
    if (schedPut.status !== 200 || schedPut.data.item.subject !== 'Reasoning Special') {
      throw new Error(`PUT /api/schedule/CLS_14 failed: ${JSON.stringify(schedPut)}`);
    }
    console.log('  ✓ PUT /api/schedule/CLS_14 updated class successfully');

    const schedDel = await httpRequestJson(`http://localhost:${testPort}/api/schedule/CLS_14`, 'DELETE');
    if (schedDel.status !== 200 || schedDel.data.schedule.length !== 13) {
      throw new Error(`DELETE /api/schedule/CLS_14 failed: ${JSON.stringify(schedDel)}`);
    }
    console.log('  ✓ DELETE /api/schedule/CLS_14 removed class successfully');

    // 5. Test Per-Teacher Single Last Topic JSON persistence (only one topic per teacher)
    await httpRequestJson(`http://localhost:${testPort}/api/teacher-topics`, 'POST', {
      teacherId: 'anil-sir',
      teacherName: 'Anil Sir',
      topic: 'Noun Part 1',
      classId: 'CLS_01',
      subject: 'English',
      date: '2026-11-27'
    });
    const topicPost = await httpRequestJson(`http://localhost:${testPort}/api/teacher-topics`, 'POST', {
      teacherId: 'anil-sir',
      teacherName: 'Anil Sir',
      topic: 'Noun Part 2',
      classId: 'CLS_01',
      subject: 'English',
      date: '2026-11-28'
    });
    if (topicPost.status !== 200 || !topicPost.data.record || topicPost.data.record.lastTopic !== 'NOUN PART 2' || topicPost.data.record.history !== undefined) {
      throw new Error(`POST /api/teacher-topics failed single-topic check: ${JSON.stringify(topicPost)}`);
    }
    const topicGet = await httpGetJson(`http://localhost:${testPort}/api/teacher-topics`);
    if (topicGet.status !== 200 || !topicGet.data.teachers['anil-sir'] || topicGet.data.teachers['anil-sir'].lastTopic !== 'NOUN PART 2') {
      throw new Error(`GET /api/teacher-topics failed: ${JSON.stringify(topicGet)}`);
    }
    const persistedJson = JSON.parse(fs.readFileSync(path.join(tempDataDir, 'teacherTopics.json'), 'utf8'));
    if (persistedJson.teachers['anil-sir'].lastTopic !== 'NOUN PART 2' || persistedJson.teachers['anil-sir'].history !== undefined) {
      throw new Error('teacherTopics.json did not persist single lastTopic properly');
    }
    console.log('  ✓ Single last-topic per teacher persisted in teacherTopics.json & verified via API');

    // 6. Test Daily Created Status Toggle API
    const statusOn = await httpRequestJson(`http://localhost:${testPort}/api/daily-status`, 'POST', {
      date: '2026-11-28',
      classId: 'CLS_01',
      created: true
    });
    if (statusOn.status !== 200 || !statusOn.data.dates['2026-11-28'] || !statusOn.data.dates['2026-11-28'].CLS_01) {
      throw new Error(`POST /api/daily-status (true) failed: ${JSON.stringify(statusOn)}`);
    }
    const statusOff = await httpRequestJson(`http://localhost:${testPort}/api/daily-status`, 'POST', {
      date: '2026-11-28',
      classId: 'CLS_01',
      created: false
    });
    if (statusOff.status !== 200 || (statusOff.data.dates['2026-11-28'] && statusOff.data.dates['2026-11-28'].CLS_01)) {
      throw new Error(`POST /api/daily-status (false) failed: ${JSON.stringify(statusOff)}`);
    }
    console.log('  ✓ Daily created toggle persisted & cleared in dailyStatus.json');
  } finally {
    serverProc.kill();
    fs.rmSync(tempDataDir, { recursive: true, force: true });
  }

  console.log('\n======================================================');
  console.log('ALL YOUTUBE THUMBNAIL STUDIO TESTS PASSED! ✓');
  console.log('======================================================');
}

runThumbnailTests().catch((err) => {
  console.error('Thumbnail test failed:', err);
  process.exit(1);
});
