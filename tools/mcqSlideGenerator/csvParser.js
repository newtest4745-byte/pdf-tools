const { normalizeText } = require('./docxParser');

/**
 * RFC-4180 CSV parser supporting quoted fields, escaped quotes (""),
 * embedded commas, and multi-line fields across CRLF/LF/CR endings.
 *
 * @param {string} rawText
 * @returns {string[][]}
 */
function parseCsvRows(rawText) {
  let text = String(rawText || '');
  if (text.charCodeAt(0) === 0xfeff) {
    text = text.slice(1); // strip UTF-8 BOM
  }

  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < text.length && text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && i + 1 < text.length && text[i + 1] === '\n') {
        i++;
      }
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  return rows.filter((r) => !(r.length === 1 && r[0].trim() === ''));
}

/**
 * Convert a plain CSV string cell into the cell structure expected by pptxBuilder:
 * { paragraphs: [{ runs: [{ type: 'text', text, vertAlign: null }] }], images: [], hasContent }
 */
function textToCell(rawValue) {
  const cleaned = String(rawValue == null ? '' : rawValue).replace(/\r/g, '');
  const lines = cleaned
    .split('\n')
    .map((line) => normalizeText(line).trim())
    .filter((line) => line.length > 0);

  const paragraphs = lines.map((line) => ({
    runs: [{ type: 'text', text: line, vertAlign: null }]
  }));

  return {
    paragraphs,
    images: [],
    hasContent: paragraphs.length > 0
  };
}

function normalizeHeaderName(raw) {
  return String(raw || '')
    .trim()
    .toLowerCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ');
}

function detectHeaderColumnMap(firstRow) {
  if (!Array.isArray(firstRow) || firstRow.length < 5) return null;

  const normalized = firstRow.map(normalizeHeaderName);
  const qRe = /^(?:q(?:ues(?:tion)?)?s?\.?(?:\s*(?:no\.?|text))?|s\.?\s*no\.?|sr\.?\s*no\.?)$/;
  const optRes = [
    /^(?:opt(?:ion)?s?\s*(?:1|a)|[a1])$/,
    /^(?:opt(?:ion)?s?\s*(?:2|b)|[b2])$/,
    /^(?:opt(?:ion)?s?\s*(?:3|c)|[c3])$/,
    /^(?:opt(?:ion)?s?\s*(?:4|d)|[d4])$/,
    /^(?:opt(?:ion)?s?\s*(?:5|e)|[e5])$/
  ];

  const qIdx = normalized.findIndex((h) => qRe.test(h));
  const opt1Idx = normalized.findIndex((h) => optRes[0].test(h));
  const opt2Idx = normalized.findIndex((h) => optRes[1].test(h));
  const opt3Idx = normalized.findIndex((h) => optRes[2].test(h));
  const opt4Idx = normalized.findIndex((h) => optRes[3].test(h));
  const opt5Idx = normalized.findIndex((h) => optRes[4].test(h));

  // Header matches Question + Option1..Option4
  if (qIdx !== -1 && opt1Idx !== -1 && opt2Idx !== -1 && opt3Idx !== -1 && opt4Idx !== -1) {
    return {
      hasHeader: true,
      qIdx,
      optIdxs: [opt1Idx, opt2Idx, opt3Idx, opt4Idx],
      opt5Idx: opt5Idx !== -1 ? opt5Idx : null
    };
  }

  // Fallback partial header recognition matching docxParser's isHeaderRow
  if (qRe.test(normalized[0]) && optRes[0].test(normalized[1]) && optRes[1].test(normalized[2])) {
    const col5IsOpt5 =
      normalized.length >= 6 && (optRes[4].test(normalized[5]) || normalized[5] === '');
    return {
      hasHeader: true,
      qIdx: 0,
      optIdxs: [1, 2, 3, 4],
      opt5Idx: col5IsOpt5 ? 5 : null
    };
  }

  return null;
}

/**
 * Parse a .csv question bank containing Question,Option1,Option2,Option3,Option4[,Option5] columns.
 *
 * @param {Buffer|string} csvInput
 * @returns {{ questions: Array, stats: { tablesFound: number, rowsExtracted: number } }}
 */
function parseCsvQuestionBank(csvInput) {
  if (Buffer.isBuffer(csvInput)) {
    if (csvInput.length === 0) {
      throw new Error('Uploaded .csv file is empty.');
    }
  } else if (!csvInput || !String(csvInput).trim()) {
    throw new Error('Uploaded .csv file is empty.');
  }

  const rawText = Buffer.isBuffer(csvInput) ? csvInput.toString('utf8') : String(csvInput);
  const rows = parseCsvRows(rawText);
  if (rows.length === 0) {
    throw new Error('Uploaded .csv file contains no rows.');
  }

  const headerMap = detectHeaderColumnMap(rows[0]);
  const startRow = headerMap ? 1 : 0;
  const colMap = headerMap || {
    hasHeader: false,
    qIdx: 0,
    optIdxs: [1, 2, 3, 4],
    opt5Idx: rows.some((r) => r.length >= 6) ? 5 : null
  };

  const maxColCount = rows.reduce((max, r) => Math.max(max, r.length), 0);
  if (maxColCount < 5) {
    throw new Error(
      'CSV must contain at least 5 columns (Question, Option1, Option2, Option3, Option4[, Option5]).'
    );
  }

  const questions = [];
  for (let rIdx = startRow; rIdx < rows.length; rIdx++) {
    const row = rows[rIdx];
    if (row.length < 5) continue;

    const qCell = textToCell(row[colMap.qIdx]);
    const optCells = colMap.optIdxs.map((idx) => textToCell(row[idx]));
    const opt5Raw =
      colMap.opt5Idx !== null && colMap.opt5Idx < row.length ? row[colMap.opt5Idx] : '';
    const opt5Cell = textToCell(opt5Raw);

    if (!qCell.hasContent && optCells.every((o) => !o.hasContent) && !opt5Cell.hasContent) {
      continue;
    }
    if (!qCell.hasContent) {
      continue;
    }

    const allOptions = opt5Cell.hasContent ? [...optCells, opt5Cell] : optCells;
    questions.push({
      question: qCell,
      options: allOptions,
      hasImageOptions: false
    });
  }

  if (questions.length === 0) {
    throw new Error(
      'No valid question rows found in the .csv file. Expected columns: Question, Option1, Option2, Option3, Option4[, Option5].'
    );
  }

  return {
    questions,
    stats: {
      tablesFound: 1,
      rowsExtracted: questions.length
    }
  };
}

module.exports = {
  parseCsvRows,
  parseCsvQuestionBank
};
