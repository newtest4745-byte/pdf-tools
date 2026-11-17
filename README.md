# PDF Content Detector & Screenshot Server

A lightweight, self-contained Node.js server that detects content in PDF documents (text, keywords, emails, URLs, dates, monetary values, and custom regex) and generates high-resolution page screenshots (PNG).

Includes both a **REST API** and a **Web Dashboard** for interactive file uploads, in-browser inspection, search highlighting, and screenshot downloads.

---

## 🚀 Features

- **Content Detection**:
  - **Full & Per-Page Text Extraction**: Extracts all text with word & character counts.
  - **Heading & Unwanted Text Avoidance**: Automatically detects and excludes slide titles (e.g. `3. ADVICE`, `1. INFORMATION`), page numbers, and custom words from screenshots.
  - **Target Keyword Search**: Search for specific words or phrases with occurrence count, page numbers, line numbers, and context snippets.
  - **Automated Entity Recognition**:
    - 📧 Emails (e.g., `user@domain.com`)
    - 🔗 URLs & Links (e.g., `https://example.com`)
    - 💰 Currencies & Amounts (e.g., `$1,450,000.00`, `€500.00`)
    - 📅 Dates (ISO, US, and EU date formats)
    - 📞 Phone numbers
  - **Custom Regex**: Pass any regex pattern to detect domain-specific IDs, codes, or formats.
- **Page Screenshots**:
  - High-resolution rendering directly to PNG images.
  - Configurable scale / DPI (e.g., `1.0x`, `1.5x`, `2.0x` retina quality).
  - Target specific pages or render the full document.
  - Direct image download endpoint.
- **Zero External Binary Dependencies**:
  - Uses native JavaScript PDF rendering (`pdf-parse`).
  - No need to install Poppler, Ghostscript, or GraphicsMagick.
- **Built-in Web Studio**:
  - Clean, modern dashboard served at `http://localhost:3000`.
  - Drag-and-drop file uploader.
  - One-click "Try Sample PDF" button for instant testing.
  - Screenshot gallery with modal lightbox zoom and download buttons.
  - Extracted text view with per-page copy-to-clipboard.

---

## 📦 Project Structure

```text
├── package.json               # Dependencies and run scripts
├── server.js                  # Express application and API routes
├── sample-multipage.pdf       # Multi-page test PDF with sample data
├── services/
│   └── pdfDetector.js         # Core PDF content detection and screenshot generator
├── public/                    # Web UI frontend
│   ├── index.html             # Dashboard interface
│   ├── styles.css             # Modern stylesheet
│   └── app.js                 # Client-side file handling and visualization
└── test/
    └── unit-test.js           # Verification test suite
```

---

## 🛠️ Quick Start

### 1. Install Dependencies
```bash
npm install
```

### 2. Start the Server
```bash
npm start
```
The server will start at **`http://localhost:3000`**.

For live code reloading during development:
```bash
npm run dev
```

### 3. Run Automated Tests
```bash
npm test
```

---

## 📡 REST API Reference

### 1. Upload & Process PDF
- **Endpoint**: `POST /api/process`
- **Content-Type**: `multipart/form-data`
- **Form Fields**:
  - `pdf` *(required)*: The PDF file to upload.
  - `search` *(optional)*: Comma-separated keywords to detect (e.g., `revenue, invoice, total`).
  - `regex` *(optional)*: Custom regex string to match (e.g., `\b[A-Z]{3}-\d{4}\b`).
  - `scale` *(optional)*: Screenshot resolution multiplier (default: `1.5`).
  - `pages` *(optional)*: Pages to screenshot (`all` or comma-separated list like `1,2`).

#### Example with `curl`:
```bash
curl -X POST http://localhost:3000/api/process \
  -F "pdf=@sample-multipage.pdf" \
  -F "search=revenue, budget" \
  -F "scale=1.5"
```

#### Example Response:
```json
{
  "success": true,
  "documentId": "doc_1763402400000_a1b2c3",
  "filename": "sample-multipage.pdf",
  "fileSize": 1845,
  "processingTimeMs": 284,
  "totalPages": 2,
  "metadata": {
    "pdfVersion": "1.4",
    "author": null,
    "title": null
  },
  "detected": {
    "summary": {
      "keywordsFound": 2,
      "emailsFound": 2,
      "urlsFound": 2,
      "phonesFound": 1,
      "currenciesFound": 3,
      "datesFound": 2
    },
    "keywords": [
      {
        "keyword": "revenue",
        "match": "revenue",
        "page": 1,
        "lineNumber": 9,
        "context": "During the fourth quarter of 2026, total revenue reached $1,450,000.00,"
      }
    ],
    "emails": [
      "jane.doe@enterprise-analytics.io",
      "helpdesk@company-service.org"
    ],
    "urls": [
      "https://enterprise-analytics.io",
      "https://compliance.internal.net"
    ],
    "currencies": [
      "$1,450,000.00",
      "$320,500.00",
      "$85,000.00"
    ],
    "dates": [
      "2026-12-31",
      "2027-01-15"
    ]
  },
  "pages": [
    {
      "pageNumber": 1,
      "text": "Confidential Quarterly Report - Q4 2026...",
      "wordCount": 48,
      "screenshotUrl": "/screenshots/doc_.../page-1.png"
    }
  ],
  "screenshots": [
    {
      "pageNumber": 1,
      "width": 918,
      "height": 1188,
      "url": "/screenshots/doc_.../page-1.png",
      "sizeBytes": 58617
    }
  ]
}
```

---

### 2. Test with Bundled Sample PDF
- **Endpoint**: `POST /api/process-sample`
- **Body** *(JSON, optional)*:
```json
{
  "search": "revenue, budget, compliance"
}
```

#### Example with `curl`:
```bash
curl -X POST http://localhost:3000/api/process-sample \
  -H "Content-Type: application/json" \
  -d "{\"search\": \"revenue, budget\"}"
```

---

### 3. In-Document Search (Existing Processed PDF)
Search for new keywords on a document without re-rendering screenshots:
- **Endpoint**: `POST /api/detect`
- **Body** *(JSON)*:
```json
{
  "documentId": "doc_1763402400000_a1b2c3",
  "search": "database, scaling",
  "regex": "\\bQ[1-4]\\b"
}
```

---

### 4. Fetch or Download Page Screenshot
- **Endpoint**: `GET /api/documents/:id/page/:pageNumber/screenshot`
- **Query Params**:
  - `download=true`: Prompts file download in browser.

#### Example:
```bash
# View in browser or img tag:
http://localhost:3000/api/documents/doc_1763402400000_a1b2c3/page/1/screenshot

# Download image file:
http://localhost:3000/api/documents/doc_1763402400000_a1b2c3/page/1/screenshot?download=true
```

---

### 5. Health Check
- **Endpoint**: `GET /api/health`
```json
{
  "status": "ok",
  "uptime": 42,
  "timestamp": "2026-11-17T17:00:00.000Z"
}
```

---

## 💻 Programmatic Usage (Node.js Service)

You can also use the detector and screenshot engine directly in your own code:

```javascript
const fs = require('fs');
const { processPdf } = require('./services/pdfDetector');

async function analyzePdf() {
  const buffer = fs.readFileSync('document.pdf');
  
  const result = await processPdf(buffer, {
    keywords: ['Confidential', 'Agreement', 'Payment'],
    takeScreenshots: true,
    outputDir: './output-screenshots',
    urlPrefix: '/static/screenshots',
    scale: 2.0 // High-res 2x
  });

  console.log(`Pages: ${result.totalPages}`);
  console.log('Detected Emails:', result.detected.emails);
  console.log('Screenshots:', result.screenshots);
}

analyzePdf();
```
