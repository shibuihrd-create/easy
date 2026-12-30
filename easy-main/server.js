const express = require('express');
const multer = require('multer');
const pdfjsLib = require('pdfjs-dist/legacy/build/pdf.js');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

const PUBLIC_DIR = path.join(__dirname, 'public');
const DATA_DIR = path.join(__dirname, 'data');
const MAX_UPLOAD_MB = 20;

// PDFs stay in memory and are never written to disk, so no student data is left behind.
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_UPLOAD_MB * 1024 * 1024, files: 1 },
  fileFilter: (req, file, cb) => {
    if (file.mimetype === 'application/pdf') return cb(null, true);
    const err = new Error('Only PDF files are allowed.');
    err.status = 400;
    cb(err);
  }
});

app.disable('x-powered-by');

// Only the public folder and these three browser libraries are reachable from outside.
app.use(express.static(PUBLIC_DIR));
[
  'xlsx/dist/xlsx.full.min.js',
  'jspdf/dist/jspdf.umd.min.js',
  'jspdf-autotable/dist/jspdf.plugin.autotable.min.js'
].forEach(lib => {
  app.get(`/libs/${lib}`, (req, res) => res.sendFile(path.join(__dirname, 'node_modules', lib)));
});

// ==================== EXCEL CREDIT LOADER ====================
const CREDIT_FILES = {
  '2019': path.join(DATA_DIR, 'KTU_BTech_Course_Credits_2019_Scheme_S1_S8.xlsx'),
  '2024': path.join(DATA_DIR, 'KTU_BTech_Course_Credits_2024_Scheme_S1_S8.xlsx')
};

// Shared with the Multi-Exam page. Fills in codes the scheme files do not list.
const COMMON_CREDIT_FILE = path.join(PUBLIC_DIR, 'KTU_Course_Credits.xlsx');

function normalizeCourseCode(code) {
  return String(code || '').replace(/\s+/g, '').toUpperCase();
}

// The scheme file wins wherever both files list the same course.
function loadCreditsFromExcel(scheme) {
  return { ...readCreditFile(COMMON_CREDIT_FILE), ...readCreditFile(CREDIT_FILES[scheme]) };
}

function readCreditFile(filePath) {
  const creditsMap = {};

  if (!filePath || !fs.existsSync(filePath)) {
    console.warn(`Credit Excel file not found: ${filePath}`);
    return creditsMap;
  }

  const workbook = XLSX.readFile(filePath);

  workbook.SheetNames.forEach(sheetName => {
    if (sheetName.toLowerCase() === 'overview') return;

    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

    let headerRowIdx = -1;
    let codeCol = -1;
    let creditCol = -1;

    for (let i = 0; i < Math.min(rows.length, 10); i++) {
      const headers = rows[i].map(cell => String(cell).trim().toLowerCase());
      const cIdx = headers.findIndex(h => h.includes('course code') || h.includes('course id'));
      const crIdx = headers.findIndex(h => h.includes('credit'));
      // A title such as "Course Codes & Credits" matches both, so they must be separate columns.
      if (cIdx !== -1 && crIdx !== -1 && cIdx !== crIdx) {
        headerRowIdx = i;
        codeCol = cIdx;
        creditCol = crIdx;
        break;
      }
    }

    if (headerRowIdx === -1) return;

    for (let i = headerRowIdx + 1; i < rows.length; i++) {
      const row = rows[i];
      const rawCode = normalizeCourseCode(row[codeCol]);
      const rawCredit = parseFloat(String(row[creditCol]).trim());

      if (rawCode && !isNaN(rawCredit) && rawCredit >= 0) {
        creditsMap[rawCode] = rawCredit;
      }
    }
  });

  return creditsMap;
}

const EXCEL_CREDITS_CACHE = {
  '2019': loadCreditsFromExcel('2019'),
  '2024': loadCreditsFromExcel('2024')
};

console.log(
  `Loaded credits from Excel — 2019: ${Object.keys(EXCEL_CREDITS_CACHE['2019']).length} courses, ` +
  `2024: ${Object.keys(EXCEL_CREDITS_CACHE['2024']).length} courses`
);

// Endpoint to fetch credit map (re-reads Excel if ?reload=true)
app.get('/api/credits', (req, res) => {
  const scheme = req.query.scheme === '2024' ? '2024' : '2019';
  if (req.query.reload === 'true') {
    EXCEL_CREDITS_CACHE[scheme] = loadCreditsFromExcel(scheme);
  }
  res.json({
    scheme,
    credits: EXCEL_CREDITS_CACHE[scheme]
  });
});

// ==================== PDF PARSING ====================
const COURSE_CODE_PATTERN = '(?=[A-Z0-9]*[A-Z]{2})(?=[A-Z0-9]*\\d{2})[A-Z0-9]{4,10}';
const KTU_ID_PATTERN = '(?=[A-Z0-9]{10,13}\\b)[A-Z]{2,6}\\d{2}[A-Z]{2,5}\\d{3}';

async function extractPdfText(buffer) {
  const data = new Uint8Array(buffer);
  const pdf = await pdfjsLib.getDocument({ data, isEvalSupported: false }).promise;
  let fullText = '';

  for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
    const page = await pdf.getPage(pageNum);
    const content = await page.getTextContent();

    const items = content.items
      .filter(item => item.str.trim().length > 0)
      .map(item => ({
        x: item.transform[4],
        y: item.transform[5],
        str: item.str
      }))
      .sort((a, b) => b.y - a.y);

    const rows = [];
    items.forEach(item => {
      const existingRow = rows.find(r => Math.abs(r.y - item.y) <= 6);
      if (existingRow) {
        existingRow.items.push(item);
      } else {
        rows.push({ y: item.y, items: [item] });
      }
    });

    rows.forEach(row => {
      const lineStr = row.items
        .sort((a, b) => a.x - b.x)
        .map(item => item.str)
        .join(' ')
        .replace(/\s+/g, ' ')
        .trim();
      if (lineStr) fullText += lineStr + '\n';
    });
  }

  return fullText;
}

function parseKTUPdf(text) {
  const lines = text.split('\n').map(l => l.trim()).filter(Boolean);

  let detectedScheme = '2019';
  if (/2024\s*Scheme/i.test(text)) {
    detectedScheme = '2024';
  } else if (/2019\s*Scheme/i.test(text)) {
    detectedScheme = '2019';
  }

  const examLineIdx = lines.findIndex(l => /Exam/i.test(l) && /Scheme/i.test(l));
  const examLine = examLineIdx !== -1 ? lines[examLineIdx] : 'KTU Result Analysis';

  let collegeName = '';
  const collegeKeywordLine = lines.slice(0, 12).find(l =>
    /(College|Institute|School of Engineering|Academy|Campus)/i.test(l) &&
    !/APJ Abdul Kalam/i.test(l) &&
    !/Technological University/i.test(l)
  );

  if (collegeKeywordLine) {
    collegeName = collegeKeywordLine.replace(/^(Exam\s*)?Centre\s*:\s*/i, '').trim();
  } else if (examLineIdx > 0) {
    const prevLine = lines[examLineIdx - 1];
    if (!/APJ Abdul Kalam|Technological University|Result/i.test(prevLine)) {
      collegeName = prevLine.replace(/^(Exam\s*)?Centre\s*:\s*/i, '').trim();
    }
  }

  const batchCounts = {};
  const regGlobalRegex = new RegExp(`\\b${KTU_ID_PATTERN}\\b`, 'g');
  const regMatches = text.match(regGlobalRegex) || [];
  regMatches.forEach(reg => {
    const yrMatch = reg.match(/^[A-Z]+(\d{2})/);
    if (yrMatch) {
      const yr = yrMatch[1];
      batchCounts[yr] = (batchCounts[yr] || 0) + 1;
    }
  });
  const regularYear = Object.keys(batchCounts).reduce((a, b) =>
    batchCounts[a] > batchCounts[b] ? a : b, ''
  );

  const departments = {};
  const courseNames = {};
  let currentDept = 'UNKNOWN';
  let pendingCourseCode = null;

  const studentLineStartRegex = new RegExp(`^${KTU_ID_PATTERN}\\b`);
  const studentExtractRegex = new RegExp(`^((?=[A-Z0-9]{10,13}\\b)[A-Z]{2,6}(\\d{2})[A-Z]{2,5}\\d{3})\\s+(.+)$`);
  const wrappedGradeLineRegex = new RegExp(`^${COURSE_CODE_PATTERN}\\s*\\(`);
  const soloCodeRegex = new RegExp(`^(${COURSE_CODE_PATTERN})$`);
  const courseDefRegex = new RegExp(`^(${COURSE_CODE_PATTERN})\\s+(.+)$`);
  const gradeGlobalRegex = new RegExp(`(${COURSE_CODE_PATTERN})\\s*\\(([^)]+)\\)`, 'g');

  const mergedLines = [];
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (studentLineStartRegex.test(line)) {
      mergedLines.push(line);
    } else if (
      mergedLines.length > 0 &&
      wrappedGradeLineRegex.test(line) &&
      !line.includes('[Full Time]')
    ) {
      mergedLines[mergedLines.length - 1] += ' ' + line;
    } else {
      mergedLines.push(line);
    }
  }

  for (let i = 0; i < mergedLines.length; i++) {
    const line = mergedLines[i];

    if (line.includes('[Full Time]')) {
      let deptTitle = line.split('[Full Time]')[0].trim();
      if (!deptTitle && i > 0) {
        deptTitle = mergedLines[i - 1].trim();
      }
      currentDept = deptTitle;
      if (!departments[currentDept]) {
        departments[currentDept] = { students: [], courseNames: {} };
      }
      pendingCourseCode = null;
      continue;
    }

    if (/^Course Code/i.test(line) || /^Register No/i.test(line)) {
      pendingCourseCode = null;
      continue;
    }

    if (pendingCourseCode && !line.includes('(') && !studentLineStartRegex.test(line)) {
      if (departments[currentDept]) {
        departments[currentDept].courseNames[pendingCourseCode] = line;
      }
      courseNames[pendingCourseCode] = line;
      pendingCourseCode = null;
      continue;
    }

    const soloCode = line.match(soloCodeRegex);
    if (soloCode) {
      pendingCourseCode = soloCode[1];
      continue;
    }

    const courseDef = line.match(courseDefRegex);
    if (courseDef && !wrappedGradeLineRegex.test(line) && !studentLineStartRegex.test(line)) {
      const code = courseDef[1].trim();
      const title = courseDef[2].trim();
      if (departments[currentDept]) {
        departments[currentDept].courseNames[code] = title;
      }
      courseNames[code] = title;
      pendingCourseCode = null;
      continue;
    }

    const studentMatch = line.match(studentExtractRegex);
    if (studentMatch && departments[currentDept]) {
      pendingCourseCode = null;
      const regNo = studentMatch[1];
      const batchYear = studentMatch[2];
      const isRegular = batchYear === regularYear;
      const gradeStr = studentMatch[3];

      const grades = [];
      gradeGlobalRegex.lastIndex = 0;
      let match;
      while ((match = gradeGlobalRegex.exec(gradeStr)) !== null) {
        grades.push({ code: match[1], grade: match[2].trim() });
      }

      if (grades.length > 0) {
        departments[currentDept].students.push({
          regNo,
          isRegular,
          grades
        });
      }
    }
  }

  return { collegeName, detectedScheme, examLine, regularYear, departments, courseNames };
}

app.post('/analyze', upload.single('pdf_file'), async (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'Please select a PDF file.' });
  }

  try {
    const extractedText = await extractPdfText(req.file.buffer);
    const parsed = parseKTUPdf(extractedText);
    parsed.excelCredits = EXCEL_CREDITS_CACHE[parsed.detectedScheme] || {};
    if (!Object.values(parsed.departments).some(d => d.students.length)) {
      return res.status(422).json({ error: 'No KTU results were found in this PDF. Upload the result PDF downloaded from KTU.' });
    }
    res.json(parsed);
  } catch (err) {
    console.error('PDF parsing failed:', err.message);
    res.status(422).json({ error: 'This file could not be read as a PDF. It may be damaged or password-protected.' });
  }
});

app.use((err, req, res, next) => {
  if (res.headersSent) return next(err);
  if (err.code === 'LIMIT_FILE_SIZE') {
    return res.status(413).json({ error: `The PDF is larger than ${MAX_UPLOAD_MB} MB.` });
  }
  const status = err.status || (err instanceof multer.MulterError ? 400 : 500);
  if (status >= 500) console.error(err);
  res.status(status).json({ error: status >= 500 ? 'Something went wrong on the server.' : err.message });
});

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});
