const express = require('express');
const multer = require('multer');
const pdfjsLib = require('pdfjs-dist/legacy/build/pdf.js');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

if (!fs.existsSync('./uploads')) {
  fs.mkdirSync('./uploads');
}

const upload = multer({
  dest: 'uploads/',
  fileFilter: (req, file, cb) => {
    if (file.mimetype === 'application/pdf') cb(null, true);
    else cb(new Error('Only PDF files are allowed!'));
  }
});

app.use(express.static(__dirname));
app.use('/libs', express.static(path.join(__dirname, 'node_modules')));

const COURSE_CODE_PATTERN = '(?=[A-Z0-9]*[A-Z]{2})(?=[A-Z0-9]*\\d{2})[A-Z0-9]{4,10}';
// Replace line 25 in server.js with:
const KTU_ID_PATTERN = '(?=[A-Z0-9]{10,13}\\b)[A-Z]{2,6}\\d{2}[A-Z]{2,5}\\d{3}';
async function extractPdfText(filePath) {
  const data = new Uint8Array(fs.readFileSync(filePath));
  const pdf = await pdfjsLib.getDocument({ data }).promise;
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

  // Extract College Name from the top lines of the KTU PDF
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

  // Detect Regular Batch Year across 10 to 12 character KTU IDs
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
  // And replace studentExtractRegex (around line 122) with:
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
    const extractedText = await extractPdfText(req.file.path);
    const parsed = parseKTUPdf(extractedText);
    fs.unlinkSync(req.file.path);
    res.json(parsed);
  } catch (err) {
    if (fs.existsSync(req.file.path)) fs.unlinkSync(req.file.path);
    res.status(500).json({ error: 'Failed to parse PDF: ' + err.message });
  }
});

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});
