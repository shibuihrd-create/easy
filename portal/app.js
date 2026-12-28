if (typeof pdfjsLib !== 'undefined') {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
}

let allRecords = [];
let currentRows = [];
let hasSearched = false;
let studentNameMap = new Map();
let rollListMeta = { className: '', facultyAdvisor: '' };
let studentRollMap = new Map(); // regNo -> { rollNo, name }
let studentSemesterData = new Map();
let studentSortedSemesters = [];
let backlogBuckets = {
  '0': [],
  '1': [],
  '2': [],
  '3': [],
  '4': [],
  '5': [],
  '6+': []
};
let studentBacklogSubjects = new Map(); // regNo -> ["CODE1 (Grade)", ...]

function switchMainTab(tabId) {
  document.querySelectorAll('.main-tab').forEach(btn => {
    const isActive = btn.dataset.tab === tabId;
    btn.classList.toggle('active', isActive);
    btn.setAttribute('aria-selected', isActive ? 'true' : 'false');
  });
  document.querySelectorAll('.tab-panel').forEach(panel => {
    panel.classList.toggle('active', panel.id === tabId);
  });
}

function setStatus(id, msg, isError = false) {
  const el = document.getElementById(id);
  if (!el) return;
  el.textContent = msg;
  el.style.color = isError ? '#b91c1c' : '#1e3a8a';
}

function getAllPdfFiles(fileList) {
  const all = Array.from(fileList || []);
  const matched = [];
  const skipped = [];

  for (const f of all) {
    const lowerName = f.name.toLowerCase();
    const isPdf = f.type === 'application/pdf' || lowerName.endsWith('.pdf');
    if (isPdf) {
      matched.push(f);
    } else {
      skipped.push(f.webkitRelativePath || f.name);
    }
  }

  console.log(
    `Folder scan: ${all.length} total files, ${matched.length} PDF(s) found, ${skipped.length} non-PDF file(s) skipped.`
  );
  return { matched, skipped };
}

function saveStudentDetail(regNoRaw, nameRaw, rollNoRaw = '') {
  const regText = String(regNoRaw || '').toUpperCase().replace(/\s+/g, '');
  const regMatch = regText.match(/(L?[A-Z]{3}\d{2}[A-Z]{2}\d{3})/);
  const name = String(nameRaw || '').replace(/\s+/g, ' ').trim();
  const rollNo = String(rollNoRaw || '').trim();

  if (regMatch && name && name.length >= 2) {
    const regNo = regMatch[1];
    studentNameMap.set(regNo, name);
    studentRollMap.set(regNo, { rollNo, name });
    return true;
  }
  return false;
}

async function processRollListFile() {
  const input = document.getElementById('rollListInput');
  const file = input?.files?.[0];
  if (!file) {
    setStatus('rollListStatus', 'Please select a Roll List file (.xlsx, .xls, .csv, or .pdf) first.', true);
    return;
  }

  const lowerName = file.name.toLowerCase();
  setStatus('rollListStatus', `Reading ${file.name}...`);
  studentNameMap = new Map();
  studentRollMap = new Map();
  rollListMeta = { className: '', facultyAdvisor: '' };

  try {
    if (lowerName.endsWith('.pdf') || file.type === 'application/pdf') {
      if (typeof pdfjsLib === 'undefined') {
        setStatus('rollListStatus', 'PDF.js library failed to load. Check internet connection.', true);
        return;
      }
      const buffer = await file.arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
      let fullText = '';
      for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const content = await page.getTextContent();
        fullText += ' ' + content.items.map(item => item.str).join(' ');
      }
      const cleanText = fullText.replace(/\s+/g, ' ').trim();
      const regRegex = /\b(L?[A-Z]{3}\d{2}[A-Z]{2}\d{3})\b/gi;
      const matches = [...cleanText.matchAll(regRegex)];

      for (let i = 0; i < matches.length; i++) {
        const regNo = matches[i][1].toUpperCase();
        const start = matches[i].index + regNo.length;
        const end = i + 1 < matches.length ? matches[i + 1].index : Math.min(cleanText.length, start + 60);
        const rawChunk = cleanText.slice(start, end).trim();
        const nameMatch = rawChunk.match(/^[\s,:-]*([A-Za-z][A-Za-z.\s]{1,50})/);
        if (nameMatch) {
          saveStudentDetail(regNo, nameMatch[1]);
        }
      }
    } else {
      if (typeof XLSX === 'undefined') {
        setStatus('rollListStatus', 'XLSX library failed to load. Check internet connection.', true);
        return;
      }

      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });

      wb.SheetNames.forEach(sheetName => {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });
        let rollCol = -1;
        let regCol = -1;
        let nameCol = -1;

        rows.forEach(row => {
          const cells = row.map(c => String(c ?? '').replace(/\s+/g, ' ').trim());
          if (!cells.some(Boolean)) return;

          const rowJoinedLower = cells.join(' ').toLowerCase();

          // 1. Metadata rows
          if (rowJoinedLower.includes('class name') && cells[1] && !/uni\s*reg/i.test(cells[1])) {
            rollListMeta.className = cells[1];
            return;
          }
          if (rowJoinedLower.includes('faculty advisor') && cells[1]) {
            rollListMeta.facultyAdvisor = cells[1].replace(/,\s*$/, '').trim();
            return;
          }

          // 2. Header row detection (Roll No | Uni Reg No | Name)
          const detectedRegIdx = cells.findIndex(c => /uni\s*reg|reg\s*no|register|ktu\s*id/i.test(c));
          const detectedNameIdx = cells.findIndex(c => /\bname\b/i.test(c));
          if (detectedRegIdx !== -1 && detectedNameIdx !== -1) {
            regCol = detectedRegIdx;
            nameCol = detectedNameIdx;
            rollCol = cells.findIndex(c => /roll\s*no|sl\s*no/i.test(c));
            return;
          }

          // 3. Try detected columns first
          if (regCol !== -1 && nameCol !== -1) {
            const rollNo = rollCol !== -1 ? cells[rollCol] : '';
            if (saveStudentDetail(cells[regCol], cells[nameCol], rollNo)) {
              return;
            }
          }

          // 4. Fallback: find any KTU ID anywhere in the row
          const regIdx = cells.findIndex(c => /L?[A-Z]{3}\d{2}[A-Z]{2}\d{3}/i.test(c.replace(/\s+/g, '')));
          if (regIdx === -1) return;

          const rollNo = regIdx > 0 && /^\d+$/.test(cells[regIdx - 1]) ? cells[regIdx - 1] : '';
          let name = '';
          for (let j = regIdx + 1; j < cells.length; j++) {
            if (cells[j] && /[A-Za-z]{2,}/.test(cells[j])) {
              name = cells[j];
              break;
            }
          }
          if (!name && regIdx > 0 && /[A-Za-z]{2,}/.test(cells[regIdx - 1])) {
            name = cells[regIdx - 1];
          }
          saveStudentDetail(cells[regIdx], name, rollNo);
        });
      });
    }

    console.log('Roll List parsed:', {
      meta: rollListMeta,
      count: studentRollMap.size,
      sample: [...studentRollMap.entries()].slice(0, 5)
    });

    if (!studentNameMap.size) {
      setStatus(
        'rollListStatus',
        `No KTU ID / student name pairs found in "${file.name}". Open browser Console (F12) for details.`,
        true
      );
      return;
    }

    const metaParts = [];
    if (rollListMeta.className) metaParts.push(`Class: ${rollListMeta.className}`);
    if (rollListMeta.facultyAdvisor) metaParts.push(`Advisor: ${rollListMeta.facultyAdvisor}`);
    const metaSuffix = metaParts.length ? ` (${metaParts.join(' · ')})` : '';

    setStatus(
      'rollListStatus',
      `Loaded ${studentNameMap.size} student(s) from ${file.name}${metaSuffix}.`
    );

    if (allRecords.length && hasSearched) applyFilters();
  } catch (err) {
    console.error('Failed to parse roll list:', err);
    setStatus('rollListStatus', `Failed to read roll list: ${err.message}`, true);
