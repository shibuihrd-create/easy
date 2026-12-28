pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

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
  }
}

function classifyAttemptType(examName = '') {
  const lower = examName.toLowerCase();
  if (lower.includes('revaluation') || lower.includes('rv')) return 'Revaluation';
  if (lower.includes('(s)') || lower.includes('supple') || lower.includes('supplementary')) return 'Supplementary';
  return 'Regular';
}

function extractSemester(examName = '') {
  const match = examName.match(/\bS([1-8])\b/i);
  return match ? `S${match[1]}` : 'Other';
}

function getSemesterOrder(sem) {
  const m = sem.match(/^S(\d)$/);
  return m ? parseInt(m[1], 10) : 99;
}

async function parseKtuPdf(file) {
  const buffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
  let fullText = '';
  let page1Text = '';

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    const pageText = content.items.map(item => item.str).join(' ');
    if (i === 1) page1Text = pageText;
    fullText += ' ' + pageText;
  }

  // Normalize whitespace, remove "*TBP -To Be Published Soon" & "(No change)"
  const tbpRegex = /\*?\s*TBP\s*[-–—]?\s*To\s+Be\s+Published\s+Soon/gi;
  const noChangeRegex = /\(\s*No\s+change\s*\)/gi;

  const cleanP1 = page1Text
    .replace(tbpRegex, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const cleanAll = fullText
    .replace(tbpRegex, ' ')
    .replace(/\s+/g, ' ')
    .replace(/\(\s+/g, '(')
    .replace(/\s+\)/g, ')')
    .replace(/([A-Z])\s*\+/g, '$1+')
    .replace(noChangeRegex, '')
    .trim();

  // 1. Auto-detect Exam Name (including "Revaluation Result-" prefix if present)
  const examMatch = cleanP1.match(
    /(?:Revaluation\s+Result\s*[-–—]?\s*)?(B\.?\s*Tech|M\.?\s*Tech|B\.?\s*Arch|MCA)\s+S[1-8][^.]*?\d{4}(?:\s*\([^)]+\))*/i
  );
  const examName = examMatch
    ? examMatch[0].trim()
    : file.name.replace(/\.pdf$/i, '').replace(/[_-]+/g, ' ').trim();

  // 2. Course Code -> Course Name mapping (supports 2019 & 2024 Scheme codes)
  const courseMap = {};
  const courseTableRegex =
    /\b((?:\d{2})?[A-Z]{2,6}\d{3})\s+([A-Z][A-Z0-9\s&.,()/-]{3,80}?)(?=\s+(?:(?:\d{2})?[A-Z]{2,6}\d{3}\s+[A-Z]|Register No\b|\bL?[A-Z]{3}\d{2}[A-Z]{2}\d{3}\b))/g;
  for (const cm of cleanAll.matchAll(courseTableRegex)) {
    const code = cm[1].toUpperCase();
    const name = cm[2].replace(/\s+/g, ' ').trim();
    if (!courseMap[code] && !name.includes('(')) {
      courseMap[code] = name;
    }
  }

  // 3. Regular & Lateral Entry register numbers & grades (LP treated as PASS)
  const regRegex = /\b(L?[A-Z]{3}\d{2}[A-Z]{2}\d{3})\b/g;
  const courseGradeRegex =
    /\b((?:\d{2})?[A-Z]{2,6}\d{3})\s*\(\s*(O|S|A\+|A|B\+|B|C\+|C|D|P|LP|F|FE|I|Absent|AB|Withheld|WH|Pass)\s*\)/gi;

  const records = [];
  const matches = [...cleanAll.matchAll(regRegex)];

  for (let i = 0; i < matches.length; i++) {
    const regNo = matches[i][1].toUpperCase();
    const start = matches[i].index + regNo.length;
    const end = i + 1 < matches.length ? matches[i + 1].index : cleanAll.length;
    const chunk = cleanAll.slice(start, end);

    const entryType = regNo.startsWith('L') ? 'LATERAL' : 'REGULAR';
    const deptMatch = regNo.match(/^L?[A-Z]{3}(\d{2})([A-Z]{2})/);
    const batch = deptMatch ? `20${deptMatch[1]}` : 'UNKNOWN';
    const department = deptMatch ? deptMatch[2] : 'UNKNOWN';

    const seen = new Set();
    for (const gm of chunk.matchAll(courseGradeRegex)) {
      const courseCode = gm[1].toUpperCase();
      if (seen.has(courseCode)) continue;
      seen.add(courseCode);

      const rawGrade = gm[2].toUpperCase();
      let status = 'PASS';
      let grade = rawGrade;

      if (['F', 'FE', 'I'].includes(rawGrade)) {
        status = 'FAIL';
      } else if (['ABSENT', 'AB'].includes(rawGrade)) {
        status = 'ABSENT';
        grade = 'AB';
      } else if (['WITHHELD', 'WH'].includes(rawGrade)) {
        status = 'WITHHELD';
        grade = 'WH';
      }

      records.push({
        reg_no: regNo,
        entry_type: entryType,
        department,
        batch,
        exam: examName,
        course_code: courseCode,
        course_name: courseMap[courseCode] || '',
        grade,
        status
      });
    }
  }

  return { examName, records, sampleText: cleanAll.slice(0, 220) };
}

function populateDropdowns() {
  const fill = (id, label, items) => {
    const sel = document.getElementById(id);
    if (!sel) return;
    sel.innerHTML = `<option value="">${label}</option>`;
    items.forEach(item => sel.add(new Option(item, item)));
  };

  fill('filterExam', 'All Exams', [...new Set(allRecords.map(r => r.exam))].sort());
  fill('filterDept', 'All Departments', [...new Set(allRecords.map(r => r.department))].sort());
  fill('filterBatch', 'All Batches', [...new Set(allRecords.map(r => r.batch))].sort());
}

function applyFilters() {
  hasSearched = true;
  const val = id => (document.getElementById(id)?.value || '');
  const exam = val('filterExam');
  const dept = val('filterDept');
  const batch = val('filterBatch');
  const entry = val('filterEntry');
  const status = val('filterStatus');
  const regNo = val('filterRegNo').trim().toUpperCase();
  const course = val('filterCourse').trim().toUpperCase();

  currentRows = allRecords.filter(r => {
    if (exam && r.exam !== exam) return false;
    if (dept && r.department !== dept) return false;
    if (batch && r.batch !== batch) return false;
    if (entry && r.entry_type !== entry) return false;
    if (status && r.status !== status) return false;
    if (regNo && !r.reg_no.includes(regNo)) return false;
    if (course && !r.course_code.includes(course)) return false;
    return true;
  });

  renderTable(currentRows);
  setStatus(
    'queryStatus',
    allRecords.length ? `Showing ${currentRows.length} of ${allRecords.length} record(s).` : ''
  );
}

function showBacklogBucket(bucketKey) {
  const panel = document.getElementById('backlogIdsPanel');
  const titleEl = document.getElementById('backlogIdsTitle');
  const listEl = document.getElementById('backlogIdsList');
  if (!panel || !titleEl || !listEl) return;

  document.querySelectorAll('#summaryGrid .stat-card').forEach(card => {
    card.classList.toggle('active-bucket', card.dataset.bucket === bucketKey);
  });

  const ids = (backlogBuckets[bucketKey] || []).slice().sort();
  const labelMap = {
    '0': 'All Pass',
    '1': '1 Backlog',
    '2': '2 Backlogs',
    '3': '3 Backlogs',
    '4': '4 Backlogs',
    '5': '5 Backlogs',
    '6+': '≥6 Backlogs'
  };

  titleEl.textContent = `${labelMap[bucketKey] || bucketKey} — ${ids.length} Student(s)`;
  listEl.innerHTML = '';

  if (!ids.length) {
    listEl.innerHTML = '<span style="color:#64748b; font-size:0.9rem;">No students in this category.</span>';
  } else {
    const frag = document.createDocumentFragment();
    ids.forEach(regNo => {
      const chip = document.createElement('button');
      chip.type = 'button';
      chip.className = 'id-chip';

      const info = studentRollMap.get(regNo);
      const studentLabel = info
        ? `${info.rollNo ? `#${info.rollNo} · ` : ''}${regNo} — ${info.name}`
        : regNo;

      const subjects = studentBacklogSubjects.get(regNo) || [];
      const subjectsHtml = subjects.length
        ? `<span class="chip-subjects">| Backlogs: ${subjects.join(', ')}</span>`
        : '';

      chip.innerHTML = `<span class="chip-student">${studentLabel}</span>${subjectsHtml}`;
      chip.title = `View ${(info && info.name) || regNo} details in Tab 3`;
      chip.addEventListener('click', () => {
        const inp = document.getElementById('studentLookupInput');
        if (inp) inp.value = regNo;
        switchMainTab('tab-student');
        lookupStudentDetails();
      });
      frag.appendChild(chip);
    });
    listEl.appendChild(frag);
  }

  panel.style.display = 'block';
}

function renderTable(rows) {
  const tbody = document.getElementById('resultsTableBody');
  if (!tbody) return;
  tbody.innerHTML = '';

  // Reset backlog buckets & subject map
  backlogBuckets = { '0': [], '1': [], '2': [], '3': [], '4': [], '5': [], '6+': [] };
  studentBacklogSubjects = new Map();

  // Track per-student, per-course cleared status & latest grade across filtered rows
  const studentCourseMap = new Map();

  if (!rows.length) {
    const emptyMsg = !allRecords.length
      ? 'No records loaded. Please load KTU result PDF(s) in Tab 1.'
      : !hasSearched
        ? 'Records are loaded. Select your filters and click "Search" to view results.'
        : 'No records matching the selected filters.';
    tbody.innerHTML =
      `<tr><td colspan="9" style="text-align:center; padding:24px; color:#64748b;">${emptyMsg}</td></tr>`;
  } else {
    const frag = document.createDocumentFragment();
    rows.forEach(r => {
      if (!studentCourseMap.has(r.reg_no)) {
        studentCourseMap.set(r.reg_no, new Map());
      }
      const courseMap = studentCourseMap.get(r.reg_no);
      const prev = courseMap.get(r.course_code);
      // If passed in any matching exam, treat course as cleared
      if (!prev || r.status === 'PASS') {
        courseMap.set(r.course_code, { status: r.status, grade: r.grade });
      }

      const tr = document.createElement('tr');
      const badgeClass =
        r.status === 'PASS' ? 'badge-pass'
        : r.status === 'FAIL' ? 'badge-fail'
        : 'badge-absent';

      tr.innerHTML = `
        <td>${r.reg_no}</td>
        <td>${r.entry_type}</td>
        <td>${r.department}</td>
        <td>${r.batch}</td>
        <td>${r.exam}</td>
        <td>${r.course_code}</td>
        <td>${r.course_name}</td>
        <td>${r.grade}</td>
        <td class="${badgeClass}">${r.status}</td>
      `;
      frag.appendChild(tr);
    });
    tbody.appendChild(frag);
  }

  // Group each student into their active backlog bucket and record backlog subjects
  studentCourseMap.forEach((courseMap, regNo) => {
    const backlogList = [];
    courseMap.forEach((entry, courseCode) => {
      if (entry.status !== 'PASS') {
        backlogList.push(`${courseCode} (${entry.grade})`);
      }
    });

    backlogList.sort();
    studentBacklogSubjects.set(regNo, backlogList);
    const activeBacklogs = backlogList.length;

    if (activeBacklogs === 0) backlogBuckets['0'].push(regNo);
    else if (activeBacklogs === 1) backlogBuckets['1'].push(regNo);
    else if (activeBacklogs ===
