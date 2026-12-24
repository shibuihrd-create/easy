pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

let allRecords = [];
let currentRows = [];

function setStatus(id, msg, isError = false) {
  const el = document.getElementById(id);
  if (!el) return;
  el.textContent = msg;
  el.style.color = isError ? '#b91c1c' : '#1e3a8a';
}

function getMatchingResultPdfs(fileList) {
  const all = Array.from(fileList || []);
  const matched = [];
  const skipped = [];

  for (const f of all) {
    const lowerName = f.name.toLowerCase();
    const isPdf = f.type === 'application/pdf' || lowerName.endsWith('.pdf');
    const relPath = f.webkitRelativePath || f.name;
    // Only include files directly inside the selected folder ("FolderName/result_S8.pdf")
    const isTopLevel = relPath.split('/').length <= 2;

    if (isTopLevel && isPdf && lowerName.startsWith('result')) {
      matched.push(f);
    } else if (isPdf) {
      skipped.push(relPath);
    }
  }

  console.log(
    `Folder scan: ${all.length} total files, ${matched.length} top-level "result*.pdf" matched, ${skipped.length} other PDF(s) skipped.`
  );
  if (skipped.length) console.log('Skipped PDFs:', skipped.slice(0, 10));
  return { matched, skipped };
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

  // 3. Regular & Lateral Entry register numbers & grades
  const regRegex = /\b(L?[A-Z]{3}\d{2}[A-Z]{2}\d{3})\b/g;
  const courseGradeRegex =
    /\b((?:\d{2})?[A-Z]{2,6}\d{3})\s*\(\s*(O|S|A\+|A|B\+|B|C\+|C|D|P|F|FE|I|Absent|AB|Withheld|WH|Pass)\s*\)/gi;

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

function renderTable(rows) {
  const tbody = document.getElementById('resultsTableBody');
  if (!tbody) return;
  tbody.innerHTML = '';

  const uniqueStudents = new Set();
  let passCount = 0;
  let otherCount = 0;

  if (!rows.length) {
    tbody.innerHTML =
      `<tr><td colspan="9" style="text-align:center; padding:24px; color:#64748b;">No records loaded or matching filters.</td></tr>`;
  } else {
    const frag = document.createDocumentFragment();
    rows.forEach(r => {
      uniqueStudents.add(r.reg_no);
      if (r.status === 'PASS') passCount++;
      else otherCount++;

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

  document.getElementById('statRecords').textContent = rows.length;
  document.getElementById('statStudents').textContent = uniqueStudents.size;
  document.getElementById('statPass').textContent = passCount;
  document.getElementById('statFail').textContent = otherCount;
}

function lookupStudentDetails() {
  const inputEl = document.getElementById('studentLookupInput');
  const panel = document.getElementById('studentDetailsPanel');
  const tbody = document.getElementById('studentDetailsTableBody');
  const regNo = (inputEl?.value || '').trim().toUpperCase();

  if (!allRecords.length) {
    panel.style.display = 'none';
    setStatus('studentLookupStatus', 'Please load a folder of result PDFs first.', true);
    return;
  }

  if (!regNo) {
    panel.style.display = 'none';
    setStatus('studentLookupStatus', 'Please enter a valid KTU ID (e.g., ADR22EC003).', true);
    return;
  }

  const studentRecords = allRecords.filter(r => r.reg_no === regNo);

  if (!studentRecords.length) {
    panel.style.display = 'none';
    setStatus('studentLookupStatus', `No records found for "${regNo}".`, true);
    return;
  }

  // Group by course_code to calculate unique courses, passed, and active backlogs
  const courseStatusMap = new Map();
  studentRecords.forEach(r => {
    const existing = courseStatusMap.get(r.course_code);
    // If passed in any loaded exam, treat the course as cleared
    if (!existing || r.status === 'PASS') {
      courseStatusMap.set(r.course_code, r.status);
    }
  });

  const totalCourses = courseStatusMap.size;
  let passedCourses = 0;
  let backlogs = 0;
  courseStatusMap.forEach(status => {
    if (status === 'PASS') passedCourses++;
    else backlogs++;
  });

  const sample = studentRecords[0];
  setStatus(
    'studentLookupStatus',
    `${regNo} · ${sample.entry_type} · Dept: ${sample.department} · Batch: ${sample.batch} — ${studentRecords.length} record(s) across loaded PDFs.`
  );

  document.getElementById('stuTotalCourses').textContent = totalCourses;
  document.getElementById('stuPassedCourses').textContent = passedCourses;
  document.getElementById('stuBacklogs').textContent = backlogs;

  tbody.innerHTML = '';
  const frag = document.createDocumentFragment();
  studentRecords.forEach(r => {
    const tr = document.createElement('tr');
    const badgeClass =
      r.status === 'PASS' ? 'badge-pass'
      : r.status === 'FAIL' ? 'badge-fail'
      : 'badge-absent';

    tr.innerHTML = `
      <td>${r.exam}</td>
      <td>${r.course_code}</td>
      <td>${r.course_name}</td>
      <td>${r.grade}</td>
      <td class="${badgeClass}">${r.status}</td>
    `;
    frag.appendChild(tr);
  });
  tbody.appendChild(frag);
  panel.style.display = 'block';
}

async function processSelectedPdfs() {
  const input = document.getElementById('pdfFilesInput');
  const allFiles = input?.files;

  if (!allFiles || !allFiles.length) {
    setStatus('uploadStatus', 'Please select a folder containing KTU result PDF files first.', true);
    return;
  }

  const { matched: files, skipped } = getMatchingResultPdfs(allFiles);

  if (!files.length) {
    allRecords = [];
    populateDropdowns();
    applyFilters();
    const skippedInfo = skipped.length
      ? ` Skipped ${skipped.length} other PDF(s) such as: ${skipped.slice(0, 3).join(', ')}.`
      : '';
    setStatus(
      'uploadStatus',
      `No top-level PDF files starting with "result" found in the selected folder.${skippedInfo}`,
      true
    );
    return;
  }

  setStatus('uploadStatus', `Reading ${files.length} "result*.pdf" file(s)... please wait.`);

  allRecords = [];
  const examNames = new Set();
  const failedFiles = [];
  let lastSample = '';

  for (let idx = 0; idx < files.length; idx++) {
    const file = files[idx];
    setStatus(
      'uploadStatus',
      `Processing ${idx + 1} of ${files.length}: ${file.webkitRelativePath || file.name}...`
    );
    try {
      const parsed = await parseKtuPdf(file);
      allRecords.push(...parsed.records);
      lastSample = parsed.sampleText;
      if (parsed.records.length) examNames.add(parsed.examName);
    } catch (err) {
      console.error(`Failed to parse ${file.name}:`, err);
      failedFiles.push(`${file.name} (${err.message})`);
    }
  }

  if (!allRecords.length) {
    const failMsg = failedFiles.length ? ` Errors: ${failedFiles.join('; ')}` : '';
    setStatus(
      'uploadStatus',
      `No KTU register numbers/grades matched.${failMsg} Sample text: "${lastSample}"`,
      true
    );
    populateDropdowns();
    applyFilters();
    return;
  }

  const failedNote = failedFiles.length ? ` (${failedFiles.length} file(s) failed)` : '';
  setStatus(
    'uploadStatus',
    `Loaded ${allRecords.length} course record(s) from ${files.length - failedFiles.length} file(s): ${[...examNames].join(', ')}${failedNote}`
  );
  populateDropdowns();
  applyFilters();
}

document.addEventListener('DOMContentLoaded', () => {
  document.getElementById('pdfFilesInput')?.addEventListener('change', processSelectedPdfs);
  document.getElementById('parseBtn')?.addEventListener('click', processSelectedPdfs);

  document.getElementById('clearDataBtn')?.addEventListener('click', () => {
    document.getElementById('pdfFilesInput').value = '';
    setStatus('uploadStatus', '');
    allRecords = [];
    populateDropdowns();
    applyFilters();

    const panel = document.getElementById('studentDetailsPanel');
    if (panel) panel.style.display = 'none';
    setStatus('studentLookupStatus', '');
  });

  document.getElementById('applyFiltersBtn')?.addEventListener('click', applyFilters);
  document.getElementById('resetFiltersBtn')?.addEventListener('click', () => {
    ['filterExam', 'filterDept', 'filterBatch', 'filterEntry', 'filterStatus', 'filterRegNo', 'filterCourse']
      .forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
      });
    applyFilters();
  });

  document.getElementById('getStudentDetailsBtn')?.addEventListener('click', lookupStudentDetails);
  document.getElementById('studentLookupInput')?.addEventListener('keydown', e => {
    if (e.key === 'Enter') lookupStudentDetails();
  });
  document.getElementById('clearStudentLookupBtn')?.addEventListener('click', () => {
    const inp = document.getElementById('studentLookupInput');
    if (inp) inp.value = '';
    const panel = document.getElementById('studentDetailsPanel');
    if (panel) panel.style.display = 'none';
    setStatus('studentLookupStatus', '');
  });

  document.getElementById('exportExcelBtn')?.addEventListener('click', () => {
    if (!currentRows.length) return alert('No records to export.');
    const ws = XLSX.utils.json_to_sheet(currentRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'KTU Results');
    XLSX.writeFile(wb, 'KTU_SAMARTH_Results.xlsx');
  });

  document.getElementById('exportPdfBtn')?.addEventListener('click', () => {
    if (!currentRows.length) return alert('No records to export.');
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF('landscape');
    doc.text('KTU SAMARTH — Filtered Result Report', 14, 15);
    doc.autoTable({
      startY: 22,
      head: [['Register No', 'Type', 'Dept', 'Batch', 'Exam', 'Course Code', 'Course Name', 'Grade', 'Status']],
      body: currentRows.map(r => [
        r.reg_no, r.entry_type, r.department, r.batch, r.exam, r.course_code, r.course_name, r.grade, r.status
      ])
    });
    doc.save('KTU_SAMARTH_Results.pdf');
  });

  renderTable([]);
});
