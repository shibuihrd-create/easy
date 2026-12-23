pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

let allRecords = [];
let currentRows = [];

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

  const cleanP1 = page1Text.replace(/\s+/g, ' ').trim();
  const cleanAll = fullText.replace(/\s+/g, ' ').trim();

  // 1. Auto-detect Exam Name from page 1
  const examMatch = cleanP1.match(
    /(B\.?\s*Tech|M\.?\s*Tech|B\.?\s*Arch|MCA)\s+S[1-8]\s*\([^)]+\)\s*Exam\s+[A-Za-z]+\s+\d{4}(?:\s*\([^)]+\))*/i
  );
  const examName = examMatch
    ? examMatch[0].trim()
    : file.name.replace(/\.pdf$/i, '').replace(/[_-]+/g, ' ').trim();

  // 2. Course Code -> Course Name mapping
  const courseMap = {};
  const courseTableRegex =
    /\b([A-Z]{2,4}\d{3})\s+([A-Z][A-Z0-9\s&.,()/-]{3,80}?)(?=\s+(?:[A-Z]{2,4}\d{3}\s+[A-Z]|Register No\b|\bL?[A-Z]{3}\d{2}[A-Z]{2}\d{3}\b))/g;
  for (const cm of cleanAll.matchAll(courseTableRegex)) {
    const code = cm[1].toUpperCase();
    const name = cm[2].replace(/\s+/g, ' ').trim();
    if (!courseMap[code] && !name.includes('(')) {
      courseMap[code] = name;
    }
  }

  // 3. Regular (KSD...) & Lateral Entry (LKSD...) register numbers & grades
  const regRegex = /\b(L?[A-Z]{3}\d{2}[A-Z]{2}\d{3})\b/g;
  const courseGradeRegex =
    /([A-Z]{2,4}\d{3})\s*\(\s*(S|A\+|A|B\+|B|C\+|C|D|P|F|FE|I|Absent|AB|Withheld|Pass)\s*\)/gi;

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

      if (['F', 'FE', 'I'].includes(rawGrade)) status = 'FAIL';
      else if (['ABSENT', 'AB'].includes(rawGrade)) { status = 'ABSENT'; grade = 'AB'; }
      else if (rawGrade === 'WITHHELD') { status = 'WITHHELD'; grade = 'WH'; }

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

  return { examName, records };
}

function populateDropdowns() {
  const exams = [...new Set(allRecords.map(r => r.exam))].sort();
  const depts = [...new Set(allRecords.map(r => r.department))].sort();
  const batches = [...new Set(allRecords.map(r => r.batch))].sort();

  const fill = (id, label, items) => {
    const sel = document.getElementById(id);
    sel.innerHTML = `<option value="">${label}</option>`;
    items.forEach(item => sel.add(new Option(item, item)));
  };

  fill('filterExam', 'All Exams', exams);
  fill('filterDept', 'All Departments', depts);
  fill('filterBatch', 'All Batches', batches);
}

function applyFilters() {
  const exam = document.getElementById('filterExam').value;
  const dept = document.getElementById('filterDept').value;
  const batch = document.getElementById('filterBatch').value;
  const entry = document.getElementById('filterEntry').value;
  const status = document.getElementById('filterStatus').value;
  const regNo = document.getElementById('filterRegNo').value.trim().toUpperCase();
  const course = document.getElementById('filterCourse').value.trim().toUpperCase();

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
  document.getElementById('queryStatus').textContent =
    allRecords.length ? `Showing ${currentRows.length} of ${allRecords.length} record(s).` : '';
}

function renderTable(rows) {
  const tbody = document.getElementById('resultsTableBody');
  tbody.innerHTML = '';

  const uniqueStudents = new Set();
  let passCount = 0;
  let otherCount = 0;

  if (!rows.length) {
    tbody.innerHTML =
      `<tr><td colspan="9" style="text-align:center; padding:24px; color:#64748b;">No records loaded or matching filters.</td></tr>`;
  } else {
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
      tbody.appendChild(tr);
    });
  }

  document.getElementById('statRecords').textContent = rows.length;
  document.getElementById('statStudents').textContent = uniqueStudents.size;
  document.getElementById('statPass').textContent = passCount;
  document.getElementById('statFail').textContent = otherCount;
}

document.getElementById('parseBtn').addEventListener('click', async () => {
  const files = document.getElementById('pdfFilesInput').files;
  const statusEl = document.getElementById('uploadStatus');

  if (!files.length) {
    statusEl.textContent = 'Please select one or more KTU result PDF files first.';
    return;
  }

  statusEl.textContent = 'Reading PDF(s)... please wait.';
  try {
    allRecords = [];
    const examNames = [];

    for (const file of files) {
      const parsed = await parseKtuPdf(file);
      allRecords.push(...parsed.records);
      if (parsed.records.length) examNames.push(parsed.examName);
    }

    if (!allRecords.length) {
      statusEl.textContent = 'No KTU register numbers or grades found in the selected PDF(s).';
      populateDropdowns();
      applyFilters();
      return;
    }

    statusEl.textContent = `Loaded ${allRecords.length} course records from: ${examNames.join(', ')}`;
    populateDropdowns();
    applyFilters();
  } catch (err) {
    console.error(err);
    statusEl.textContent = `Error reading PDF: ${err.message}`;
  }
});

document.getElementById('clearDataBtn').addEventListener('click', () => {
  document.getElementById('pdfFilesInput').value = '';
  document.getElementById('uploadStatus').textContent = '';
  allRecords = [];
  populateDropdowns();
  applyFilters();
});

document.getElementById('applyFiltersBtn').addEventListener('click', applyFilters);
document.getElementById('resetFiltersBtn').addEventListener('click', () => {
  ['filterExam', 'filterDept', 'filterBatch', 'filterEntry', 'filterStatus', 'filterRegNo', 'filterCourse']
    .forEach(id => document.getElementById(id).value = '');
  applyFilters();
});

document.getElementById('exportExcelBtn').addEventListener('click', () => {
  if (!currentRows.length) return alert('No records to export.');
  const ws = XLSX.utils.json_to_sheet(currentRows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'KTU Results');
  XLSX.writeFile(wb, 'KTU_SAMARTH_Results.xlsx');
});

document.getElementById('exportPdfBtn').addEventListener('click', () => {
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
