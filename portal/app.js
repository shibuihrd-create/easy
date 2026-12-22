// Replace with your Supabase Project URL and Publishable/anon key
const SUPABASE_URL = 'https://sidfokqnpzcwhocacsze.supabase.co/rest/v1/';
const SUPABASE_ANON_KEY = 'sb_publishable_abtLcn4IJT23wP6Kr5tNFA_d4LV2vgW';

const db = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);
pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

let currentRows = [];

// Tab switching
document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById(btn.dataset.tab).classList.add('active');
  });
});

// Load filter dropdown options from Supabase
async function loadFilters() {
  const { data: exams } = await db
    .from('exams')
    .select('id, exam_name')
    .order('uploaded_at', { ascending: false });

  const examSelect = document.getElementById('filterExam');
  examSelect.innerHTML = '<option value="">All Exams</option>';
  (exams || []).forEach(e => examSelect.add(new Option(e.exam_name, e.id)));

  const { data: meta } = await db.from('results').select('department, batch').limit(10000);
  const depts = [...new Set((meta || []).map(r => r.department).filter(Boolean))].sort();
  const batches = [...new Set((meta || []).map(r => r.batch).filter(Boolean))].sort();

  const deptSelect = document.getElementById('filterDept');
  deptSelect.innerHTML = '<option value="">All Departments</option>';
  depts.forEach(d => deptSelect.add(new Option(d, d)));

  const batchSelect = document.getElementById('filterBatch');
  batchSelect.innerHTML = '<option value="">All Batches</option>';
  batches.forEach(b => batchSelect.add(new Option(b, b)));
}

// Parse a KTU result PDF (metadata + course names + regular & lateral students)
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

  // 1. Extract Exam Name (handles "(R, S) Exam April 2026 (2019 Scheme) (S6 Result)")
  let examName = '';
  const examMatch = cleanP1.match(
    /(B\.?\s*Tech|M\.?\s*Tech|B\.?\s*Arch|MCA)\s+S[1-8]\s*\([^)]+\)\s*Exam\s+[A-Za-z]+\s+\d{4}(?:\s*\([^)]+\))*/i
  );
  examName = examMatch
    ? examMatch[0].trim()
    : file.name.replace(/\.pdf$/i, '').replace(/[_-]+/g, ' ').trim();

  // 2. Extract Semester, Scheme, Exam Centre, Generated Date
  const semMatch = examName.match(/\b(S[1-8])\b/i);
  const semester = semMatch ? semMatch[1].toUpperCase() : null;

  const schemeMatch = cleanP1.match(/\((\d{4})\s*Scheme\)/i);
  const scheme = schemeMatch ? schemeMatch[1] : '2019';

  const centreMatch = cleanP1.match(/Exam Centre:\s*(.+?)(?=\s+(?:B\.?\s*Tech|M\.?\s*Tech|B\.?\s*Arch|MCA)\s+S[1-8])/i);
  const examCentre = centreMatch ? centreMatch[1].trim() : null;

  const genMatch = cleanP1.match(/Generated on\s+([\d/]+\s+[\d:]+\s*(?:AM|PM)?)/i);
  const generatedOn = genMatch ? genMatch[1].trim() : null;

  // 3. Extract Course Code -> Course Name mapping from department tables
  const courseMap = {};
  const courseTableRegex = /\b([A-Z]{2,4}\d{3})\s+([A-Z][A-Z0-9\s&.,()/-]{3,80}?)(?=\s+(?:[A-Z]{2,4}\d{3}\s+[A-Z]|Register No\b|\bL?[A-Z]{3}\d{2}[A-Z]{2}\d{3}\b))/g;
  for (const cm of cleanAll.matchAll(courseTableRegex)) {
    const code = cm[1].toUpperCase();
    const name = cm[2].replace(/\s+/g, ' ').trim();
    if (!courseMap[code] && !name.includes('(')) {
      courseMap[code] = name;
    }
  }

  // 4. Extract Regular (KSD...) and Lateral Entry (LKSD...) register numbers & grades
  const regRegex = /\b(L?[A-Z]{3}\d{2}[A-Z]{2}\d{3})\b/g;
  const courseGradeRegex = /([A-Z]{2,4}\d{3})\s*\(\s*(S|A\+|A|B\+|B|C\+|C|D|P|F|FE|I|Absent|AB|Withheld|Pass)\s*\)/gi;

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

    const seenForStudent = new Set();
    for (const gm of chunk.matchAll(courseGradeRegex)) {
      const courseCode = gm[1].toUpperCase();
      if (seenForStudent.has(courseCode)) continue;
      seenForStudent.add(courseCode);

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
        course_code: courseCode,
        course_name: courseMap[courseCode] || '',
        grade,
        status
      });
    }
  }

  return { examName, semester, scheme, examCentre, generatedOn, records };
}

// Handle Admin PDF Upload
document.getElementById('uploadForm').addEventListener('submit', async (e) => {
  e.preventDefault();
  const statusEl = document.getElementById('uploadStatus');
  const manualExamName = document.getElementById('examNameInput').value.trim();
  const files = document.getElementById('pdfFilesInput').files;

  if (!files.length) return;
  statusEl.textContent = 'Parsing PDF(s)... please wait.';

  try {
    let totalSaved = 0;
    const savedExams = [];

    for (const file of files) {
      const parsed = await parseKtuPdf(file);
      if (!parsed.records.length) continue;

      const finalExamName = manualExamName || parsed.examName;

      const { data: exam, error: examErr } = await db
        .from('exams')
        .upsert(
          {
            exam_name: finalExamName,
            semester: parsed.semester,
            scheme: parsed.scheme,
            exam_centre: parsed.examCentre,
            generated_on: parsed.generatedOn
          },
          { onConflict: 'exam_name' }
        )
        .select()
        .single();

      if (examErr) throw examErr;

      const rowsToInsert = parsed.records.map(r => ({ ...r, exam_id: exam.id }));

      for (let i = 0; i < rowsToInsert.length; i += 500) {
        const batch = rowsToInsert.slice(i, i + 500);
        const { error: insErr } = await db
          .from('results')
          .upsert(batch, { onConflict: 'exam_id,reg_no,course_code' });
        if (insErr) throw insErr;
      }

      totalSaved += rowsToInsert.length;
      savedExams.push(finalExamName);
    }

    if (!totalSaved) {
      statusEl.textContent = 'No KTU register numbers/grades found in the selected PDF(s).';
      return;
    }

    statusEl.textContent = `Success! Saved ${totalSaved} course records for: ${savedExams.join(', ')}`;
    await loadFilters();
    await fetchResults();
  } catch (err) {
    console.error(err);
    statusEl.textContent = `Error: ${err.message}`;
  }
});

// Fetch & filter stored results from Supabase
async function fetchResults() {
  const statusEl = document.getElementById('queryStatus');
  statusEl.textContent = 'Loading results...';

  let query = db
    .from('results')
    .select('reg_no, entry_type, department, batch, course_code, course_name, grade, status, exams(exam_name)')
    .order('reg_no', { ascending: true })
    .limit(5000);

  const examId = document.getElementById('filterExam').value;
  const dept = document.getElementById('filterDept').value;
  const batch = document.getElementById('filterBatch').value;
  const entry = document.getElementById('filterEntry').value;
  const status = document.getElementById('filterStatus').value;
  const regNo = document.getElementById('filterRegNo').value.trim().toUpperCase();
  const course = document.getElementById('filterCourse').value.trim().toUpperCase();

  if (examId) query = query.eq('exam_id', examId);
  if (dept) query = query.eq('department', dept);
  if (batch) query = query.eq('batch', batch);
  if (entry) query = query.eq('entry_type', entry);
  if (status) query = query.eq('status', status);
  if (regNo) query = query.ilike('reg_no', `%${regNo}%`);
  if (course) query = query.ilike('course_code', `%${course}%`);

  const { data, error } = await query;
  if (error) {
    statusEl.textContent = `Error loading data: ${error.message}`;
    return;
  }

  currentRows = (data || []).map(r => ({
    reg_no: r.reg_no,
    entry_type: r.entry_type || (r.reg_no.startsWith('L') ? 'LATERAL' : 'REGULAR'),
    department: r.department,
    batch: r.batch,
    exam: r.exams?.exam_name || '',
    course_code: r.course_code,
    course_name: r.course_name || '',
    grade: r.grade,
    status: r.status
  }));

  renderTable(currentRows);
  statusEl.textContent = `Showing ${currentRows.length} record(s).`;
}

function renderTable(rows) {
  const tbody = document.getElementById('resultsTableBody');
  tbody.innerHTML = '';

  const uniqueStudents = new Set();
  let passCount = 0;
  let otherCount = 0;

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

  document.getElementById('statRecords').textContent = rows.length;
  document.getElementById('statStudents').textContent = uniqueStudents.size;
  document.getElementById('statPass').textContent = passCount;
  document.getElementById('statFail').textContent = otherCount;
}

// Export Excel
document.getElementById('exportExcelBtn').addEventListener('click', () => {
  if (!currentRows.length) return alert('No records to export.');
  const ws = XLSX.utils.json_to_sheet(currentRows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'KTU Results');
  XLSX.writeFile(wb, 'KTU_SAMARTH_Results.xlsx');
});

// Export PDF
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

document.getElementById('applyFiltersBtn').addEventListener('click', fetchResults);
document.getElementById('resetFiltersBtn').addEventListener('click', () => {
  ['filterExam', 'filterDept', 'filterBatch', 'filterEntry', 'filterStatus', 'filterRegNo', 'filterCourse']
    .forEach(id => document.getElementById(id).value = '');
  fetchResults();
});

// Initialize on load
loadFilters().then(fetchResults);
