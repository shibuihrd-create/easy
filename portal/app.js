// Replace with your Supabase Project URL and Publishable/anon key
const SUPABASE_URL = 'https://sidfokqnpzcwhocacsze.supabase.co';
const SUPABASE_ANON_KEY = 'sb_publishable_abtLcn4IJT23wP6Kr5tNFA_d4LV2vgW';

const db = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

let currentRows = [];
let examNameMap = {};

// Load filter dropdown options from Supabase
async function loadFilters() {
  const statusEl = document.getElementById('queryStatus');

  try {
    // 1. Load Exams and build ID -> Name lookup map
    const { data: exams, error: examErr } = await db
      .from('exams')
      .select('id, exam_name')
      .order('id', { ascending: false });

    if (examErr) {
      console.error('Exams load error:', examErr);
      statusEl.textContent = `Error loading exams: ${examErr.message}`;
    } else {
      const examSelect = document.getElementById('filterExam');
      examSelect.innerHTML = '<option value="">All Exams</option>';
      examNameMap = {};
      (exams || []).forEach(e => {
        examNameMap[e.id] = e.exam_name;
        examSelect.add(new Option(e.exam_name, e.id));
      });
    }

    // 2. Load distinct Departments and Batches from results
    const { data: meta, error: metaErr } = await db
      .from('results')
      .select('department, batch')
      .limit(10000);

    if (metaErr) {
      console.error('Meta load error:', metaErr);
      return;
    }

    const depts = [...new Set((meta || []).map(r => r.department).filter(Boolean))].sort();
    const batches = [...new Set((meta || []).map(r => r.batch).filter(Boolean))].sort();

    const deptSelect = document.getElementById('filterDept');
    deptSelect.innerHTML = '<option value="">All Departments</option>';
    depts.forEach(d => deptSelect.add(new Option(d, d)));

    const batchSelect = document.getElementById('filterBatch');
    batchSelect.innerHTML = '<option value="">All Batches</option>';
    batches.forEach(b => batchSelect.add(new Option(b, b)));
  } catch (err) {
    console.error('Unexpected filter load error:', err);
  }
}

// Fetch & filter stored results from Supabase
async function fetchResults() {
  const statusEl = document.getElementById('queryStatus');
  statusEl.textContent = 'Loading results...';

  try {
    let query = db
      .from('results')
      .select('*')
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
      console.error('Supabase query error:', error);
      statusEl.textContent = `Error loading data: ${error.message}`;
      return;
    }

    currentRows = (data || []).map(r => {
      const reg = r.reg_no || '';
      return {
        reg_no: reg,
        entry_type: r.entry_type || (reg.startsWith('L') ? 'LATERAL' : 'REGULAR'),
        department: r.department || '',
        batch: r.batch || '',
        exam: examNameMap[r.exam_id] || (r.exam_id ? `Exam #${r.exam_id}` : ''),
        course_code: r.course_code || '',
        course_name: r.course_name || '',
        grade: r.grade || '',
        status: r.status || ''
      };
    });

    renderTable(currentRows);
    statusEl.textContent = `Showing ${currentRows.length} record(s).`;
  } catch (err) {
    console.error('Fetch error:', err);
    statusEl.textContent = `Error: ${err.message}`;
  }
}

// Render rows into the table and update summary KPI cards
function renderTable(rows) {
  const tbody = document.getElementById('resultsTableBody');
  tbody.innerHTML = '';

  const uniqueStudents = new Set();
  let passCount = 0;
  let otherCount = 0;

  if (!rows.length) {
    const tr = document.createElement('tr');
    tr.innerHTML = `<td colspan="9" style="text-align:center; padding:24px; color:#64748b;">No matching records found.</td>`;
    tbody.appendChild(tr);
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

// Button listeners
document.getElementById('applyFiltersBtn').addEventListener('click', fetchResults);
document.getElementById('resetFiltersBtn').addEventListener('click', () => {
  ['filterExam', 'filterDept', 'filterBatch', 'filterEntry', 'filterStatus', 'filterRegNo', 'filterCourse']
    .forEach(id => {
      const el = document.getElementById(id);
      if (el) el.value = '';
    });
  fetchResults();
});

// Initialize on page load
document.addEventListener('DOMContentLoaded', () => {
  loadFilters().then(fetchResults);
});
