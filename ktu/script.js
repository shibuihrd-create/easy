const form = document.getElementById('pdfForm');
const statusText = document.getElementById('status');
const resultsSection = document.getElementById('resultsSection');
const collegeHeaderBanner = document.getElementById('collegeHeaderBanner');
const examHeaderBanner = document.getElementById('examHeaderBanner');
const schemeSelect = document.getElementById('schemeSelect');
const deptFilter = document.getElementById('deptFilter');
const regularCheckbox = document.getElementById('regularOnly');
const batchLabel = document.getElementById('batchLabel');
const studentSearch = document.getElementById('studentSearch');

const classExcelInput = document.getElementById('classExcelInput');
const facultyExcelInput = document.getElementById('facultyExcelInput');
const activeClassTags = document.getElementById('activeClassTags');
const classRosterStatus = document.getElementById('classRosterStatus');
const classSortByRoll = document.getElementById('classSortByRoll');

let cachedData = null;
let courseCreditsMap = {};
let excelCreditsCache = {};
const deptSortState = {};
let uploadedClassesMap = {};
let uploadedFacultyMap = {};

const FAIL_GRADES = ['F', 'FE', 'Absent', 'Ab', 'I'];
const GRADE_KEYS = ['S', 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'P', 'F', 'FE', 'Absent'];

// ==================== TAB SWITCHING ====================
document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-pane').forEach(p => {
      p.style.display = 'none';
      p.classList.remove('active');
    });

    btn.classList.add('active');
    const targetPane = document.getElementById(btn.dataset.tab);
    targetPane.style.display = 'block';
    targetPane.classList.add('active');

    if (btn.dataset.tab === 'classTab' && cachedData) {
      renderClassTab();
    }
  });
});

// ==================== SGPA & CREDITS HELPERS ====================
function getGradePoint(grade, scheme) {
  const g = grade.trim();
  const basePoints = {
    'S': 10.0,
    'A+': 9.0,
    'A': 8.5,
    'B+': 8.0,
    'B': 7.5,
    'C+': 7.0,
    'C': 6.5,
    'D': 6.0,
    'P': 5.5,
    'F': 0.0,
    'FE': 0.0,
    'Absent': 0.0,
    'Ab': 0.0,
    'I': 0.0
  };
  if (g === 'LP') return scheme === '2019' ? 4.0 : 0.0;
  return Object.prototype.hasOwnProperty.call(basePoints, g) ? basePoints[g] : 0.0;
}

function normalizeCourseCode(code) {
  return String(code || '').replace(/\s+/g, '').toUpperCase();
}

function normalizeFacultyName(name) {
  return String(name || '').replace(/\s+/g, ' ').trim();
}

// Populates courseCreditsMap ONLY from backend excelCredits / /api/credits
function initializeCredits(data, scheme) {
  courseCreditsMap = {};
  const excelMap = excelCreditsCache[scheme] || data.excelCredits || {};

  Object.entries(excelMap).forEach(([code, creditVal]) => {
    const nCode = normalizeCourseCode(code);
    const parsed = parseFloat(creditVal);
    if (!isNaN(parsed) && parsed >= 0) {
      courseCreditsMap[nCode] = parsed;
    }
  });
}

// ==================== PDF UPLOAD ====================
form.addEventListener('submit', (e) => {
  e.preventDefault();
  const fileInput = document.getElementById('pdf_file');
  if (!fileInput.files[0]) return;

  const formData = new FormData();
  formData.append('pdf_file', fileInput.files[0]);
  statusText.textContent = 'Analyzing PDF...';

  fetch('/analyze', {
    method: 'POST',
    body: formData
  })
    .then(res => res.json())
    .then(data => {
      if (data.error) {
        statusText.textContent = data.error;
        return;
      }
      statusText.textContent = '';
      cachedData = data;

      schemeSelect.value = data.detectedScheme || '2019';
      collegeHeaderBanner.textContent = data.collegeName || '';
      collegeHeaderBanner.style.display = data.collegeName ? 'block' : 'none';
      examHeaderBanner.textContent = data.examLine;
      batchLabel.textContent = `20${data.regularYear}`;

      if (data.excelCredits) {
        excelCreditsCache[data.detectedScheme || '2019'] = data.excelCredits;
      }
      initializeCredits(data, schemeSelect.value);

      deptFilter.innerHTML = '';
      const allOpt = document.createElement('option');
      allOpt.value = 'ALL';
      allOpt.textContent = 'All Departments';
      deptFilter.appendChild(allOpt);

      Object.keys(data.departments).forEach(deptName => {
        const opt = document.createElement('option');
        opt.value = deptName;
        opt.textContent = deptName;
        deptFilter.appendChild(opt);
      });

      resultsSection.style.display = 'block';
      renderAll();
      renderClassTab();
    })
    .catch(() => {
      statusText.textContent = 'Error uploading or parsing PDF.';
    });
});

schemeSelect.addEventListener('change', async () => {
  if (!cachedData) return;
  const scheme = schemeSelect.value;

  if (!excelCreditsCache[scheme]) {
    try {
      const res = await fetch(`/api/credits?scheme=${encodeURIComponent(scheme)}`);
      const payload = await res.json();
      excelCreditsCache[scheme] = payload.credits || {};
    } catch (err) {
      console.warn('Could not load Excel credits for scheme', scheme, err);
    }
  }

  initializeCredits(cachedData, scheme);
  renderAll();
  renderClassTab();
});

deptFilter.addEventListener('change', renderAll);
regularCheckbox.addEventListener('change', renderAll);
studentSearch.addEventListener('input', renderStudentTablesOnly);
if (classSortByRoll) {
  classSortByRoll.addEventListener('change', () => {
    if (cachedData) renderClassTab();
  });
}

// ==================== TAB 1: OVERALL & DEPARTMENT ANALYSIS ====================
function renderAll() {
  if (!cachedData) return;

  const selectedDept = deptFilter.value;
  const onlyRegular = regularCheckbox.checked;
  const deptBody = document.getElementById('deptTableBody');
  const courseContainer = document.getElementById('courseSectionsContainer');
  deptBody.innerHTML = '';
  courseContainer.innerHTML = '';

  let totalReg = 0;
  let totalApp = 0;
  let totalPass = 0;

  const deptEntries = Object.entries(cachedData.departments).filter(
    ([deptName]) => selectedDept === 'ALL' || deptName === selectedDept
  );

  deptEntries.forEach(([deptName, deptData]) => {
    const filteredStudents = onlyRegular
      ? deptData.students.filter(s => s.isRegular)
      : deptData.students;

    const regCount = filteredStudents.length;
    let appCount = 0;
    let passCount = 0;
    const courseStats = {};

    filteredStudents.forEach(student => {
      const allAbsent = student.grades.every(g => g.grade === 'Absent' || g.grade === 'Ab');
      if (!allAbsent) appCount++;

      const passedAll = student.grades.every(g => !FAIL_GRADES.includes(g.grade));
      if (passedAll) passCount++;

      student.grades.forEach(({ code, grade }) => {
        const nCode = normalizeCourseCode(code);
        const normGrade = grade === 'Ab' ? 'Absent' : grade;
        if (!courseStats[nCode]) {
          courseStats[nCode] = {
            appeared: 0,
            passed: 0,
            failed: 0,
            grades: { S: 0, 'A+': 0, A: 0, 'B+': 0, B: 0, 'C+': 0, C: 0, D: 0, P: 0, F: 0, FE: 0, Absent: 0 }
          };
        }

        if (Object.prototype.hasOwnProperty.call(courseStats[nCode].grades, normGrade)) {
          courseStats[nCode].grades[normGrade]++;
        }

        if (normGrade !== 'Absent') {
          courseStats[nCode].appeared++;
          if (!FAIL_GRADES.includes(normGrade)) courseStats[nCode].passed++;
          else courseStats[nCode].failed++;
        } else {
          courseStats[nCode].failed++;
        }
      });
    });

    totalReg += regCount;
    totalApp += appCount;
    totalPass += passCount;

    const passPctApp = appCount ? ((passCount / appCount) * 100).toFixed(2) : '0.00';
    const passPctReg = regCount ? ((passCount / regCount) * 100).toFixed(2) : '0.00';

    const deptTr = document.createElement('tr');
    [deptName, regCount, appCount, passCount, `${passPctApp}%`, `${passPctReg}%`].forEach((val, idx) => {
      const td = document.createElement('td');
      if (idx === 4) {
        const strong = document.createElement('strong');
        strong.textContent = val;
        td.appendChild(strong);
      } else {
        td.textContent = val;
      }
      deptTr.appendChild(td);
    });
    deptBody.appendChild(deptTr);

    const deptBlock = document.createElement('div');
    deptBlock.className = 'dept-course-group';
    deptBlock.dataset.dept = deptName;

    const subHeading = document.createElement('h3');
    subHeading.className = 'dept-subheading';
    subHeading.textContent = deptName;

    const wrapper = document.createElement('div');
    wrapper.className = 'table-wrapper';

    const cTable = document.createElement('table');
    cTable.className = 'grouped-course-table';

    const cThead = document.createElement('thead');
    const cHeadRow = document.createElement('tr');
    ['Code', 'Course Name', 'App.', 'Pass', 'Fail', 'Pass %', 'S', 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'P', 'F', 'FE', 'Abs'].forEach(col => {
      const th = document.createElement('th');
      th.textContent = col;
      cHeadRow.appendChild(th);
    });
    cThead.appendChild(cHeadRow);
    cTable.appendChild(cThead);

    const cTbody = document.createElement('tbody');
    const courseEntries = Object.entries(courseStats);

    if (courseEntries.length === 0) {
      const emptyTr = document.createElement('tr');
      const emptyTd = document.createElement('td');
      emptyTd.colSpan = 18;
      emptyTd.textContent = 'No student records match this filter.';
      emptyTr.appendChild(emptyTd);
      cTbody.appendChild(emptyTr);
    } else {
      courseEntries.forEach(([code, stats]) => {
        const cName = (deptData.courseNames && deptData.courseNames[code]) || cachedData.courseNames[code] || '-';
        const cPassPct = stats.appeared ? ((stats.passed / stats.appeared) * 100).toFixed(2) : '0.00';

        const tr = document.createElement('tr');

        const tdCode = document.createElement('td');
        tdCode.textContent = code;
        tr.appendChild(tdCode);

        const tdName = document.createElement('td');
        tdName.textContent = cName;
        tr.appendChild(tdName);

        [stats.appeared, stats.passed, stats.failed].forEach(num => {
          const td = document.createElement('td');
          td.textContent = num;
          tr.appendChild(td);
        });

        const tdPct = document.createElement('td');
        const strongPct = document.createElement('strong');
        strongPct.textContent = `${cPassPct}%`;
        tdPct.appendChild(strongPct);
        tr.appendChild(tdPct);

        GRADE_KEYS.forEach(g => {
          const td = document.createElement('td');
          td.textContent = stats.grades[g];
          tr.appendChild(td);
        });

        cTbody.appendChild(tr);
      });
    }

    cTable.appendChild(cTbody);
    wrapper.appendChild(cTable);
    deptBlock.append(subHeading, wrapper);
    courseContainer.appendChild(deptBlock);
  });

  if (selectedDept === 'ALL') {
    const overallAppPct = totalApp ? ((totalPass / totalApp) * 100).toFixed(2) : '0.00';
    const overallRegPct = totalReg ? ((totalPass / totalReg) * 100).toFixed(2) : '0.00';

    const totalTr = document.createElement('tr');
    totalTr.className = 'total-row';
    ['Overall Total', totalReg, totalApp, totalPass, `${overallAppPct}%`, `${overallRegPct}%`].forEach(val => {
      const td = document.createElement('td');
      const strong = document.createElement('strong');
      strong.textContent = val;
      td.appendChild(strong);
      totalTr.appendChild(td);
    });
    deptBody.appendChild(totalTr);
  }

  renderStudentTablesOnly();
}

function renderStudentTablesOnly() {
  if (!cachedData) return;

  const selectedDept = deptFilter.value;
  const onlyRegular = regularCheckbox.checked;
  const scheme = schemeSelect.value;
  const searchQuery = studentSearch.value.trim().toUpperCase();
  const studentContainer = document.getElementById('studentSectionsContainer');
  studentContainer.innerHTML = '';

  const deptEntries = Object.entries(cachedData.departments).filter(
    ([deptName]) => selectedDept === 'ALL' || deptName === selectedDept
  );

  deptEntries.forEach(([deptName, deptData]) => {
    if (!deptSortState[deptName]) deptSortState[deptName] = 'none';
    const currentSort = deptSortState[deptName];

    const deptCourseCodes = [];
    if (deptData.courseNames) {
      Object.keys(deptData.courseNames).forEach(code => {
        const nCode = normalizeCourseCode(code);
        if (!deptCourseCodes.includes(nCode)) deptCourseCodes.push(nCode);
      });
    }
    deptData.students.forEach(student => {
      student.grades.forEach(({ code }) => {
        const nCode = normalizeCourseCode(code);
        if (!deptCourseCodes.includes(nCode)) deptCourseCodes.push(nCode);
      });
    });

    const computedStudents = deptData.students
      .filter(s => {
        if (onlyRegular && !s.isRegular) return false;
        if (searchQuery && !s.regNo.toUpperCase().includes(searchQuery)) return false;
        return true;
      })
      .map(student => {
        let totalCredits = 0;
        let earnedCreditPoints = 0;
        const failedSubjects = [];
        const studentGradeMap = {};

        student.grades.forEach(({ code, grade }) => {
          const nCode = normalizeCourseCode(code);
          studentGradeMap[nCode] = grade;
          const credits = Object.prototype.hasOwnProperty.call(courseCreditsMap, nCode)
            ? courseCreditsMap[nCode]
            : 0;
          const gp = getGradePoint(grade, scheme);

          totalCredits += credits;
          earnedCreditPoints += credits * gp;

          if (FAIL_GRADES.includes(grade)) failedSubjects.push(nCode);
        });

        const numericSgpa = totalCredits > 0 ? earnedCreditPoints / totalCredits : 0;
        return {
          ...student,
          studentGradeMap,
          totalCredits,
          numericSgpa,
          sgpaText: numericSgpa.toFixed(2),
          failedCount: failedSubjects.length,
          isPassed: failedSubjects.length === 0
        };
      });

    if (currentSort === 'desc') computedStudents.sort((a, b) => b.numericSgpa - a.numericSgpa);
    else if (currentSort === 'asc') computedStudents.sort((a, b) => a.numericSgpa - b.numericSgpa);

    const studentBlock = document.createElement('div');
    studentBlock.className = 'dept-student-group';
    studentBlock.dataset.dept = deptName;

    const headingBar = document.createElement('div');
    headingBar.className = 'dept-subheading-bar';

    const headingTitle = document.createElement('h3');
    headingTitle.textContent = `${deptName} — Student-Wise Grade & SGPA Report (${scheme} Scheme)`;

    const sortBtn = document.createElement('button');
    sortBtn.type = 'button';
    sortBtn.className = 'sort-sgpa-btn';
    sortBtn.textContent = currentSort === 'none'
      ? 'Sort by SGPA: Default'
      : currentSort === 'desc'
      ? 'Sort by SGPA: High → Low ▼'
      : 'Sort by SGPA: Low → High ▲';

    sortBtn.addEventListener('click', () => {
      deptSortState[deptName] = deptSortState[deptName] === 'none'
        ? 'desc'
        : deptSortState[deptName] === 'desc'
        ? 'asc'
        : 'none';
      renderStudentTablesOnly();
    });

    headingBar.append(headingTitle, sortBtn);

    const wrapper = document.createElement('div');
    wrapper.className = 'table-wrapper';

    const table = document.createElement('table');
    table.className = 'student-sgpa-table';

    const thead = document.createElement('thead');
    const headRow = document.createElement('tr');
    const headers = ['Register No', 'Type', ...deptCourseCodes, 'Total Credits', 'SGPA', 'Status'];

    headers.forEach(colText => {
      const th = document.createElement('th');
      th.textContent = colText;
      if (deptCourseCodes.includes(colText) && deptData.courseNames && deptData.courseNames[colText]) {
        th.title = deptData.courseNames[colText];
      }
      headRow.appendChild(th);
    });
    thead.appendChild(headRow);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    if (computedStudents.length === 0) {
      const emptyRow = document.createElement('tr');
      const emptyCell = document.createElement('td');
      emptyCell.colSpan = headers.length;
      emptyCell.textContent = 'No matching students found.';
      emptyRow.appendChild(emptyCell);
      tbody.appendChild(emptyRow);
    } else {
      computedStudents.forEach(student => {
        const tr = document.createElement('tr');

        const tdReg = document.createElement('td');
        const strongReg = document.createElement('strong');
        strongReg.textContent = student.regNo;
        tdReg.appendChild(strongReg);
        tr.appendChild(tdReg);

        const tdType = document.createElement('td');
        tdType.textContent = student.isRegular ? 'Regular' : 'Supp.';
        tr.appendChild(tdType);

        deptCourseCodes.forEach(code => {
          const tdGrade = document.createElement('td');
          const gradeVal = student.studentGradeMap[code];
          if (gradeVal) {
            tdGrade.textContent = gradeVal;
            if (FAIL_GRADES.includes(gradeVal)) tdGrade.className = 'grade-cell-fail';
          } else {
            tdGrade.textContent = '-';
            tdGrade.className = 'grade-cell-na';
          }
          tr.appendChild(tdGrade);
        });

        const tdCredits = document.createElement('td');
        tdCredits.textContent = student.totalCredits;
        tr.appendChild(tdCredits);

        const tdSgpa = document.createElement('td');
        const strongSgpa = document.createElement('strong');
        strongSgpa.textContent = student.sgpaText;
        tdSgpa.appendChild(strongSgpa);
        tr.appendChild(tdSgpa);

        const tdStatus = document.createElement('td');
        const badge = document.createElement('span');
        badge.className = student.isPassed ? 'badge-pass' : 'badge-fail';
        badge.textContent = student.isPassed ? 'PASS' : `FAIL (${student.failedCount})`;
        tdStatus.appendChild(badge);
        tr.appendChild(tdStatus);

        tbody.appendChild(tr);
      });
    }

    table.appendChild(tbody);
    wrapper.appendChild(table);
    studentBlock.append(headingBar, wrapper);
    studentContainer.appendChild(studentBlock);
  });
}

// ==================== TAB 2: EXCEL / CSV ROSTER & FACULTY ANALYSIS ====================
function buildPdfStudentLookup() {
  const lookup = {};
  if (!cachedData) return lookup;

  Object.entries(cachedData.departments).forEach(([deptName, deptData]) => {
    deptData.students.forEach(student => {
      lookup[student.regNo.trim().toUpperCase()] = {
        ...student,
        deptName,
        deptCourseNames: deptData.courseNames || {}
      };
    });
  });
  return lookup;
}

document.getElementById('loadClassExcelBtn').addEventListener('click', () => {
  const files = classExcelInput.files;
  if (!files || files.length === 0) {
    alert('Please select at least one Excel or CSV file containing the student list.');
    return;
  }

  Array.from(files).forEach(file => {
    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = new Uint8Array(evt.target.result);
      const workbook = XLSX.read(data, { type: 'array' });

      workbook.SheetNames.forEach(sheetName => {
        const aoa = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: '' });
        if (aoa.length === 0) return;

        const baseFileName = file.name.replace(/\.[^/.]+$/, '');
        let extractedClassName = workbook.SheetNames.length > 1 ? `${baseFileName} - ${sheetName}` : baseFileName;
        let extractedAdvisor = '-';
        let headerRowIdx = 0;

        for (let r = 0; r < Math.min(10, aoa.length); r++) {
          const row = aoa[r].map(cell => String(cell).trim());
          const firstCellLower = (row[0] || '').toLowerCase();

          if (firstCellLower.includes('class name') && row[1]) {
            extractedClassName = row[1].replace(/,+$/, '').trim();
          } else if (firstCellLower.includes('advisor') && row[1]) {
            extractedAdvisor = row[1].replace(/,+$/, '').trim();
          } else if (row.some(c => /uni\s*reg|ktu|reg\s*no/i.test(c)) && row.some(c => /name/i.test(c))) {
            headerRowIdx = r;
            break;
          }
        }

        const headers = aoa[headerRowIdx].map(h => String(h).trim());
        const rollCol = headers.findIndex(h => /roll/i.test(h));
        const regCol = headers.findIndex(h => /uni\s*reg|ktu|reg\s*no|id/i.test(h));
        const nameCol = headers.findIndex(h => /name/i.test(h) && !/class/i.test(h));

        const targetRegCol = regCol !== -1 ? regCol : 1;
        const targetNameCol = nameCol !== -1 ? nameCol : 2;

        if (!uploadedClassesMap[extractedClassName]) {
          uploadedClassesMap[extractedClassName] = { advisor: extractedAdvisor, students: [] };
        } else if (extractedAdvisor !== '-') {
          uploadedClassesMap[extractedClassName].advisor = extractedAdvisor;
        }

        for (let r = headerRowIdx + 1; r < aoa.length; r++) {
          const row = aoa[r];
          if (!row || row.length === 0) continue;

          const rollNo = rollCol !== -1 ? String(row[rollCol] || '').trim() : String(r - headerRowIdx);
          const rawId = String(row[targetRegCol] || '').trim().toUpperCase();
          const studentName = String(row[targetNameCol] || '').trim();

          // Validate KTU Register Number (10 to 12 alphanumeric characters)
          if (!rawId || !/^(?=[A-Z0-9]{10,12}$)[A-Z]{2,7}\d{2}[A-Z]{2}\d{3}$/.test(rawId)) continue;
          if (!uploadedClassesMap[extractedClassName].students.some(s => s.regNo === rawId)) {
            uploadedClassesMap[extractedClassName].students.push({
              rollNo: rollNo || '-',
              regNo: rawId,
              studentName: studentName || '-'
            });
          }
        }
      });

      classExcelInput.value = '';
      renderClassTab();
    };
    reader.readAsArrayBuffer(file);
  });
});

document.getElementById('loadFacultyExcelBtn').addEventListener('click', () => {
  const files = facultyExcelInput.files;
  if (!files || files.length === 0) {
    alert('Please select at least one Excel or CSV file containing the Faculty details.');
    return;
  }

  Array.from(files).forEach(file => {
    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = new Uint8Array(evt.target.result);
      const workbook = XLSX.read(data, { type: 'array' });

      workbook.SheetNames.forEach(sheetName => {
