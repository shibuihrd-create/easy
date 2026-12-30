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

const FAIL_GRADES = ['F', 'FE', 'Absent', 'I'];
const WITHHELD = 'Withheld';
const CREDIT_KEY = 'samarth-credit-edits'; // same store as the Multi-Exam page
let assumedCredits = new Set();            // courses in neither credit sheet
const openSections = {};                   // remembers which departments are expanded

function normalizeGrade(grade) {
  const g = String(grade || '').trim();
  if (/^(ab|absent)$/i.test(g)) return 'Absent';
  if (/^(wh|withheld)$/i.test(g)) return WITHHELD;
  if (/^pass$/i.test(g)) return 'PASS';
  return g.toUpperCase();
}

const isWithheld = student => student.grades.some(g => g.grade === WITHHELD);

function outcomeOf(failedCount, withheld) {
  if (failedCount) return { text: `FAIL (${failedCount})`, cls: 'badge-fail' };
  return withheld ? { text: 'WITHHELD', cls: 'badge-withheld' } : { text: 'PASS', cls: 'badge-pass' };
}

// SGPA order, with students who have no SGPA always last.
function bySgpa(direction) {
  return (a, b) => {
    if (a.numericSgpa == null || b.numericSgpa == null) return (a.numericSgpa == null) - (b.numericSgpa == null);
    return direction * (a.numericSgpa - b.numericSgpa);
  };
}

function readCreditEdits() {
  try { return JSON.parse(localStorage.getItem(CREDIT_KEY)) || {}; } catch (e) { return {}; }
}

function saveCreditEdit(code, value) {
  const edits = readCreditEdits();
  if (value === null) delete edits[code]; else edits[code] = value;
  try { localStorage.setItem(CREDIT_KEY, JSON.stringify(edits)); } catch (e) { /* storage unavailable */ }
}

// Exact code first, then sheet patterns: XX is the branch code, a final N the elective choice.
function sheetCredit(map, code) {
  if (Object.prototype.hasOwnProperty.call(map, code)) return map[code];
  const values = new Set(Object.keys(map)
    .filter(k => /XX|N$/.test(k) && new RegExp(`^${k.replace('XX', '[A-Z]{2}').replace(/N$/, '[A-Z0-9]')}$`).test(code))
    .map(k => map[k]));
  return values.size === 1 ? [...values][0] : undefined;
}

// Excel allows 31 characters, no : \ / ? * [ ], and no repeated sheet names.
function sheetName(wb, name) {
  const base = name.replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 31) || 'Sheet';
  const used = new Set(wb.SheetNames.map(s => s.toLowerCase()));
  let out = base;
  for (let i = 2; used.has(out.toLowerCase()); i++) out = `${base.slice(0, 27)} ${i}`;
  return out;
}

function makeCollapsible(block, heading, wrapper, key, open) {
  const details = document.createElement('details');
  details.open = key in openSections ? openSections[key] : open;
  const summary = document.createElement('summary');
  summary.className = 'dept-subheading-bar';
  summary.append(...(Array.isArray(heading) ? heading : [heading]));
  summary.addEventListener('click', () => { openSections[key] = !details.open; });
  details.append(summary, wrapper);
  block.appendChild(details);
}
const GRADE_KEYS = ['S', 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'P', 'F', 'FE', 'Absent', 'Withheld'];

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
    'I': 0.0
  };
  if (g === 'LP') return scheme === '2019' ? 4.0 : 0.0;
  return Object.prototype.hasOwnProperty.call(basePoints, g) ? basePoints[g] : 0.0;
}

function guessDefaultCredits(code, scheme) {
  if (scheme === '2024') {
    if (/^UC(PWT|PST|SEM)/.test(code)) return 0;
    if (/^UCHUT/.test(code)) return 1;
    if (/^[A-Z]{4}L\d{3}/.test(code)) return 1;
    if (/^UCEST105/.test(code) || /^[A-Z]{4}T101/.test(code)) return 4;
    return 3;
  } else {
    if (/416$/.test(code)) return 4;
    if (/404$/.test(code)) return 1;
    if (/^[A-Z]{2,3}L\d{3}/.test(code)) return 2;
    if (/^[A-Z]{2,3}D415/.test(code) || /^[A-Z]{2,3}Q413/.test(code)) return 2;
    if (/^(MCN|HUT)/.test(code)) return 0;
    return 3;
  }
}

function normalizeCourseCode(code) {
  return String(code || '').replace(/\s+/g, '').toUpperCase();
}

function normalizeFacultyName(name) {
  return String(name || '').replace(/\s+/g, ' ').trim();
}

function initializeCredits(data, scheme) {
  courseCreditsMap = {};
  assumedCredits = new Set();
  const excelMap = excelCreditsCache[scheme] || data.excelCredits || {};
  const edits = readCreditEdits();

  Object.values(data.departments).forEach(dept => {
    dept.students.forEach(student => {
      student.grades.forEach(({ code }) => {
        const nCode = normalizeCourseCode(code);
        if (!Object.prototype.hasOwnProperty.call(courseCreditsMap, nCode)) {
          const known = edits[nCode] ?? sheetCredit(excelMap, nCode);
          if (known === undefined) assumedCredits.add(nCode);
          courseCreditsMap[nCode] = known ?? guessDefaultCredits(nCode, scheme);
        }
      });
    });
  });
}

function renderCreditCheck() {
  const box = document.getElementById('creditCheck');
  box.replaceChildren();
  box.hidden = assumedCredits.size === 0;
  if (box.hidden) return;
  const note = document.createElement('p');
  note.innerHTML = '<strong>Check these credits.</strong> These courses are not in the credit sheet, so SGPA uses an assumed value. Type the correct credits and press Enter. They are remembered in this browser.';
  const list = document.createElement('div');
  list.className = 'credit-list';
  [...assumedCredits].sort().forEach(code => {
    const label = document.createElement('label');
    const input = document.createElement('input');
    input.type = 'number';
    input.min = '0';
    input.max = '20';
    input.step = '0.5';
    input.className = 'credit-input';
    input.placeholder = courseCreditsMap[code];
    input.addEventListener('change', () => {
      const value = Number(input.value);
      if (input.value === '' || !(value >= 0 && value <= 20)) return;
      saveCreditEdit(code, value);
      courseCreditsMap[code] = value;
      assumedCredits.delete(code);
      label.remove();
      if (!assumedCredits.size) box.hidden = true;
      renderStudentTablesOnly();
      renderClassTab();
    });
    label.append(`${code} `, input);
    list.appendChild(label);
  });
  box.append(note, list);
}

function renderSummaryCards(registered, appeared, passed, withheld) {
  const box = document.getElementById('summaryCards');
  box.replaceChildren(...[
    ['Registered', registered], ['Appeared', appeared], ['Passed all', passed],
    ['Pass % (appeared)', appeared ? `${((passed / appeared) * 100).toFixed(1)}%` : '-'],
    ...(withheld ? [['Withheld', withheld]] : [])
  ].map(([label, value]) => {
    const card = document.createElement('div');
    card.className = 'summary-card';
    const strong = document.createElement('strong');
    strong.textContent = value;
    const span = document.createElement('span');
    span.textContent = label;
    card.append(strong, span);
    return card;
  }));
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
      Object.values(data.departments).forEach(d => d.students.forEach(s => s.grades.forEach(g => {
        g.grade = normalizeGrade(g.grade);
      })));
      cachedData = data;
      Object.keys(openSections).forEach(k => delete openSections[k]);

      schemeSelect.value = data.detectedScheme || '2019';
      collegeHeaderBanner.textContent = data.collegeName || '';
      collegeHeaderBanner.style.display = data.collegeName ? 'block' : 'none';
      examHeaderBanner.textContent = data.examLine;
      batchLabel.textContent = `20${data.regularYear}`;
      if (data.excelCredits) {
        excelCreditsCache[data.detectedScheme || '2019'] = data.excelCredits;
      }
      initializeCredits(data, schemeSelect.value);
      renderCreditCheck();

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
  renderCreditCheck();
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
  let totalWithheld = 0;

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
      const allAbsent = student.grades.every(g => g.grade === 'Absent');
      // A withheld student with no failed course is undecided: left out of Appeared and Passed.
      const failedAny = student.grades.some(g => FAIL_GRADES.includes(g.grade));
      const undecided = !failedAny && isWithheld(student);
      if (!allAbsent && !undecided) appCount++;

      if (undecided) totalWithheld++;
      if (!failedAny && !undecided) passCount++;

      student.grades.forEach(({ code, grade }) => {
        const nCode = normalizeCourseCode(code);
        const normGrade = grade;
        if (!courseStats[nCode]) {
          courseStats[nCode] = {
            appeared: 0,
            passed: 0,
            failed: 0,
            grades: { S: 0, 'A+': 0, A: 0, 'B+': 0, B: 0, 'C+': 0, C: 0, D: 0, P: 0, F: 0, FE: 0, Absent: 0, Withheld: 0 }
          };
        }

        if (Object.prototype.hasOwnProperty.call(courseStats[nCode].grades, normGrade)) {
          courseStats[nCode].grades[normGrade]++;
        }

        if (normGrade === WITHHELD) {
          // not decided yet: counted only in its own column
        } else if (normGrade !== 'Absent') {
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
    ['Code', 'Course Name', 'App.', 'Pass', 'Fail', 'Pass %', ...GRADE_KEYS.map(g => ({ Absent: 'Abs', Withheld: 'WH' }[g] || g))].forEach(col => {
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
      emptyTd.colSpan = 19;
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
    subHeading.className = '';
    makeCollapsible(deptBlock, subHeading, wrapper, `course|${deptName}`, deptEntries.length === 1);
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

  renderSummaryCards(totalReg, totalApp, totalPass, totalWithheld);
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
          const credits = courseCreditsMap[nCode] ?? 3;
          const gp = getGradePoint(grade, scheme);

          if (grade === 'PASS') return; // pass/fail course: no grade point
          totalCredits += credits;
          earnedCreditPoints += credits * gp;

          if (FAIL_GRADES.includes(grade)) failedSubjects.push(nCode);
        });

        const withheld = isWithheld(student);
        const numericSgpa = totalCredits > 0 && !withheld ? earnedCreditPoints / totalCredits : null;
        return {
          ...student,
          studentGradeMap,
          totalCredits,
          numericSgpa,
          sgpaText: numericSgpa == null ? '-' : numericSgpa.toFixed(2),
          failedCount: failedSubjects.length,
          withheld
        };
      });

    if (currentSort === 'desc') computedStudents.sort(bySgpa(-1));
    else if (currentSort === 'asc') computedStudents.sort(bySgpa(1));

    const studentBlock = document.createElement('div');
    studentBlock.className = 'dept-student-group';
    studentBlock.dataset.dept = deptName;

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

    sortBtn.addEventListener('click', e => {
      e.preventDefault(); // do not collapse the section
      e.stopPropagation();
      openSections[`student|${deptName}`] = true;
      deptSortState[deptName] = deptSortState[deptName] === 'none'
        ? 'desc'
        : deptSortState[deptName] === 'desc'
        ? 'asc'
        : 'none';
      renderStudentTablesOnly();
    });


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
        const outcome = outcomeOf(student.failedCount, student.withheld);
        badge.className = outcome.cls;
        badge.textContent = outcome.text;
        tdStatus.appendChild(badge);
        tr.appendChild(tdStatus);

        tbody.appendChild(tr);
      });
    }

    table.appendChild(tbody);
    wrapper.appendChild(table);
    makeCollapsible(studentBlock, [headingTitle, sortBtn], wrapper, `student|${deptName}`, deptEntries.length === 1);
    if (searchQuery) studentBlock.querySelector('details').open = computedStudents.length > 0;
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
        const aoa = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: '' });
        if (aoa.length === 0) return;

        const baseFileName = file.name.replace(/\.[^/.]+$/, '');
        let extractedClassName = workbook.SheetNames.length > 1 ? `${baseFileName} - ${sheetName}` : baseFileName;
        let headerRowIdx = 0;

        for (let r = 0; r < Math.min(10, aoa.length); r++) {
          const row = aoa[r].map(cell => String(cell).trim());
          const firstCellLower = (row[0] || '').toLowerCase();

          if (firstCellLower.includes('class name') && row[1]) {
            extractedClassName = row[1].replace(/,+$/, '').trim();
          } else if (row.some(c => /course\s*code|subject\s*code/i.test(c)) && row.some(c => /faculty|staff|teacher/i.test(c))) {
            headerRowIdx = r;
            break;
          }
        }

        const headers = aoa[headerRowIdx].map(h => String(h).trim());
        const codeCol = headers.findIndex(h => /code/i.test(h));
        const courseNameCol = headers.findIndex(h => /course\s*name|subject/i.test(h));
        const facultyCol = headers.findIndex(h => /faculty|staff|teacher/i.test(h));
        const creditCol = headers.findIndex(h => /credit/i.test(h));

        const targetCodeCol = codeCol !== -1 ? codeCol : 0;
        const targetCourseCol = courseNameCol !== -1 ? courseNameCol : 1;
        const targetFacCol = facultyCol !== -1 ? facultyCol : 2;

        if (!uploadedFacultyMap[extractedClassName]) {
          uploadedFacultyMap[extractedClassName] = {};
        }

        for (let r = headerRowIdx + 1; r < aoa.length; r++) {
          const row = aoa[r];
          if (!row || row.length === 0) continue;

          const normCode = normalizeCourseCode(row[targetCodeCol]);
          const cleanCourseName = String(row[targetCourseCol] || '').replace(/\s+/g, ' ').trim();
          const cleanFaculty = normalizeFacultyName(row[targetFacCol]);
          const rawCredit = creditCol !== -1 ? parseFloat(String(row[creditCol]).trim()) : NaN;
          const hasCredit = !isNaN(rawCredit) && rawCredit >= 0;

          if (!normCode || !cleanFaculty) continue;

          uploadedFacultyMap[extractedClassName][normCode] = {
            faculty: cleanFaculty,
            courseName: cleanCourseName,
            credits: hasCredit ? rawCredit : null
          };

          if (hasCredit) {
            courseCreditsMap[normCode] = rawCredit;
          }
        }
      });

      facultyExcelInput.value = '';
      renderClassTab();
    };
    reader.readAsArrayBuffer(file);
  });
});

document.getElementById('clearClassListBtn').addEventListener('click', () => {
  uploadedClassesMap = {};
  uploadedFacultyMap = {};
  classExcelInput.value = '';
  facultyExcelInput.value = '';
  renderClassTab();
});

function renderClassTab() {
  if (!cachedData) return;

  const scheme = schemeSelect.value;
  const pdfLookup = buildPdfStudentLookup();
  const classNames = Object.keys(uploadedClassesMap);

  const summaryBody = document.getElementById('classSummaryBody');
  const backlogBody = document.getElementById('classBacklogBody');
  const classCourseContainer = document.getElementById('classCourseContainer');
  const classStudentContainer = document.getElementById('classStudentContainer');
  const classFailedContainer = document.getElementById('classFailedContainer');

  activeClassTags.innerHTML = '';
  summaryBody.innerHTML = '';
  backlogBody.innerHTML = '';
  classCourseContainer.innerHTML = '';
  classStudentContainer.innerHTML = '';
  classFailedContainer.innerHTML = '';

  if (classNames.length === 0) {
    classRosterStatus.textContent = 'No class student list uploaded yet. Upload your student list and faculty sheet above.';
    return;
  }

  classRosterStatus.textContent = `Loaded ${classNames.length} class roster(s).`;

  classNames.forEach(className => {
    const classObj = uploadedClassesMap[className];
    const roster = classObj.students;
    const advisorName = classObj.advisor || '-';
    const classFacultyInfo = uploadedFacultyMap[className] || {};
    const hasFacultySheet = Object.keys(classFacultyInfo).length > 0;

    const tag = document.createElement('span');
    tag.className = 'class-tag';

    const strong = document.createElement('strong');
    strong.textContent = className;
    const infoText = document.createTextNode(
      ` (${roster.length} students${advisorName !== '-' ? ` • Advisor: ${advisorName}` : ''}${hasFacultySheet ? ' • Faculty Loaded ✓' : ''}) `
    );

    const removeBtn = document.createElement('button');
    removeBtn.type = 'button';
    removeBtn.className = 'remove-tag-btn';
    removeBtn.textContent = '×';
    removeBtn.addEventListener('click', () => {
      delete uploadedClassesMap[className];
      delete uploadedFacultyMap[className];
      renderClassTab();
    });

    tag.append(strong, infoText, removeBtn);
    activeClassTags.appendChild(tag);

    const matchedStudents = [];
    const missingRegNos = [];
    const classCourseCodes = [];
    const combinedCourseNames = { ...cachedData.courseNames };

    Object.entries(classFacultyInfo).forEach(([cCode, info]) => {
      if (info.courseName) combinedCourseNames[cCode] = info.courseName;
    });

    roster.forEach(entry => {
      const pdfRecord = pdfLookup[entry.regNo];
      if (pdfRecord) {
        Object.assign(combinedCourseNames, pdfRecord.deptCourseNames);
        pdfRecord.grades.forEach(({ code }) => {
          const nCode = normalizeCourseCode(code);
          if (!classCourseCodes.includes(nCode)) classCourseCodes.push(nCode);
        });
        matchedStudents.push({
          ...pdfRecord,
          rollNo: entry.rollNo,
          studentName: entry.studentName
        });
      } else {
        missingRegNos.push(`${entry.regNo} (${entry.studentName})`);
      }
    });

    const foundCount = matchedStudents.length;
    let appCount = 0;
    let passCount = 0;
    let sgpaSum = 0;
    let sgpaCount = 0;
    const courseStats = {};

    const computedClassStudents = matchedStudents.map(student => {
      const allAbsent = student.grades.every(g => g.grade === 'Absent');
      // A withheld student with no failed course is undecided: left out of Appeared and Passed.
      const failedAny = student.grades.some(g => FAIL_GRADES.includes(g.grade));
      const undecided = !failedAny && isWithheld(student);
      if (!allAbsent && !undecided) appCount++;

      if (!failedAny && !undecided) passCount++;

      let totalCredits = 0;
      let earnedPoints = 0;
      const failedSubjects = [];
      const studentGradeMap = {};

      student.grades.forEach(({ code, grade }) => {
        const nCode = normalizeCourseCode(code);
        const normGrade = grade;
        studentGradeMap[nCode] = normGrade;

        if (!courseStats[nCode]) {
          courseStats[nCode] = {
            appeared: 0,
            passed: 0,
            failed: 0,
            grades: { S: 0, 'A+': 0, A: 0, 'B+': 0, B: 0, 'C+': 0, C: 0, D: 0, P: 0, F: 0, FE: 0, Absent: 0, Withheld: 0 }
          };
        }

        if (Object.prototype.hasOwnProperty.call(courseStats[nCode].grades, normGrade)) {
          courseStats[nCode].grades[normGrade]++;
        }

        if (normGrade === WITHHELD) {
          // not decided yet: counted only in its own column
        } else if (normGrade !== 'Absent') {
          courseStats[nCode].appeared++;
          if (!FAIL_GRADES.includes(normGrade)) courseStats[nCode].passed++;
          else courseStats[nCode].failed++;
        } else {
          courseStats[nCode].failed++;
        }

        const facCredit = classFacultyInfo[nCode]?.credits;
        const credits = (facCredit !== null && facCredit !== undefined)
          ? facCredit
          : (courseCreditsMap[nCode] ?? courseCreditsMap[code] ?? 3);
        const gp = getGradePoint(normGrade, scheme);
        if (normGrade === 'PASS') return; // pass/fail course: no grade point
        totalCredits += credits;
        earnedPoints += credits * gp;

        if (FAIL_GRADES.includes(normGrade)) failedSubjects.push(`${nCode} (${normGrade})`);
      });

      const withheld = isWithheld(student);
      const numericSgpa = totalCredits > 0 && !withheld ? earnedPoints / totalCredits : null;
      if (numericSgpa != null) { sgpaSum += numericSgpa; sgpaCount++; }

      return {
        ...student,
        studentGradeMap,
        totalCredits,
        numericSgpa,
        sgpaText: numericSgpa == null ? '-' : numericSgpa.toFixed(2),
        failedSubjects,
        failedCount: failedSubjects.length,
        withheld
      };
    });

    // Always compute actual SGPA rank first
    computedClassStudents.sort(bySgpa(-1));
    computedClassStudents.forEach((student, idx) => {
      student.rank = student.numericSgpa == null ? '-' : idx + 1;
    });

    if (classSortByRoll && classSortByRoll.checked) {
      computedClassStudents.sort((a, b) => {
        const ra = String(a.rollNo || '').trim();
        const rb = String(b.rollNo || '').trim();
        const na = parseInt(ra, 10);
        const nb = parseInt(rb, 10);
        if (!isNaN(na) && !isNaN(nb) && na !== nb) return na - nb;
        return ra.localeCompare(rb, undefined, { numeric: true, sensitivity: 'base' });
      });
    }

    const passPctApp = appCount ? ((passCount / appCount) * 100).toFixed(2) : '0.00';
    const passPctFound = foundCount ? ((passCount / foundCount) * 100).toFixed(2) : '0.00';
    const avgSgpa = sgpaCount ? (sgpaSum / sgpaCount).toFixed(2) : '-';

    let b0 = 0, b1 = 0, b2 = 0, b3 = 0, bMore = 0;
    computedClassStudents.forEach(s => {
      if (s.failedCount === 0) { if (!s.withheld) b0++; }
      else if (s.failedCount === 1) b1++;
      else if (s.failedCount === 2) b2++;
      else if (s.failedCount === 3) b3++;
      else bMore++;
    });

    const bTr = document.createElement('tr');
    [className, b0, b1, b2, b3, bMore].forEach((val, idx) => {
      const td = document.createElement('td');
      if (idx === 0) {
        const strong = document.createElement('strong');
        strong.textContent = val;
        td.appendChild(strong);
      } else {
        td.textContent = val;
      }
      bTr.appendChild(td);
    });
    backlogBody.appendChild(bTr);

    const sumTr = document.createElement('tr');
    [className, advisorName, roster.length, foundCount, appCount, passCount, `${passPctApp}%`, `${passPctFound}%`, avgSgpa].forEach((val, idx) => {
      const td = document.createElement('td');
      if (idx === 0 || idx === 6 || idx === 8) {
        const strong = document.createElement('strong');
        strong.textContent = val;
        td.appendChild(strong);
      } else {
        td.textContent = val;
      }
      sumTr.appendChild(td);
    });
    summaryBody.appendChild(sumTr);

    const cBlock = document.createElement('div');
    cBlock.className = 'class-course-group';
    cBlock.dataset.className = className;

    const cHeading = document.createElement('h3');
    cHeading.className = 'dept-subheading';
    cHeading.textContent = `${className}${advisorName !== '-' ? ` (Advisor: ${advisorName})` : ''} — Course Performance (${foundCount}/${roster.length} Matched)`;

    const cWrapper = document.createElement('div');
    cWrapper.className = 'table-wrapper';

    const cTable = document.createElement('table');
    cTable.className = 'grouped-course-table';

    const cThead = document.createElement('thead');
    const cHeadRow = document.createElement('tr');
    ['Code', 'Course Name', 'Faculty', 'App.', 'Pass', 'Fail', 'Pass %', ...GRADE_KEYS].forEach(h => {
      const th = document.createElement('th');
      th.textContent = { Absent: 'Abs', Withheld: 'WH' }[h] || h;
      cHeadRow.appendChild(th);
    });
    cThead.appendChild(cHeadRow);
    cTable.appendChild(cThead);

    const cTbody = document.createElement('tbody');
    const courseEntries = Object.entries(courseStats);

    if (courseEntries.length === 0) {
      const tr = document.createElement('tr');
      const td = document.createElement('td');
      td.colSpan = 20;
      td.textContent = 'None of the Uni Reg Nos in this list were found in the uploaded PDF.';
      tr.appendChild(td);
      cTbody.appendChild(tr);
    } else {
      courseEntries.forEach(([code, stats]) => {
        const facRecord = classFacultyInfo[code];
        const facultyName = facRecord ? facRecord.faculty : '-';
        const cName = (facRecord && facRecord.courseName) || combinedCourseNames[code] || '-';
        const cPassPct = stats.appeared ? ((stats.passed / stats.appeared) * 100).toFixed(2) : '0.00';

        const tr = document.createElement('tr');
        const rowVals = [code, cName, facultyName, stats.appeared, stats.passed, stats.failed, `${cPassPct}%`, ...GRADE_KEYS.map(g => stats.grades[g])];

        rowVals.forEach((val, idx) => {
          const td = document.createElement('td');
          if (idx === 2) {
            td.style.textAlign = 'left';
            td.style.whiteSpace = 'nowrap';
          }
          if (idx === 6) {
            const strong = document.createElement('strong');
            strong.textContent = val;
            td.appendChild(strong);
          } else {
            td.textContent = val;
          }
          tr.appendChild(td);
        });
        cTbody.appendChild(tr);
      });
    }

    cTable.appendChild(cTbody);
    cWrapper.appendChild(cTable);
    cBlock.append(cHeading, cWrapper);
    classCourseContainer.appendChild(cBlock);

    const sBlock = document.createElement('div');
    sBlock.className = 'class-student-group';
    sBlock.dataset.className = className;

    const sHeading = document.createElement('h3');
    sHeading.className = 'dept-subheading';
    sHeading.textContent = `${className}${advisorName !== '-' ? ` (Advisor: ${advisorName})` : ''} — Student SGPA Ranking`;

    const sWrapper = document.createElement('div');
    sWrapper.className = 'table-wrapper';

    const sTable = document.createElement('table');
    sTable.className = 'student-sgpa-table';

    const sThead = document.createElement('thead');
    const sHeadRow = document.createElement('tr');
    const sHeaders = ['Rank', 'Roll No', 'Uni Reg No', 'Name', ...classCourseCodes, 'Credits', 'SGPA', 'Status'];
    sHeaders.forEach(text => {
      const th = document.createElement('th');
      th.textContent = text;
      sHeadRow.appendChild(th);
    });
    sThead.appendChild(sHeadRow);
    sTable.appendChild(sThead);

    const sTbody = document.createElement('tbody');
    if (computedClassStudents.length === 0) {
      const emptyTr = document.createElement('tr');
      const emptyTd = document.createElement('td');
      emptyTd.colSpan = sHeaders.length;
      emptyTd.textContent = 'No matching Uni Reg Nos found in the uploaded PDF.';
      emptyTr.appendChild(emptyTd);
      sTbody.appendChild(emptyTr);
    } else {
      computedClassStudents.forEach((student, rankIdx) => {
        const tr = document.createElement('tr');

        const tdRank = document.createElement('td');
        tdRank.textContent = student.rank;
        tr.appendChild(tdRank);

        const tdRoll = document.createElement('td');
        tdRoll.textContent = student.rollNo;
        tr.appendChild(tdRoll);

        const tdReg = document.createElement('td');
        const strongReg = document.createElement('strong');
        strongReg.textContent = student.regNo;
        tdReg.appendChild(strongReg);
        tr.appendChild(tdReg);

        const tdName = document.createElement('td');
        tdName.style.textAlign = 'left';
        tdName.style.whiteSpace = 'nowrap';
        tdName.textContent = student.studentName;
        tr.appendChild(tdName);

        classCourseCodes.forEach(code => {
          const tdGrade = document.createElement('td');
          const val = student.studentGradeMap[code];
          if (val) {
            tdGrade.textContent = val;
            if (FAIL_GRADES.includes(val)) tdGrade.className = 'grade-cell-fail';
          } else {
            tdGrade.textContent = '-';
            tdGrade.className = 'grade-cell-na';
          }
          tr.appendChild(tdGrade);
        });

        const tdCred = document.createElement('td');
        tdCred.textContent = student.totalCredits;
        tr.appendChild(tdCred);

        const tdSgpa = document.createElement('td');
        const strongSgpa = document.createElement('strong');
        strongSgpa.textContent = student.sgpaText;
        tdSgpa.appendChild(strongSgpa);
        tr.appendChild(tdSgpa);

        const tdStatus = document.createElement('td');
        const badge = document.createElement('span');
        const outcome = outcomeOf(student.failedCount, student.withheld);
        badge.className = outcome.cls;
        badge.textContent = outcome.text;
        tdStatus.appendChild(badge);
        tr.appendChild(tdStatus);

        sTbody.appendChild(tr);
      });
    }

    sTable.appendChild(sTbody);
    sWrapper.appendChild(sTable);
    sBlock.append(sHeading, sWrapper);

    if (missingRegNos.length > 0) {
      const missingNote = document.createElement('p');
      missingNote.className = 'hint-text';
      missingNote.style.padding = '8px 14px';
      missingNote.style.color = '#b91c1c';
      missingNote.textContent = `Not found in PDF (${missingRegNos.length}): ${missingRegNos.join(', ')}`;
      sBlock.appendChild(missingNote);
    }

    classStudentContainer.appendChild(sBlock);

    const failedStudents = computedClassStudents.filter(s => s.failedCount > 0);
    const fBlock = document.createElement('div');
    fBlock.className = 'class-failed-group';
    fBlock.dataset.className = className;

    const fHeading = document.createElement('h3');
    fHeading.className = 'dept-subheading';
    fHeading.textContent = `${className}${advisorName !== '-' ? ` (Advisor: ${advisorName})` : ''} — Failed Students (${failedStudents.length})`;

    const fWrapper = document.createElement('div');
    fWrapper.className = 'table-wrapper';

    const fTable = document.createElement('table');
    fTable.className = 'grouped-course-table';

    const fThead = document.createElement('thead');
    const fHeadRow = document.createElement('tr');
    ['Sl No', 'Roll No', 'Uni Reg No', 'Name', 'Backlogs', 'Failed Subject(s)'].forEach(h => {
      const th = document.createElement('th');
      th.textContent = h;
      fHeadRow.appendChild(th);
    });
    fThead.appendChild(fHeadRow);
    fTable.appendChild(fThead);

    const fTbody = document.createElement('tbody');
    if (failedStudents.length === 0) {
      const emptyTr = document.createElement('tr');
      const emptyTd = document.createElement('td');
      emptyTd.colSpan = 6;
      emptyTd.textContent = 'No failed students in this class.';
      emptyTr.appendChild(emptyTd);
      fTbody.appendChild(emptyTr);
    } else {
      failedStudents.forEach((student, idx) => {
        const tr = document.createElement('tr');

        const tdSl = document.createElement('td');
        tdSl.textContent = idx + 1;
        tr.appendChild(tdSl);

        const tdRoll = document.createElement('td');
        tdRoll.textContent = student.rollNo;
        tr.appendChild(tdRoll);

        const tdReg = document.createElement('td');
        const strongReg = document.createElement('strong');
        strongReg.textContent = student.regNo;
        tdReg.appendChild(strongReg);
        tr.appendChild(tdReg);

        const tdName = document.createElement('td');
        tdName.style.textAlign = 'left';
        tdName.style.whiteSpace = 'nowrap';
        tdName.textContent = student.studentName;
        tr.appendChild(tdName);

        const tdCount = document.createElement('td');
        tdCount.className = 'grade-cell-fail';
        tdCount.textContent = student.failedCount;
        tr.appendChild(tdCount);

        const tdSubs = document.createElement('td');
        tdSubs.style.textAlign = 'left';
        tdSubs.textContent = student.failedSubjects.join(', ');
        tr.appendChild(tdSubs);

        fTbody.appendChild(tr);
      });
    }

    fTable.appendChild(fTbody);
    fWrapper.appendChild(fTable);
    fBlock.append(fHeading, fWrapper);
    classFailedContainer.appendChild(fBlock);
  });

}

// ==================== EXPORTS WITH COLLEGE NAME HEADING ====================
function assumedNote() {
  return `Assumed credits (not in the credit sheet): ${[...assumedCredits].sort().map(c => `${c}=${courseCreditsMap[c]}`).join(', ')}`;
}

function getReportHeaderRows(subTitle) {
  const rows = [];
  if (cachedData && cachedData.collegeName) {
    rows.push([cachedData.collegeName.toUpperCase()]);
  }
  rows.push([examHeaderBanner.textContent || 'KTU Result Analysis']);
  if (subTitle) rows.push([subTitle]);
  if (assumedCredits.size) rows.push([assumedNote()]);
  rows.push([]);
  return rows;
}

function getFileSuffix() {
  const deptPart = deptFilter.value === 'ALL'
    ? 'All_Depts'
    : deptFilter.value.replace(/[^a-zA-Z0-9]+/g, '_');
  const batchPart = regularCheckbox.checked
    ? `Regular_20${cachedData.regularYear}`
    : 'All_Students';
  return `${deptPart}_${batchPart}_${schemeSelect.value}Scheme`;
}

function extractCleanTableRows(tableEl) {
  const rows = [];
  tableEl.querySelectorAll('tr').forEach(tr => {
    const rowData = [];
    tr.querySelectorAll('th, td').forEach(cell => {
      const input = cell.querySelector('input');
      rowData.push(input ? input.value : cell.textContent.trim());
    });
    rows.push(rowData);
  });
  return rows;
}

document.getElementById('exportCsvBtn').addEventListener('click', () => {
  const deptRows = extractCleanTableRows(document.getElementById('deptTable'));
  const combined = [
    ...getReportHeaderRows(`Scheme: ${schemeSelect.value} Scheme`),
    ['DEPARTMENT-WISE PASS PERCENTAGE'],
    ...deptRows,
    [],
    ['COURSE-WISE PASS PERCENTAGE & GRADE DISTRIBUTION']
  ];

  document.querySelectorAll('.dept-course-group').forEach(group => {
    const rows = extractCleanTableRows(group.querySelector('table'));
    combined.push([], [group.dataset.dept], ...rows);
  });

  combined.push([], ['STUDENT-WISE REPORT & SGPA']);
  document.querySelectorAll('.dept-student-group').forEach(group => {
    const rows = extractCleanTableRows(group.querySelector('table'));
    combined.push([], [group.dataset.dept], ...rows);
  });

  const ws = XLSX.utils.aoa_to_sheet(combined);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Full Analysis');
  XLSX.writeFile(wb, `KTU_SGPA_Report_${getFileSuffix()}.csv`);
});

document.getElementById('exportExcelBtn').addEventListener('click', () => {
  const wb = XLSX.utils.book_new();
  const deptSheetData = [
    ...getReportHeaderRows(`Scheme: ${schemeSelect.value} Scheme`),
    ...extractCleanTableRows(document.getElementById('deptTable'))
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(deptSheetData), 'Department Summary');

  document.querySelectorAll('.dept-course-group').forEach((group, index) => {
    const sheetData = [
      ...getReportHeaderRows(`${group.dataset.dept} — Course Analysis`),
      ...extractCleanTableRows(group.querySelector('table'))
    ];
    const safeName = sheetName(wb, `C_${group.dataset.dept}`);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheetData), safeName);
  });

  document.querySelectorAll('.dept-student-group').forEach((group, index) => {
    const sheetData = [
      ...getReportHeaderRows(`${group.dataset.dept} — Student SGPA Report`),
      ...extractCleanTableRows(group.querySelector('table'))
    ];
    const safeName = sheetName(wb, `S_${group.dataset.dept}`);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheetData), safeName);
  });

  XLSX.writeFile(wb, `KTU_SGPA_Report_${getFileSuffix()}.xlsx`);
});

document.getElementById('exportPdfBtn').addEventListener('click', () => {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF('l', 'pt', 'a4');
  const deptLabel = deptFilter.value === 'ALL' ? 'All Departments' : deptFilter.value;
  const batchText = regularCheckbox.checked ? `Regular Only (20${cachedData.regularYear} Batch)` : 'All Students';

  let headerY = 30;
  if (cachedData && cachedData.collegeName) {
    doc.setFontSize(15);
    doc.setTextColor(30, 58, 138);
    doc.text(cachedData.collegeName.toUpperCase(), 40, headerY);
    headerY += 18;
  }

  doc.setFontSize(12);
  doc.setTextColor(0);
  doc.text(examHeaderBanner.textContent || 'KTU Result & SGPA Analysis', 40, headerY);
  headerY += 15;

  doc.setFontSize(9.5);
  doc.setTextColor(100);
  doc.text(`Scheme: ${schemeSelect.value}  |  Department: ${deptLabel}  |  Filter: ${batchText}`, 40, headerY);
  if (assumedCredits.size) {
    const lines = doc.splitTextToSize(assumedNote(), 750);
    doc.text(lines, 40, headerY + 13);
    headerY += 13 * lines.length;
  }
  headerY += 20;

  doc.setFontSize(11);
  doc.setTextColor(0);
  doc.text('1. Department-Wise Pass Percentage', 40, headerY);
  const deptAllRows = extractCleanTableRows(document.getElementById('deptTable'));
  doc.autoTable({
    head: [deptAllRows[0]],
    body: deptAllRows.slice(1),
    startY: headerY + 6,
    theme: 'grid',
    styles: { fontSize: 8 },
    headStyles: { fillColor: [37, 99, 235] }
  });

  let currentY = doc.lastAutoTable.finalY + 22;
  document.querySelectorAll('.dept-course-group').forEach(group => {
    const rows = extractCleanTableRows(group.querySelector('table'));
    if (currentY > 480) { doc.addPage(); currentY = 40; }
    doc.setFontSize(10);
    doc.setTextColor(30, 58, 138);
    doc.text(`${group.dataset.dept} — Course Analysis`, 40, currentY);
    doc.autoTable({
      head: [rows[0]],
      body: rows.slice(1),
      startY: currentY + 6,
      theme: 'grid',
      styles: { fontSize: 6.5, cellPadding: 2.5 },
      headStyles: { fillColor: [37, 99, 235] }
    });
    currentY = doc.lastAutoTable.finalY + 20;
  });

  doc.addPage();
  currentY = 40;
  document.querySelectorAll('.dept-student-group').forEach(group => {
    const rows = extractCleanTableRows(group.querySelector('table'));
    if (currentY > 480) { doc.addPage(); currentY = 40; }
    doc.setFontSize(11);
    doc.setTextColor(30, 58, 138);
    doc.text(`${group.dataset.dept} — Student-Wise SGPA Report (${schemeSelect.value} Scheme)`, 40, currentY);
    doc.autoTable({
      head: [rows[0]],
      body: rows.slice(1),
      startY: currentY + 8,
      theme: 'grid',
      styles: { fontSize: 7, cellPadding: 2.5 },
      headStyles: { fillColor: [21, 128, 61] }
    });
    currentY = doc.lastAutoTable.finalY + 22;
  });

  doc.save(`KTU_SGPA_Report_${getFileSuffix()}.pdf`);
});

document.getElementById('exportClassExcelBtn').addEventListener('click', () => {
  const wb = XLSX.utils.book_new();
  const summarySheetData = [
    ...getReportHeaderRows(`Class-Wise & Faculty Analysis | Scheme: ${schemeSelect.value} Scheme`),
    ...extractCleanTableRows(document.getElementById('classSummaryTable'))
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summarySheetData), 'Class Summary');

  const backlogSheetData = [
    ...getReportHeaderRows(`Class-Wise Backlog Summary | Scheme: ${schemeSelect.value} Scheme`),
    ...extractCleanTableRows(document.getElementById('classBacklogTable'))
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(backlogSheetData), 'Backlog Summary');

  document.querySelectorAll('.class-course-group').forEach((group, idx) => {
    const sheetData = [
      ...getReportHeaderRows(`${group.dataset.className} — Course Performance`),
      ...extractCleanTableRows(group.querySelector('table'))
    ];
    const safeName = sheetName(wb, `C_${group.dataset.className}`);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheetData), safeName);
  });

  document.querySelectorAll('.class-student-group').forEach((group, idx) => {
    const sheetData = [
      ...getReportHeaderRows(`${group.dataset.className} — Student SGPA Ranking`),
      ...extractCleanTableRows(group.querySelector('table'))
    ];
    const safeName = sheetName(wb, `S_${group.dataset.className}`);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheetData), safeName);
  });

  document.querySelectorAll('.class-failed-group').forEach((group, idx) => {
    const sheetData = [
      ...getReportHeaderRows(`${group.dataset.className} — Failed Students List`),
      ...extractCleanTableRows(group.querySelector('table'))
    ];
    const safeName = sheetName(wb, `F_${group.dataset.className}`);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheetData), safeName);
  });

  XLSX.writeFile(wb, `KTU_Class_Faculty_Report_${schemeSelect.value}Scheme.xlsx`);
});

document.getElementById('exportClassPdfBtn').addEventListener('click', () => {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF('l', 'pt', 'a4');

  let headerY = 30;
  if (cachedData && cachedData.collegeName) {
    doc.setFontSize(15);
    doc.setTextColor(30, 58, 138);
    doc.text(cachedData.collegeName.toUpperCase(), 40, headerY);
    headerY += 18;
  }

  doc.setFontSize(12);
  doc.setTextColor(0);
  doc.text(examHeaderBanner.textContent || 'Class-Wise & Faculty-Wise Result Analysis', 40, headerY);
  headerY += 15;

  doc.setFontSize(9.5);
  doc.setTextColor(100);
  doc.text(`Class-Wise & Faculty-Wise Result Analysis  |  Scheme: ${schemeSelect.value}`, 40, headerY);
  if (assumedCredits.size) {
    const lines = doc.splitTextToSize(assumedNote(), 750);
    doc.text(lines, 40, headerY + 13);
    headerY += 13 * lines.length;
  }
  headerY += 18;

  const sumRows = extractCleanTableRows(document.getElementById('classSummaryTable'));
  doc.autoTable({
    head: [sumRows[0]],
    body: sumRows.slice(1),
    startY: headerY,
    theme: 'grid',
    styles: { fontSize: 8 },
    headStyles: { fillColor: [37, 99, 235] }
  });

  let currentY = doc.lastAutoTable.finalY + 22;
  const backlogRows = extractCleanTableRows(document.getElementById('classBacklogTable'));
  if (backlogRows.length > 1) {
    if (currentY > 480) { doc.addPage(); currentY = 40; }
    doc.setFontSize(10);
    doc.setTextColor(30, 58, 138);
    doc.text('Class-Wise Backlog Summary', 40, currentY);
    doc.autoTable({
      head: [backlogRows[0]],
      body: backlogRows.slice(1),
      startY: currentY + 6,
      theme: 'grid',
      styles: { fontSize: 8 },
      headStyles: { fillColor: [37, 99, 235] }
    });
    currentY = doc.lastAutoTable.finalY + 22;
  }

  document.querySelectorAll('.class-course-group').forEach(group => {
    const rows = extractCleanTableRows(group.querySelector('table'));
    if (currentY > 480) { doc.addPage(); currentY = 40; }
    doc.setFontSize(10);
    doc.setTextColor(30, 58, 138);
    doc.text(`${group.dataset.className} — Course Performance`, 40, currentY);
    doc.autoTable({
      head: [rows[0]],
      body: rows.slice(1),
      startY: currentY + 6,
      theme: 'grid',
      styles: { fontSize: 6.5, cellPadding: 2.5 },
      headStyles: { fillColor: [37, 99, 235] }
    });
    currentY = doc.lastAutoTable.finalY + 20;
  });

  doc.addPage();
  currentY = 40;
  document.querySelectorAll('.class-student-group').forEach(group => {
    const rows = extractCleanTableRows(group.querySelector('table'));
    if (currentY > 480) { doc.addPage(); currentY = 40; }
    doc.setFontSize(11);
    doc.setTextColor(30, 58, 138);
    doc.text(`${group.dataset.className} — Student SGPA Ranking`, 40, currentY);
    doc.autoTable({
      head: [rows[0]],
      body: rows.slice(1),
      startY: currentY + 8,
      theme: 'grid',
      styles: { fontSize: 7, cellPadding: 2.5 },
      headStyles: { fillColor: [21, 128, 61] }
    });
    currentY = doc.lastAutoTable.finalY + 22;
  });

  document.querySelectorAll('.class-failed-group').forEach(group => {
    const rows = extractCleanTableRows(group.querySelector('table'));
    if (currentY > 480) { doc.addPage(); currentY = 40; }
    doc.setFontSize(11);
    doc.setTextColor(185, 28, 28);
    doc.text(`${group.dataset.className} — Failed Students List`, 40, currentY);
    doc.autoTable({
      head: [rows[0]],
      body: rows.slice(1),
      startY: currentY + 8,
      theme: 'grid',
      styles: { fontSize: 7.5, cellPadding: 2.5 },
      headStyles: { fillColor: [185, 28, 28] }
    });
    currentY = doc.lastAutoTable.finalY + 22;
  });

  doc.save(`KTU_Class_Faculty_Report_${schemeSelect.value}Scheme.pdf`);
});

// ==================== SAMPLE TEMPLATES FOR CLASS & FACULTY ====================
document.getElementById('downloadClassStudentTplBtn').addEventListener('click', () => {
  const sampleRows = [
    ['Class Name', 'S4 CSE A', ''],
    ['Faculty Advisor', 'Dr. Rajesh Nair', ''],
    ['Roll No', 'Uni Reg No', 'Name'],
    [1, 'KSD23CS001', 'AARON JOSEPH'],
    [2, 'KSD23CS002', 'ABHINAV K'],
    [3, 'KSD23CS003', 'ANJALI MENON'],
    [4, 'KSD23CS004', 'DEVIKA S'],
    [5, 'KSD23CS005', 'FARHAN P']
  ];
  const ws = XLSX.utils.aoa_to_sheet(sampleRows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Student List');
  XLSX.writeFile(wb, 'Sample_Class_Student_List.xlsx');
});

document.getElementById('downloadClassFacultyTplBtn').addEventListener('click', () => {
  const sampleRows = [
    ['Class Name', 'CSE 2023 B', '', ''],
    ['Course Code', 'Course Name', 'Faculty', 'Credit'],
    ['CST302', 'Compiler Design', 'Dr. RAHUL C', 4],
    ['CST304', 'Computer Graphics And Image Processing', 'PROF.NAYANA MURALI', 4],
    ['CST306', 'Algorithm Analysis And Design', 'Dr. SULPHIKAR A', 4],
    ['CST362', 'Programming in Python', 'DR. SARITH DIVAKAR M', 3],
    ['CST332', 'Foundations of security in computing', 'DR.JAYALEKSHMI S', 3],
    ['CST312', 'Foundations of machine learning', 'PROF. RICHU NORMAN', 3],
    ['HUT300', 'Industrial Economics & Foreign Trade', 'PROF. JASIR M H', 2],
    ['CST308', 'Comprehensive Course Work', 'PROF. RICHU NORMAN', 2],
    ['CSL332', 'Networking Lab', 'DR. SARITH DIVAKAR M', 2],
    ['CSD334', 'Mini Project', 'PROF. SAFARUNNISA K M', 2]
  ];
  const ws = XLSX.utils.aoa_to_sheet(sampleRows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Faculty Sheet');
  XLSX.writeFile(wb, 'Sample_Faculty_Allocation_Sheet.xlsx');
});
