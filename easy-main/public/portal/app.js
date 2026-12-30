'use strict';
pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

// KTU grade points (B.Tech 2019 and 2024). LP appears in some 2019-scheme results.
const GRADE_POINTS = { S: 10, 'A+': 9, A: 8.5, 'B+': 8, B: 7.5, 'C+': 7, C: 6.5, D: 6, P: 5.5, LP: 4, F: 0, FE: 0, I: 0, AB: 0 };
const REG = 'L?[A-Z]{3}\\d{2}[A-Z]{2}\\d{3}';
const CREDIT_FILE = 'KTU_Course_Credits.xlsx';
const CREDIT_KEY = 'samarth-credit-edits';   // only values typed in the Credits tab

let records = [];
let roll = new Map();               // regNo -> { rollNo, name }
let rollMeta = { className: '', advisor: '' };
let credits = {};                   // typed by hand; these override the file
let fileCredits = {};               // read from CREDIT_FILE
let model = new Map();              // regNo -> student profile (scope applied)
let bucket = null;
let analysisRows = [];

try { credits = JSON.parse(localStorage.getItem(CREDIT_KEY)) || {}; } catch (e) { credits = {}; }

const $ = id => document.getElementById(id);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pct = (a, b) => (b ? Math.round((a / b) * 1000) / 10 : 0);
const two = n => (n == null ? '-' : n.toFixed(2));
const uniq = a => [...new Set(a)].sort();
const semNo = s => (/^S\d$/.test(s) ? Number(s[1]) : 99);
const nameOf = reg => roll.get(reg)?.name || '';

function setStatus(id, msg, isError = false) {
  $(id).textContent = msg;
  $(id).style.color = isError ? '#b91c1c' : '#1e3a8a';
}

function table(head, rows, empty = 'Nothing to show.') {
  if (!rows.length) return `<p class="note" style="padding:12px">${esc(empty)}</p>`;
  return `<table><thead><tr>${head.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${
    rows.map(r => `<tr>${r.map(c => `<td>${c && c.html !== undefined ? c.html : esc(c)}</td>`).join('')}</tr>`).join('')
  }</tbody></table>`;
}

/* ---------- Parsing ---------- */

async function pdfPages(file) {
  const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer(), isEvalSupported: false }).promise;
  const pages = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    const content = await (await pdf.getPage(i)).getTextContent();
    pages.push(content.items.map(item => item.str).join(' '));
  }
  return pages;
}

function examInfo(exam) {
  const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const found = [...exam.toLowerCase().matchAll(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s,.-]*(20\d\d)/g)].pop();
  const year = found ? Number(found[2]) : Number((exam.match(/20\d\d/g) || [0]).pop());
  const month = found ? months.indexOf(found[1]) + 1 : 0;
  const reval = /revaluation|\brv\b/i.test(exam);
  const supple = /\(\s*S\b|supple/i.test(exam);
  const sem = exam.match(/\bS([1-8])\b/i);
  return {
    order: year * 1000 + month * 10 + (reval ? 1 : 0),
    type: reval ? 'Revaluation' : supple ? 'Supplementary' : 'Regular',
    sem: sem ? `S${sem[1]}` : 'Other'
  };
}

async function parseKtuPdf(file) {
  const pages = await pdfPages(file);
  const tbp = /\*?\s*TBP\s*[-–—]?\s*To\s+Be\s+Published\s+Soon/gi;
  const p1 = (pages[0] || '').replace(tbp, ' ').replace(/\s+/g, ' ').trim();
  const all = pages.join(' ').replace(tbp, ' ').replace(/\s+/g, ' ')
    .replace(/\(\s+/g, '(').replace(/\s+\)/g, ')').replace(/([A-Z])\s*\+/g, '$1+')
    .replace(/\(\s*No\s+change\s*\)/gi, '').trim();

  const examMatch = p1.match(/(?:Revaluation\s+Result\s*[-–—]?\s*)?(B\.?\s*Tech|M\.?\s*Tech|B\.?\s*Arch|MCA)\s+S[1-8][^.]*?\d{4}(?:\s*\([^)]+\))*/i);
  const exam = examMatch ? examMatch[0].trim() : file.name.replace(/\.pdf$/i, '').replace(/[_-]+/g, ' ').trim();

  const names = {};
  const courseRow = new RegExp(`\\b((?:\\d{2})?[A-Z]{2,6}\\d{3})\\s+([A-Z][A-Z0-9\\s&.,()/-]{3,80}?)(?=\\s+(?:(?:\\d{2})?[A-Z]{2,6}\\d{3}\\s+[A-Z]|Register No\\b|\\b${REG}\\b))`, 'g');
  for (const m of all.matchAll(courseRow)) {
    if (!names[m[1]] && !m[2].includes('(')) names[m[1]] = m[2].trim();
  }

  const out = [];
  const students = [...all.matchAll(new RegExp(`\\b(${REG})\\b`, 'g'))];
  const gradeRe = /\b((?:\d{2})?[A-Z]{2,6}\d{3})\s*\(\s*(O|S|A\+|A|B\+|B|C\+|C|D|P|LP|F|FE|I|Absent|AB|Withheld|WH|Pass)\s*\)/gi;
  students.forEach((m, i) => {
    const reg = m[1];
    const chunk = all.slice(m.index + reg.length, i + 1 < students.length ? students[i + 1].index : all.length);
    const parts = reg.match(/^L?[A-Z]{3}(\d{2})([A-Z]{2})/);
    for (const g of chunk.matchAll(gradeRe)) {
      let grade = g[2].toUpperCase();
      let status = 'PASS';
      if (['F', 'FE', 'I'].includes(grade)) status = 'FAIL';
      else if (grade === 'ABSENT' || grade === 'AB') { status = 'ABSENT'; grade = 'AB'; }
      else if (grade === 'WITHHELD' || grade === 'WH') { status = 'WITHHELD'; grade = 'WH'; }
      const code = g[1].toUpperCase();
      out.push({
        reg_no: reg, entry_type: reg.startsWith('L') ? 'LATERAL' : 'REGULAR',
        department: parts[2], batch: `20${parts[1]}`, exam,
        course_code: code, course_name: names[code] || '', grade, status
      });
    }
  });
  return out;
}

async function loadPdfs(fileList) {
  const files = [...fileList].filter(f => /\.pdf$/i.test(f.name));
  if (!files.length) return setStatus('uploadStatus', 'No PDF files in that selection.', true);
  const found = [];
  const problems = [];
  for (let i = 0; i < files.length; i++) {
    setStatus('uploadStatus', `Reading ${i + 1} of ${files.length}: ${files[i].name}`);
    try {
      const rows = await parseKtuPdf(files[i]);
      if (rows.length) found.push(...rows); else problems.push(`${files[i].name} (no results matched)`);
    } catch (err) {
      problems.push(`${files[i].name} (${err.message})`);
    }
  }
  // The same student, course and exam counts once, even if a PDF is loaded twice.
  const unique = new Map();
  found.forEach(r => unique.set(`${r.reg_no}|${r.course_code}|${r.exam}`, r));
  records = [...unique.values()];
  setStatus('uploadStatus',
    `Loaded ${records.length} record(s) from ${files.length - problems.length} file(s).` +
    (problems.length ? ` Skipped: ${problems.join('; ')}` : ''), !records.length);
  refresh();
}

function saveStudent(regRaw, nameRaw, rollNo = '') {
  const reg = String(regRaw || '').toUpperCase().replace(/\s+/g, '').match(new RegExp(REG));
  const name = String(nameRaw || '').replace(/\s+/g, ' ').trim();
  if (!reg) return;
  roll.set(reg[0], { name: name || roll.get(reg[0])?.name || '', rollNo: String(rollNo).trim() || roll.get(reg[0])?.rollNo || '' });
}

async function loadRoll(file) {
  if (!file) return;
  roll = new Map();
  rollMeta = { className: '', advisor: '' };
  try {
    if (/\.pdf$/i.test(file.name)) {
      const text = (await pdfPages(file)).join(' ').replace(/\s+/g, ' ');
      const hits = [...text.matchAll(new RegExp(`\\b(${REG})\\b`, 'gi'))];
      hits.forEach((m, i) => {
        const chunk = text.slice(m.index + m[1].length, i + 1 < hits.length ? hits[i + 1].index : m.index + 70);
        saveStudent(m[1], (chunk.match(/^[\s,:-]*([A-Za-z][A-Za-z.\s]{1,50})/) || [])[1]);
      });
    } else {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
      wb.SheetNames.forEach(sheet => {
        let regCol = -1, nameCol = -1, rollCol = -1;
        XLSX.utils.sheet_to_json(wb.Sheets[sheet], { header: 1, defval: '' }).forEach(row => {
          const cells = row.map(c => String(c ?? '').replace(/\s+/g, ' ').trim());
          const joined = cells.join(' ').toLowerCase();
          if (joined.includes('class name') && cells[1] && !/uni\s*reg/i.test(cells[1])) { rollMeta.className = cells[1]; return; }
          if (joined.includes('faculty advisor') && cells[1]) { rollMeta.advisor = cells[1].replace(/,\s*$/, ''); return; }
          const r = cells.findIndex(c => /uni\s*reg|reg\s*no|register|ktu\s*id/i.test(c));
          const n = cells.findIndex(c => /\bname\b/i.test(c));
          if (r !== -1 && n !== -1) { regCol = r; nameCol = n; rollCol = cells.findIndex(c => /roll\s*no|sl\s*no/i.test(c)); return; }
          const idx = cells.findIndex(c => new RegExp(REG, 'i').test(c.replace(/\s+/g, '')));
          if (idx === -1) return;
          const at = regCol !== -1 ? regCol : idx;
          const name = nameCol !== -1 ? cells[nameCol] : cells.slice(idx + 1).find(c => /[A-Za-z]{2,}/.test(c));
          const no = rollCol !== -1 ? cells[rollCol] : /^\d+$/.test(cells[idx - 1] || '') ? cells[idx - 1] : '';
          saveStudent(cells[at] || cells[idx], name, no);
        });
      });
    }
    if (!roll.size) setStatus('rollStatus', 'No KTU IDs found in that file.', true);
    else setStatus('rollStatus', `Loaded ${roll.size} student(s)${rollMeta.className ? `, class ${rollMeta.className}` : ''}.`);
  } catch (err) {
    setStatus('rollStatus', `Could not read the roll list: ${err.message}`, true);
  }
  $('rollOnly').checked = roll.size > 0;
  refresh();
}

/* ---------- Student model: built from full history, independent of file order ---------- */

function scopedRecords() {
  return $('rollOnly').checked ? records.filter(r => roll.has(r.reg_no)) : records;
}

function buildCourse(attempts) {
  const list = attempts.map(a => ({ ...a, ...examInfo(a.exam) })).sort((a, b) => a.order - b.order);
  // KTU keeps the better of original and revaluation, so a pass is never undone.
  const passes = list.filter(a => a.status === 'PASS')
    .sort((a, b) => (GRADE_POINTS[b.grade] ?? -1) - (GRADE_POINTS[a.grade] ?? -1) || b.order - a.order);
  const final = passes[0] || list[list.length - 1];
  const sittings = Math.max(1, list.filter(a => a.type !== 'Revaluation').length);
  const failed = list.filter(a => a.status !== 'PASS');
  let remarks;
  if (!passes.length) remarks = `Active backlog (${sittings} chance(s))`;
  else if (!failed.length) remarks = final.type === 'Regular' ? 'Passed in Regular' : `Passed (${final.type})`;
  else remarks = `Cleared in ${sittings} chance(s) via ${final.type}`;
  const sems = list.map(a => a.sem).sort((a, b) => semNo(a) - semNo(b));
  return {
    code: final.course_code, name: list.find(a => a.course_name)?.course_name || '',
    sem: sems[0], exam: final.exam, grade: final.grade, chances: sittings,
    status: !passes.length ? final.status : failed.length ? 'CLEARED' : 'PASS',
    passed: passes.length > 0, remarks
  };
}

// An exact code wins. Otherwise match 2024-scheme patterns from the credit sheet:
// XX stands for the branch code, a final N for the elective choice.
function creditOf(code) {
  const all = { ...fileCredits, ...credits };
  if (all[code] !== undefined) return all[code];
  const values = new Set(Object.keys(all)
    .filter(k => /XX|N$/.test(k) && new RegExp(`^${k.replace('XX', '[A-Z]{2}').replace(/N$/, '[A-Z0-9]')}$`).test(code))
    .map(k => all[k]));
  return values.size === 1 ? [...values][0] : undefined;
}

function gpa(courses) {
  let points = 0, total = 0;
  const missing = [];
  let withheld = false;
  courses.forEach(c => {
    const credit = creditOf(c.code);
    if (credit === 0 || c.grade === 'PASS') return;
    if (c.status === 'WITHHELD') { withheld = true; return; }
    if (credit === undefined) { missing.push(c.code); return; }
    points += credit * (GRADE_POINTS[c.grade] ?? 0);
    total += credit;
  });
  const ok = !missing.length && !withheld && total > 0;
  return { value: ok ? points / total : null, points, total, missing, withheld };
}

function buildModel() {
  const grouped = new Map();
  scopedRecords().forEach(r => {
    if (!grouped.has(r.reg_no)) grouped.set(r.reg_no, new Map());
    const g = grouped.get(r.reg_no);
    if (!g.has(r.course_code)) g.set(r.course_code, []);
    g.get(r.course_code).push(r);
  });
  model = new Map();
  grouped.forEach((byCourse, reg) => {
    const courses = [...byCourse.values()].map(buildCourse)
      .sort((a, b) => semNo(a.sem) - semNo(b.sem) || a.code.localeCompare(b.code));
    const sample = byCourse.values().next().value[0];
    const lateral = sample.entry_type === 'LATERAL';
    const sems = uniq(courses.map(c => c.sem)).filter(s => s !== 'Other');
    const sgpa = {};
    sems.forEach(s => { sgpa[s] = gpa(courses.filter(c => c.sem === s)); });
    // CGPA: lateral entry excludes S1 and S2.
    const counted = sems.filter(s => !lateral || semNo(s) > 2);
    const first = lateral ? 3 : 1;
    const complete = counted.length > 0 && counted.every((s, i) => semNo(s) === first + i);
    let cgpa = null;
    if (complete && counted.every(s => sgpa[s].value != null)) {
      cgpa = counted.reduce((n, s) => n + sgpa[s].points, 0) / counted.reduce((n, s) => n + sgpa[s].total, 0);
    }
    model.set(reg, {
      reg, courses, sgpa, sems, cgpa, cgpaRange: cgpa == null ? '' : `${counted[0]}-${counted[counted.length - 1]}`,
      dept: sample.department, batch: sample.batch, entry: sample.entry_type,
      backlogs: courses.filter(c => !c.passed)
    });
  });
}

const byRollThenReg = (a, b) =>
  (Number(roll.get(a.reg)?.rollNo) || 1e9) - (Number(roll.get(b.reg)?.rollNo) || 1e9) || a.reg.localeCompare(b.reg);

/* ---------- Filter tab ---------- */

function filteredRows() {
  const v = id => $(id).value.trim();
  return scopedRecords().filter(r =>
    (!v('fExam') || r.exam === v('fExam')) && (!v('fDept') || r.department === v('fDept')) &&
    (!v('fBatch') || r.batch === v('fBatch')) && (!v('fEntry') || r.entry_type === v('fEntry')) &&
    (!v('fStatus') || r.status === v('fStatus')) &&
    r.reg_no.includes(v('fReg').toUpperCase()) && r.course_code.includes(v('fCourse').toUpperCase()));
}

const BUCKETS = ['All Pass', '1 Backlog', '2 Backlogs', '3 Backlogs', '4 Backlogs', '5 Backlogs', '6 or more'];
const ROW_HEAD = ['Register No', 'Name', 'Type', 'Dept', 'Batch', 'Exam', 'Course Code', 'Course Name', 'Grade', 'Status'];
const rowArray = r => [r.reg_no, nameOf(r.reg_no), r.entry_type, r.department, r.batch, r.exam, r.course_code, r.course_name, r.grade, r.status];

function renderFilter() {
  const rows = filteredRows();
  const students = uniq(rows.map(r => r.reg_no)).map(reg => model.get(reg)).sort(byRollThenReg);
  const groups = BUCKETS.map((_, i) => students.filter(s => Math.min(s.backlogs.length, 6) === i));
  $('buckets').innerHTML = BUCKETS.map((label, i) =>
    `<button class="stat-card ${i === 0 ? 'stat-green' : i < 3 ? 'stat-blue' : i < 5 ? 'stat-violet' : 'stat-red'} ${bucket === i ? 'active-bucket' : ''}" data-b="${i}"><span class="stat-value">${groups[i].length}</span><span class="stat-label">${label}</span></button>`).join('');
  const panel = $('bucketPanel');
  panel.hidden = bucket == null;
  if (bucket != null) {
    panel.innerHTML = `<h3 class="card-title">${BUCKETS[bucket]} (${groups[bucket].length})</h3><br>` + (groups[bucket].map(s =>
      `<button class="id-chip" data-reg="${s.reg}"><span>${esc(s.reg)} ${esc(nameOf(s.reg))}</span><span>${esc(s.backlogs.map(c => `${c.code} (${c.grade})`).join(', '))}</span></button>`).join('') || '<p class="note">No students.</p>');
  }
  const subjects = new Map();
  students.forEach(s => s.backlogs.forEach(c => {
    const e = subjects.get(c.code) || { name: c.name, n: 0 };
    e.n++; subjects.set(c.code, e);
  }));
  $('subjectBacklogs').innerHTML = table(['Code', 'Subject', 'Students'],
    [...subjects].sort((a, b) => b[1].n - a[1].n || a[0].localeCompare(b[0])).map(([c, e]) => [c, e.name, e.n]), 'No active backlogs.');
  $('results').innerHTML = table(ROW_HEAD, rows.map(rowArray), records.length ? 'No matching records.' : 'Load result PDFs first.');
  setStatus('queryStatus', records.length ? `${rows.length} record(s), ${students.length} student(s).` : '');
}

/* ---------- Analysis tab ---------- */

const bar = p => ({ html: `<span class="bar"><i style="width:${p}%"></i></span>${p}%` });

function analyse() {
  const view = $('aView').value;
  const exam = $('aExam').value;
  $('aExam').disabled = view !== 'sitting' && view !== 'grades';
  let head, rows, note;
  const group = (items, key) => items.reduce((m, x) => m.set(key(x), [...(m.get(key(x)) || []), x]), new Map());
  const recs = scopedRecords().filter(r => !exam || r.exam === exam);

  if (view === 'sitting') {
    note = 'Pass % = passed / (passed + failed + absent) in that exam. Withheld results are left out.';
    head = ['Exam', 'Code', 'Subject', 'Appeared', 'Passed', 'Failed', 'Absent', 'Pass %'];
    rows = [...group(recs, r => `${r.exam}|${r.course_code}`).values()].map(g => {
      const n = s => g.filter(r => r.status === s).length;
      const total = n('PASS') + n('FAIL') + n('ABSENT');
      return [g[0].exam, g[0].course_code, g[0].course_name, total, n('PASS'), n('FAIL'), n('ABSENT'), pct(n('PASS'), total)];
    }).sort((a, b) => a[0].localeCompare(b[0]) || a[7] - b[7]);
  } else if (view === 'subject') {
    note = 'Each student counted once, using the latest position after supplementary and revaluation.';
    head = ['Code', 'Subject', 'Students', 'Passed', 'Backlog', 'Pass %'];
    const all = [...model.values()].flatMap(s => s.courses).filter(c => c.status !== 'WITHHELD');
    rows = [...group(all, c => c.code).values()].map(g => {
      const passed = g.filter(c => c.passed).length;
      return [g[0].code, g[0].name, g.length, passed, g.length - passed, pct(passed, g.length)];
    }).sort((a, b) => a[5] - b[5]);
  } else if (view === 'grades') {
    note = 'Number of results with each grade.';
    const grades = ['S', 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'P', 'PASS', 'LP', 'F', 'FE', 'I', 'AB', 'WH'].filter(g => recs.some(r => r.grade === g));
    head = ['Code', 'Subject', ...grades];
    rows = [...group(recs, r => r.course_code).values()].map(g =>
      [g[0].course_code, g[0].course_name, ...grades.map(x => g.filter(r => r.grade === x).length)]).sort((a, b) => a[0].localeCompare(b[0]));
  } else {
    note = 'All-pass % = students with no active backlog / students with results.';
    head = [view === 'dept' ? 'Department' : 'Batch', 'Students', 'All pass', 'With backlogs', 'All-pass %'];
    rows = [...group([...model.values()], s => s[view])].map(([k, g]) => {
      const clear = g.filter(s => !s.backlogs.length).length;
      return [k, g.length, clear, g.length - clear, pct(clear, g.length)];
    }).sort((a, b) => String(a[0]).localeCompare(String(b[0])));
  }
  analysisRows = [head, ...rows];
  $('aNote').textContent = note;
  const hasPct = head[head.length - 1].includes('%');
  $('analysis').innerHTML = table(head, hasPct ? rows.map(r => [...r.slice(0, -1), bar(r[r.length - 1])]) : rows, 'Load result PDFs first.');
}

/* ---------- Student lookup ---------- */

function findStudent() {
  const q = $('lookup').value.trim().toUpperCase();
  if (!q) return null;
  if (model.has(q)) return model.get(q);
  const hits = [...model.values()].filter(s => nameOf(s.reg).toUpperCase().includes(q));
  return hits.length === 1 ? hits[0] : null;
}

function renderStudent(sem = 'ALL') {
  const s = findStudent();
  $('student').innerHTML = '';
  if (!s) return setStatus('lookupStatus', $('lookup').value ? 'No single matching student in the current scope. Enter the full KTU ID.' : '', true);
  setStatus('lookupStatus', `${s.reg} ${nameOf(s.reg)} · ${s.entry} · ${s.dept} · Batch ${s.batch}`);
  const missing = uniq(Object.values(s.sgpa).flatMap(g => g.missing));
  const card = (v, l, c) => `<div class="stat-card ${c}"><span class="stat-value">${v}</span><span class="stat-label">${l}</span></div>`;
  $('student').innerHTML =
    `<div class="summary-grid">${card(s.courses.length, 'Courses', 'stat-blue')}${card(s.courses.filter(c => c.passed).length, 'Passed / cleared', 'stat-green')}${card(s.backlogs.length, 'Backlogs', 'stat-red')}${card(two(s.cgpa), s.cgpa == null ? 'CGPA' : `CGPA (${s.cgpaRange}) · ${(s.cgpa * 10).toFixed(1)}%`, 'stat-violet')}</div>` +
    table(['Semester', 'SGPA', 'Credits counted'], s.sems.map(x => [x, two(s.sgpa[x].value), s.sgpa[x].value == null ? '-' : s.sgpa[x].total])) +
    (missing.length ? `<p class="note">Add credits in tab 2 for: ${esc(missing.join(', '))}</p>` : '') +
    (s.cgpa == null && !missing.length ? '<p class="note">CGPA needs results for every semester from the first, with none withheld.</p>' : '') +
    `<div class="sem-tabs">${['ALL', ...uniq(s.courses.map(c => c.sem))].map(x => `<button class="sem-tab ${x === sem ? 'active' : ''}" data-sem="${x}">${x === 'ALL' ? 'All' : x}</button>`).join('')}</div>` +
    `<div class="table-wrap boxed">${table(['Sem', 'Exam', 'Code', 'Course', 'Grade', 'Chances', 'Status', 'Remarks'],
      s.courses.filter(c => sem === 'ALL' || c.sem === sem).map(c => [c.sem, c.exam, c.code, c.name, c.grade, c.chances,
        { html: `<span class="${c.passed ? 'badge-pass' : c.status === 'FAIL' ? 'badge-fail' : 'badge-absent'}">${c.status}</span>` }, c.remarks]))}</div>`;
}

/* ---------- Reports and exports ---------- */

function newDoc() { return new window.jspdf.jsPDF('landscape'); }

function pageNumbers(doc) {
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) {
    doc.setPage(i);
    doc.setFontSize(8);
    doc.text(`Generated by KTU SAMARTH (unofficial) - page ${i} of ${n}`, 14, doc.internal.pageSize.height - 7);
  }
}

function drawCard(doc, s) {
  doc.setFontSize(14);
  doc.text('Student Report Card', 14, 15);
  doc.setFontSize(10);
  const info = roll.get(s.reg);
  doc.text(`${s.reg}   ${info?.name || ''}${info?.rollNo ? `   Roll No: ${info.rollNo}` : ''}`, 14, 22);
  doc.text(`Department: ${s.dept}   Batch: ${s.batch}   Entry: ${s.entry}   Active backlogs: ${s.backlogs.length}   CGPA: ${two(s.cgpa)}${s.cgpa == null ? '' : ` (${s.cgpaRange})`}`, 14, 28);
  doc.text(`SGPA: ${s.sems.map(x => `${x} ${two(s.sgpa[x].value)}`).join('   ') || '-'}`, 14, 34);
  doc.autoTable({
    startY: 39, styles: { fontSize: 8 },
    head: [['Sem', 'Code', 'Course', 'Grade', 'Chances', 'Status', 'Remarks']],
    body: s.courses.map(c => [c.sem, c.code, c.name, c.grade, c.chances, c.status, c.remarks])
  });
}

function reportStudents() {
  return [...model.values()]
    .filter(s => (!$('rDept').value || s.dept === $('rDept').value) && (!$('rBatch').value || s.batch === $('rBatch').value))
    .sort(byRollThenReg);
}

function advisorData() {
  const students = reportStudents();
  const sems = uniq(students.flatMap(s => s.sems));
  const clear = students.filter(s => !s.backlogs.length).length;
  const missing = $('rollOnly').checked ? [...roll.keys()].filter(reg => !model.has(reg)) : [];
  const subjects = new Map();
  students.flatMap(s => s.courses).filter(c => c.status !== 'WITHHELD').forEach(c => {
    const e = subjects.get(c.code) || [c.code, c.name, 0, 0];
    e[2]++; if (c.passed) e[3]++;
    subjects.set(c.code, e);
  });
  return {
    students,
    summary: [
      ['Class', rollMeta.className || '-'], ['Faculty advisor', rollMeta.advisor || '-'],
      ['Students with results', students.length], ['All pass', clear], ['With backlogs', students.length - clear],
      ['All-pass %', pct(clear, students.length)],
      ['Roll-list students without results', missing.map(r => `${r} ${nameOf(r)}`.trim()).join(', ') || 'None']
    ],
    head: ['Roll', 'Register No', 'Name', ...sems.map(s => `SGPA ${s}`), 'CGPA', 'Backlogs', 'Backlog subjects'],
    list: students.map(s => [roll.get(s.reg)?.rollNo || '', s.reg, nameOf(s.reg), ...sems.map(x => two(s.sgpa[x]?.value)), two(s.cgpa), s.backlogs.length, s.backlogs.map(c => c.code).join(', ')]),
    subjectHead: ['Code', 'Subject', 'Students', 'Passed', 'Pass %'],
    subjects: [...subjects.values()].map(e => [...e, pct(e[3], e[2])]).sort((a, b) => a[4] - b[4])
  };
}

function saveSheets(name, sheets) {
  const wb = XLSX.utils.book_new();
  Object.entries(sheets).forEach(([title, rows]) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), title));
  XLSX.writeFile(wb, name);
}

function withStudents(fn) {
  const d = advisorData();
  if (!d.students.length) return setStatus('reportStatus', 'No students to report. Load results and check the filters.', true);
  fn(d);
  setStatus('reportStatus', `Report created for ${d.students.length} student(s).`);
}

/* ---------- Credits ---------- */

function saveCredits() {
  try { localStorage.setItem(CREDIT_KEY, JSON.stringify(credits)); } catch (e) { /* storage unavailable */ }
}

function courseList() {
  const m = new Map();
  records.forEach(r => {
    const e = m.get(r.course_code) || { name: '', sem: examInfo(r.exam).sem };
    e.name = e.name || r.course_name;
    m.set(r.course_code, e);
  });
  return [...m].sort((a, b) => semNo(a[1].sem) - semNo(b[1].sem) || a[0].localeCompare(b[0]));
}

function renderCredits() {
  $('creditBody').innerHTML = courseList().map(([code, c]) =>
    `<tr><td>${code}</td><td>${esc(c.name)}</td><td>${c.sem}</td><td><input class="credit-input" type="number" min="0" max="20" step="0.5" data-code="${code}" value="${creditOf(code) ?? ''}" aria-label="Credits for ${code}"></td></tr>`
  ).join('') || '<tr><td colspan="4">Load result PDFs first.</td></tr>';
}

function readCreditSheet(buffer) {
  const wb = XLSX.read(buffer, { type: 'array' });
  const found = {};
  wb.SheetNames.forEach(sheet => {
    XLSX.utils.sheet_to_json(wb.Sheets[sheet], { header: 1, defval: '' }).forEach(row => {
      // Ignore empty cells: the credit is the last filled cell after the course code.
      const cells = row.map(c => String(c).replace(/\s+/g, '')).filter(Boolean);
      const i = cells.findIndex(c => /^(\d{2})?[A-Z]{2,6}\d{2}[\dN]$/i.test(c));
      if (i === -1 || i === cells.length - 1) return;
      const value = Number(cells[cells.length - 1]);
      if (value >= 0 && value <= 20) found[cells[i].toUpperCase()] = value;
    });
  });
  return found;
}

// Looks beside index.html first, then one folder up, then the site root.
async function loadCreditFile() {
  if (location.protocol === 'file:') {
    return setStatus('creditStatus', `${CREDIT_FILE} can only be read when the site is opened from a web server, not by double-clicking index.html.`, true);
  }
  setStatus('creditStatus', `Reading ${CREDIT_FILE}...`);
  for (const path of [CREDIT_FILE, `../${CREDIT_FILE}`, `/${CREDIT_FILE}`]) {
    try {
      const res = await fetch(path, { cache: 'no-store' });
      if (!res.ok) continue;
      const found = readCreditSheet(await res.arrayBuffer());
      if (!Object.keys(found).length) continue;
      fileCredits = found;
      setStatus('creditStatus', `Credits for ${Object.keys(found).length} course code(s) loaded from ${CREDIT_FILE}.`);
      return refresh();
    } catch (err) {
      console.error(`Could not read ${path}:`, err);
    }
  }
  setStatus('creditStatus', `Could not load ${CREDIT_FILE}. Upload it to the same folder as index.html, with that exact name.`, true);
}

/* ---------- Wiring ---------- */

function fillSelect(id, label, items) {
  const sel = $(id), old = sel.value;
  sel.innerHTML = `<option value="">${label}</option>`;
  items.forEach(x => sel.add(new Option(x, x)));
  sel.value = items.includes(old) ? old : '';
}

function refresh({ keepCredits = false } = {}) {
  $('rollOnly').disabled = !roll.size;
  if (!roll.size) $('rollOnly').checked = false;
  buildModel();
  const scoped = scopedRecords();
  fillSelect('fExam', 'All exams', uniq(scoped.map(r => r.exam)));
  fillSelect('aExam', 'All exams', uniq(scoped.map(r => r.exam)));
  ['fDept', 'rDept'].forEach(id => fillSelect(id, 'All departments', uniq(scoped.map(r => r.department))));
  ['fBatch', 'rBatch'].forEach(id => fillSelect(id, 'All batches', uniq(scoped.map(r => r.batch))));
  $('studentOptions').innerHTML = [...model.keys()].sort().map(reg => `<option value="${reg}">${esc(nameOf(reg))}</option>`).join('');
  $('scopeInfo').textContent = $('rollOnly').checked
    ? `${model.size} of ${roll.size} listed students have results`
    : records.length ? `All ${model.size} students` : '';
  if (!keepCredits) renderCredits();
  renderFilter();
  analyse();
  renderStudent();
}

document.addEventListener('DOMContentLoaded', () => {
  const on = (id, ev, fn) => $(id).addEventListener(ev, fn);
  const showTab = id => {
    document.querySelectorAll('.main-tab').forEach(b => b.classList.toggle('active', b.dataset.tab === id));
    document.querySelectorAll('.tab-panel').forEach(p => p.classList.toggle('active', p.id === id));
  };
  document.querySelectorAll('.main-tab').forEach(b => b.addEventListener('click', () => showTab(b.dataset.tab)));
  ['pdfInput', 'pdfSingle'].forEach(id => on(id, 'change', e => loadPdfs(e.target.files)));
  on('clearData', 'click', () => { records = []; $('pdfInput').value = $('pdfSingle').value = ''; setStatus('uploadStatus', ''); refresh(); });
  on('rollInput', 'change', e => loadRoll(e.target.files[0]));
  on('clearRoll', 'click', () => { roll = new Map(); rollMeta = { className: '', advisor: '' }; $('rollInput').value = ''; setStatus('rollStatus', ''); refresh(); });
  on('rollOnly', 'change', () => refresh());

  on('creditExport', 'click', () => saveSheets('KTU_course_credits.xlsx', {
    Credits: [['Code', 'Course name', 'Semester', 'Credits'], ...courseList().map(([c, x]) => [c, x.name, x.sem, creditOf(c) ?? ''])]
  }));
  on('creditBody', 'change', e => {
    const code = e.target.dataset.code, v = e.target.value;
    if (v === '' || !(Number(v) >= 0)) delete credits[code]; else credits[code] = Number(v);
    saveCredits();
    refresh({ keepCredits: true });
  });

  ['fExam', 'fDept', 'fBatch', 'fEntry', 'fStatus'].forEach(id => on(id, 'change', renderFilter));
  ['fReg', 'fCourse'].forEach(id => on(id, 'input', renderFilter));
  on('resetFilters', 'click', () => {
    ['fExam', 'fDept', 'fBatch', 'fEntry', 'fStatus', 'fReg', 'fCourse'].forEach(id => { $(id).value = ''; });
    bucket = null;
    renderFilter();
  });
  on('buckets', 'click', e => {
    const b = e.target.closest('[data-b]');
    if (!b) return;
    bucket = bucket === Number(b.dataset.b) ? null : Number(b.dataset.b);
    renderFilter();
  });
  on('bucketPanel', 'click', e => {
    const b = e.target.closest('[data-reg]');
    if (!b) return;
    $('lookup').value = b.dataset.reg;
    renderStudent();
    showTab('tab-student');
  });
  on('xlsxRows', 'click', () => {
    const rows = filteredRows();
    if (!rows.length) return alert('No records to export.');
    saveSheets('KTU_SAMARTH_Results.xlsx', { 'KTU Results': [ROW_HEAD, ...rows.map(rowArray)] });
  });
  on('pdfRows', 'click', () => {
    const rows = filteredRows();
    if (!rows.length) return alert('No records to export.');
    const doc = newDoc();
    doc.text('KTU SAMARTH - Filtered Result Report', 14, 15);
    doc.autoTable({ startY: 22, styles: { fontSize: 7 }, head: [ROW_HEAD], body: rows.map(rowArray) });
    pageNumbers(doc);
    doc.save('KTU_SAMARTH_Results.pdf');
  });

  ['aView', 'aExam'].forEach(id => on(id, 'change', analyse));
  on('xlsxAnalysis', 'click', () => {
    if (analysisRows.length < 2) return alert('Nothing to export.');
    saveSheets('KTU_pass_analysis.xlsx', { Analysis: analysisRows });
  });

  on('lookupBtn', 'click', () => renderStudent());
  on('lookup', 'keydown', e => { if (e.key === 'Enter') renderStudent(); });
  on('student', 'click', e => { if (e.target.dataset.sem) renderStudent(e.target.dataset.sem); });
  on('cardBtn', 'click', () => {
    const s = findStudent();
    if (!s) return setStatus('lookupStatus', 'Enter a student first.', true);
    const doc = newDoc();
    drawCard(doc, s);
    pageNumbers(doc);
    doc.save(`Report_${s.reg}.pdf`);
  });

  on('allCards', 'click', () => withStudents(d => {
    const doc = newDoc();
    d.students.forEach((s, i) => { if (i) doc.addPage(); drawCard(doc, s); });
    pageNumbers(doc);
    doc.save('KTU_report_cards.pdf');
  }));
  on('advisorPdf', 'click', () => withStudents(d => {
    const doc = newDoc();
    doc.text('Class Advisor Summary', 14, 15);
    doc.autoTable({ startY: 20, theme: 'plain', styles: { fontSize: 9 }, body: d.summary });
    doc.autoTable({ startY: doc.lastAutoTable.finalY + 6, styles: { fontSize: 8 }, head: [d.head], body: d.list });
    doc.addPage();
    doc.text('Subject-wise pass percentage', 14, 15);
    doc.autoTable({ startY: 20, styles: { fontSize: 8 }, head: [d.subjectHead], body: d.subjects });
    pageNumbers(doc);
    doc.save('KTU_advisor_summary.pdf');
  }));
  on('advisorXlsx', 'click', () => withStudents(d => saveSheets('KTU_advisor_summary.xlsx', {
    Summary: d.summary, Students: [d.head, ...d.list], Subjects: [d.subjectHead, ...d.subjects]
  })));

  refresh();
  loadCreditFile();
});
