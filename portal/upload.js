// Replace with your Supabase Project URL and Publishable/anon key
const SUPABASE_URL = 'YOUR_SUPABASE_URL';
const SUPABASE_ANON_KEY = 'YOUR_SUPABASE_ANON_KEY';

const db = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);
pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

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

  // 1. Exam Name
  const examMatch = cleanP1.match(
    /(B\.?\s*Tech|M\.?\s*Tech|B\.?\s*Arch|MCA)\s+S[1-8]\s*\([^)]+\)\s*Exam\s+[A-Za-z]+\s+\d{4}(?:\s*\([^)]+\))*/i
  );
  const examName = examMatch
    ? examMatch[0].trim()
    : file.name.replace(/\.pdf$/i, '').replace(/[_-]+/g, ' ').trim();

  // 2. Semester, Scheme, Exam Centre, Generated Date
  const semMatch = examName.match(/\b(S[1-8])\b/i);
  const semester = semMatch ? semMatch[1].toUpperCase() : null;

  const schemeMatch = cleanP1.match(/\((\d{4})\s*Scheme\)/i);
  const scheme = schemeMatch ? schemeMatch[1] : '2019';

  const centreMatch = cleanP1.match(/Exam Centre:\s*(.+?)(?=\s+(?:B\.?\s*Tech|M\.?\s*Tech|B\.?\s*Arch|MCA)\s+S[1-8])/i);
  const examCentre = centreMatch ? centreMatch[1].trim() : null;

  const genMatch = cleanP1.match(/Generated on\s+([\d/]+\s+[\d:]+\s*(?:AM|PM)?)/i);
  const generatedOn = genMatch ? genMatch[1].trim() : null;

  // 3. Course Code -> Course Name mapping
  const courseMap = {};
  const courseTableRegex = /\b([A-Z]{2,4}\d{3})\s+([A-Z][A-Z0-9\s&.,()/-]{3,80}?)(?=\s+(?:[A-Z]{2,4}\d{3}\s+[A-Z]|Register No\b|\bL?[A-Z]{3}\d{2}[A-Z]{2}\d{3}\b))/g;
  for (const cm of cleanAll.matchAll(courseTableRegex)) {
    const code = cm[1].toUpperCase();
    const name = cm[2].replace(/\s+/g, ' ').trim();
    if (!courseMap[code] && !name.includes('(')) {
      courseMap[code] = name;
    }
  }

  // 4. Regular (KSD...) & Lateral Entry (LKSD...) register numbers & grades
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
  } catch (err) {
    console.error(err);
    statusEl.textContent = `Error: ${err.message}`;
  }
});
