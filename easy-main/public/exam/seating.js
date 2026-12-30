(function () {
  let importedStudents = []; // { ktuId, subject }
  let importedRooms = [];    // { roomNo, rows, cols }
  let currentAllocations = [];
  let currentSummary = [];

  const STORE_KEY = 'samarth-seating';
  const $ = id => document.getElementById(id);
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const subjectKey = s => s.subject.trim().toLowerCase();

  // Lists are kept in this browser only; nothing is sent to the server.
  function saveSeatingData() {
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify({ students: importedStudents, rooms: importedRooms }));
    } catch (e) { /* storage unavailable: the lists last until the page is closed */ }
  }

  function showCounts() {
    const seats = importedRooms.reduce((sum, rm) => sum + rm.rows * rm.cols, 0);
    $('studentImportCount').textContent = `${importedStudents.length} students loaded`;
    $('roomImportCount').textContent = importedRooms.length
      ? `${importedRooms.length} classrooms (${seats} seats)`
      : '0 classrooms loaded';
  }

  function showStatus(message, color = '#b91c1c') {
    $('seatStatusMsg').style.color = color;
    $('seatStatusMsg').textContent = message;
  }

  // A new list makes the plan on screen out of date.
  function clearPlan() {
    currentAllocations = [];
    currentSummary = [];
    $('seatingRoomsContainer').innerHTML = '';
    $('seatSearchResult').textContent = '';
  }

  // Excel allows 31 characters, no : \ / ? * [ ], and no repeated sheet names.
  function sheetName(wb, name) {
    const base = String(name).replace(/[\\/?*[\]:]/g, '-').slice(0, 31) || 'Room';
    const used = new Set(wb.SheetNames.map(s => s.toLowerCase()));
    let out = base;
    for (let n = 2; used.has(out.toLowerCase()); n++) out = `${base.slice(0, 27)} ${n}`;
    return out;
  }

  function pickField(row, candidates, fallbackIndex = 0) {
    const keys = Object.keys(row);
    for (const cand of candidates) {
      const found = keys.find(k => k.toLowerCase().replace(/[^a-z0-9]/g, '') === cand);
      if (found && String(row[found]).trim() !== '') return String(row[found]).trim();
    }
    const vals = Object.values(row);
    return vals[fallbackIndex] !== undefined ? String(vals[fallbackIndex]).trim() : '';
  }

  function compareNatural(a, b) {
    return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
  }

  async function readSheetsFromFiles(fileList) {
    const allRows = [];
    for (const file of fileList) {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer);
      wb.SheetNames.forEach(sheetName => {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: '' });
        allRows.push(...rows);
      });
    }
    return allRows;
  }

  function loadSavedSeatingData() {
    try {
      const saved = JSON.parse(localStorage.getItem(STORE_KEY)) || {};
      if (Array.isArray(saved.students)) importedStudents = saved.students;
      if (Array.isArray(saved.rooms)) importedRooms = saved.rooms;
    } catch (e) { /* nothing usable saved */ }
    showCounts();
  }

  // 1. Import Student Details (KTU ID, Subject Name)
  $('seatStudentFile').addEventListener('change', async (e) => {
    if (!e.target.files.length) return;
    try {
      const rows = await readSheetsFromFiles(e.target.files);
      const parsed = rows.map(r => ({
        ktuId: pickField(r, ['ktuid', 'kturegno', 'uniregno', 'registerno', 'regno', 'studentid'], 0).toUpperCase(),
        subject: pickField(r, ['subjectname', 'subject', 'course', 'coursename', 'coursecode'], 1) || 'General'
      })).filter(s => s.ktuId);
      if (!parsed.length) return showStatus('No students found in that file. Compare it with the sample student sheet.');

      const unique = new Map();
      parsed.forEach(s => { if (!unique.has(s.ktuId)) unique.set(s.ktuId, s); });
      importedStudents = [...unique.values()];
      clearPlan();
      saveSeatingData();
      showCounts();
      const repeated = parsed.length - unique.size;
      showStatus(repeated ? `${repeated} repeated KTU ID row(s) skipped; the first row for each student was used.` : '', '#b45309');
    } catch (err) {
      showStatus(`Could not read the student file: ${err.message}`);
    }
  });

  // 2. Import Classroom Details (Classroom No, Rows, Columns)
  $('seatRoomFile').addEventListener('change', async (e) => {
    if (!e.target.files.length) return;
    try {
      const rows = await readSheetsFromFiles(e.target.files);
      const parsed = rows.map(r => ({
        roomNo: pickField(r, ['classroomno', 'classroom', 'roomno', 'room', 'hallno', 'hall'], 0),
        rows: Math.floor(Number(pickField(r, ['rows', 'row', 'noofrows'], 1))),
        cols: Math.floor(Number(pickField(r, ['columns', 'column', 'cols', 'col', 'noofcolumns'], 2)))
      })).filter(rm => rm.roomNo && rm.rows > 0 && rm.cols > 0 && rm.rows <= 100 && rm.cols <= 100);
      if (!parsed.length) return showStatus('No classrooms found in that file. Compare it with the sample classroom sheet.');

      const unique = new Map();
      parsed.forEach(rm => { if (!unique.has(rm.roomNo)) unique.set(rm.roomNo, rm); });
      importedRooms = [...unique.values()].sort((a, b) => compareNatural(a.roomNo, b.roomNo));
      clearPlan();
      saveSeatingData();
      showCounts();
      const repeated = parsed.length - unique.size;
      showStatus(repeated ? `${repeated} repeated classroom row(s) skipped.` : '', '#b45309');
    } catch (err) {
      showStatus(`Could not read the classroom file: ${err.message}`);
    }
  });

  // Sample Templates
  document.getElementById('downloadStudentTplBtn').addEventListener('click', () => {
    const wb = XLSX.utils.book_new();
    const sample = [
      { 'KTU ID': 'KSD23CS001', 'Subject Name': 'Data Structures' },
      { 'KTU ID': 'KSD23CS002', 'Subject Name': 'Data Structures' },
      { 'KTU ID': 'KSD23EC001', 'Subject Name': 'Signals and Systems' },
      { 'KTU ID': 'KSD23EC002', 'Subject Name': 'Signals and Systems' },
      { 'KTU ID': 'KSD23ME001', 'Subject Name': 'Thermodynamics' },
      { 'KTU ID': 'KSD23ME002', 'Subject Name': 'Thermodynamics' }
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sample), 'Students');
    XLSX.writeFile(wb, 'Student_Details_Template.xlsx');
  });

  document.getElementById('downloadRoomTplBtn').addEventListener('click', () => {
    const wb = XLSX.utils.book_new();
    const sample = [
      { 'Classroom No': 'LH-101', 'Rows': 5, 'Columns': 6 },
      { 'Classroom No': 'LH-102', 'Rows': 5, 'Columns': 6 },
      { 'Classroom No': 'LH-103', 'Rows': 4, 'Columns': 6 }
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sample), 'Classrooms');
    XLSX.writeFile(wb, 'Classroom_Details_Template.xlsx');
  });

  // Clear Imported & Saved Data
  $('clearSeatingImportsBtn').addEventListener('click', () => {
    try { localStorage.removeItem(STORE_KEY); } catch (e) { /* storage unavailable */ }
    importedStudents = [];
    importedRooms = [];
    clearPlan();
    $('seatStudentFile').value = '';
    $('seatRoomFile').value = '';
    showCounts();
    showStatus('Cleared students and classrooms.', '#475569');
  });

  // Build subject queues sorted ascending by KTU ID (largest subject first)
  function buildSubjectQueues(students) {
    const map = {};
    students.forEach(s => {
      const key = s.subject.trim().toLowerCase();
      if (!map[key]) map[key] = [];
      map[key].push(s);
    });
    const buckets = Object.values(map);
    buckets.forEach(list => list.sort((a, b) => compareNatural(a.ktuId, b.ktuId)));
    return buckets.sort((a, b) => b.length - a.length);
  }

  // Picks the next two bench partners. It keeps to the same two subjects so columns stay tidy,
  // but brings in the largest remaining subject as soon as waiting would force a clash later.
  function nextPair(queues, last) {
    const active = queues.filter(q => q.length).sort((a, b) => b.length - a.length);
    if (!active.length) return [];
    const remaining = active.reduce((n, q) => n + q.length, 0);
    let left = active.find(q => q === last.left) || active.find(q => q !== last.right) || active[0];
    let right = active.find(q => q === last.right && q !== left) || active.find(q => q !== left);
    const urgent = active[0];
    if (urgent !== left && urgent !== right && urgent.length > Math.ceil((remaining - 2) / 2)) {
      if (left.length >= (right ? right.length : 0)) right = urgent; else left = urgent;
    }
    last.left = left;
    last.right = right;
    return [left, right];
  }

  const largestQueue = queues => queues.reduce((m, q) => (q.length > m.length ? q : m), queues[0]);

  function buildFlatInterleaved(students) {
    const queues = buildSubjectQueues(students);
    const out = [];
    let added = true;
    while (added) {
      added = false;
      for (const q of queues) {
        if (q.length) {
          out.push(q.shift());
          added = true;
        }
      }
    }
    return out;
  }

  function buildNoticeBoardSummary(allocations) {
    const grouped = new Map();
    allocations.forEach(row => {
      if (row['KTU ID'] === 'EMPTY') return;
      const room = row['Classroom No'];
      const subj = row['Subject Name'] || 'General';
      const key = `${room}|||${subj}`;
      if (!grouped.has(key)) {
        grouped.set(key, { room, subj, ids: [] });
      }
      grouped.get(key).ids.push(row['KTU ID']);
    });

    const summary = [];
    grouped.forEach(({ room, subj, ids }) => {
      const sorted = [...ids].sort(compareNatural);
      summary.push({
        'Classroom No': room,
        'Subject Name': subj,
        'KTU ID Range': sorted.length === 1 ? sorted[0] : `${sorted[0]} – ${sorted[sorted.length - 1]}`,
        'Count': sorted.length
      });
    });
    return summary.sort((a, b) => compareNatural(a['Classroom No'], b['Classroom No']));
  }

  // 3. Generate Seating Plan
  document.getElementById('generateSeatingBtn').addEventListener('click', () => {
    const statusEl = document.getElementById('seatStatusMsg');
    if (!importedStudents.length || !importedRooms.length) {
      statusEl.style.color = '#b91c1c';
      statusEl.textContent = 'Please import both Student Details and Classroom Details first.';
      return;
    }

    const sortedRooms = [...importedRooms].sort((a, b) => compareNatural(a.roomNo, b.roomNo));
    const mode = document.getElementById('seatFillMode')?.value || 'col-bench2';
    const totalSeats = sortedRooms.reduce((sum, r) => sum + r.rows * r.cols, 0);
    const container = document.getElementById('seatingRoomsContainer');
    container.innerHTML = '';
    currentAllocations = [];
    currentSummary = [];

    const queues = buildSubjectQueues(importedStudents);
    const flatQueue = buildFlatInterleaved(importedStudents);
    let flatCursor = 0;
    let placedCount = 0;
    let benchConflicts = 0;
    let spareSeats = Math.max(0, totalSeats - importedStudents.length);
    const lastPair = {};

    sortedRooms.forEach(room => {
      const matrix = Array.from({ length: room.rows }, () => Array(room.cols).fill(null));

      if (mode === 'row-wise') {
        for (let r = 0; r < room.rows; r++) {
          for (let c = 0; c < room.cols; c++) {
            const st = flatQueue[flatCursor++];
            if (st) { matrix[r][c] = st; placedCount++; }
          }
        }
      } else if (mode === 'col-strict') {
        for (let c = 0; c < room.cols; c++) {
          for (let r = 0; r < room.rows; r++) {
            const st = flatQueue[flatCursor++];
            if (st) { matrix[r][c] = st; placedCount++; }
          }
        }
      } else {
        for (let c = 0; c < room.cols; c += 2) {
          for (let r = 0; r < room.rows; r++) {
            if (!queues.some(q => q.length)) break;
            if (c + 1 >= room.cols) {
              matrix[r][c] = largestQueue(queues).shift();
              placedCount++;
              continue;
            }
            const [left, right] = nextPair(queues, lastPair);
            matrix[r][c] = left.shift();
            placedCount++;
            if (right) {
              matrix[r][c + 1] = right.shift();
              placedCount++;
            } else if (left.length) {
              // One subject left: leave the partner seat empty while there are spare seats.
              if (spareSeats > 0) spareSeats--;
              else { matrix[r][c + 1] = left.shift(); placedCount++; }
            }
          }
        }
      }

      // Count clashes from the finished room, whichever rule was used.
      matrix.forEach(row => {
        for (let c = 0; c + 1 < room.cols; c += 2) {
          if (row[c] && row[c + 1] && subjectKey(row[c]) === subjectKey(row[c + 1])) benchConflicts++;
        }
      });

      const card = document.createElement('div');
      card.className = 'seat-room-card';

      const grid = document.createElement('div');
      grid.className = 'seat-grid';
      grid.style.setProperty('--cols', room.cols);

      let occupied = 0;
      for (let r = 0; r < room.rows; r++) {
        for (let c = 0; c < room.cols; c++) {
          const st = matrix[r][c];
          if (st) occupied++;

          const benchNum = Math.floor(c / 2) + 1;
          const side = room.cols >= 2 ? (c % 2 === 0 ? 'L' : 'R') : '';
          const benchLabel = side ? `B${benchNum}-${side}` : `R${r + 1}-C${c + 1}`;
          const seatCode = `R${r + 1}-C${c + 1}`;

          currentAllocations.push({
            'Classroom No': room.roomNo,
            'Bench': benchLabel,
            'Seat': seatCode,
            'Row': r + 1,
            'Column': c + 1,
            'KTU ID': st ? st.ktuId : 'EMPTY',
            'Subject Name': st ? st.subject : ''
          });

          const cell = document.createElement('div');
          cell.className = st ? 'seat-cell' : 'seat-cell empty';
          cell.dataset.ktuid = st ? st.ktuId.toLowerCase() : '';
          cell.dataset.room = room.roomNo;
          cell.dataset.seat = `${benchLabel} (${seatCode})`;
          cell.innerHTML = `<strong>${benchLabel} · ${seatCode}</strong><div>${st ? esc(st.ktuId) : 'EMPTY'}</div>${st ? `<small>${esc(st.subject)}</small>` : ''}`;
          grid.appendChild(cell);
        }
      }

      const header = document.createElement('div');
      header.className = 'seat-room-header';
      header.innerHTML = `<h3>Classroom: ${esc(room.roomNo)} (${room.rows} × ${room.cols})</h3><span>Occupied: <strong>${occupied} / ${room.rows * room.cols}</strong></span>`;
      card.appendChild(header);
      card.appendChild(grid);
      container.appendChild(card);
    });

    currentSummary = buildNoticeBoardSummary(currentAllocations);

    const unallocated = importedStudents.length - placedCount;
    if (unallocated > 0) {
      statusEl.style.color = '#b91c1c';
      statusEl.textContent = `Shortfall: ${unallocated} students unallocated (${importedStudents.length} students, ${totalSeats} seats).`;
    } else if (benchConflicts > 0) {
      statusEl.style.color = '#b45309';
      statusEl.textContent = `Allocated all ${placedCount} students (rooms & KTU IDs sorted), but ${benchConflicts} bench(es) shared a subject.`;
    } else {
      statusEl.style.color = '#15803d';
      statusEl.textContent = `Allocated all ${placedCount} students (rooms & KTU IDs sorted) with 0 same-subject bench conflicts.`;
    }
  });

  // 4. Student Seat Lookup by KTU ID
  document.getElementById('seatSearchInput').addEventListener('input', (e) => {
    const q = e.target.value.trim().toLowerCase();
    const out = document.getElementById('seatSearchResult');
    let matchText = '';
    document.querySelectorAll('.seat-cell').forEach(cell => {
      const hit = q && cell.dataset.ktuid.includes(q);
      cell.classList.toggle('highlight', Boolean(hit));
      if (hit && !matchText) {
        matchText = `${cell.dataset.ktuid.toUpperCase()} → ${cell.dataset.room} (${cell.dataset.seat})`;
      }
    });
    out.textContent = q ? (matchText || 'No matching KTU ID found') : '';
  });

  // Print Notice Board
  document.getElementById('printSeatBoardBtn').addEventListener('click', () => {
    if (!currentAllocations.length) return alert('Generate a seating plan first.');
    window.print();
  });

  // 5. Export Seating Excel
  document.getElementById('exportSeatExcelBtn').addEventListener('click', () => {
    if (!currentAllocations.length) return alert('Generate a seating plan first.');
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(currentSummary), 'Notice_Board_Summary');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(currentAllocations), 'All_Rooms');
    const rooms = [...new Set(currentAllocations.map(a => a['Classroom No']))];
    rooms.forEach(roomNo => {
      const roomData = currentAllocations.filter(a => a['Classroom No'] === roomNo);
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(roomData), sheetName(wb, roomNo));
    });
    XLSX.writeFile(wb, 'KTU_Exam_Seating_Plan.xlsx');
  });

  // 6. Export Door & Room PDF
  document.getElementById('exportSeatPdfBtn').addEventListener('click', () => {
    if (!currentAllocations.length) return alert('Generate a seating plan first.');
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF();
    const title = document.getElementById('seatExamTitle').value || 'Exam Seating Plan';

    doc.setFontSize(14);
    doc.text(title, 14, 15);
    doc.setFontSize(11);
    doc.text('Notice-Board Seating Summary', 14, 23);

    doc.autoTable({
      startY: 28,
      head: [['Classroom No', 'Subject Name', 'KTU ID Range', 'Count']],
      body: currentSummary.map(s => [s['Classroom No'], s['Subject Name'], s['KTU ID Range'], String(s['Count'])]),
      styles: { fontSize: 9 }
    });

    const rooms = [...new Set(currentAllocations.map(a => a['Classroom No']))];
    rooms.forEach(roomNo => {
      doc.addPage();
      doc.setFontSize(14);
      doc.text(title, 14, 15);
      doc.setFontSize(11);
      doc.text(`Classroom No: ${roomNo}`, 14, 23);

      const rows = currentAllocations
        .filter(a => a['Classroom No'] === roomNo && a['KTU ID'] !== 'EMPTY')
        .map(a => [a['Bench'], a['Seat'], a['KTU ID'], a['Subject Name'], '']);

      doc.autoTable({
        startY: 28,
        head: [['Bench', 'Seat', 'KTU ID', 'Subject Name', 'Signature']],
        body: rows,
        styles: { fontSize: 9 }
      });
    });

    doc.save('KTU_Exam_Seating_Charts.pdf');
  });

  loadSavedSeatingData();
})();
