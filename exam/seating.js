(function () {
  let importedStudents = []; // { ktuId, subject }
  let importedRooms = [];    // { roomNo, rows, cols }
  let currentAllocations = [];
  let currentSummary = [];

  // Top-level Module Switcher
  document.querySelectorAll('#mainModuleNav .tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('#mainModuleNav .tab-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      const target = btn.dataset.module;
      document.getElementById('resultModule').style.display = target === 'resultModule' ? 'block' : 'none';
      document.getElementById('seatingModule').style.display = target === 'seatingModule' ? 'block' : 'none';
    });
  });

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

  // Load saved students & rooms from SQLite backend
  async function loadSavedSeatingData() {
    try {
      const res = await fetch('/api/seating/data', { credentials: 'same-origin' });
      if (!res.ok) return;
      const { students, rooms } = await res.json();
      importedStudents = Array.isArray(students) ? students : [];
      importedRooms = Array.isArray(rooms) ? rooms : [];
      importedRooms.sort((a, b) => compareNatural(a.roomNo, b.roomNo));

      const totalCap = importedRooms.reduce((sum, rm) => sum + rm.rows * rm.cols, 0);
      document.getElementById('studentImportCount').textContent = importedStudents.length
        ? `${importedStudents.length} students loaded (saved)`
        : '0 students loaded';
      document.getElementById('roomImportCount').textContent = importedRooms.length
        ? `${importedRooms.length} classrooms (${totalCap} seats, saved)`
        : '0 classrooms loaded';
    } catch {
      // Ignore if not logged in yet
    }
  }

  // 1. Import Student Details (KTU ID, Subject Name) & Save to Backend
  document.getElementById('seatStudentFile').addEventListener('change', async (e) => {
    const rows = await readSheetsFromFiles(e.target.files);
    const parsed = rows.map(r => ({
      ktuId: pickField(r, ['ktuid', 'kturegno', 'uniregno', 'registerno', 'regno', 'studentid'], 0),
      subject: pickField(r, ['subjectname', 'subject', 'course', 'coursename', 'coursecode'], 1) || 'General'
    })).filter(s => s.ktuId);

    if (!parsed.length) return;

    try {
      const res = await fetch('/api/seating/students', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        credentials: 'same-origin',
        body: JSON.stringify({ students: parsed })
      });
      if (res.ok) {
        await loadSavedSeatingData();
        return;
      }
    } catch {}

    importedStudents = parsed;
    document.getElementById('studentImportCount').textContent = `${importedStudents.length} students loaded`;
  });

  // 2. Import Classroom Details (Classroom No, Rows, Columns) & Save to Backend
  document.getElementById('seatRoomFile').addEventListener('change', async (e) => {
    const rows = await readSheetsFromFiles(e.target.files);
    const parsed = rows.map(r => ({
      roomNo: pickField(r, ['classroomno', 'classroom', 'roomno', 'room', 'hallno', 'hall'], 0),
      rows: Number(pickField(r, ['rows', 'row', 'noofrows'], 1)),
      cols: Number(pickField(r, ['columns', 'column', 'cols', 'col', 'noofcolumns'], 2))
    })).filter(rm => rm.roomNo && rm.rows > 0 && rm.cols > 0);

    if (!parsed.length) return;

    try {
      const res = await fetch('/api/seating/rooms', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        credentials: 'same-origin',
        body: JSON.stringify({ rooms: parsed })
      });
      if (res.ok) {
        await loadSavedSeatingData();
        return;
      }
    } catch {}

    importedRooms = parsed.sort((a, b) => compareNatural(a.roomNo, b.roomNo));
    const totalCap = importedRooms.reduce((sum, rm) => sum + rm.rows * rm.cols, 0);
    document.getElementById('roomImportCount').textContent = `${importedRooms.length} classrooms (${totalCap} seats)`;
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
  document.getElementById('clearSeatingImportsBtn').addEventListener('click', async () => {
    try {
      await fetch('/api/seating/data', { method: 'DELETE', credentials: 'same-origin' });
    } catch {}

    importedStudents = [];
    importedRooms = [];
    currentAllocations = [];
    currentSummary = [];
    document.getElementById('seatStudentFile').value = '';
    document.getElementById('seatRoomFile').value = '';
    document.getElementById('studentImportCount').textContent = '0 students loaded';
    document.getElementById('roomImportCount').textContent = '0 classrooms loaded';
    document.getElementById('seatStatusMsg').textContent = 'Cleared saved students and classrooms.';
    document.getElementById('seatingRoomsContainer').innerHTML = '';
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

  function popDifferentSubject(queues, forbiddenSubjects) {
    for (const q of queues) {
      if (!q.length) continue;
      const subj = q[0].subject.trim().toLowerCase();
      if (!forbiddenSubjects.has(subj)) return q.shift();
    }
    for (const q of queues) {
      if (q.length) return q.shift();
    }
    return null;
  }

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
          const hasPartner = c + 1 < room.cols;
          for (let r = 0; r < room.rows; r++) {
            const left = popDifferentSubject(queues, new Set());
            if (!left) continue;
            matrix[r][c] = left;
            placedCount++;

            if (hasPartner) {
              const forbidden = new Set([left.subject.trim().toLowerCase()]);
              const right = popDifferentSubject(queues, forbidden);
              if (right) {
                if (right.subject.trim().toLowerCase() === left.subject.trim().toLowerCase()) {
                  benchConflicts++;
                }
                matrix[r][c + 1] = right;
                placedCount++;
              }
            }
          }
        }
      }

      const card = document.createElement('div');
      card.className = 'seat-room-card';

      const grid = document.createElement('div');
      grid.className = 'seat-grid';
      grid.style.gridTemplateColumns = `repeat(${room.cols}, minmax(125px, 1fr))`;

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
          cell.innerHTML = `<strong>${benchLabel} · ${seatCode}</strong><div>${st ? st.ktuId : 'EMPTY'}</div>${st ? `<small>${st.subject}</small>` : ''}`;
          grid.appendChild(cell);
        }
      }

      const header = document.createElement('div');
      header.className = 'seat-room-header';
      header.innerHTML = `<h3>Classroom: ${room.roomNo} (${room.rows} × ${room.cols})</h3><span>Occupied: <strong>${occupied} / ${room.rows * room.cols}</strong></span>`;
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
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(roomData), roomNo.slice(0, 30));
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

  // Load saved records on initial page load and right after login
  loadSavedSeatingData();
  document.getElementById('loginForm')?.addEventListener('submit', () => {
    setTimeout(loadSavedSeatingData, 500);
  });
})();
