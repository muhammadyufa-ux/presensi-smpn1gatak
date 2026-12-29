const API_URL = 'https://script.google.com/macros/s/AKfycbzDzC7nXhXlWLVNJxFdnMF01FVWsOVR-jvI4yNeNgduZmZae8rZFu946vh9O2MKrlSWIg/exec';

const state = {
  classes: [],
  teachers: [],
  holidays: new Map(),
  rows: [],
  filterAlpaOnly: false,
  alpaCounts: {},
  lastMatrix: null
};

const els = {
  kelasSelect: document.getElementById('kelasSelect'),
  tanggalInput: document.getElementById('tanggalInput'),
  guruSelect: document.getElementById('guruSelect'),
  searchInput: document.getElementById('searchInput'),
  studentList: document.getElementById('studentList'),
  summaryText: document.getElementById('summaryText'),
  statusBanner: document.getElementById('statusBanner'),
  btnAllPresent: document.getElementById('btnAllPresent'),
  btnFilterAlpa: document.getElementById('btnFilterAlpa'),
  btnExportCsv: document.getElementById('btnExportCsv'),
  btnPrintMatrix: document.getElementById('btnPrintMatrix'),
  printArea: document.getElementById('printArea'),
  btnSave: document.getElementById('btnSave'),
  pinModal: document.getElementById('pinModal'),
  pinModalDesc: document.getElementById('pinModalDesc'),
  pinInput: document.getElementById('pinInput'),
  btnCancelPin: document.getElementById('btnCancelPin'),
  btnConfirmPin: document.getElementById('btnConfirmPin')
};

function todayISO() {
  const now = new Date();
  const offset = now.getTimezoneOffset() * 60000;
  return new Date(now - offset).toISOString().slice(0, 10);
}

function showBanner(msg, type = 'info') {
  if (!msg) {
    els.statusBanner.className = 'banner';
    els.statusBanner.textContent = '';
    return;
  }
  els.statusBanner.className = `banner ${type}`;
  els.statusBanner.textContent = msg;
}

async function apiGet(params = {}) {
  const url = new URL(API_URL);
  Object.entries(params).forEach(([k, v]) => url.searchParams.set(k, v));
  const res = await fetch(url.toString(), { method: 'GET' });
  if (!res.ok) throw new Error(`HTTP ${res.status}`);
  return res.json();
}

async function apiPost(body) {
  const res = await fetch(API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(body)
  });
  if (!res.ok) throw new Error(`HTTP ${res.status}`);
  return res.json();
}

async function loadBootstrap() {
  els.tanggalInput.value = todayISO();
  try {
    const data = await apiGet({ action: 'bootstrap' });
    if (!data.ok) throw new Error(data.message || 'Gagal memuat bootstrap');

    state.classes = data.classes || [];
    state.teachers = data.teachers || [];
    (data.holidays || []).forEach(h => state.holidays.set(h.date, h.label));

    els.kelasSelect.innerHTML = state.classes
      .map(c => `<option value="${c}">${c}</option>`)
      .join('');

    els.guruSelect.innerHTML = state.teachers
      .map(t => `<option value="${t.nama}">${t.nama} (${t.role || 'guru'})</option>`)
      .join('');

    await loadAttendance();
  } catch (err) {
    showBanner(`Gagal terhubung ke API: ${err.message}`, 'err');
    els.studentList.innerHTML = '<p style="color:#991b1b;text-align:center;">Periksa API_URL dan izin Web App.</p>';
  }
}

async function loadAttendance() {
  const kelas = els.kelasSelect.value;
  const tanggal = els.tanggalInput.value;
  if (!kelas || !tanggal) return;

  state.alpaCounts = {};
  state.lastMatrix = null;
  els.studentList.innerHTML = '<p style="color:#64748b;text-align:center;">Memuat daftar siswa...</p>';
  try {
    const data = await apiGet({ action: 'attendance', kelas, tanggal });
    if (!data.ok) throw new Error(data.message || 'Gagal memuat presensi');

    state.rows = data.rows || [];

    if (data.isHoliday) {
      showBanner(`Tanggal libur: ${data.holidayLabel}`, 'warn');
    } else if (tanggal < todayISO()) {
      showBanner('Tanggal lampau: penyimpanan memerlukan PIN otorisasi (override).', 'warn');
    } else {
      showBanner('', 'info');
    }

    if (state.filterAlpaOnly) {
      await loadMonthlyMatrix();
    } else {
      renderStudents();
    }
  } catch (err) {
    showBanner(err.message, 'err');
  }
}

async function ensureMatrixLoaded() {
  const kelas = els.kelasSelect.value;
  const tanggal = els.tanggalInput.value;
  if (!kelas || !tanggal) return null;

  const bulan = tanggal.slice(0, 7);
  if (
    state.lastMatrix &&
    state.lastMatrix.kelas === kelas &&
    state.lastMatrix.bulan === bulan
  ) {
    return state.lastMatrix;
  }

  const res = await apiGet({ action: 'matrix', kelas, bulan, minAlpa: 3 });
  if (!res.ok) throw new Error(res.message || 'Gagal memuat matriks bulanan');

  state.lastMatrix = res;
  state.alpaCounts = res.alpaCounts || {};
  return res;
}

async function loadMonthlyMatrix() {
  try {
    const res = await ensureMatrixLoaded();
    if (!res) return;

    const totalFlagged = (res.flaggedNis || []).length;
    showBanner(
      `Rekap ${res.bulan}: ${totalFlagged} murid dengan Alpa ≥ 3 (hari efektif acuan: ${res.effectiveDays} hari).`,
      totalFlagged > 0 ? 'warn' : 'info'
    );
    renderStudents();
  } catch (err) {
    showBanner(`Gagal memuat rekap bulanan: ${err.message}`, 'err');
  }
}

function updateSummary() {
  const counts = { H: 0, S: 0, I: 0, A: 0 };
  state.rows.forEach(r => { if (counts[r.status] !== undefined) counts[r.status]++; });
  els.summaryText.textContent = `H: ${counts.H} • S: ${counts.S} • I: ${counts.I} • A: ${counts.A}`;
}

function renderStudents() {
  const q = els.searchInput.value.trim().toLowerCase();
  const filtered = state.rows.filter(r => {
    const matchText = !q || r.nama.toLowerCase().includes(q) || r.nis.toLowerCase().includes(q);
    if (!matchText) return false;
    if (state.filterAlpaOnly) {
      return r.status === 'A' || (state.alpaCounts[r.nis] || 0) >= 3;
    }
    return true;
  });

  if (filtered.length === 0) {
    els.studentList.innerHTML = '<p style="color:#64748b;text-align:center;">Tidak ada siswa yang sesuai filter.</p>';
    updateSummary();
    return;
  }

  els.studentList.innerHTML = filtered.map(r => {
    const alpaBulan = state.alpaCounts[r.nis] || 0;
    const alpaBadge = alpaBulan >= 3 ? ` • <strong>Alpa bln ini: ${alpaBulan}</strong>` : '';
    return `
      <div class="student-row" data-nis="${r.nis}">
        <div class="student-info">
          <div class="student-name">${r.nama}</div>
          <div class="student-meta">NIS ${r.nis}${r.lp ? ' • ' + r.lp : ''}${r.agama ? ' • ' + r.agama : ''}${alpaBadge}</div>
        </div>
        <div class="status-group">
          ${['H', 'S', 'I', 'A'].map(st => `
            <button type="button"
              class="status-btn ${st} ${r.status === st ? 'active' : ''}"
              data-status="${st}">${st}</button>
          `).join('')}
        </div>
      </div>
    `;
  }).join('');

  updateSummary();
}

async function submitAttendance(overrideDate = false, pin = '') {
  const payload = {
    action: 'saveAttendance',
    auth: { guru: els.guruSelect.value, pin },
    meta: {
      kelas: els.kelasSelect.value,
      tanggal: els.tanggalInput.value,
      overrideDate
    },
    items: state.rows.map(r => ({ nis: r.nis, status: r.status, catatan: r.catatan || '' }))
  };

  els.btnSave.disabled = true;
  els.btnSave.textContent = 'Menyimpan...';
  try {
    const res = await apiPost(payload);
    if (!res.ok) {
      if (res.code === 'AUTH_LOCKED' || res.code === 'AUTH_INVALID') {
        openPinModal(res.message);
        return;
      }
      throw new Error(res.message || 'Gagal menyimpan');
    }
    state.lastMatrix = null;
    closePinModal();
    showBanner(`${res.message} (${res.savedCount} murid)`, 'ok');
  } catch (err) {
    showBanner(`Gagal menyimpan: ${err.message}`, 'err');
  } finally {
    els.btnSave.disabled = false;
    els.btnSave.textContent = 'Simpan Presensi';
  }
}

function csvEscape(val) {
  const s = String(val ?? '');
  return /[",\n;]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

async function exportMatrixCsv() {
  try {
    const data = await ensureMatrixLoaded();
    if (!data) return;

    const dayHeaders = data.days.map(d => d.slice(8, 10));
    const header = ['NIS', 'Nama', 'L/P', 'Agama', ...dayHeaders, 'H', 'S', 'I', 'A'];

    const lines = [
      header.map(csvEscape).join(','),
      ...data.matrix.map(row => {
        const dailyCells = data.days.map(d => row.daily[d] || '');
        return [
          row.nis,
          row.nama,
          row.lp,
          row.agama,
          ...dailyCells,
          row.counts.H,
          row.counts.S,
          row.counts.I,
          row.counts.A
        ].map(csvEscape).join(',');
      })
    ];

    const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Rekap_Presensi_${data.kelas.replace(/\s+/g, '_')}_${data.bulan}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  } catch (err) {
    showBanner(`Gagal ekspor CSV: ${err.message}`, 'err');
  }
}

async function printMatrixReport() {
  try {
    const data = await ensureMatrixLoaded();
    if (!data) return;

    const dayHeaders = data.days.map(d => `<th>${d.slice(8, 10)}</th>`).join('');
    const bodyRows = data.matrix.map((row, idx) => {
      const flagged = row.counts.A >= (data.minAlpa || 3) ? 'flagged-row' : '';
      const cells = data.days.map(d => {
        const v = row.daily[d] || '';
        const cls = v === 'L' ? 'cell-L' : v === 'A' ? 'cell-A' : '';
        return `<td class="${cls}">${v}</td>`;
      }).join('');

      return `
        <tr class="${flagged}">
          <td>${idx + 1}</td>
          <td>${row.nis}</td>
          <td class="name-col">${row.nama}</td>
          <td>${row.lp}</td>
          ${cells}
          <td>${row.counts.H}</td>
          <td>${row.counts.S}</td>
          <td>${row.counts.I}</td>
          <td><strong>${row.counts.A}</strong></td>
        </tr>
      `;
    }).join('');

    els.printArea.innerHTML = `
      <div class="print-header">
        <h2>REKAP PRESENSI BULANAN — SMP NEGERI 1 GATAK</h2>
        <p>Kelas: <strong>${data.kelas}</strong> • Bulan: <strong>${data.bulan}</strong> • Hari Efektif Acuan: ${data.effectiveDays} hari</p>
      </div>
      <table class="matrix-table">
        <thead>
          <tr>
            <th>No</th>
            <th>NIS</th>
            <th>Nama</th>
            <th>L/P</th>
            ${dayHeaders}
            <th>H</th>
            <th>S</th>
            <th>I</th>
            <th>A</th>
          </tr>
        </thead>
        <tbody>${bodyRows}</tbody>
      </table>
    `;

    window.print();
  } catch (err) {
    showBanner(`Gagal menyiapkan cetakan: ${err.message}`, 'err');
  }
}

function openPinModal(msg) {
  els.pinModalDesc.textContent = msg || 'Masukkan PIN otorisasi untuk melanjutkan penyimpanan.';
  els.pinInput.value = '';
  els.pinModal.classList.add('open');
  els.pinInput.focus();
}

function closePinModal() {
  els.pinModal.classList.remove('open');
}

// Event Listeners
els.kelasSelect.addEventListener('change', loadAttendance);
els.tanggalInput.addEventListener('change', loadAttendance);
els.searchInput.addEventListener('input', renderStudents);

els.btnAllPresent.addEventListener('click', () => {
  state.rows.forEach(r => { r.status = 'H'; });
  renderStudents();
});

els.btnFilterAlpa.addEventListener('click', async () => {
  state.filterAlpaOnly = !state.filterAlpaOnly;
  els.btnFilterAlpa.classList.toggle('btn-primary', state.filterAlpaOnly);
  els.btnFilterAlpa.classList.toggle('btn-outline', !state.filterAlpaOnly);

  if (state.filterAlpaOnly) {
    await loadMonthlyMatrix();
  } else {
    showBanner('', 'info');
    renderStudents();
  }
});

els.btnExportCsv.addEventListener('click', exportMatrixCsv);
els.btnPrintMatrix.addEventListener('click', printMatrixReport);

els.studentList.addEventListener('click', (e) => {
  const btn = e.target.closest('.status-btn');
  if (!btn) return;
  const rowEl = btn.closest('.student-row');
  const nis = rowEl.dataset.nis;
  const nextStatus = btn.dataset.status;

  const target = state.rows.find(r => r.nis === nis);
  if (target) {
    target.status = nextStatus;
    rowEl.querySelectorAll('.status-btn').forEach(b => {
      b.classList.toggle('active', b.dataset.status === nextStatus);
    });
    updateSummary();
  }
});

els.btnSave.addEventListener('click', () => {
  const isPast = els.tanggalInput.value < todayISO();
  if (isPast) {
    openPinModal('Tanggal lampau terkunci. Masukkan PIN guru untuk override.');
  } else {
    submitAttendance(false, '');
  }
});

els.btnCancelPin.addEventListener('click', closePinModal);
els.btnConfirmPin.addEventListener('click', () => {
  const pin = els.pinInput.value.trim();
  if (!pin) return;
  submitAttendance(true, pin);
});

loadBootstrap();
