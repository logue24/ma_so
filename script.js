(() => {
  'use strict';

  const DATA_URL = 'data.xlsx';

  const els = {
    input: document.getElementById('searchInput'),
    clearBtn: document.getElementById('clearBtn'),
    searchBtn: document.getElementById('searchBtn'),
    statusBox: document.getElementById('statusBox'),
    resultPanel: document.getElementById('resultPanel'),
    resultList: document.getElementById('resultList'),
    loadingOverlay: document.getElementById('loadingOverlay'),
    loadingText: document.querySelector('#loadingOverlay p'),
    year: document.getElementById('year'),
  };

  let lookup = new Map();

  // Bản quyền — năm tự động cập nhật theo năm hiện tại
  els.year.textContent = new Date().getFullYear();

  // ----- Chống sao chép nội dung (âm thầm, không cần hiển thị thông báo) -----
  const block = (e) => e.preventDefault();
  document.addEventListener('copy', block);
  document.addEventListener('cut', block);
  document.addEventListener('contextmenu', block);
  document.addEventListener('dragstart', block);
  document.addEventListener('selectstart', (e) => {
    if (e.target === els.input) return;
    e.preventDefault();
  });
  // Vẫn cho phép thao tác bình thường (copy/paste/chuột phải) trong ô nhập liệu
  ['copy', 'cut', 'contextmenu'].forEach((evt) => {
    els.input.addEventListener(evt, (e) => e.stopPropagation());
  });

  function normalize(value) {
    return String(value ?? '')
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/\s+/g, ' ');
  }

  function isKeyHeader(header) {
    const h = normalize(header);
    return h.includes('ma so') || h === 'ma' || h.includes('code') || h.includes('id');
  }

  function isDateHeader(header) {
    const h = normalize(header);
    return h.includes('ngay') || h.includes('date');
  }

  function excelSerialToDate(serial) {
    // Quy đổi số serial ngày của Excel (gốc 1899-12-30) sang mốc UTC chuẩn,
    // rồi tách lấy đúng năm/tháng/ngày lịch — không lệch múi giờ.
    const utcMs = Math.round((serial - 25569) * 86400000);
    const d = new Date(utcMs);
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
  }

  function formatDate(date) {
    const d = String(date.getDate()).padStart(2, '0');
    const m = String(date.getMonth() + 1).padStart(2, '0');
    const y = date.getFullYear();
    return `${d}/${m}/${y}`;
  }

  function formatValue(label, value) {
    if (value instanceof Date) {
      return formatDate(value);
    }
    if (isDateHeader(label) && typeof value === 'number' && value > 0) {
      return formatDate(excelSerialToDate(value));
    }
    return value === '' ? '—' : value;
  }

  async function loadData() {
    try {
      const res = await fetch(DATA_URL, { cache: 'no-store' });
      if (!res.ok) throw new Error('HTTP ' + res.status);

      const buffer = await res.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });

      if (!rows.length) throw new Error('Sheet trống');

      const headers = Object.keys(rows[0]);
      const keyField = headers.find(isKeyHeader) || headers[0];

      lookup = new Map();
      for (const row of rows) {
        const key = normalize(row[keyField]);
        if (key) lookup.set(key, row);
      }

      els.loadingOverlay.classList.add('hidden');
      els.input.disabled = false;
      els.searchBtn.disabled = false;
      els.input.focus();
    } catch (err) {
      els.loadingText.textContent = 'Không tải được dữ liệu. Kiểm tra file "data.xlsx" đã được tải lên cùng thư mục chưa.';
      els.loadingOverlay.classList.add('error');
    }
  }

  function showStatus(message, type) {
    els.statusBox.textContent = message;
    els.statusBox.className = 'status-box ' + type;
    els.statusBox.hidden = false;
  }
  function hideStatus() {
    els.statusBox.hidden = true;
  }
  function hideResult() {
    els.resultPanel.classList.remove('show');
    els.resultPanel.hidden = true;
  }

  function renderResult(row) {
    els.resultList.innerHTML = '';
    Object.entries(row).forEach(([label, value]) => {
      const rowEl = document.createElement('div');
      rowEl.className = 'result-row';

      const labelEl = document.createElement('span');
      labelEl.className = 'result-label';
      labelEl.textContent = label;

      const valueEl = document.createElement('span');
      valueEl.className = 'result-value';
      valueEl.textContent = formatValue(label, value);

      rowEl.append(labelEl, valueEl);
      els.resultList.appendChild(rowEl);
    });

    els.resultPanel.hidden = false;
    requestAnimationFrame(() => {
      els.resultPanel.classList.add('show');
      els.resultPanel.scrollIntoView({ behavior: 'smooth', block: 'center' });
    });
  }

  function search() {
    hideStatus();
    hideResult();

    const raw = els.input.value.trim();
    if (!raw) {
      showStatus('Vui lòng nhập mã số cần tra cứu.', 'warn');
      return;
    }

    const row = lookup.get(normalize(raw));
    if (row) {
      renderResult(row);
    } else {
      showStatus('Không tìm thấy mã số "' + raw + '".', 'error');
    }
  }

  els.searchBtn.addEventListener('click', search);
  els.input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') search();
  });
  els.input.addEventListener('input', () => {
    els.clearBtn.hidden = els.input.value.length === 0;
  });
  els.clearBtn.addEventListener('click', () => {
    els.input.value = '';
    els.clearBtn.hidden = true;
    hideStatus();
    hideResult();
    els.input.focus();
  });

  loadData();
})();
