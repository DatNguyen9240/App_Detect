/**
 * MES/ERP Production Report Anomaly Detection Engine
 * Công cụ tự động phân tích & phát hiện lỗi dữ liệu báo công Excel
 * Thiết kế ĐỘNG 100% - Tự động học Routing quy trình công nghệ cho mọi đơn hàng / mã hàng khác nhau
 */

// State
let rawData = [];
let analyzedResults = {
  kpis: {
    totalRows: 0,
    totalDispatches: 0,
    criticalErrors: 0,
    warnings: 0,
    flawedDispatches: 0,
    integrityScore: 100
  },
  anomalies: [],
  dispatchMap: {},
  batchMap: {},
  workOrderMap: {},
  inferredRoutings: {},
  categoryCounts: {
    all: 0,
    bypass: 0,
    wip: 0,
    outsource: 0,
    duplicate: 0,
    quantity: 0,
    ticket: 0
  }
};

let currentFilter = 'all';
let currentSearch = '';
let currentSeverity = 'all';
let currentGd = 'all';

// DOM Elements
document.addEventListener('DOMContentLoaded', () => {
  initEventListeners();
});

function initEventListeners() {
  const dropzone = document.getElementById('dropzone');
  const fileInput = document.getElementById('fileInput');
  const btnSelectFile = document.getElementById('btnSelectFile');
  const btnClear = document.getElementById('btnClear');
  const btnExportExcel = document.getElementById('btnExportExcel');
  const btnCopyErrors = document.getElementById('btnCopyErrors');
  const searchInput = document.getElementById('searchInput');
  const severityFilter = document.getElementById('severityFilter');
  const gdFilter = document.getElementById('gdFilter');
  const modalClose = document.getElementById('modalClose');
  const modalOverlay = document.getElementById('modalOverlay');

  // Drag and drop
  dropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropzone.classList.add('drag-active');
  });

  dropzone.addEventListener('dragleave', () => {
    dropzone.classList.remove('drag-active');
  });

  dropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzone.classList.remove('drag-active');
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      handleFile(e.dataTransfer.files[0]);
    }
  });

  // File input
  btnSelectFile.addEventListener('click', (e) => {
    e.stopPropagation();
    fileInput.click();
  });

  dropzone.addEventListener('click', () => {
    fileInput.click();
  });

  fileInput.addEventListener('change', (e) => {
    if (e.target.files && e.target.files.length > 0) {
      handleFile(e.target.files[0]);
    }
  });

  // Global paste support (Ctrl+V file or text)
  document.addEventListener('paste', (e) => {
    if (e.clipboardData.files && e.clipboardData.files.length > 0) {
      handleFile(e.clipboardData.files[0]);
      showToast('Đã nhận file Excel từ Clipboard!', 'success');
    } else {
      const text = e.clipboardData.getData('text');
      if (text && text.includes('\t') && text.split('\n').length > 2) {
        handlePastedTSV(text);
      }
    }
  });

  // Clear
  if (btnClear) {
    btnClear.addEventListener('click', (e) => {
      e.stopPropagation();
      clearData();
    });
  }

  // Export
  if (btnExportExcel) {
    btnExportExcel.addEventListener('click', exportAnomaliesExcel);
  }

  if (btnCopyErrors) {
    btnCopyErrors.addEventListener('click', copyErrorReport);
  }

  // Filter tabs
  document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      currentFilter = btn.dataset.category;
      renderTable();
    });
  });

  // Search & severity
  if (searchInput) {
    searchInput.addEventListener('input', (e) => {
      currentSearch = e.target.value.toLowerCase().trim();
      renderTable();
    });
  }

  if (severityFilter) {
    severityFilter.addEventListener('change', (e) => {
      currentSeverity = e.target.value;
      renderTable();
    });
  }

  if (gdFilter) {
    gdFilter.addEventListener('change', (e) => {
      currentGd = e.target.value;
      renderTable();
    });
  }

  // Modal
  if (modalClose) {
    modalClose.addEventListener('click', closeModal);
  }
  if (modalOverlay) {
    modalOverlay.addEventListener('click', (e) => {
      if (e.target === modalOverlay) closeModal();
    });
  }
}

// Handle File Upload
function handleFile(file) {
  if (!file.name.match(/\.(xlsx|xls|csv)$/i)) {
    showToast('Vui lòng chọn file Excel định dạng .xlsx, .xls hoặc .csv', 'danger');
    return;
  }

  showToast('Đang đọc file: ' + file.name + '...', 'info');

  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const json = XLSX.utils.sheet_to_json(worksheet);

      if (!json || json.length === 0) {
        showToast('File không có dữ liệu hợp lệ!', 'danger');
        return;
      }

      updateFileInfo(file.name, json.length, (file.size / 1024).toFixed(1) + ' KB');
      processData(json);
      showToast(`Đã phân tích xong ${json.length} dòng dữ liệu!`, 'success');
    } catch (err) {
      console.error(err);
      showToast('Lỗi khi đọc file Excel: ' + err.message, 'danger');
    }
  };
  reader.readAsArrayBuffer(file);
}

// Handle Pasted TSV Text (from Excel Copy)
function handlePastedTSV(tsvText) {
  try {
    const lines = tsvText.trim().split('\n');
    const headers = lines[0].split('\t').map(h => h.trim());
    const json = [];

    for (let i = 1; i < lines.length; i++) {
      const parts = lines[i].split('\t');
      const row = {};
      headers.forEach((h, idx) => {
        row[h] = parts[idx] ? parts[idx].trim() : '';
      });
      json.push(row);
    }

    if (json.length > 0) {
      updateFileInfo('Dữ liệu dán từ Clipboard (TSV)', json.length, `${(tsvText.length / 1024).toFixed(1)} KB`);
      processData(json);
      showToast(`Đã phân tích xong ${json.length} dòng từ Clipboard!`, 'success');
    }
  } catch (err) {
    console.error(err);
    showToast('Lỗi khi phân tích dữ liệu dán: ' + err.message, 'danger');
  }
}

function updateFileInfo(name, rowCount, sizeStr) {
  document.getElementById('fileLoadedInfo').style.display = 'flex';
  document.getElementById('infoFileName').textContent = name;
  document.getElementById('infoRowCount').textContent = rowCount + ' dòng';
  document.getElementById('infoFileSize').textContent = sizeStr;
}

function clearData() {
  rawData = [];
  analyzedResults = {
    kpis: { totalRows: 0, totalDispatches: 0, criticalErrors: 0, warnings: 0, flawedDispatches: 0, integrityScore: 100 },
    anomalies: [],
    dispatchMap: {},
    batchMap: {},
    workOrderMap: {},
    inferredRoutings: {},
    externalOpsByGd: {},
    categoryCounts: { all: 0, bypass: 0, wip: 0, outsource: 0, duplicate: 0, quantity: 0, ticket: 0 }
  };
  currentGd = 'all';
  const gdFilter = document.getElementById('gdFilter');
  if (gdFilter) gdFilter.innerHTML = '<option value="all">Tất cả đơn hàng (GD)</option>';
  const infoGdTags = document.getElementById('infoGdTags');
  if (infoGdTags) infoGdTags.textContent = '--';
  document.getElementById('fileLoadedInfo').style.display = 'none';
  renderKPIs();
  renderFilterCounts();
  renderTable();
  showToast('Đã xóa dữ liệu thành công!', 'info');
}

// -------------------------------------------------------------
// DYNAMIC ROUTING INFERENCE ENGINE (HỌC QUY TRÌNH TỰ ĐỘNG)
// -------------------------------------------------------------
function buildDynamicRoutings(rows) {
  const workOrderMap = {};
  
  rows.forEach(r => {
    // Nhóm theo Đơn hàng (工单号), hoặc theo Mã loại vật tư (物料类别/物料编码) nếu không có mã GD
    const gd = (r['工单号'] || r['物料类别'] || r['物料编码'] || 'CHUNG').trim();
    if (!workOrderMap[gd]) workOrderMap[gd] = [];
    workOrderMap[gd].push(r);
  });

  const routings = {};

  Object.entries(workOrderMap).forEach(([gd, rawGdRows]) => {
    // Sắp xếp theo thời gian tăng dần để thứ tự công đoạn luôn đúng dù file xuất mới-trước hay cũ-trước
    const gdRows = [...rawGdRows].sort((a, b) => {
      const tA = new Date(a['录单日期'] || a['开工时间'] || 0).getTime();
      const tB = new Date(b['录单日期'] || b['开工时间'] || 0).getTime();
      return tA - tB;
    });

    const nextOps = {};
    const inDegree = {};
    const allOps = new Set();
    const opFirstSeen = {};

    gdRows.forEach((r, idx) => {
      const op = (r['报工工序'] || '').trim();
      const next = (r['下一工序'] || '').trim();
      if (op) {
        allOps.add(op);
        if (opFirstSeen[op] === undefined) opFirstSeen[op] = idx;
      }
      if (next) {
        allOps.add(next);
        if (opFirstSeen[next] === undefined) opFirstSeen[next] = idx + 0.5;
      }
      if (op && next) {
        if (!nextOps[op]) nextOps[op] = new Set();
        nextOps[op].add(next);
        inDegree[next] = (inDegree[next] || 0) + 1;
        if (inDegree[op] === undefined) inDegree[op] = 0;
      }
    });

    // Các công đoạn khởi đầu (in-degree = 0), sắp xếp theo thời điểm xuất hiện đầu tiên
    const startNodes = Array.from(allOps)
      .filter(op => !inDegree[op] || inDegree[op] === 0)
      .sort((a, b) => opFirstSeen[a] - opFirstSeen[b]);

    const sequence = [];
    const visited = new Set();

    startNodes.forEach(start => {
      let curr = start;
      while (curr && !visited.has(curr)) {
        sequence.push(curr);
        visited.add(curr);
        const neighbors = nextOps[curr] ? Array.from(nextOps[curr]) : [];
        curr = neighbors.find(n => !visited.has(n));
      }
    });

    // Bổ sung các công đoạn còn lại chưa thăm
    Array.from(allOps)
      .filter(op => !visited.has(op))
      .sort((a, b) => opFirstSeen[a] - opFirstSeen[b])
      .forEach(op => {
        sequence.push(op);
        visited.add(op);
      });

    routings[gd] = sequence;
  });

  return { workOrderMap, routings };
}

// -------------------------------------------------------------
// QUANTITY & OPERATION AGGREGATION HELPERS
// -------------------------------------------------------------
function parseQty(val) {
  if (val === undefined || val === null || val === '') return 0;
  if (typeof val === 'number') return Number.isFinite(val) ? Math.round(val) : 0;
  const cleaned = String(val).replace(/,/g, '').trim();
  const parsed = parseFloat(cleaned);
  return Number.isFinite(parsed) ? Math.round(parsed) : 0;
}

function opsMatch(a, b) {
  const x = (a || '').trim();
  const y = (b || '').trim();
  if (!x || !y) return false;
  return x === y || x.includes(y) || y.includes(x);
}

function aggregateDispatchOps(rows) {
  const sortedRows = [...rows].sort((a, b) => {
    const tA = new Date(a['录单日期'] || a['开工时间'] || 0).getTime();
    const tB = new Date(b['录单日期'] || b['开工时间'] || 0).getTime();
    if (tA !== tB) return tA - tB;
    return (a._rowNum || 0) - (b._rowNum || 0);
  });

  const opMap = {};
  const opList = [];

  sortedRows.forEach(r => {
    const op = (r['报工工序'] || '').trim();
    if (!op) return;
    if (!opMap[op]) {
      const entry = {
        op,
        rows: [],
        totalGood: 0,
        totalDefect: 0,
        totalConsumed: 0,
        transferableGood: 0,
        warehouseGood: 0,
        warehouseRows: [],
        nextOps: new Set(),
        rowNums: [],
        tickets: []
      };
      opMap[op] = entry;
      opList.push(entry);
    }

    const entry = opMap[op];
    const good = parseQty(r['良品数']);
    const defect = parseQty(r['不良待判数']);
    const warehouse = (r['仓库'] || '').trim();
    const nextOp = (r['下一工序'] || '').trim();
    const ticketNo = (r['报工单号'] || '').trim();

    entry.rows.push(r);
    entry.totalGood += good;
    entry.totalDefect += defect;
    entry.totalConsumed += good + defect;
    if (warehouse) {
      entry.warehouseGood += good;
      entry.warehouseRows.push(r);
    } else {
      entry.transferableGood += good;
    }
    if (nextOp) entry.nextOps.add(nextOp);
    entry.rowNums.push(r._rowNum);
    if (ticketNo) entry.tickets.push(ticketNo);
  });

  function findAgg(targetOp) {
    const t = (targetOp || '').trim();
    if (!t) return null;
    if (opMap[t]) return opMap[t];
    return opList.find(item => opsMatch(item.op, t)) || null;
  }

  return { opMap, opList, findAgg };
}

// -------------------------------------------------------------
// CORE ANOMALY DETECTION ENGINE (KHÔNG HARDCODE)
// -------------------------------------------------------------
function processData(rows) {
  rawData = rows;
  const anomalies = [];
  const dispatchMap = {};
  const batchMap = {};
  const dispatchOpAgg = {};

  // 1. Phân nhóm Lệnh phái công & Lô sản xuất
  rows.forEach((r, idx) => {
    const rowNum = idx + 2; // Header = dòng 1
    const pNo = (r['派工单号'] || '').trim();
    const itemCode = (r['物料类别'] || r['物料编码'] || 'Unknown').trim();
    const gd = (r['工单号'] || itemCode || 'CHUNG').trim();
    const batch = (r['生产批次'] || r['用料批次'] || r['上工序关联批次'] || '').trim();

    if (!dispatchMap[pNo]) {
      dispatchMap[pNo] = {
        pNo,
        itemCode,
        gd,
        rows: []
      };
    }
    const rowObj = { ...r, _rowNum: rowNum };
    dispatchMap[pNo].rows.push(rowObj);

    if (batch) {
      if (!batchMap[batch]) batchMap[batch] = [];
      batchMap[batch].push(rowObj);
    }
  });

  // 2. Học động chuỗi Routing công nghệ cho từng Đơn hàng & cộng dồn từng công đoạn theo PGD
  const { workOrderMap, routings } = buildDynamicRoutings(rows);
  const activeRoutings = {};
  const externalOpsByGd = {};
  Object.entries(workOrderMap).forEach(([gd, gdRows]) => {
    const seq = routings[gd] || [];
    activeRoutings[gd] = seq.filter(step => gdRows.some(r => opsMatch(r['报工工序'], step)));
    let lastActiveIdx = -1;
    seq.forEach((step, idx) => {
      if (gdRows.some(r => opsMatch(r['报工工序'], step))) lastActiveIdx = idx;
    });
    externalOpsByGd[gd] = seq.filter((step, idx) => idx < lastActiveIdx && !gdRows.some(r => opsMatch(r['报工工序'], step)));
  });

  Object.entries(dispatchMap).forEach(([pNo, group]) => {
    dispatchOpAgg[pNo] = aggregateDispatchOps(group.rows);
  });

  // Helper tìm công đoạn đầu vào (liền trước) của một công đoạn trong cùng PGD
  function findPrevAggForOp(pNo, currAgg) {
    const aggData = dispatchOpAgg[pNo];
    if (!aggData) return null;

    // Ưu tiên công đoạn khai báo 下一工序 trỏ thẳng sang currAgg.op
    const directPrev = aggData.opList.find(prev =>
      prev.op !== currAgg.op &&
      Array.from(prev.nextOps).some(n => opsMatch(n, currAgg.op))
    );
    if (directPrev) return directPrev;

    // Fallback theo thứ tự routing động của đơn hàng
    const gd = dispatchMap[pNo]?.gd;
    const routing = routings[gd] || [];
    const currIdx = routing.findIndex(step => opsMatch(step, currAgg.op));
    if (currIdx > 0) {
      for (let i = currIdx - 1; i >= 0; i--) {
        const candidate = aggData.findAgg(routing[i]);
        if (candidate && candidate.op !== currAgg.op) return candidate;
      }
    }
    return null;
  }

  // --- RULE B: Duplicate Ticket / Excess Over-Report (Cho phép tách phiếu cộng dồn hợp lệ, chỉ bắt khi trùng phiếu hoặc cộng dồn vượt đầu vào) ---
  const duplicateHandledOps = new Set();

  Object.entries(dispatchMap).forEach(([pNo, group]) => {
    if (!pNo || pNo === 'Trống') return;
    const aggData = dispatchOpAgg[pNo];

    aggData.opList.forEach(currAgg => {
      const list = currAgg.rows;
      if (list.length <= 1) return;

      // Kiểm tra xem có trùng chính xác số phiếu báo công (报工单号) không
      const ticketCounts = {};
      const dupTickets = new Set();
      list.forEach(x => {
        const t = (x['报工单号'] || '').trim();
        if (!t) return;
        ticketCounts[t] = (ticketCounts[t] || 0) + 1;
        if (ticketCounts[t] > 1) dupTickets.add(t);
      });

      const prevAgg = findPrevAggForOp(pNo, currAgg);
      const hasPrev = Boolean(prevAgg);
      const isOverPrev = hasPrev && currAgg.totalConsumed > prevAgg.totalGood;

      // Nếu các phiếu tách hợp lệ và tổng tiêu hao cộng dồn <= công đoạn trước -> HỢP LỆ (ví dụ 200 + 100 = 300)
      if (dupTickets.size === 0 && !isOverPrev) return;

      const rowsStr = list
        .map(x => `Dòng #${x._rowNum} (${x['报工单号'] || 'Trống'}: ${parseQty(x['良品数'])} đạt${parseQty(x['不良待判数']) > 0 ? ' + ' + parseQty(x['不良待判数']) + ' phế' : ''})`)
        .join(', ');

      duplicateHandledOps.add(`${pNo}::${currAgg.op}`);

      if (dupTickets.size > 0) {
        anomalies.push({
          id: `D-${pNo}-${currAgg.op}`,
          rowNum: list[0]._rowNum,
          pNo,
          op: currAgg.op,
          category: 'duplicate',
          severity: 'critical',
          title: `Trùng số phiếu báo công tại "${currAgg.op}" (${Array.from(dupTickets).join(', ')})`,
          detail: `Lệnh ${pNo} có ${list.length} dòng cho công đoạn "${currAgg.op}" bị trùng mã phiếu (${Array.from(dupTickets).join(', ')}): ${rowsStr}. Tổng cộng dồn: ${currAgg.totalConsumed} con.`,
          recommendation: 'Xóa dòng nhập trùng mã phiếu báo công.'
        });
      } else if (isOverPrev) {
        const excess = currAgg.totalConsumed - prevAgg.totalGood;
        anomalies.push({
          id: `D-${pNo}-${currAgg.op}`,
          rowNum: list[0]._rowNum,
          pNo,
          op: currAgg.op,
          category: 'duplicate',
          severity: 'critical',
          title: `Báo trùng / Cộng dồn vượt mức công đoạn trước (+${excess} con)`,
          detail: `Lệnh ${pNo} báo ${list.length} lần tại "${currAgg.op}" (${rowsStr}), cộng dồn tổng tiêu hao = ${currAgg.totalConsumed} con (${currAgg.totalGood} đạt + ${currAgg.totalDefect} phế), vượt quá đầu vào từ bước "${prevAgg.op}" (${prevAgg.totalGood} con đạt) là ${excess} con.`,
          recommendation: `Kiểm tra các phiếu tách của ${pNo} tại "${currAgg.op}": hủy phiếu báo thừa hoặc giảm số lượng sao cho tổng cộng dồn không vượt quá ${prevAgg.totalGood} con.`
        });
      }
    });
  });

  // --- RULE C: Dynamic Process Bypass & Truncation (Nhảy cóc / Bỏ qua công đoạn - ĐỘNG 100%) ---
  Object.entries(dispatchMap).forEach(([pNo, group]) => {
    if (!pNo || pNo === 'Trống') return;
    const gd = group.gd;
    // Chỉ kiểm tra nhảy cóc trên các công đoạn nội bộ thực tế có báo công trong đơn hàng (bỏ qua bước gia công ngoài không có dòng báo công)
    const routing = activeRoutings[gd] || routings[gd] || [];
    if (routing.length < 2) return;

    const aggData = dispatchOpAgg[pNo];
    const recordedOps = Array.from(new Set(group.rows.map(r => (r['报工工序'] || '').trim()).filter(Boolean)));

    // Xác định vị trí công đoạn xa nhất đã hoàn thành trong chuỗi Routing chuẩn
    let maxStepIdx = -1;
    routing.forEach((step, idx) => {
      if (recordedOps.some(o => opsMatch(o, step))) {
        maxStepIdx = Math.max(maxStepIdx, idx);
      }
    });

    if (maxStepIdx > 0) {
      // Kiểm tra có bước trung gian nào trước maxStepIdx bị bỏ qua hoàn toàn không
      const skippedSteps = [];
      for (let i = 0; i < maxStepIdx; i++) {
        const expectedStep = routing[i];
        const isDone = recordedOps.some(o => opsMatch(o, expectedStep));
        if (!isDone) {
          skippedSteps.push(expectedStep);
        }
      }

      if (skippedSteps.length > 0) {
        anomalies.push({
          id: `BP-SKIP-${pNo}`,
          rowNum: group.rows[0]._rowNum,
          pNo,
          op: skippedSteps.join(' + '),
          category: 'bypass',
          severity: 'critical',
          title: `Nhảy cóc / Bỏ qua công đoạn (${skippedSteps.join(', ')})`,
          detail: `Lệnh ${pNo} đã làm đến bước "${routing[maxStepIdx]}" nhưng bỏ qua hoàn toàn các bước trung gian: ${skippedSteps.join(', ')}.`,
          recommendation: 'Kiểm tra xem sản phẩm có bỏ qua công đoạn trên thực tế không hoặc bổ sung dữ liệu báo công.'
        });
      }

      // Kiểm tra lệnh bị dừng dang dở giữa chừng mà không có công đoạn tiếp theo
      const isLastStep = maxStepIdx === routing.length - 1;
      const furthestAgg = aggData ? aggData.findAgg(routing[maxStepIdx]) : null;
      const hasNextOp = furthestAgg ? furthestAgg.nextOps.size > 0 : false;

      if (!isLastStep && !hasNextOp && maxStepIdx < routing.length - 2) {
        anomalies.push({
          id: `BP-TRUNC-${pNo}`,
          rowNum: furthestAgg ? furthestAgg.rowNums[0] : group.rows[0]._rowNum,
          pNo,
          op: routing[maxStepIdx],
          category: 'bypass',
          severity: 'warning',
          title: `Lệnh phái công dừng lại ở bước ${maxStepIdx + 1}/${routing.length}`,
          detail: `Lệnh ${pNo} chỉ mới báo công đến bước "${routing[maxStepIdx]}", chưa hoàn tất các công đoạn còn lại (${routing.slice(maxStepIdx + 1).join(' -> ')}).`,
          recommendation: 'Kiểm tra tiến độ thực tế trên chuyền hoặc tiếp tục tạo các công đoạn tiếp theo.'
        });
      }
    }
  });

  // --- RULE E1: Step-to-Step Aggregated Quantity Check (Cộng dồn từng công đoạn trong 1 tờ PGD - ĐỘNG 100%) ---
  const overConsumedEvents = [];

  Object.entries(dispatchMap).forEach(([pNo, group]) => {
    if (!pNo || pNo === 'Trống') return;
    const aggData = dispatchOpAgg[pNo];
    const comparedPairs = new Set();

    aggData.opList.forEach(prevAgg => {
      prevAgg.nextOps.forEach(nextOpName => {
        const currAgg = aggData.findAgg(nextOpName);
        if (!currAgg || currAgg.op === prevAgg.op) return;

        const pairKey = `${prevAgg.op}::${currAgg.op}`;
        if (comparedPairs.has(pairKey)) return;
        comparedPairs.add(pairKey);

        const prevGood = prevAgg.totalGood;
        const currGood = currAgg.totalGood;
        const currDefect = currAgg.totalDefect;
        const currConsumed = currAgg.totalConsumed;

        const currRowsDesc = currAgg.rows.length > 1
          ? `${currAgg.rows.map(x => `${parseQty(x['良品数'])}`).join(' + ')} = ${currGood} đạt`
          : `${currGood} đạt`;
        const prevRowsDesc = prevAgg.rows.length > 1
          ? `${prevAgg.rows.map(x => `${parseQty(x['良品数'])}`).join(' + ')} = ${prevGood} đạt`
          : `${prevGood} đạt`;

        if (currConsumed > prevGood) {
          const excess = currConsumed - prevGood;
          overConsumedEvents.push({
            pNo,
            rowNum: currAgg.rowNums[0],
            ticketNo: currAgg.tickets.join(', ') || '--',
            opPrev: prevAgg.op,
            opCurr: currAgg.op,
            prevGood,
            currGood,
            currDefect,
            excess,
            batch: (currAgg.rows[0]['生产批次'] || prevAgg.rows[0]['生产批次'] || '').trim(),
            gd: group.gd
          });

          // Nếu RULE B chưa báo trùng cho cặp cộng dồn nhiều dòng này thì báo Q-OVER
          if (!duplicateHandledOps.has(`${pNo}::${currAgg.op}`)) {
            anomalies.push({
              id: `Q-OVER-${pNo}-${currAgg.op}`,
              rowNum: currAgg.rowNums[0],
              pNo,
              op: currAgg.op,
              category: 'quantity',
              severity: 'critical',
              title: `Tiêu hao vượt mức bàn giao từ công đoạn trước (+${excess} con)`,
              detail: `Công đoạn "${currAgg.op}" (Dòng #${currAgg.rowNums.join(', #')}, Phiếu ${currAgg.tickets.join(', ') || '--'}) báo cộng dồn ${currConsumed} con (${currRowsDesc}${currDefect > 0 ? ' + ' + currDefect + ' phế' : ''}), nhưng bước liền trước "${prevAgg.op}" chỉ bàn giao ${prevRowsDesc}. Tiêu hao vượt quá ${excess} con.`,
              recommendation: `Kiểm tra phiếu ${currAgg.tickets.join(', ') || '--'}: Nếu ${currDefect} con phế đã được báo ở bước trước thì sửa Bất lương về 0, hoặc điều chỉnh Lương phẩm để tổng cộng dồn không vượt quá ${prevGood}.`
            });
          }
        } else if (currGood > prevGood) {
          const inflate = currGood - prevGood;
          anomalies.push({
            id: `Q-INFLATE-${pNo}-${currAgg.op}`,
            rowNum: currAgg.rowNums[0],
            pNo,
            op: currAgg.op,
            category: 'quantity',
            severity: 'critical',
            title: `Lương phẩm tự nhiên tăng thêm so với công đoạn trước (+${inflate} con)`,
            detail: `Bước "${currAgg.op}" báo cộng dồn ${currRowsDesc}, trong khi bước trước "${prevAgg.op}" chỉ có ${prevRowsDesc}.`,
            recommendation: `Kiểm tra lại số lượng thực tế kiểm đếm trên chuyền và điều chỉnh tổng cộng dồn không vượt quá ${prevGood} con.`
          });
        } else if (currConsumed < prevGood) {
          const shortfall = prevGood - currConsumed;
          anomalies.push({
            id: `Q-SHORT-${pNo}-${currAgg.op}`,
            rowNum: currAgg.rowNums[0],
            pNo,
            op: currAgg.op,
            category: 'quantity',
            severity: 'warning',
            title: `Chưa báo đủ sản lượng so với công đoạn trước (-${shortfall} con)`,
            detail: `Lệnh ${pNo} ở bước trước "${prevAgg.op}" đạt ${prevRowsDesc}, nhưng sang bước "${currAgg.op}" (Dòng #${currAgg.rowNums.join(', #')}) mới báo tiêu hao ${currConsumed} con (${currRowsDesc}${currDefect > 0 ? ' + ' + currDefect + ' phế' : ''}). Còn ${shortfall} con chưa báo công hoặc thất thoát chưa rõ nguyên nhân.`,
            recommendation: `Kiểm tra xem còn ${shortfall} con dở dang chưa báo công tại "${currAgg.op}" hay bị thiếu/hỏng chưa nhập vào cột Bất lương.`
          });
        }
      });
    });
  });

  // --- RULE E2A: Work-Order Transfer Pool & Warehouse Diversion (Quỹ 转交数/结存数 toàn Đơn hàng & Lỗi nhập kho giữa chừng - ĐỘNG 100%) ---
  const gdRowMap = {};
  Object.values(dispatchMap).forEach(group => {
    group.rows.forEach(rowObj => {
      const gd = (rowObj['工单号'] || rowObj['物料类别'] || rowObj['物料编码'] || 'CHUNG').trim();
      if (!gdRowMap[gd]) gdRowMap[gd] = [];
      gdRowMap[gd].push(rowObj);
    });
  });

  const poolDeficitCovered = new Set();
  const poolCheckedByGd = new Set();

  Object.entries(gdRowMap).forEach(([gd, gdRows]) => {
    if (!gd || gd === 'Trống') return;
    const routing = routings[gd] || [];

    // Xây danh sách cặp chuyển tiếp (fromOp -> toOp) trong cùng đơn hàng
    const gdOpPairs = {};
    gdRows.forEach(r => {
      const op = (r['报工工序'] || '').trim();
      const nextOp = (r['下一工序'] || '').trim();
      if (op && nextOp) {
        const key = `${op} -> ${nextOp}`;
        if (!gdOpPairs[key]) gdOpPairs[key] = { fromOp: op, toOp: nextOp };
      }
    });

    Object.values(gdOpPairs).forEach(pair => {
      const allFromRows = gdRows.filter(r => opsMatch(r['报工工序'], pair.fromOp));
      const nonWarehouseFromRows = allFromRows.filter(r => !(r['仓库'] || '').trim());
      const divertedRows = allFromRows.filter(r => (r['仓库'] || '').trim() !== '');
      const toRows = gdRows.filter(r => opsMatch(r['报工工序'], pair.toOp));

      const isActiveTransition = nonWarehouseFromRows.length > 0 || toRows.length > 0;
      if (!isActiveTransition) return;

      // 1) Bắt lỗi nhập kho ở bước trung gian làm tụt 转交数 sang công đoạn kế tiếp
      const divertedDetails = [];
      divertedRows.forEach(dRow => {
        const dPno = (dRow['派工单号'] || '').trim() || 'KHÔNG CÓ MÃ PGD';
        const wh = (dRow['仓库'] || '').trim();
        const dGood = parseQty(dRow['良品数']);
        const dDefect = parseQty(dRow['不良待判数']);
        const samePnoToAgg = dispatchOpAgg[dPno]?.findAgg(pair.toOp);
        const samePnoToConsumed = samePnoToAgg ? samePnoToAgg.totalConsumed : 0;

        divertedDetails.push({
          pNo: dPno,
          rowNum: dRow._rowNum,
          ticketNo: (dRow['报工单号'] || '--').trim(),
          creator: (dRow['创建人'] || '--').trim(),
          warehouse: wh,
          good: dGood,
          defect: dDefect,
          samePnoToConsumed
        });

        anomalies.push({
          id: `Q-DIVERT-${dPno}-${dRow._rowNum}`,
          rowNum: dRow._rowNum,
          pNo: dPno,
          op: pair.fromOp,
          category: 'quantity',
          severity: 'critical',
          title: `Nhập kho "${wh}" tại bước trung gian làm mất ${dGood.toLocaleString()} con chuyển giao (转交数)`,
          detail: `Lệnh ${dPno} (Dòng #${dRow._rowNum}, Phiếu ${dRow['报工单号'] || '--'}, Người tạo: ${dRow['创建人'] || '--'}) tại công đoạn "${pair.fromOp}" đã nhập ${dGood.toLocaleString()} con vào kho "${wh}" thay vì chuyển giao trực tiếp sang "${pair.toOp}".${samePnoToConsumed > 0 ? ` Đáng chú ý: chính lệnh ${dPno} sau đó vẫn báo công ${samePnoToConsumed.toLocaleString()} con ở "${pair.toOp}", khiến quỹ 结存数 của đơn ${gd} bị âm/hụt ${dGood.toLocaleString()} con cho các lệnh báo sau!` : ''}`,
          recommendation: `Kiểm tra phiếu ${dRow['报工单号'] || '--'} (${dPno}): hủy nhập kho "${wh}" hoặc chuyển kho về công đoạn "${pair.toOp}" để khôi phục ${dGood.toLocaleString()} con vào 转交数.`
        });
      });

      // 2) Tính quỹ 转交数 / 结存数 của bước toOp trên toàn đơn hàng 工单号
      const transferableToNext = nonWarehouseFromRows.reduce((acc, r) => acc + parseQty(r['良品数']), 0);
      const totalToGood = toRows.reduce((acc, r) => acc + parseQty(r['良品数']), 0);
      const totalToDefect = toRows.reduce((acc, r) => acc + parseQty(r['不良待判数']), 0);
      const totalToConsumed = totalToGood + totalToDefect;
      const poolAvailable = transferableToNext - totalToConsumed; // Tương ứng cột 结存数 trên ERP

      const toStepIdx = routing.findIndex(s => opsMatch(s, pair.toOp));

      // Tìm tất cả PGD trong đơn đã qua fromOp nhưng chưa báo đủ toOp (và không phải PGD đã nhảy cóc qua toOp)
      const pnosInFrom = Array.from(new Set(allFromRows.map(r => (r['派工单号'] || '').trim()).filter(Boolean)));
      const pendingList = [];

      pnosInFrom.forEach(pNo => {
        const aggData = dispatchOpAgg[pNo];
        if (!aggData) return;
        const fromAgg = aggData.findAgg(pair.fromOp);
        if (!fromAgg || fromAgg.totalGood <= 0) return;

        const toAgg = aggData.findAgg(pair.toOp);
        const toDone = toAgg ? toAgg.totalConsumed : 0;
        const needed = fromAgg.totalGood - toDone;
        if (needed <= 0) return;

        // Nếu chưa báo toOp nhưng đã làm các bước sau toOp thì là Nhảy cóc (RULE C), không tính là đang chờ toOp
        if (toDone === 0 && toStepIdx >= 0) {
          const hasStepAfterTo = routing.slice(toStepIdx + 1).some(laterStep => Boolean(aggData.findAgg(laterStep)));
          if (hasStepAfterTo) return;
        }

        pendingList.push({
          pNo,
          rowNum: fromAgg.rowNums[0],
          fromGood: fromAgg.totalGood,
          toDone,
          needed
        });
      });

      const totalPendingNeeded = pendingList.reduce((acc, item) => acc + item.needed, 0);
      if (toRows.length > 0 || divertedRows.length > 0) {
        poolCheckedByGd.add(`${gd}::${pair.toOp}`);
      }

      if (pendingList.length > 0 && poolAvailable < totalPendingNeeded && (toRows.length > 0 || divertedRows.length > 0)) {
        const totalDeficit = totalPendingNeeded - poolAvailable;
        const pendingNames = pendingList.map(p => `${p.pNo} (${p.needed} con)`).join(', ');

        // Xác định nguyên nhân gây thâm hụt quỹ: nhập kho giữa chừng hoặc báo tiêu hao vượt mức
        const culpritParts = [];
        divertedDetails.forEach(d => {
          culpritParts.push(`lệnh ${d.pNo} (Dòng #${d.rowNum}, Phiếu ${d.ticketNo}) nhập ${d.good} con vào kho "${d.warehouse}"`);
        });
        overConsumedEvents
          .filter(e => e.gd === gd && opsMatch(e.opCurr, pair.toOp))
          .forEach(e => {
            culpritParts.push(`lệnh ${e.pNo} (Dòng #${e.rowNum}, Phiếu ${e.ticketNo}) báo tiêu hao vượt ${e.excess} con`);
          });
        const culpritText = culpritParts.length > 0 ? ` Nguyên nhân: ${culpritParts.join('; ')}.` : '';

        pendingList.forEach(item => {
          poolDeficitCovered.add(`${item.pNo}::${pair.toOp}`);
          const shortVsPool = Math.max(0, item.needed - Math.max(0, poolAvailable));
          const divertCulprit = divertedDetails[0];
          const overCulprit = overConsumedEvents.find(e => e.gd === gd && opsMatch(e.opCurr, pair.toOp));

          let recText = `Kiểm tra lại quỹ 转交数 của đơn ${gd} tại công đoạn "${pair.toOp}" để bổ sung ${totalDeficit.toLocaleString()} con còn thiếu.`;
          if (divertCulprit) {
            recText = `Hủy nhập kho "${divertCulprit.warehouse}" ở phiếu ${divertCulprit.ticketNo} (${divertCulprit.pNo}) để trả lại ${divertCulprit.good.toLocaleString()} con vào 转交数 cho "${pair.toOp}".`;
          } else if (overCulprit) {
            recText = `Điều chỉnh phiếu ${overCulprit.ticketNo} của lệnh ${overCulprit.pNo} để hoàn trả ${overCulprit.excess} con vào quỹ đơn ${gd}.`;
          }

          anomalies.push({
            id: `Q-DEFICIT-${item.pNo}-${pair.toOp}`,
            rowNum: item.rowNum,
            pNo: item.pNo,
            op: `${pair.fromOp} ➔ ${pair.toOp}`,
            category: 'quantity',
            severity: 'critical',
            title: `Kẹt hạn ngạch 结存数 khi báo bước "${pair.toOp}" (Quỹ đơn còn ${poolAvailable.toLocaleString()} / Tổng cần ${totalPendingNeeded.toLocaleString()} con)`,
            detail: `Lệnh ${item.pNo} còn cần báo ${item.needed.toLocaleString()} con ở "${pair.toOp}" (đã xong "${pair.fromOp}": ${item.fromGood.toLocaleString()} con${item.toDone > 0 ? `, đã báo ${item.toDone.toLocaleString()} con` : ''}). Tuy nhiên toàn đơn ${gd} chỉ còn 结存数 = ${poolAvailable.toLocaleString()} con (转交数 ${transferableToNext.toLocaleString()} - Đã báo ${totalToConsumed.toLocaleString()}), trong khi tổng các lệnh đang chờ (${pendingNames}) cần ${totalPendingNeeded.toLocaleString()} con — THÂM HỤT CHUNG ${totalDeficit.toLocaleString()} con${shortVsPool > 0 && pendingList.length === 1 ? ` (riêng tờ này thiếu ${shortVsPool} con)` : ''}.${culpritText}`,
            recommendation: recText
          });
        });
      }
    });
  });

  // --- RULE E2C: Active Routing WIP Pending Detection (Phát hiện hàng tồn chưa báo công / báo thiếu giữa các công đoạn thực tế, kể cả khi qua bước gia công ngoài) ---
  Object.entries(gdRowMap).forEach(([gd, gdRows]) => {
    if (!gd || gd === 'Trống') return;
    const routing = routings[gd] || [];
    const activeRouting = activeRoutings[gd] || [];
    if (activeRouting.length < 2) return;

    for (let i = 0; i < activeRouting.length - 1; i++) {
      const fromOp = activeRouting[i];
      const toOp = activeRouting[i + 1];
      const fromFullIdx = routing.findIndex(s => opsMatch(s, fromOp));
      const toFullIdx = routing.findIndex(s => opsMatch(s, toOp));
      const bridgedExternalOps = (fromFullIdx >= 0 && toFullIdx > fromFullIdx + 1)
        ? routing.slice(fromFullIdx + 1, toFullIdx).filter(s => !gdRows.some(r => opsMatch(r['报工工序'], s)))
        : [];

      // Nếu cặp này đã bị cảnh báo thâm hụt quỹ 结存数 (Q-DEFICIT) ở RULE E2A thì bỏ qua để tránh trùng
      if (poolCheckedByGd.has(`${gd}::${toOp}`)) {
        const hasDeficitForToOp = anomalies.some(a => a.id.startsWith('Q-DEFICIT-') && a.id.endsWith(`-${toOp}`) && dispatchMap[a.pNo]?.gd === gd);
        if (hasDeficitForToOp) continue;
      }

      const allFromRows = gdRows.filter(r => opsMatch(r['报工工序'], fromOp));
      const toRows = gdRows.filter(r => opsMatch(r['报工工序'], toOp));
      if (allFromRows.length === 0 || toRows.length === 0) continue;

      const totalFromGood = allFromRows.reduce((acc, r) => acc + parseQty(r['良品数']), 0);
      const totalToGood = toRows.reduce((acc, r) => acc + parseQty(r['良品数']), 0);
      const totalToDefect = toRows.reduce((acc, r) => acc + parseQty(r['不良待判数']), 0);
      const totalToConsumed = totalToGood + totalToDefect;

      const pnosInFrom = Array.from(new Set(allFromRows.map(r => (r['派工单号'] || '').trim()).filter(Boolean)));
      const wipList = [];

      pnosInFrom.forEach(pNo => {
        const aggData = dispatchOpAgg[pNo];
        if (!aggData) return;
        const fromAgg = aggData.findAgg(fromOp);
        if (!fromAgg || fromAgg.totalGood <= 0) return;

        const toAgg = aggData.findAgg(toOp);
        const toGood = toAgg ? toAgg.totalGood : 0;
        const toDefect = toAgg ? toAgg.totalDefect : 0;
        const toDone = toAgg ? toAgg.totalConsumed : 0;
        const needed = fromAgg.totalGood - toDone;
        if (needed <= 0) return;

        // Chỉ bỏ qua nếu hoàn toàn chưa báo toOp (toDone === 0) nhưng đã báo bước sau toOp (tức lỗi Nhảy cóc ở RULE C)
        if (toDone === 0) {
          const hasStepAfterTo = activeRouting.slice(i + 2).some(laterStep => Boolean(aggData.findAgg(laterStep)));
          if (hasStepAfterTo) return;
        }

        wipList.push({
          pNo,
          rowNum: toAgg ? toAgg.rowNums[0] : fromAgg.rowNums[0],
          fromGood: fromAgg.totalGood,
          toGood,
          toDefect,
          toDone,
          needed
        });
      });

      if (wipList.length === 0) continue;

      const totalWipNeeded = wipList.reduce((acc, item) => acc + item.needed, 0);
      const defectNote = totalToDefect > 0
        ? ` + ${totalToDefect.toLocaleString()} pcs lỗi chờ phán định (不良待判数)`
        : '';

      wipList.forEach(item => {
        const itemReportedDesc = item.toDone > 0
          ? `${item.toDone.toLocaleString()} pcs (${item.toGood.toLocaleString()} pcs đạt${item.toDefect > 0 ? ` + ${item.toDefect.toLocaleString()} pcs lỗi chờ phán định 不良待判数` : ''})`
          : '0 pcs';

        anomalies.push({
          id: `WIP-PENDING-${item.pNo}-${toOp}`,
          rowNum: item.rowNum,
          pNo: item.pNo,
          op: `${fromOp} ➔ ${toOp}`,
          externalOps: bridgedExternalOps,
          category: 'wip',
          severity: 'warning',
          title: `Tồn ${item.needed.toLocaleString()} pcs chờ báo công tại "${toOp}"`,
          detail: `Lệnh ${item.pNo} chuyển từ "${fromOp}" (${item.fromGood.toLocaleString()} pcs)${bridgedExternalOps.length > 0 ? ` ➔ qua gia công ngoài (${bridgedExternalOps.join(', ')})` : ''}, đã báo công tại "${toOp}": ${itemReportedDesc} ➔ Còn tồn chưa báo công: ${item.needed.toLocaleString()} pcs. Tổng đơn ${gd}: "${fromOp}" đạt ${totalFromGood.toLocaleString()} pcs; "${toOp}" đã báo ${totalToGood.toLocaleString()} pcs đạt${defectNote} (tiêu hao ${totalToConsumed.toLocaleString()} pcs); tổng tồn tại "${toOp}": ${totalWipNeeded.toLocaleString()} pcs (${wipList.length} lệnh).`,
          recommendation: `Kiểm tra tiến độ thực tế của lệnh ${item.pNo} tại công đoạn "${toOp}" (${item.needed.toLocaleString()} pcs) và bổ sung phiếu báo công khi hoàn thành.`
        });
      });
    }
  });

  // --- RULE G: Outsourced Step Tracking (Hiển thị toàn bộ các lệnh có chuyển sang công đoạn Gia công ngoài) ---
  Object.entries(gdRowMap).forEach(([gd, gdRows]) => {
    if (!gd || gd === 'Trống') return;
    const extOps = externalOpsByGd[gd] || [];
    if (extOps.length === 0) return;

    const routing = routings[gd] || [];
    const activeRouting = activeRoutings[gd] || [];

    extOps.forEach(extOp => {
      const extRowsFrom = gdRows.filter(r => opsMatch(r['下一工序'], extOp));
      if (extRowsFrom.length === 0) return;

      const extIdx = routing.findIndex(s => opsMatch(s, extOp));
      const nextActiveOp = extIdx >= 0
        ? routing.slice(extIdx + 1).find(s => activeRouting.some(a => opsMatch(a, s)))
        : null;

      const pnoGroups = {};
      extRowsFrom.forEach(r => {
        const pNo = (r['派工单号'] || '').trim() || 'KHÔNG CÓ MÃ PGD';
        if (!pnoGroups[pNo]) pnoGroups[pNo] = [];
        pnoGroups[pNo].push(r);
      });

      Object.entries(pnoGroups).forEach(([pNo, pRows]) => {
        const fromOp = (pRows[0]['报工工序'] || '').trim();
        const sentQty = pRows.reduce((acc, r) => acc + parseQty(r['良品数']), 0);
        const warehouses = Array.from(new Set(pRows.map(r => (r['仓库'] || '').trim()).filter(Boolean)));
        const rowNums = pRows.map(r => r._rowNum);
        const tickets = Array.from(new Set(pRows.map(r => (r['报工单号'] || '').trim()).filter(Boolean)));

        const aggData = dispatchOpAgg[pNo];
        const nextAgg = nextActiveOp && aggData ? aggData.findAgg(nextActiveOp) : null;
        const returnedGood = nextAgg ? nextAgg.totalGood : 0;
        const returnedDefect = nextAgg ? nextAgg.totalDefect : 0;
        const returnedConsumed = nextAgg ? nextAgg.totalConsumed : 0;
        const pendingReturn = Math.max(0, sentQty - returnedConsumed);

        const whText = warehouses.length > 0 ? ` (qua kho: ${warehouses.join(', ')})` : '';
        const nextText = nextActiveOp
          ? ` Đã về "${nextActiveOp}": ${returnedConsumed.toLocaleString()} pcs (${returnedGood.toLocaleString()} đạt${returnedDefect > 0 ? ` + ${returnedDefect.toLocaleString()} lỗi` : ''})${pendingReturn > 0 ? `, còn lại ${pendingReturn.toLocaleString()} pcs chưa báo về` : ' — đã về đủ'}.`
          : '';

        anomalies.push({
          id: `OUTSOURCE-${pNo}-${extOp}`,
          rowNum: rowNums[0],
          pNo,
          gd,
          op: `${fromOp} ➔ ${extOp}${nextActiveOp ? ` ➔ ${nextActiveOp}` : ''}`,
          externalOps: [extOp],
          category: 'outsource',
          severity: 'info',
          title: `Đi gia công ngoài "${extOp}" (${sentQty.toLocaleString()} pcs)`,
          detail: `Lệnh ${pNo} (Dòng #${rowNums.join(', #')}, Phiếu ${tickets.join(', ') || '--'}) chuyển ${sentQty.toLocaleString()} pcs từ "${fromOp}" sang gia công ngoài "${extOp}"${whText}.${nextText}`,
          recommendation: pendingReturn > 0 && nextActiveOp
            ? `Theo dõi tiến độ gia công ngoài "${extOp}" và cập nhật báo công phần còn lại (${pendingReturn.toLocaleString()} pcs) tại "${nextActiveOp}".`
            : `Theo dõi phiếu gia công ngoài "${extOp}" (không phát sinh báo công nội bộ trên MES).`
        });
      });
    });
  });

  // --- RULE E2B: Batch Pool WIP Deficit Fallback (Kiểm tra theo Lô sản xuất nếu chưa phủ bởi Đơn hàng) ---
  Object.entries(batchMap).forEach(([batch, bRows]) => {
    if (!batch || batch === 'Trống') return;

    const opPairs = {};
    bRows.forEach(r => {
      const op = (r['报工工序'] || '').trim();
      const nextOp = (r['下一工序'] || '').trim();
      if (op && nextOp) {
        const key = `${op} -> ${nextOp}`;
        if (!opPairs[key]) opPairs[key] = { fromOp: op, toOp: nextOp, fromRows: [] };
        opPairs[key].fromRows.push(r);
      }
    });

    Object.values(opPairs).forEach(pair => {
      const nonWhFromRows = pair.fromRows.filter(r => !(r['仓库'] || '').trim());
      const toRows = bRows.filter(r => opsMatch(r['报工工序'], pair.toOp));
      if (nonWhFromRows.length === 0 || toRows.length === 0) return;

      const sumFromGood = nonWhFromRows.reduce((acc, r) => acc + parseQty(r['良品数']), 0);
      const sumToConsumed = toRows.reduce((acc, r) => acc + parseQty(r['良品数']) + parseQty(r['不良待判数']), 0);
      const available = sumFromGood - sumToConsumed;

      const doneFromPnos = Array.from(new Set(pair.fromRows.map(r => (r['派工单号'] || '').trim()).filter(Boolean)));
      doneFromPnos.forEach(pNo => {
        if (poolDeficitCovered.has(`${pNo}::${pair.toOp}`)) return;
        const pGd = dispatchMap[pNo]?.gd;
        if (pGd && poolCheckedByGd.has(`${pGd}::${pair.toOp}`)) return;

        const aggData = dispatchOpAgg[pNo];
        const fromAgg = aggData?.findAgg(pair.fromOp);
        const toAgg = aggData?.findAgg(pair.toOp);
        const toDone = toAgg ? toAgg.totalConsumed : 0;
        if (!fromAgg || toDone > 0) return;

        const routing = pGd ? (routings[pGd] || []) : [];
        const toStepIdx = routing.findIndex(s => opsMatch(s, pair.toOp));
        if (toStepIdx >= 0 && routing.slice(toStepIdx + 1).some(laterStep => Boolean(aggData.findAgg(laterStep)))) {
          return;
        }

        const needed = fromAgg.totalGood;
        if (available < needed) {
          const deficit = needed - available;
          const culprit = overConsumedEvents.find(e => e.batch === batch && opsMatch(e.opCurr, pair.toOp));
          const culpritInfo = culprit
            ? ` (do lệnh ${culprit.pNo} tại dòng #${culprit.rowNum} báo tiêu hao vượt ${culprit.excess} con)`
            : '';

          anomalies.push({
            id: `Q-DEFICIT-${pNo}-${pair.toOp}`,
            rowNum: fromAgg.rowNums[0],
            pNo,
            op: `${pair.fromOp} ➔ ${pair.toOp}`,
            category: 'quantity',
            severity: 'critical',
            title: `Thiếu hụt số lượng khả dụng khi tạo bước tiếp theo (Chỉ còn ${available}/${needed} con)`,
            detail: `Lệnh ${pNo} đã hoàn thành bước "${pair.fromOp}" với ${needed} con, nhưng khi tạo bước tiếp theo "${pair.toOp}", lô chung ${batch} chỉ còn ${available} con khả dụng (thiếu ${deficit} con)${culpritInfo}.`,
            recommendation: culprit
              ? `Điều chỉnh lại phiếu ${culprit.ticketNo} của lệnh ${culprit.pNo} (sửa Bất lương về 0 hoặc giảm Lương phẩm) để hoàn trả ${deficit} con cho lệnh ${pNo}.`
              : `Kiểm tra lại số lượng xuất/tiêu hao của các lệnh trước trong cùng lô ${batch}.`
          });
        }
      });
    });
  });

  // --- RULE F: Non-standard Ticket / Quick Dispatch Interception (Chứng từ chen ngang - ĐỘNG 100%) ---
  rows.forEach((r, idx) => {
    const rowNum = idx + 2;
    const ticketNo = (r['报工单号'] || '').trim();
    const ticketType = (r['单据类型'] || '').trim();
    const pNo = (r['派工单号'] || '').trim();
    const op = (r['报工工序'] || '').trim();

    if (!pNo || ticketType.includes('快速') || ticketNo.startsWith('KSBG')) {
      anomalies.push({
        id: `TK-${rowNum}`,
        rowNum,
        pNo: pNo || 'KHÔNG CÓ MÃ PGD',
        op,
        category: 'ticket',
        severity: 'critical',
        title: 'Chứng từ báo nhanh chen ngang (Thiếu mã phái công PGD)',
        detail: `Phiếu "${ticketNo}" (${ticketType}) ghi nhận ${r['良品数']} chiếc cho bước "${op}" nhưng không gắn mã Lệnh phái công (PGD).`,
        recommendation: 'Gán đúng mã phái công hoặc kiểm tra lý do phát sinh phiếu báo nhanh.'
      });
    }
  });

  // Compile KPIs & Category counts
  const categoryCounts = {
    all: anomalies.length,
    bypass: anomalies.filter(a => a.category === 'bypass').length,
    wip: anomalies.filter(a => a.category === 'wip').length,
    outsource: anomalies.filter(a => a.category === 'outsource').length,
    duplicate: anomalies.filter(a => a.category === 'duplicate').length,
    quantity: anomalies.filter(a => a.category === 'quantity').length,
    ticket: anomalies.filter(a => a.category === 'ticket').length
  };

  const criticalErrors = anomalies.filter(a => a.severity === 'critical').length;
  const warnings = anomalies.filter(a => a.severity === 'warning').length;
  const flawedDispatches = new Set(
    anomalies
      .filter(a => a.severity === 'critical' || a.severity === 'warning')
      .map(a => a.pNo)
      .filter(p => p && p !== 'Trống')
  ).size;
  const totalDispatches = Object.keys(dispatchMap).filter(k => k && k !== 'Trống').length;

  let integrityScore = 100;
  if (rows.length > 0) {
    const penalty = (criticalErrors * 1.5) + (warnings * 0.5);
    integrityScore = Math.max(0, Math.round(100 - (penalty / rows.length * 100)));
  }

  analyzedResults = {
    kpis: {
      totalRows: rows.length,
      totalDispatches,
      criticalErrors,
      warnings,
      flawedDispatches,
      integrityScore
    },
    anomalies,
    dispatchMap,
    batchMap,
    workOrderMap,
    inferredRoutings: routings,
    externalOpsByGd,
    categoryCounts
  };

  renderGdControls();
  renderKPIs();
  renderFilterCounts();
  renderTable();
}

function renderGdControls() {
  const gds = Object.keys(analyzedResults.workOrderMap || {}).filter(g => g && g !== 'Trống').sort();
  currentGd = 'all';

  const gdFilter = document.getElementById('gdFilter');
  if (gdFilter) {
    gdFilter.innerHTML = '<option value="all">Tất cả đơn hàng (GD: ' + gds.length + ')</option>' +
      gds.map(gd => `<option value="${escapeHtml(gd)}">${escapeHtml(gd)}</option>`).join('');
    gdFilter.value = 'all';
  }

  const infoGdTags = document.getElementById('infoGdTags');
  if (infoGdTags) {
    if (gds.length === 0) {
      infoGdTags.textContent = '--';
    } else {
      const extMap = analyzedResults.externalOpsByGd || {};
      infoGdTags.innerHTML = gds.map(gd => {
        const extOps = extMap[gd] || [];
        const extBadge = extOps.length > 0
          ? `<span class="badge" style="background: rgba(56, 189, 248, 0.15); color: #38bdf8; border: 1px solid rgba(56, 189, 248, 0.35); font-size: 11px; cursor: pointer;" onclick="filterByGd('${escapeHtml(gd)}')" title="Đơn ${escapeHtml(gd)} có bước gia công ngoài: ${escapeHtml(extOps.join(', '))}">🏭 Gia công ngoài: ${escapeHtml(extOps.join(', '))}</span>`
          : '';
        return `<span class="badge badge-info" style="cursor: pointer; font-size: 11px;" onclick="filterByGd('${escapeHtml(gd)}')" title="Bấm để lọc theo ${escapeHtml(gd)}">${escapeHtml(gd)}</span>${extBadge}`;
      }).join('');
    }
  }
}

function filterByGd(gd) {
  currentGd = currentGd === gd ? 'all' : gd;
  const gdFilter = document.getElementById('gdFilter');
  if (gdFilter) gdFilter.value = currentGd;
  renderTable();
}

// -------------------------------------------------------------
// UI RENDERING
// -------------------------------------------------------------
function renderKPIs() {
  const { kpis } = analyzedResults;
  document.getElementById('kpiTotalRows').textContent = kpis.totalRows.toLocaleString();
  document.getElementById('kpiTotalDispatches').textContent = kpis.totalDispatches;
  document.getElementById('kpiCritical').textContent = kpis.criticalErrors;
  document.getElementById('kpiWarnings').textContent = kpis.warnings;
  document.getElementById('kpiFlawedDispatches').textContent = kpis.flawedDispatches;
  document.getElementById('kpiIntegrity').textContent = kpis.integrityScore + '%';

  const scoreEl = document.getElementById('kpiIntegrity');
  if (kpis.integrityScore < 70) {
    scoreEl.style.color = '#f43f5e';
  } else if (kpis.integrityScore < 90) {
    scoreEl.style.color = '#f59e0b';
  } else {
    scoreEl.style.color = '#10b981';
  }
}

function renderFilterCounts() {
  const { categoryCounts } = analyzedResults;
  Object.entries(categoryCounts).forEach(([cat, count]) => {
    const el = document.getElementById(`count-${cat}`);
    if (el) el.textContent = count;
  });
}

function renderTable() {
  const tbody = document.getElementById('anomalyTableBody');
  const emptyState = document.getElementById('emptyState');
  const tableCard = document.getElementById('tableCard');

  let filtered = analyzedResults.anomalies.filter(item => {
    const itemGd = item.gd || analyzedResults.dispatchMap[item.pNo]?.gd || 'CHUNG';
    // GD match
    if (currentGd !== 'all' && itemGd !== currentGd) return false;
    // Category match
    if (currentFilter !== 'all' && item.category !== currentFilter) return false;
    // Severity match
    if (currentSeverity !== 'all' && item.severity !== currentSeverity) return false;
    // Search match
    if (currentSearch) {
      const matchPNo = (item.pNo || '').toLowerCase().includes(currentSearch);
      const matchGd = itemGd.toLowerCase().includes(currentSearch);
      const matchOp = (item.op || '').toLowerCase().includes(currentSearch);
      const matchDetail = (item.detail || '').toLowerCase().includes(currentSearch);
      const matchRow = String(item.rowNum).includes(currentSearch);
      if (!matchPNo && !matchGd && !matchOp && !matchDetail && !matchRow) return false;
    }
    return true;
  });

  if (filtered.length === 0) {
    tbody.innerHTML = '';
    emptyState.style.display = 'block';
    return;
  }

  emptyState.style.display = 'none';

  // Group by PGD so each PGD only appears once in the main list
  const grouped = [];
  const pMap = {};

  filtered.forEach(item => {
    const pNo = item.pNo || 'KHÔNG CÓ PGD';
    const itemGd = item.gd || analyzedResults.dispatchMap[pNo]?.gd || '';
    if (!pMap[pNo]) {
      pMap[pNo] = {
        pNo,
        gd: itemGd,
        items: [],
        severity: 'info',
        categories: new Set(),
        rowNums: new Set(),
        ops: new Set(),
        externalOps: new Set()
      };
      grouped.push(pMap[pNo]);
    }
    const g = pMap[pNo];
    g.items.push(item);
    g.categories.add(item.category);
    if (item.rowNum) g.rowNums.add(item.rowNum);
    if (item.op) g.ops.add(item.op);
    if (item.externalOps) item.externalOps.forEach(eo => g.externalOps.add(eo));
    if (item.severity === 'critical') g.severity = 'critical';
    else if (item.severity === 'warning' && g.severity !== 'critical') g.severity = 'warning';
  });

  tbody.innerHTML = grouped.map((g, idx) => {
    const sevBadge = g.severity === 'critical' 
      ? '<span class="badge badge-danger">Lỗi Nghiêm trọng</span>' 
      : g.severity === 'warning'
        ? '<span class="badge badge-warning">Cảnh báo</span>'
        : '<span class="badge badge-info">🏭 Gia công ngoài</span>';

    const catBadges = Array.from(g.categories).map(cat => getCategoryBadge(cat)).join(' ');
    const extList = Array.from(g.externalOps);
    const extBadgeHtml = extList.length > 0
      ? `<span class="badge" style="background: rgba(56, 189, 248, 0.15); color: #38bdf8; border: 1px solid rgba(56, 189, 248, 0.35);">🏭 Gia công ngoài: ${escapeHtml(extList.join(', '))}</span>`
      : '';
    const rowNumsList = Array.from(g.rowNums);
    const rowNumsStr = rowNumsList.length > 0 ? rowNumsList.map(r => '#' + r).join(', ') : '--';
    const opsStr = Array.from(g.ops).map(o => escapeHtml(o)).join('; ');

    let detailsHtml = '';
    if (g.items.length === 1) {
      const it = g.items[0];
      detailsHtml = `
        <div style="font-weight: 600; color: #e2e8f0; margin-bottom: 3px;">${escapeHtml(it.title)}</div>
        <div style="font-size: 12px; color: #94a3b8; line-height: 1.4;">${escapeHtml(it.detail)}</div>
        <div style="font-size: 11px; color: #38bdf8; margin-top: 4px;">💡 Khuyến nghị: ${escapeHtml(it.recommendation)}</div>
      `;
    } else {
      detailsHtml = `
        <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 8px;">
          <span class="badge ${g.severity === 'critical' ? 'badge-danger' : 'badge-warning'}" style="font-size: 11px;">
            Tổng ${g.items.length} vi phạm
          </span>
        </div>
        <div style="display: flex; flex-direction: column; gap: 6px;">
          ${g.items.map((it, i) => `
            <div style="padding: 7px 10px; background: rgba(255, 255, 255, 0.03); border-radius: 6px; border-left: 3px solid ${it.severity === 'critical' ? '#f43f5e' : '#f59e0b'};">
              <div style="font-weight: 600; color: #e2e8f0; font-size: 12px; display: flex; justify-content: space-between;">
                <span>${i + 1}. ${escapeHtml(it.title)}</span>
                <span style="color: #64748b; font-weight: normal; font-size: 11px;">Dòng #${it.rowNum}</span>
              </div>
              <div style="font-size: 11.5px; color: #94a3b8; line-height: 1.35; margin-top: 2px;">${escapeHtml(it.detail)}</div>
              <div style="font-size: 11px; color: #38bdf8; margin-top: 2px;">💡 ${escapeHtml(it.recommendation)}</div>
            </div>
          `).join('')}
        </div>
      `;
    }

    return `
      <tr>
        <td style="text-align: center; font-weight: 600; color: #64748b; font-size: 13px;">${idx + 1}</td>
        <td>
          <span class="code-tag" onclick="openDispatchTimeline('${g.pNo}')" title="Bấm để xem toàn bộ routing của lệnh">${escapeHtml(g.pNo)}</span>
          ${g.gd ? `<div style="margin-top: 5px;"><span class="badge badge-info" style="font-size: 10.5px; cursor: pointer;" onclick="filterByGd('${escapeHtml(g.gd)}')" title="Bấm để lọc theo đơn hàng ${escapeHtml(g.gd)}">${escapeHtml(g.gd)}</span></div>` : ''}
        </td>
        <td style="font-weight: 600; color: #94a3b8; font-size: 12px; line-height: 1.4;">${rowNumsStr}</td>
        <td>
          <div style="display: flex; flex-wrap: wrap; gap: 4px; margin-bottom: 5px;">${catBadges}${extBadgeHtml}</div>
          <div style="font-size: 11.5px; color: #cbd5e1; line-height: 1.3;">${opsStr}</div>
        </td>
        <td>${detailsHtml}</td>
        <td>${sevBadge}</td>
        <td style="text-align: right;">
          <button class="btn btn-secondary" style="padding: 6px 12px; font-size: 11px;" onclick="openDispatchTimeline('${g.pNo}')">
            Xem Routing
          </button>
        </td>
      </tr>
    `;
  }).join('');
}

function getCategoryBadge(cat) {
  switch (cat) {
    case 'weight': return '<span class="badge badge-danger">⚖️ Đơn trọng</span>';
    case 'bypass': return '<span class="badge badge-danger">🔀 Nhảy cóc</span>';
    case 'wip': return '<span class="badge badge-warning">⏳ Tồn công đoạn</span>';
    case 'outsource': return '<span class="badge badge-info">🏭 Gia công ngoài</span>';
    case 'duplicate': return '<span class="badge badge-danger">🔁 Trùng lặp</span>';
    case 'time': return '<span class="badge badge-warning">⏱️ Ngược thời gian</span>';
    case 'quantity': return '<span class="badge badge-danger">🔢 Sai số lượng</span>';
    case 'ticket': return '<span class="badge badge-danger">⚠️ Sai chứng từ</span>';
    default: return '<span class="badge badge-info">Logic</span>';
  }
}

// -------------------------------------------------------------
// DISPATCH ROUTING TIMELINE MODAL (ĐỘNG THEO TỪNG ĐƠN HÀNG)
// -------------------------------------------------------------
function openDispatchTimeline(pNo) {
  if (!pNo || pNo === 'Trống' || pNo === 'KHÔNG CÓ MÃ PGD') {
    showToast('Lệnh này không có mã phái công hợp lệ để xem routing!', 'warning');
    return;
  }

  const group = analyzedResults.dispatchMap[pNo];
  if (!group) {
    showToast(`Không tìm thấy dữ liệu cho mã ${pNo}`, 'warning');
    return;
  }

  const modal = document.getElementById('modalOverlay');
  document.getElementById('modalTitle').textContent = `Chi tiết Routing Lệnh Phái Công: ${pNo} (Đơn hàng: ${group.gd || 'Chung'})`;

  // Lấy chuỗi Routing động đã được học riêng cho đơn hàng này
  const gd = group.gd;
  let standardSteps = analyzedResults.inferredRoutings[gd] ? [...analyzedResults.inferredRoutings[gd]] : [];

  // Nếu không có routing động, lấy tất cả các bước xuất hiện trong group
  if (standardSteps.length === 0) {
    standardSteps = Array.from(new Set(group.rows.map(r => (r['报工工序'] || '').trim()).filter(Boolean)));
  }

  // Đảm bảo không sót bất kỳ công đoạn nào của PGD này
  group.rows.forEach(r => {
    const op = (r['报工工序'] || '').trim();
    if (op && !standardSteps.some(s => s.includes(op) || op.includes(s))) {
      standardSteps.push(op);
    }
  });

  const recordedMap = {};
  group.rows.forEach(r => {
    const op = (r['报工工序'] || '').trim();
    if (!recordedMap[op]) recordedMap[op] = [];
    recordedMap[op].push(r);
  });

  // Lấy tất cả lỗi liên quan đến lệnh PGD này để hiển thị trực tiếp trên từng bước Routing
  const pNoAnomalies = analyzedResults.anomalies.filter(a => a.pNo === pNo);
  const deficitAnomalies = pNoAnomalies.filter(a => a.id.startsWith('Q-DEFICIT'));
  const wipAnomalies = pNoAnomalies.filter(a => a.id.startsWith('WIP-PENDING'));

  function getAnomaliesForStep(stepName) {
    return pNoAnomalies.filter(a => {
      if (a.op && a.op.includes('➔')) {
        const targetOp = a.op.split('➔')[1];
        return opsMatch(targetOp, stepName);
      }
      return opsMatch(a.op, stepName);
    });
  }

  const timelineContainer = document.getElementById('timelineContainer');
  timelineContainer.innerHTML = standardSteps.map((stepName, stepIdx) => {
    // Tìm bản ghi tương ứng (ưu tiên khớp chính xác)
    const matchKey = Object.keys(recordedMap).find(k => k.trim() === stepName.trim())
      || Object.keys(recordedMap).find(k => opsMatch(k, stepName));
    const records = matchKey ? recordedMap[matchKey] : null;
    const stepAnomalies = getAnomaliesForStep(stepName);

    let nodeClass = 'node-ok';
    let nodeIcon = '✓';
    let statusText = '<span style="color: #34d399; font-weight: 600;">Đã hoàn thành</span>';
    let detailsHtml = '';

    if (!records || records.length === 0) {
      // Kiểm tra xem bước này có đang bị thâm hụt số lượng, tồn chờ báo công, hoặc là bước gia công ngoài không
      const gdRowsAll = analyzedResults.workOrderMap[gd] || [];
      const isExternalOrUnreportedStep = gdRowsAll.length > 0 && !gdRowsAll.some(r => opsMatch(r['报工工序'], stepName));

      const defAnomaly = deficitAnomalies.find(a => {
        const targetOp = a.op.includes('➔') ? a.op.split('➔')[1] : a.op;
        return opsMatch(targetOp, stepName);
      });
      const wipAnomaly = wipAnomalies.find(a => {
        const targetOp = a.op.includes('➔') ? a.op.split('➔')[1] : a.op;
        return opsMatch(targetOp, stepName);
      });

      if (defAnomaly) {
        nodeClass = 'node-warning';
        nodeIcon = '!';
        statusText = `<span style="color: #f43f5e; font-weight: 700;">⚠️ KẸT HẠN NGẠCH 结存数 (Thiếu số lượng chuyển giao)</span>`;
        detailsHtml = `
          <div style="padding: 8px 12px; background: rgba(244, 63, 94, 0.1); border-left: 3px solid #f43f5e; border-radius: 6px; margin-top: 5px;">
            <div style="font-weight: 600; color: #fca5a5; font-size: 12px;">${escapeHtml(defAnomaly.title)}</div>
            <div style="font-size: 11.5px; color: #cbd5e1; margin-top: 2px;">${escapeHtml(defAnomaly.detail)}</div>
            <div style="font-size: 11px; color: #38bdf8; margin-top: 4px;">💡 ${escapeHtml(defAnomaly.recommendation)}</div>
          </div>
        `;
      } else if (wipAnomaly) {
        nodeClass = 'node-warning';
        nodeIcon = '⏳';
        statusText = `<span style="color: #fbbf24; font-weight: 700;">⏳ ĐANG TỒN CHỜ BÁO CÔNG (WIP)</span>`;
        detailsHtml = `
          <div style="padding: 8px 12px; background: rgba(245, 158, 11, 0.1); border-left: 3px solid #f59e0b; border-radius: 6px; margin-top: 5px;">
            <div style="font-weight: 600; color: #fde68a; font-size: 12px;">${escapeHtml(wipAnomaly.title)}</div>
            <div style="font-size: 11.5px; color: #cbd5e1; margin-top: 2px;">${escapeHtml(wipAnomaly.detail)}</div>
            <div style="font-size: 11px; color: #38bdf8; margin-top: 4px;">💡 ${escapeHtml(wipAnomaly.recommendation)}</div>
          </div>
        `;
      } else if (isExternalOrUnreportedStep) {
        nodeClass = 'node-warning';
        nodeIcon = '🏭';
        statusText = '<span style="color: #38bdf8; font-weight: 700;">🏭 GIA CÔNG NGOÀI / KHÔNG BÁO CÔNG NỘI BỘ</span>';
        detailsHtml = `<span style="color: #94a3b8;">Toàn đơn ${escapeHtml(gd)} không phát sinh dòng báo công nội bộ cho bước này (hệ thống tự động bắc cầu sang công đoạn tiếp theo).</span>`;
      } else {
        nodeClass = 'node-bypass';
        nodeIcon = '✗';
        statusText = '<span style="color: #fb7185; font-weight: 700;">CHƯA THỰC HIỆN / BỎ QUA</span>';
        detailsHtml = `<span style="color: #fda4af;">Lệnh này chưa có bản ghi báo công cho công đoạn này.</span>`;
      }
    } else {
      const sortedRecs = [...records].sort((a, b) => {
        const tA = new Date(a['录单日期'] || a['开工时间'] || 0).getTime();
        const tB = new Date(b['录单日期'] || b['开工时间'] || 0).getTime();
        return tA - tB;
      });
      const rec = sortedRecs[0];
      const sumGood = sortedRecs.reduce((acc, x) => acc + parseQty(x['良品数']), 0);
      const sumDefect = sortedRecs.reduce((acc, x) => acc + parseQty(x['不良待判数']), 0);
      const warehouses = Array.from(new Set(sortedRecs.map(x => (x['仓库'] || '').trim()).filter(Boolean)));
      const creators = Array.from(new Set(sortedRecs.map(x => (x['创建人'] || '').trim()).filter(Boolean)));
      const weight = rec['单重'] ? rec['单重'] + ' g' : '--';
      const dateStr = sortedRecs.map(x => x['录单日期'] ? formatDate(x['录单日期']) : '').filter(Boolean).join(' / ') || '--';

      const isSplit = sortedRecs.length > 1;
      const goodSummary = isSplit
        ? `${sumGood.toLocaleString()} con đạt (${sortedRecs.map(x => parseQty(x['良品数'])).join(' + ')})`
        : `${sumGood.toLocaleString()} con đạt`;

      const hasCritical = stepAnomalies.some(a => a.severity === 'critical');
      const hasWarning = stepAnomalies.some(a => a.severity === 'warning');

      if (hasCritical) {
        nodeClass = 'node-bypass';
        nodeIcon = '!';
        statusText = `<span style="color: #fb7185; font-weight: 700;">⚠️ Lỗi tại công đoạn (${stepAnomalies.length})</span>`;
      } else if (hasWarning) {
        nodeClass = 'node-warning';
        nodeIcon = '!';
        statusText = `<span style="color: #fbbf24; font-weight: 700;">⚠️ Cảnh báo (${isSplit ? `Cộng dồn ${sortedRecs.length} phiếu` : 'Chưa báo đủ'})</span>`;
      } else if (isSplit) {
        statusText = `<span style="color: #34d399; font-weight: 600;">Đã hoàn thành (Cộng dồn ${sortedRecs.length} phiếu ✓)</span>`;
      }

      const ticketsHtml = sortedRecs
        .map(x => `${escapeHtml(x['报工单号'] || '--')} (#${x._rowNum}: ${parseQty(x['良品数'])}đ${parseQty(x['不良待判数']) > 0 ? '+' + parseQty(x['不良待判数']) + 'p' : ''})`)
        .join(', ');

      const stepAlertsHtml = stepAnomalies.map(a => `
        <div style="padding: 8px 12px; background: ${a.severity === 'critical' ? 'rgba(244, 63, 94, 0.1)' : 'rgba(245, 158, 11, 0.1)'}; border-left: 3px solid ${a.severity === 'critical' ? '#f43f5e' : '#f59e0b'}; border-radius: 6px; margin-top: 6px;">
          <div style="font-weight: 600; color: ${a.severity === 'critical' ? '#fca5a5' : '#fcd34d'}; font-size: 12px;">${escapeHtml(a.title)}</div>
          <div style="font-size: 11.5px; color: #cbd5e1; margin-top: 2px;">${escapeHtml(a.detail)}</div>
          <div style="font-size: 11px; color: #38bdf8; margin-top: 4px;">💡 ${escapeHtml(a.recommendation)}</div>
        </div>
      `).join('');

      detailsHtml = `
        <div class="timeline-details">
          <span>📦 Lương phẩm: <strong>${goodSummary}</strong></span>
          ${sumDefect > 0 ? `<span style="color: #f43f5e;">❌ Bất lương: <strong>${sumDefect.toLocaleString()} con phế</strong></span>` : ''}
          ${warehouses.length > 0 ? `<span style="color: #fbbf24;">🏪 Kho: <strong>${escapeHtml(warehouses.join(', '))}</strong></span>` : ''}
          <span>⚖️ Đơn trọng: <strong>${escapeHtml(weight)}</strong></span>
          <span>📅 Ngày nhập: <strong>${escapeHtml(dateStr)}</strong></span>
          <span>👤 Người nhập: <strong>${escapeHtml(creators.join(', ') || '--')}</strong></span>
          <span>📄 Phiếu: <strong>${ticketsHtml}</strong></span>
        </div>
        ${stepAlertsHtml}
      `;
    }

    return `
      <div class="timeline-item">
        <div class="timeline-node ${nodeClass}">${nodeIcon}</div>
        <div class="timeline-content">
          <div class="timeline-title-row">
            <span class="timeline-title">Bước ${stepIdx + 1}: ${escapeHtml(stepName)}</span>
            ${statusText}
          </div>
          ${detailsHtml}
        </div>
      </div>
    `;
  }).join('');

  modal.classList.add('active');
}

function closeModal() {
  document.getElementById('modalOverlay').classList.remove('active');
}

// -------------------------------------------------------------
// EXPORTING AND UTILITIES
// -------------------------------------------------------------
function exportAnomaliesExcel() {
  if (analyzedResults.anomalies.length === 0) {
    showToast('Không có dữ liệu lỗi để xuất!', 'warning');
    return;
  }

  // Group by PGD so each row in Excel is 1 PGD
  const pMap = {};
  const grouped = [];
  analyzedResults.anomalies.forEach(item => {
    const pNo = item.pNo || 'KHÔNG CÓ PGD';
    if (!pMap[pNo]) {
      pMap[pNo] = { pNo, items: [], severity: 'warning', rowNums: new Set(), ops: new Set() };
      grouped.push(pMap[pNo]);
    }
    pMap[pNo].items.push(item);
    if (item.rowNum) pMap[pNo].rowNums.add(item.rowNum);
    if (item.op) pMap[pNo].ops.add(item.op);
    if (item.severity === 'critical') pMap[pNo].severity = 'critical';
  });

  const exportData = grouped.map((g, idx) => ({
    'STT': idx + 1,
    'Mã lệnh phái công (PGD)': g.pNo,
    'Dòng Excel liên quan': Array.from(g.rowNums).map(r => '#' + r).join(', '),
    'Số lượng vi phạm': g.items.length,
    'Mức độ': g.severity === 'critical' ? 'LỖI NGHIÊM TRỌNG' : 'CẢNH BÁO',
    'Các công đoạn liên quan': Array.from(g.ops).join('; '),
    'Chi tiết các vi phạm': g.items.map((x, i) => `${i + 1}. [Dòng #${x.rowNum}] ${x.title}: ${x.detail}`).join(' | '),
    'Khuyến nghị khắc phục': g.items.map(x => x.recommendation).filter(Boolean).join(' | ')
  }));

  const worksheet = XLSX.utils.json_to_sheet(exportData);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Loi_Theo_PGD');

  XLSX.writeFile(workbook, `Bao_Cao_Loi_Theo_PGD_${new Date().toISOString().slice(0,10)}.xlsx`);
  showToast('Đã xuất file Excel theo PGD thành công!', 'success');
}

function copyErrorReport() {
  if (analyzedResults.anomalies.length === 0) {
    showToast('Không có dữ liệu để sao chép!', 'warning');
    return;
  }

  const summary = [
    `=== BÁO CÁO TỔNG HỢP LỖI BÁO CÔNG MES/ERP ===`,
    `Tổng dòng kiểm tra: ${analyzedResults.kpis.totalRows}`,
    `Tổng số lệnh phái công: ${analyzedResults.kpis.totalDispatches}`,
    `Lỗi nghiêm trọng: ${analyzedResults.kpis.criticalErrors}`,
    `Cảnh báo logic: ${analyzedResults.kpis.warnings}`,
    `Điểm tin cậy dữ liệu: ${analyzedResults.kpis.integrityScore}%`,
    ``,
    `--- CÁC LỖI ĐIỂN HÌNH THEO MÃ ---`
  ];

  analyzedResults.anomalies.forEach((a, i) => {
    summary.push(`${i + 1}. [${a.pNo}] [Dòng #${a.rowNum}] ${a.title}: ${a.detail}`);
  });

  navigator.clipboard.writeText(summary.join('\n')).then(() => {
    showToast('Đã sao chép báo cáo vào Clipboard!', 'success');
  }).catch(() => {
    showToast('Không thể sao chép tự động, vui lòng thử lại!', 'danger');
  });
}

function showToast(message, type = 'info') {
  const container = document.getElementById('toastContainer');
  const toast = document.createElement('div');
  toast.className = `toast`;
  if (type === 'danger') toast.style.borderLeftColor = '#f43f5e';
  if (type === 'success') toast.style.borderLeftColor = '#10b981';
  if (type === 'warning') toast.style.borderLeftColor = '#f59e0b';

  toast.innerHTML = `<span>${escapeHtml(message)}</span>`;
  container.appendChild(toast);

  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transform = 'translateY(10px)';
    setTimeout(() => toast.remove(), 300);
  }, 3500);
}

function formatDate(isoStr) {
  if (!isoStr) return '--';
  try {
    const d = new Date(isoStr);
    if (isNaN(d.getTime())) return isoStr;
    const day = String(d.getDate()).padStart(2, '0');
    const month = String(d.getMonth() + 1).padStart(2, '0');
    const year = d.getFullYear();
    const hours = String(d.getHours()).padStart(2, '0');
    const mins = String(d.getMinutes()).padStart(2, '0');
    return `${day}/${month}/${year} ${hours}:${mins}`;
  } catch (e) {
    return isoStr;
  }
}

function escapeHtml(str) {
  if (!str) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}
