/* MVP: Excel(과거 2년) 업로드 -> 작성일/키워드 검색 -> 행 선택 -> 내년 초안 생성 -> 편집/내보내기
 * 단일 페이지 HTML + SheetJS(CDN) 기반으로 MVP를 빠르게 구현합니다.
 */

const REQUIRED_HEADERS = ["업무", "담당자", "작성일"];
const REQUIRED_THIS_YEAR_HEADERS = ["업무명", "시작일", "종료일"];
const EXPORT_HEADERS = ["업무명", "담당자명", "시작일", "종료일", "상태"];
const STATUS_OPTIONS = ["예정", "진행", "완료"];

const pastRows = []; // { 업무, 담당자, 작성일Date, 작성일YMD }
let selectedPastIndexes = new Set(); // of indexes in pastRows
let draftRows = []; // { 업무명, 담당자명, 시작일YMD, 종료일YMD, 상태 }
let currentSearchResults = []; // { row, pastIndex }[]

// 올해 일정(사용자가 업로드한 실제 일정)
const THIS_YEAR = new Date().getFullYear();
let thisYearRows = []; // { 업무명, 시작일YMD, 종료일YMD }
let calendarMonth = new Date().getMonth(); // 0-based

const modal = {
  overlay: document.getElementById("modalOverlay"),
  content: document.getElementById("modalContent"),
  title: document.getElementById("modalTitle"),
  body: document.getElementById("modalBody"),
  closeBtn: document.getElementById("modalCloseBtn"),
};

function openModal(title, htmlBody) {
  if (!modal.overlay) return;
  modal.title.textContent = title;
  modal.body.innerHTML = htmlBody || "";
  modal.overlay.hidden = false;
  modal.overlay.style.display = "flex";
}

function closeModal() {
  if (!modal.overlay) return;
  modal.overlay.hidden = true;
  modal.overlay.style.display = "none";
}

const el = {
  pastFileInput: document.getElementById("pastFileInput"),
  selectedFileName: document.getElementById("selectedFileName"),
  selectAllPast: document.getElementById("selectAllPast"),
  uploadMsg: document.getElementById("uploadMsg"),
  fromDate: document.getElementById("fromDate"),
  toDate: document.getElementById("toDate"),
  keyword: document.getElementById("keyword"),
  searchBtn: document.getElementById("searchBtn"),
  createDraftBtn: document.getElementById("createDraftBtn"),
  searchMsg: document.getElementById("searchMsg"),
  resultsTableBody: document.querySelector("#resultsTable tbody"),
  selectionHint: document.getElementById("selectionHint"),
  clearDraftBtn: document.getElementById("clearDraftBtn"),
  draftTableBody: document.querySelector("#draftTable tbody"),
  exportBtn: document.getElementById("exportBtn"),
  exportMsg: document.getElementById("exportMsg"),

  thisYearFileInput: document.getElementById("thisYearFileInput"),
  thisYearSelectedFileName: document.getElementById("thisYearSelectedFileName"),
  thisYearUploadMsg: document.getElementById("thisYearUploadMsg"),
  prevMonthBtn: document.getElementById("prevMonthBtn"),
  nextMonthBtn: document.getElementById("nextMonthBtn"),
  monthLabel: document.getElementById("monthLabel"),
  calendarGrid: document.getElementById("calendarGrid"),
  calendarMsg: document.getElementById("calendarMsg"),
};

function setMsg(target, msg) {
  target.textContent = msg || "";
}

function setEnabled(btn, enabled) {
  btn.disabled = !enabled;
}

function normalizeHeader(s) {
  return String(s ?? "")
    .trim()
    .toLowerCase();
}

function excelSerialToDate(serial) {
  // Excel serial -> UTC date
  // 25569 = days between 1899-12-30 and 1970-01-01
  const days = Math.floor(serial);
  const utcMillis = (days - 25569) * 24 * 60 * 60 * 1000;
  return new Date(utcMillis);
}

function formatYMD(dateObj) {
  // dateObj assumed to represent a UTC midnight moment
  return dateObj.toISOString().slice(0, 10);
}

function parseYMDToUtcDate(ymd) {
  // input type="date" returns YYYY-MM-DD
  if (!ymd) return null;
  const d = new Date(`${ymd}T00:00:00Z`);
  if (Number.isNaN(d.getTime())) return null;
  return d;
}

function parseDateValue(v) {
  if (v === null || v === undefined) return null;
  if (typeof v === "number" && Number.isFinite(v)) {
    const dt = excelSerialToDate(v);
    if (Number.isNaN(dt.getTime())) return null;
    return { dt, ymd: formatYMD(dt) };
  }

  // Sometimes libraries return Date already
  if (v instanceof Date) {
    if (Number.isNaN(v.getTime())) return null;
    return { dt: v, ymd: formatYMD(v) };
  }

  const s = String(v).trim();
  if (!s) return null;

  // 1) YYYY-MM-DD / YYYY/MM/DD / YYYY.MM.DD
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (m) {
    const y = Number(m[1]);
    const mo = Number(m[2]) - 1;
    const d = Number(m[3]);
    const dt = new Date(Date.UTC(y, mo, d));
    if (Number.isNaN(dt.getTime())) return null;
    return { dt, ymd: formatYMD(dt) };
  }

  // 2) YYYY년 M월 D일
  m = s.match(/^(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일$/);
  if (m) {
    const y = Number(m[1]);
    const mo = Number(m[2]) - 1;
    const d = Number(m[3]);
    const dt = new Date(Date.UTC(y, mo, d));
    if (Number.isNaN(dt.getTime())) return null;
    return { dt, ymd: formatYMD(dt) };
  }

  // 3) M/D/YYYY
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
  if (m) {
    const mo = Number(m[1]) - 1;
    const d = Number(m[2]);
    const y = Number(m[3]);
    const dt = new Date(Date.UTC(y, mo, d));
    if (Number.isNaN(dt.getTime())) return null;
    return { dt, ymd: formatYMD(dt) };
  }

  // 4) Fallback to Date.parse
  const parsed = new Date(s);
  if (Number.isNaN(parsed.getTime())) return null;
  return { dt: parsed, ymd: formatYMD(parsed) };
}

function addYearsPreserveMonthDayUTC(dateObj, years) {
  const y = dateObj.getUTCFullYear() + years;
  const m = dateObj.getUTCMonth();
  const d = dateObj.getUTCDate();
  let dt = new Date(Date.UTC(y, m, d));
  // Handle invalid day (e.g., Feb 29)
  if (dt.getUTCDate() !== d) {
    dt = new Date(Date.UTC(y, m + 1, 0)); // last day of month
  }
  return dt;
}

function setYearPreserveMonthDayUTC(dateObj, year) {
  const m = dateObj.getUTCMonth();
  const d = dateObj.getUTCDate();
  let dt = new Date(Date.UTC(year, m, d));
  // Handle invalid day (e.g., Feb 29)
  if (dt.getUTCDate() !== d) {
    dt = new Date(Date.UTC(year, m + 1, 0)); // last day of month
  }
  return dt;
}

function resetAll(opts = {}) {
  const {
    clearUploadMsg = true,
    clearSelectedFileName = true,
    clearFileInputValue = true,
  } = opts;
  pastRows.length = 0;
  selectedPastIndexes = new Set();
  draftRows = [];
  if (el.selectedFileName && clearSelectedFileName) el.selectedFileName.textContent = "";
  if (el.pastFileInput && clearFileInputValue) el.pastFileInput.value = "";
  if (clearUploadMsg) setMsg(el.uploadMsg, "");
  setMsg(el.searchMsg, "");
  setMsg(el.exportMsg, "");
  el.resultsTableBody.innerHTML = "";
  el.selectionHint.textContent = "";
  el.draftTableBody.innerHTML = "";
  el.keyword.value = "";
  el.fromDate.value = "";
  el.toDate.value = "";
  if (el.selectAllPast) {
    el.selectAllPast.checked = false;
    el.selectAllPast.indeterminate = false;
  }
  setEnabled(el.searchBtn, false);
  setEnabled(el.createDraftBtn, false);
  setEnabled(el.exportBtn, false);
  setEnabled(el.clearDraftBtn, false);

  updateMonthNavButtons();
  renderCalendar();
}

function getCheckedSelectionCount() {
  return selectedPastIndexes.size;
}

function updateSelectionHintAndButtons() {
  if (el.selectionHint)
    el.selectionHint.textContent = `선택된 항목: ${getCheckedSelectionCount()}개`;
  if (el.createDraftBtn) setEnabled(el.createDraftBtn, getCheckedSelectionCount() > 0);
}

function syncSelectAllState() {
  if (!el.selectAllPast) return;

  const total = currentSearchResults.length;
  if (total === 0) {
    el.selectAllPast.checked = false;
    el.selectAllPast.indeterminate = false;
    return;
  }

  let selectedCount = 0;
  for (const { pastIndex } of currentSearchResults) {
    if (selectedPastIndexes.has(pastIndex)) selectedCount++;
  }

  if (selectedCount === 0) {
    el.selectAllPast.checked = false;
    el.selectAllPast.indeterminate = false;
  } else if (selectedCount === total) {
    el.selectAllPast.checked = true;
    el.selectAllPast.indeterminate = false;
  } else {
    el.selectAllPast.checked = false;
    el.selectAllPast.indeterminate = true;
  }
}

function renderResultsTable(rows) {
  currentSearchResults = rows;
  el.resultsTableBody.innerHTML = "";

  if (rows.length === 0) {
    el.resultsTableBody.innerHTML =
      '<tr><td colspan="4" style="color:var(--muted);padding:14px;">검색 결과가 없습니다.</td></tr>';
    syncSelectAllState();
    updateSelectionHintAndButtons();
    return;
  }

  for (const { row, pastIndex } of rows) {
    const tr = document.createElement("tr");

    const tdSel = document.createElement("td");
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = selectedPastIndexes.has(pastIndex);
    checkbox.addEventListener("change", () => {
      if (checkbox.checked) selectedPastIndexes.add(pastIndex);
      else selectedPastIndexes.delete(pastIndex);
      updateSelectionHintAndButtons();
      syncSelectAllState();
    });
    tdSel.appendChild(checkbox);

    const tdBiz = document.createElement("td");
    tdBiz.textContent = row.업무;

    const tdOwner = document.createElement("td");
    tdOwner.textContent = row.담당자;

    const tdDate = document.createElement("td");
    tdDate.textContent = row.작성일YMD;

    tr.appendChild(tdSel);
    tr.appendChild(tdBiz);
    tr.appendChild(tdOwner);
    tr.appendChild(tdDate);
    el.resultsTableBody.appendChild(tr);
  }

  updateSelectionHintAndButtons();
  syncSelectAllState();
}

function renderDraftTable() {
  el.draftTableBody.innerHTML = "";

  if (draftRows.length === 0) {
    el.draftTableBody.innerHTML =
      '<tr><td colspan="6" style="color:var(--muted);padding:14px;">초안이 비어 있습니다.</td></tr>';
    return;
  }

  draftRows.forEach((r, idx) => {
    const tr = document.createElement("tr");

    const tdBizName = document.createElement("td");
    tdBizName.textContent = r.업무명;

    const tdOwnerName = document.createElement("td");
    tdOwnerName.textContent = r.담당자명;

    const tdStart = document.createElement("td");
    const startInput = document.createElement("input");
    startInput.type = "date";
    startInput.value = r.시작일;
    startInput.addEventListener("change", () => {
      draftRows[idx].시작일 = startInput.value;
      renderCalendar();
    });
    tdStart.appendChild(startInput);

    const tdEnd = document.createElement("td");
    const endInput = document.createElement("input");
    endInput.type = "date";
    endInput.value = r.종료일;
    endInput.addEventListener("change", () => {
      draftRows[idx].종료일 = endInput.value;
    });
    tdEnd.appendChild(endInput);

    const tdStatus = document.createElement("td");
    const select = document.createElement("select");
    STATUS_OPTIONS.forEach((opt) => {
      const o = document.createElement("option");
      o.value = opt;
      o.textContent = opt;
      if (r.상태 === opt) o.selected = true;
      select.appendChild(o);
    });
    select.addEventListener("change", () => {
      draftRows[idx].상태 = select.value;
      renderCalendar();
    });
    tdStatus.appendChild(select);

    const tdDel = document.createElement("td");
    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.textContent = "삭제";
    delBtn.addEventListener("click", () => {
      draftRows = draftRows.filter((_, i) => i !== idx);
      renderDraftTable();
      setEnabled(el.exportBtn, draftRows.length > 0);
      renderCalendar();
    });
    tdDel.appendChild(delBtn);

    tr.appendChild(tdBizName);
    tr.appendChild(tdOwnerName);
    tr.appendChild(tdStart);
    tr.appendChild(tdEnd);
    tr.appendChild(tdStatus);
    tr.appendChild(tdDel);

    el.draftTableBody.appendChild(tr);
  });
}

function formatYMDFromParts(year, month0, day) {
  const mm = String(month0 + 1).padStart(2, "0");
  const dd = String(day).padStart(2, "0");
  return `${year}-${mm}-${dd}`;
}

function buildDraftEventsByDate() {
  const map = new Map(); // ymd -> array
  for (const r of draftRows) {
    const ymd = r.시작일;
    if (!ymd) continue;
    const arr = map.get(ymd) || [];
    arr.push({
      type: "draft",
      업무명: r.업무명,
      담당자명: r.담당자명,
      작성연도: r.작성연도,
      작성일YMD: r.작성일YMD,
      상태: r.상태,
      종료일: r.종료일,
    });
    map.set(ymd, arr);
  }
  return map;
}

function buildThisYearEventsByDate() {
  const map = new Map(); // ymd -> array
  for (const r of thisYearRows) {
    const ymd = r.시작일YMD;
    if (!ymd) continue;
    const arr = map.get(ymd) || [];
    arr.push({
      type: "actual",
      업무명: r.업무명,
      시작일YMD: r.시작일YMD,
      종료일YMD: r.종료일YMD,
    });
    map.set(ymd, arr);
  }
  return map;
}

function renderCalendar() {
  if (!el.calendarGrid) return;

  const year = THIS_YEAR;
  const month = calendarMonth; // 0-based
  const firstDow = new Date(Date.UTC(year, month, 1)).getUTCDay(); // 0=Sun
  const daysInMonth = new Date(Date.UTC(year, month + 1, 0)).getUTCDate();

  const draftByDate = buildDraftEventsByDate();
  const actualByDate = buildThisYearEventsByDate();

  // monthLabel
  if (el.monthLabel) {
    const mm = String(month + 1).padStart(2, "0");
    el.monthLabel.textContent = `${year}년 ${mm}월`;
  }

  const gridCells = [];
  const totalCells = 42; // 6 weeks
  for (let idx = 0; idx < totalCells; idx++) {
    const dayNum = idx - firstDow + 1;
    if (dayNum < 1 || dayNum > daysInMonth) {
      gridCells.push({ empty: true });
      continue;
    }

    const ymd = formatYMDFromParts(year, month, dayNum);
    gridCells.push({
      empty: false,
      ymd,
      dayNum,
    });
  }

  el.calendarGrid.innerHTML = "";
  const maxLinesPerCell = 3;

  for (const cell of gridCells) {
    const div = document.createElement("div");
    div.className = "calendarCell";

    if (cell.empty) {
      div.classList.add("isEmpty");
      el.calendarGrid.appendChild(div);
      continue;
    }

    const ymd = cell.ymd;
    const draftEvents = draftByDate.get(ymd) || [];
    const actualEvents = actualByDate.get(ymd) || [];

    const allEvents = [];
    for (const ev of draftEvents) allEvents.push(ev);
    for (const ev of actualEvents) allEvents.push(ev);

    div.innerHTML = `<div class="calendarDate">${cell.dayNum}</div>`;

    if (allEvents.length > 0) {
      const shown = allEvents.slice(0, maxLinesPerCell);
      for (const ev of shown) {
        let text = "";
        if (ev.type === "draft") {
          // 과거 일정은 완료 상태를 표시하지 않고, 작성일 정보를 표시한다.
          text = `작성연도 ${ev.작성연도} / 작성일 ${ev.작성일YMD} - ${ev.담당자명} - ${ev.업무명}`;
        } else {
          text = `[올해] ${ev.업무명}`;
          // 시작/종료가 다른 경우만 간단히 표시
          if (ev.시작일YMD && ev.종료일YMD && ev.시작일YMD !== ev.종료일YMD) {
            text += ` (${ev.시작일YMD}~${ev.종료일YMD})`;
          }
        }

        const line = document.createElement("div");
        line.className = `eventLine ${ev.type === "draft" ? "draft" : "actual"}`;
        line.textContent = text;
        div.appendChild(line);
      }

      if (allEvents.length > maxLinesPerCell) {
        const more = document.createElement("div");
        more.className = "eventMore";
        more.textContent = `+${allEvents.length - maxLinesPerCell}개`;
        div.appendChild(more);
      }
    }

    if (actualEvents.length > 0) {
      div.classList.add("hasActual");
    }

    // 클릭 시 해당 날짜의 전체 내용을 크게 표시
    if (!cell.empty) {
      div.style.cursor = "pointer";
      div.addEventListener("click", () => {
        const title = cell.ymd;

        const listItems = [];
        for (const ev of allEvents) {
          if (ev.type === "draft") {
            const owner = ev.담당자명 ? ` / ${ev.담당자명}` : "";
            listItems.push(
              `<div class="modalEvent draft"><div class="modalEventTitle">작성연도 ${ev.작성연도} / 작성일 ${ev.작성일YMD}</div><div>${ev.업무명}${owner}</div></div>`
            );
          } else {
            let sub = "";
            if (ev.시작일YMD && ev.종료일YMD && ev.시작일YMD !== ev.종료일YMD) {
              sub = ` (${ev.시작일YMD}~${ev.종료일YMD})`;
            }
            listItems.push(
              `<div class="modalEvent actual"><div class="modalEventTitle">올해 일정</div><div>${ev.업무명}${sub}</div></div>`
            );
          }
        }

        openModal(title, listItems.join(""));
      });
    }

    el.calendarGrid.appendChild(div);

    // 글자 크기 자동 축소(칸 높이를 벗어나면 1px 단위로 축소)
    // - 셀을 DOM에 붙인 뒤에 측정해야 정확하다.
    adjustCalendarCellTextSize(div);
  }

  if (el.calendarMsg) {
    const draftCount = draftRows.length;
    const actualCount = thisYearRows.length;
    el.calendarMsg.textContent =
      draftCount === 0 && actualCount === 0
        ? "달력에 표시할 데이터가 없습니다. 초안 생성 또는 올해 엑셀 업로드를 해주세요."
        : `초안 ${draftCount}개 + 올해 ${actualCount}개 표시 중`;
  }
}

function adjustCalendarCellTextSize(cellDiv) {
  // eventLine만 대상으로 축소
  const lines = Array.from(cellDiv.querySelectorAll(".eventLine"));
  if (lines.length === 0) return;

  const cellRect = cellDiv.getBoundingClientRect();
  const cellBottom = cellRect.bottom;

  // 최소 글자 크기
  let fontSize = 12;
  const minFont = 9;
  const step = 1;

  // 한번에 적용하기 위해 set
  for (const line of lines) {
    line.style.fontSize = `${fontSize}px`;
  }

  // 클립되어도 레이아웃 박스는 계산되므로, 실제로 요소 바닥이 셀 바닥을 넘는지로 판단
  const overflows = () => {
    const rectsCell = cellDiv.getBoundingClientRect();
    const bottom = rectsCell.bottom;
    for (const line of lines) {
      const r = line.getBoundingClientRect();
      if (r.bottom > bottom + 0.5) return true;
    }
    return false;
  };

  // 필요하면 축소
  while (fontSize > minFont && overflows()) {
    fontSize -= step;
    for (const line of lines) {
      line.style.fontSize = `${fontSize}px`;
    }
  }
}

function updateMonthNavButtons() {
  if (el.prevMonthBtn) el.prevMonthBtn.disabled = calendarMonth <= 0;
  if (el.nextMonthBtn) el.nextMonthBtn.disabled = calendarMonth >= 11;
}

function setSearchEnabled() {
  // past file loaded => allow search
  setEnabled(el.searchBtn, pastRows.length > 0);
}

async function handlePastUpload(file) {
  resetAll({ clearFileInputValue: false });
  setEnabled(el.searchBtn, false);
  setEnabled(el.createDraftBtn, false);

  try {
    if (typeof XLSX === "undefined") {
      throw new Error(
        "SheetJS(XLSX)를 로드하지 못했습니다. CDN 접근(인터넷/프록시)이 허용되는지 확인해 주세요. (CDN 스크립트: xlsx@latest)"
      );
    }

    if (el.selectedFileName) el.selectedFileName.textContent = `선택된 파일: ${file.name}`;
    setMsg(el.uploadMsg, "엑셀 업로드 처리 중...");

    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const wsName = wb.SheetNames[0];
    if (!wsName) throw new Error("워크시트를 찾지 못했습니다.");
    const ws = wb.Sheets[wsName];

    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
    if (!rows || rows.length < 2) {
      throw new Error("유효한 데이터가 없습니다.");
    }

    const headerRow = rows[0].map((h) => String(h ?? "").trim());
    const headerMap = new Map();
    headerRow.forEach((h, idx) => {
      const key = normalizeHeader(h);
      if (!key) return;
      headerMap.set(key, idx);
    });

    const missing = REQUIRED_HEADERS.filter(
      (h) => !headerMap.has(normalizeHeader(h))
    );
    if (missing.length > 0) {
      setMsg(el.uploadMsg, "필수 헤더를 확인하세요: 업무/담당자/작성일");
      el.pastFileInput.value = "";
      return;
    }

    const idxBiz = headerMap.get(normalizeHeader("업무"));
    const idxOwner = headerMap.get(normalizeHeader("담당자"));
    const idxDate = headerMap.get(normalizeHeader("작성일"));

    let skipped = 0;
    let accepted = 0;

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      const 업무 = String(row[idxBiz] ?? "").trim();
      const 담당자 = String(row[idxOwner] ?? "").trim();
      const 작성일Raw = row[idxDate];

      const parsedDate = parseDateValue(작성일Raw);

      const isInvalid =
        !업무 || !담당자 || !parsedDate || !parsedDate.ymd;
      if (isInvalid) {
        skipped++;
        continue;
      }

      accepted++;
      pastRows.push({
        업무,
        담당자,
        작성일Date: parsedDate.dt,
        작성일YMD: parsedDate.ymd,
      });
    }

    if (accepted === 0) {
      setMsg(el.uploadMsg, "유효한 행을 찾지 못했습니다. 업로드 형식을 확인해 주세요.");
      el.pastFileInput.value = "";
      return;
    }

    setMsg(
      el.uploadMsg,
      skipped > 0
        ? `업로드 완료. 일부 행이 스킵되었습니다. 제외된 행 수: ${skipped}`
        : "업로드 완료."
    );

    setSearchEnabled();
    setEnabled(el.clearDraftBtn, false);
    el.draftTableBody.innerHTML = "";
    setEnabled(el.exportBtn, false);
    setEnabled(el.createDraftBtn, false);
    el.selectionHint.textContent = "선택된 항목: 0개";
    // 같은 파일을 다시 선택해도 change 이벤트가 발생하도록 성공 시점에만 초기화
    el.pastFileInput.value = "";
  } catch (e) {
    setMsg(el.uploadMsg, `업로드 실패: ${e?.message || String(e)}`);
    el.pastFileInput.value = "";
    // 오류 메시지는 화면에 남겨야 원인을 확인할 수 있음
    resetAll({ clearUploadMsg: false });
  }
}

async function handleThisYearUpload(file) {
  if (!el.thisYearFileInput) return;
  setMsg(el.thisYearUploadMsg, "올해 엑셀 업로드 처리 중...");

  try {
    if (typeof XLSX === "undefined") {
      throw new Error(
        "SheetJS(XLSX)를 로드하지 못했습니다. CDN 접근(인터넷/프록시)이 허용되는지 확인해 주세요."
      );
    }

    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const wsName = wb.SheetNames[0];
    if (!wsName) throw new Error("워크시트를 찾지 못했습니다.");
    const ws = wb.Sheets[wsName];

    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
    if (!rows || rows.length < 2) {
      throw new Error("유효한 데이터가 없습니다.");
    }

    const headerRow = rows[0].map((h) => String(h ?? "").trim());
    const headerMap = new Map();
    headerRow.forEach((h, idx) => {
      const key = normalizeHeader(h);
      if (!key) return;
      headerMap.set(key, idx);
    });

    const missing = REQUIRED_THIS_YEAR_HEADERS.filter(
      (h) => !headerMap.has(normalizeHeader(h))
    );
    if (missing.length > 0) {
      setMsg(
        el.thisYearUploadMsg,
        "필수 헤더를 확인하세요: 업무명/시작일/종료일"
      );
      el.thisYearFileInput.value = "";
      return;
    }

    const idxBizName = headerMap.get(normalizeHeader("업무명"));
    const idxStart = headerMap.get(normalizeHeader("시작일"));
    const idxEnd = headerMap.get(normalizeHeader("종료일"));

    let skipped = 0;
    let accepted = 0;
    const next = [];

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      const 업무명 = String(row[idxBizName] ?? "").trim();
      const startRaw = row[idxStart];
      const endRaw = row[idxEnd];

      const startParsed = parseDateValue(startRaw);
      const endParsed = parseDateValue(endRaw);

      const isInvalid = !업무명 || !startParsed || !endParsed || !startParsed.ymd || !endParsed.ymd;
      if (isInvalid) {
        skipped++;
        continue;
      }

      accepted++;
      next.push({
        업무명,
        시작일YMD: startParsed.ymd,
        종료일YMD: endParsed.ymd,
      });
    }

    if (accepted === 0) {
      setMsg(el.thisYearUploadMsg, "유효한 행을 찾지 못했습니다. 업로드 형식을 확인해 주세요.");
      el.thisYearFileInput.value = "";
      return;
    }

    thisYearRows = next;
    if (el.thisYearSelectedFileName) {
      el.thisYearSelectedFileName.textContent = `선택된 파일: ${file.name}`;
    }

    setMsg(
      el.thisYearUploadMsg,
      skipped > 0
        ? `업로드 완료. 일부 행이 스킵되었습니다. 제외된 행 수: ${skipped}`
        : "업로드 완료."
    );

    el.thisYearFileInput.value = "";
    renderCalendar();
  } catch (e) {
    setMsg(el.thisYearUploadMsg, `업로드 실패: ${e?.message || String(e)}`);
    el.thisYearFileInput.value = "";
  }
}

function searchPastRows() {
  setMsg(el.searchMsg, "");
  const from = parseYMDToUtcDate(el.fromDate.value);
  const to = parseYMDToUtcDate(el.toDate.value);
  const keyword = (el.keyword.value || "").trim().toLowerCase();

  const filtered = [];
  for (let i = 0; i < pastRows.length; i++) {
    const r = pastRows[i];
    if (from && r.작성일Date < from) continue;
    if (to && r.작성일Date > to) continue;
    if (keyword) {
      const biz = (r.업무 || "").toLowerCase();
      const owner = (r.담당자 || "").toLowerCase();
      if (!biz.includes(keyword) && !owner.includes(keyword)) continue;
    }
    filtered.push({ row: r, pastIndex: i });
  }

  renderResultsTable(filtered);
  if (filtered.length === 0) {
    setMsg(el.searchMsg, "검색 결과가 없습니다.");
  }
}

function createDraftFromSelection() {
  if (selectedPastIndexes.size === 0) {
    setMsg(el.searchMsg, "선택한 항목이 없습니다.");
    return;
  }

  const next = [];
  const skippedSelected = [];

  for (const idx of selectedPastIndexes) {
    const r = pastRows[idx];
    if (!r || !r.작성일Date) {
      skippedSelected.push(idx);
      continue;
    }

    const start = setYearPreserveMonthDayUTC(r.작성일Date, THIS_YEAR);
    const startYMD = formatYMD(start);
    const endYMD = startYMD;
    const 작성연도 = r.작성일Date.getUTCFullYear();

    next.push({
      업무명: r.업무,
      담당자명: r.담당자,
      시작일: startYMD,
      종료일: endYMD,
      상태: "완료",
      작성연도,
      작성일YMD: r.작성일YMD,
    });
  }

  draftRows = next;
  renderDraftTable();
  renderCalendar();
  setEnabled(el.exportBtn, draftRows.length > 0);
  setEnabled(el.clearDraftBtn, draftRows.length > 0);
  setMsg(
    el.exportMsg,
    skippedSelected.length > 0
      ? `일부 선택 항목을 초안 생성에서 제외했습니다: ${skippedSelected.length}개`
      : ""
  );
}

function exportDraftToExcel() {
  if (draftRows.length === 0) {
    setMsg(el.exportMsg, "내보낼 초안 데이터가 없습니다.");
    return;
  }

  const exportData = draftRows.map((r) => ({
    업무명: r.업무명,
    담당자명: r.담당자명,
    시작일: r.시작일,
    종료일: r.종료일,
    상태: r.상태,
  }));

  const ws = XLSX.utils.json_to_sheet(exportData, {
    header: EXPORT_HEADERS,
  });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Schedule");

  // Download file
  XLSX.writeFile(wb, "this_year_schedule.xlsx");
  setMsg(el.exportMsg, "엑셀 내보내기 완료");
}

function wireEvents() {
  el.pastFileInput.addEventListener("change", async (e) => {
    const f = e.target.files && e.target.files[0];
    if (!f) {
      // 일부 브라우저/환경에서 선택이 풀리면 files[0]이 비는 경우가 있음
      setMsg(el.uploadMsg, "파일이 선택되지 않았습니다. 엑셀 파일을 선택해 주세요.");
      el.pastFileInput.value = "";
      setEnabled(el.searchBtn, false);
      return;
    }
    if (el.selectedFileName) el.selectedFileName.textContent = `선택된 파일: ${f.name}`;
    await handlePastUpload(f);
  });

  if (el.thisYearFileInput) {
    el.thisYearFileInput.addEventListener("change", async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) {
        setMsg(el.thisYearUploadMsg, "파일이 선택되지 않았습니다. 엑셀 파일을 선택해 주세요.");
        el.thisYearFileInput.value = "";
        return;
      }
      setMsg(el.thisYearUploadMsg, "");
      if (el.thisYearSelectedFileName) {
        el.thisYearSelectedFileName.textContent = `선택된 파일: ${f.name}`;
      }
      await handleThisYearUpload(f);
    });
  }

  if (el.prevMonthBtn) {
    el.prevMonthBtn.addEventListener("click", () => {
      if (calendarMonth <= 0) return;
      calendarMonth -= 1;
      updateMonthNavButtons();
      renderCalendar();
    });
  }

  if (el.nextMonthBtn) {
    el.nextMonthBtn.addEventListener("click", () => {
      if (calendarMonth >= 11) return;
      calendarMonth += 1;
      updateMonthNavButtons();
      renderCalendar();
    });
  }

  if (el.selectAllPast) {
    el.selectAllPast.addEventListener("change", () => {
      if (!currentSearchResults || currentSearchResults.length === 0) {
        updateSelectionHintAndButtons();
        syncSelectAllState();
        return;
      }

      const shouldSelect = el.selectAllPast.checked;
      for (const { pastIndex } of currentSearchResults) {
        if (shouldSelect) selectedPastIndexes.add(pastIndex);
        else selectedPastIndexes.delete(pastIndex);
      }

      // 선택 상태/버튼 상태를 즉시 동기화
      updateSelectionHintAndButtons();
      renderResultsTable(currentSearchResults);
    });
  }

  el.searchBtn.addEventListener("click", () => {
    searchPastRows();
    setEnabled(el.createDraftBtn, getCheckedSelectionCount() > 0);
  });

  el.createDraftBtn.addEventListener("click", () => {
    createDraftFromSelection();
  });

  el.clearDraftBtn.addEventListener("click", () => {
    draftRows = [];
    el.draftTableBody.innerHTML = "";
    renderDraftTable();
    renderCalendar();
    setEnabled(el.exportBtn, false);
    setEnabled(el.clearDraftBtn, false);
    setMsg(el.exportMsg, "");
  });

  el.exportBtn.addEventListener("click", () => exportDraftToExcel());

  if (modal.closeBtn) {
    modal.closeBtn.addEventListener("click", () => closeModal());
  }

  if (modal.overlay) {
    modal.overlay.addEventListener("click", (e) => {
      if (e.target === modal.overlay) closeModal();
    });
  }

  // ESC로 모달 닫기(디버깅/사용성 보조)
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeModal();
  });
}

wireEvents();
resetAll();

