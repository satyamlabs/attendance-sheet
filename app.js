(function () {
  'use strict';

  const STORAGE_KEY = 'attendance_calc_records_v1';
  const SETTINGS_KEY = 'attendance_calc_settings_v1';
  const DIRECTORY_KEY = 'attendance_calc_directory_v1';

  const calc = window.AttendanceCalc;

  let records = [];
  let employeeDirectory = []; // [{ key, employeeId, employeeName }]
  let settings = Object.assign({}, calc.DEFAULT_SETTINGS);
  let pendingImport = null; // { fileName, workbook, sheetName, headers, rows }

  // DOM References
  const el = {
    kpiEmployees: document.getElementById('kpiEmployees'),
    kpiEmployeesSub: document.getElementById('kpiEmployeesSub'),
    kpiWorkingDays: document.getElementById('kpiWorkingDays'),
    kpiWorkingDaysSub: document.getElementById('kpiWorkingDaysSub'),
    kpiWorkingHours: document.getElementById('kpiWorkingHours'),
    kpiWorkingHoursSub: document.getElementById('kpiWorkingHoursSub'),
    kpiAvgHours: document.getElementById('kpiAvgHours'),
    kpiLunchSub: document.getElementById('kpiLunchSub'),

    manualForm: document.getElementById('manualForm'),
    formHeading: document.getElementById('formHeading'),
    editingRecordId: document.getElementById('editingRecordId'),
    selectMasterEmployee: document.getElementById('selectMasterEmployee'),
    btnManageEmployeesQuick: document.getElementById('btnManageEmployeesQuick'),
    inputEmpId: document.getElementById('inputEmpId'),
    inputEmpName: document.getElementById('inputEmpName'),
    employeeSuggestions: document.getElementById('employeeSuggestions'),
    inputDate: document.getElementById('inputDate'),
    inputIn: document.getElementById('inputIn'),
    inputInPeriod: document.getElementById('inputInPeriod'),
    inputLunchOut: document.getElementById('inputLunchOut'),
    inputLunchOutPeriod: document.getElementById('inputLunchOutPeriod'),
    inputLunchIn: document.getElementById('inputLunchIn'),
    inputLunchInPeriod: document.getElementById('inputLunchInPeriod'),
    inputHomeOut: document.getElementById('inputHomeOut'),
    inputHomeOutPeriod: document.getElementById('inputHomeOutPeriod'),
    inputDayType: document.getElementById('inputDayType'),
    chkKeepEmployee: document.getElementById('chkKeepEmployee'),
    btnCancelEdit: document.getElementById('btnCancelEdit'),
    btnSubmitEntry: document.getElementById('btnSubmitEntry'),
    liveCalcPreview: document.getElementById('liveCalcPreview'),

    dropZone: document.getElementById('dropZone'),
    fileInput: document.getElementById('fileInput'),
    lastUploadInfo: document.getElementById('lastUploadInfo'),

    filterSearch: document.getElementById('filterSearch'),
    filterEmployee: document.getElementById('filterEmployee'),
    filterMonth: document.getElementById('filterMonth'),
    filterFrom: document.getElementById('filterFrom'),
    filterTo: document.getElementById('filterTo'),
    filterStatus: document.getElementById('filterStatus'),
    btnResetFilters: document.getElementById('btnResetFilters'),

    summaryTbody: document.getElementById('summaryTbody'),
    summaryTfoot: document.getElementById('summaryTfoot'),
    summaryCountBadge: document.getElementById('summaryCountBadge'),
    logTbody: document.getElementById('logTbody'),
    logCountBadge: document.getElementById('logCountBadge'),
    logHeading: document.getElementById('logHeading'),
    logSubheading: document.getElementById('logSubheading'),

    btnSampleExcel: document.getElementById('btnSampleExcel'),
    btnDemoData: document.getElementById('btnDemoData'),
    btnSettings: document.getElementById('btnSettings'),
    btnExportMonthly: document.getElementById('btnExportMonthly'),
    btnExportSummary: document.getElementById('btnExportSummary'),
    btnExportDetailed: document.getElementById('btnExportDetailed'),
    btnClearAll: document.getElementById('btnClearAll'),

    mappingModal: document.getElementById('mappingModal'),
    mappingFileName: document.getElementById('mappingFileName'),
    sheetPickerWrap: document.getElementById('sheetPickerWrap'),
    sheetSelect: document.getElementById('sheetSelect'),
    mappingRowCount: document.getElementById('mappingRowCount'),
    mappingPreviewTable: document.getElementById('mappingPreviewTable'),
    btnCloseMapping: document.getElementById('btnCloseMapping'),
    btnCancelMapping: document.getElementById('btnCancelMapping'),
    btnConfirmImport: document.getElementById('btnConfirmImport'),

    settingsModal: document.getElementById('settingsModal'),
    settingsForm: document.getElementById('settingsForm'),
    settingFullDay: document.getElementById('settingFullDay'),
    settingHalfDay: document.getElementById('settingHalfDay'),
    settingTimeFormat: document.getElementById('settingTimeFormat'),
    settingOvernight: document.getElementById('settingOvernight'),
    btnCloseSettings: document.getElementById('btnCloseSettings'),
    btnCancelSettings: document.getElementById('btnCancelSettings'),
    dirInputId: document.getElementById('dirInputId'),
    dirInputName: document.getElementById('dirInputName'),
    btnDirAdd: document.getElementById('btnDirAdd'),
    dirBulkInput: document.getElementById('dirBulkInput'),
    btnDirBulkAdd: document.getElementById('btnDirBulkAdd'),
    btnSyncDirectoryFromLogs: document.getElementById('btnSyncDirectoryFromLogs'),
    dirListWrap: document.getElementById('dirListWrap'),

    toastContainer: document.getElementById('toastContainer'),
  };

  function uid() {
    if (window.crypto && typeof window.crypto.randomUUID === 'function') {
      return window.crypto.randomUUID();
    }
    return 'rec_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
  }

  function todayISO() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const d = String(now.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  function nextDayISO(isoDate) {
    if (!isoDate) return todayISO();
    const parts = isoDate.split('-').map(Number);
    if (parts.length !== 3) return todayISO();
    const dt = new Date(parts[0], parts[1] - 1, parts[2] + 1);
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  }

  function escapeHtml(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function showToast(message, type) {
    const toast = document.createElement('div');
    toast.className = `toast ${type || ''}`;
    toast.textContent = message;
    el.toastContainer.appendChild(toast);
    setTimeout(() => {
      toast.remove();
    }, 3400);
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
      localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings));
      localStorage.setItem(DIRECTORY_KEY, JSON.stringify(employeeDirectory));
    } catch (err) {
      console.warn('Could not persist to localStorage:', err);
    }
  }

  function loadState() {
    try {
      const savedSettings = localStorage.getItem(SETTINGS_KEY);
      if (savedSettings) {
        settings = Object.assign({}, calc.DEFAULT_SETTINGS, JSON.parse(savedSettings));
      }
      const savedRecords = localStorage.getItem(STORAGE_KEY);
      if (savedRecords) {
        const parsed = JSON.parse(savedRecords);
        if (Array.isArray(parsed)) records = parsed;
      }
      const savedDirectory = localStorage.getItem(DIRECTORY_KEY);
      if (savedDirectory) {
        const parsedDir = JSON.parse(savedDirectory);
        if (Array.isArray(parsedDir)) employeeDirectory = parsedDir;
      }
    } catch (err) {
      console.warn('Could not load localStorage:', err);
    }
  }

  function getFilteredRecords() {
    const search = el.filterSearch.value.trim().toLowerCase();
    const empKey = el.filterEmployee.value;
    const monthFilter = el.filterMonth.value;
    const fromDate = el.filterFrom.value;
    const toDate = el.filterTo.value;
    const statusFilter = el.filterStatus.value;

    const calculated = records.map((r) => ({
      raw: r,
      calc: calc.calculateRecord(r, settings),
    }));

    return calculated.filter(({ calc: c }) => {
      if (empKey && calc.getEmployeeKey(c) !== empKey) return false;
      if (search) {
        const hay = `${c.employeeName} ${c.employeeId}`.toLowerCase();
        if (!hay.includes(search)) return false;
      }
      if (monthFilter) {
        if (!c.date || !c.date.startsWith(monthFilter + '-')) return false;
      }
      if (fromDate && c.date && c.date < fromDate) return false;
      if (toDate && c.date && c.date > toDate) return false;
      if ((fromDate || toDate) && !c.date) return false;
      if (statusFilter && c.status !== statusFilter) return false;
      return true;
    });
  }

  function addEmployeeToDirectory(rawId, rawName) {
    const employeeId = String(rawId || '').trim();
    const employeeName = String(rawName || '').trim();
    if (!employeeName && !employeeId) return false;
    const key = calc.getEmployeeKey({ employeeId, employeeName });
    const existing = employeeDirectory.find((e) => e.key === key);
    if (existing) {
      if (employeeName) existing.employeeName = employeeName;
      if (employeeId) existing.employeeId = employeeId;
      return false;
    }
    employeeDirectory.push({
      key,
      employeeId,
      employeeName: employeeName || employeeId,
    });
    employeeDirectory.sort((a, b) => a.employeeName.localeCompare(b.employeeName));
    return true;
  }

  function renderDirectoryList() {
    if (!el.dirListWrap) return;
    if (employeeDirectory.length === 0) {
      el.dirListWrap.innerHTML = '<span class="muted" style="font-size:0.8rem;">No saved employees yet. Add names above or click "Sync from Logs".</span>';
      return;
    }
    el.dirListWrap.innerHTML = employeeDirectory
      .map(
        (emp) => `
          <span class="dir-chip" data-dir-key="${escapeHtml(emp.key)}">
            <span>${escapeHtml(emp.employeeName)}</span>
            ${emp.employeeId ? `<span class="dir-chip-id">(${escapeHtml(emp.employeeId)})</span>` : ''}
            <button type="button" class="btn-dir-remove" data-dir-key="${escapeHtml(emp.key)}" title="Remove employee">&times;</button>
          </span>
        `
      )
      .join('');
  }

  function getMergedMasterEmployees() {
    const map = new Map();
    for (const d of employeeDirectory) {
      map.set(d.key, { key: d.key, employeeId: d.employeeId || '', employeeName: d.employeeName, fromDirectory: true });
    }
    const fromRecords = calc.summarizeEmployees(records, settings);
    for (const r of fromRecords) {
      if (!map.has(r.key)) {
        map.set(r.key, { key: r.key, employeeId: r.employeeId || '', employeeName: r.employeeName, fromDirectory: false });
      }
    }
    return Array.from(map.values()).sort((a, b) => a.employeeName.localeCompare(b.employeeName));
  }

  function updateEmployeeSelectors() {
    const logEmployees = calc.summarizeEmployees(records, settings);
    const currentVal = el.filterEmployee.value;

    el.filterEmployee.innerHTML = '<option value="">All Employees (' + logEmployees.length + ')</option>';
    for (const emp of logEmployees) {
      const opt = document.createElement('option');
      opt.value = emp.key;
      opt.textContent = emp.employeeId ? `${emp.employeeName} (${emp.employeeId})` : emp.employeeName;
      el.filterEmployee.appendChild(opt);
    }

    if (currentVal && logEmployees.some((e) => e.key === currentVal)) {
      el.filterEmployee.value = currentVal;
    } else {
      el.filterEmployee.value = '';
    }

    // Populate Quick Select Saved Employee dropdown & datalist from Directory + Records
    const masterList = getMergedMasterEmployees();
    const prevMasterVal = el.selectMasterEmployee.value;
    el.selectMasterEmployee.innerHTML = '<option value="">-- Select Saved Employee (' + masterList.length + ') or Type Below --</option>';
    el.employeeSuggestions.innerHTML = '';

    for (const emp of masterList) {
      const opt = document.createElement('option');
      opt.value = emp.key;
      opt.textContent = emp.employeeId ? `${emp.employeeName} (${emp.employeeId})` : emp.employeeName;
      el.selectMasterEmployee.appendChild(opt);

      const dlOpt = document.createElement('option');
      dlOpt.value = emp.employeeName;
      el.employeeSuggestions.appendChild(dlOpt);
    }

    if (prevMasterVal && masterList.some((e) => e.key === prevMasterVal)) {
      el.selectMasterEmployee.value = prevMasterVal;
    }
  }

  function render() {
    updateEmployeeSelectors();

    const filteredPairs = getFilteredRecords();
    const filteredRaw = filteredPairs.map((p) => p.raw);
    const summaries = calc.summarizeEmployees(filteredRaw, settings);

    // KPI aggregation
    const totalEmployees = summaries.length;
    let totalWorkingDays = 0;
    let totalPresentDays = 0;
    let totalFullDays = 0;
    let totalHalfDays = 0;
    let totalShortDays = 0;
    let totalWorkMinutes = 0;
    let totalLunchMinutes = 0;
    let totalOvertimeMinutes = 0;

    for (const emp of summaries) {
      totalWorkingDays += emp.totalWorkingDays;
      totalPresentDays += emp.presentDays;
      totalFullDays += emp.fullDays;
      totalHalfDays += emp.halfDays;
      totalShortDays += emp.shortDays;
      totalWorkMinutes += emp.totalWorkMinutes;
      totalLunchMinutes += emp.totalLunchMinutes;
      totalOvertimeMinutes += emp.totalOvertimeMinutes;
    }

    const regularMinutes = Math.max(0, totalWorkMinutes - totalOvertimeMinutes);
    const avgMinutes = totalPresentDays > 0 ? Math.round(totalWorkMinutes / totalPresentDays) : 0;

    el.kpiEmployees.textContent = String(totalEmployees);
    el.kpiEmployeesSub.textContent = el.filterEmployee.value ? 'Selected employee view' : 'Across filtered records';
    el.kpiWorkingDays.textContent = calc.formatDays(totalWorkingDays);
    el.kpiWorkingDaysSub.textContent = `${totalPresentDays} present day${totalPresentDays === 1 ? '' : 's'} (Half day = 0.5)`;
    el.kpiWorkingHours.textContent = calc.formatDuration(totalWorkMinutes);
    el.kpiWorkingHoursSub.textContent = `${calc.formatDecimalHours(totalWorkMinutes)} hrs · Reg: ${calc.formatDuration(regularMinutes)} · OT: +${calc.formatDuration(totalOvertimeMinutes)}`;
    el.kpiAvgHours.textContent = calc.formatDuration(avgMinutes);
    el.kpiLunchSub.textContent = `Total lunch: ${calc.formatDuration(totalLunchMinutes)}`;

    // Render Employee Summary Table
    el.summaryCountBadge.textContent = `${summaries.length} Employee${summaries.length === 1 ? '' : 's'}`;
    const selectedEmpKey = el.filterEmployee.value;

    if (summaries.length === 0) {
      el.summaryTbody.innerHTML =
        '<tr><td colspan="9" class="empty-cell">No matching employee attendance records. Add an entry manually or upload an Excel/CSV file.</td></tr>';
      el.summaryTfoot.innerHTML = '';
    } else {
      el.summaryTbody.innerHTML = summaries
        .map((emp) => {
          const isSelected = selectedEmpKey === emp.key;
          const alerts = [];
          if (emp.incompleteCount > 0) {
            alerts.push(`<span class="badge badge-warning">${emp.incompleteCount} incomplete</span>`);
          }
          if (emp.invalidCount > 0) {
            alerts.push(`<span class="badge badge-danger">${emp.invalidCount} invalid</span>`);
          }
          if (alerts.length === 0) {
            alerts.push('<span class="badge badge-success">All valid</span>');
          }

          return `
            <tr class="clickable-row ${isSelected ? 'selected-row' : ''}" data-emp-key="${escapeHtml(emp.key)}">
              <td>
                <div class="emp-cell">
                  <span class="emp-name">${escapeHtml(emp.employeeName)}</span>
                  ${emp.employeeId ? `<span class="emp-id">ID: ${escapeHtml(emp.employeeId)}</span>` : ''}
                </div>
              </td>
              <td class="num">
                <span class="strong-metric">${calc.formatDays(emp.totalWorkingDays)}</span>
                <span class="sub-metric">Present: ${emp.presentDays}d</span>
              </td>
              <td class="num">
                <span>${emp.fullDays}F / ${emp.halfDays}H / ${emp.shortDays}S</span>
              </td>
              <td class="num">
                <span class="strong-metric">${calc.formatDuration(emp.totalWorkMinutes)}</span>
                <span class="sub-metric">${calc.formatDecimalHours(emp.totalWorkMinutes)} hrs</span>
              </td>
              <td class="num">${calc.formatDuration(emp.totalLunchMinutes)}</td>
              <td class="num">${calc.formatDuration(emp.avgMinutesPerDay)}</td>
              <td class="num">${emp.totalOvertimeMinutes > 0 ? `<span class="badge badge-primary">+${calc.formatDuration(emp.totalOvertimeMinutes)}</span>` : '<span class="muted">0h 00m</span>'}</td>
              <td>${alerts.join(' ')}</td>
              <td class="actions-col">
                <div class="row-actions">
                  <button type="button" class="btn-link btn-focus-emp" data-emp-key="${escapeHtml(emp.key)}">
                    ${isSelected ? 'Show All' : 'View Logs'}
                  </button>
                  <button type="button" class="btn-link btn-export-emp-month" data-emp-key="${escapeHtml(emp.key)}" title="Export this employee's monthly Excel sheet">
                    Monthly
                  </button>
                </div>
              </td>
            </tr>
          `;
        })
        .join('');

      el.summaryTfoot.innerHTML = `
        <tr>
          <td>GRAND TOTAL (${totalEmployees} Employee${totalEmployees === 1 ? '' : 's'})</td>
          <td class="num">
            <span>${calc.formatDays(totalWorkingDays)}</span>
            <span class="sub-metric">Present: ${totalPresentDays}d</span>
          </td>
          <td class="num">${totalFullDays}F / ${totalHalfDays}H / ${totalShortDays}S</td>
          <td class="num">
            <span>${calc.formatDuration(totalWorkMinutes)}</span>
            <span class="sub-metric">${calc.formatDecimalHours(totalWorkMinutes)} hrs</span>
          </td>
          <td class="num">${calc.formatDuration(totalLunchMinutes)}</td>
          <td class="num">${calc.formatDuration(avgMinutes)}</td>
          <td class="num">${totalOvertimeMinutes > 0 ? `+${calc.formatDuration(totalOvertimeMinutes)}` : '0h 00m'}</td>
          <td colspan="2"><span class="sub-metric">Std Full Day: ${settings.fullDayHours}h · Excess = OT</span></td>
        </tr>
      `;
    }

    // Render Daily Attendance Log Table (sorted newest date first, then name)
    const sortedLogs = filteredPairs.slice().sort((a, b) => {
      const da = a.calc.date || '';
      const db = b.calc.date || '';
      if (da !== db) return db.localeCompare(da);
      return a.calc.employeeName.localeCompare(b.calc.employeeName);
    });

    el.logCountBadge.textContent = `${sortedLogs.length} Record${sortedLogs.length === 1 ? '' : 's'}`;
    if (selectedEmpKey && summaries.length === 1) {
      el.logHeading.textContent = `Daily Attendance Log — ${summaries[0].employeeName}`;
      el.logSubheading.textContent = `${calc.formatDays(summaries[0].totalWorkingDays)} working days (${summaries[0].fullDays}F / ${summaries[0].halfDays}H) · ${calc.formatDuration(summaries[0].totalWorkMinutes)} total working hrs`;
    } else {
      el.logHeading.textContent = 'Daily Attendance Log';
      el.logSubheading.textContent = 'Showing all punched records matching current filters';
    }

    if (sortedLogs.length === 0) {
      el.logTbody.innerHTML = '<tr><td colspan="11" class="empty-cell">No daily records match the current filter.</td></tr>';
    } else {
      el.logTbody.innerHTML = sortedLogs
        .map(({ raw, calc: c }) => {
          let statusBadge = '';
          if (c.status === 'valid') {
            const labelMap = { full: 'Full Day (1d)', half: 'Half Day (0.5d)', short: 'Short (0d)' };
            const clsMap = { full: 'badge-success', half: 'badge-warning', short: 'badge-neutral' };
            statusBadge = `<span class="badge ${clsMap[c.dayType] || 'badge-neutral'}">${labelMap[c.dayType] || 'Valid'}</span>`;
            if (c.note) {
              statusBadge += ` <span class="sub-metric">${escapeHtml(c.note)}</span>`;
            }
          } else if (c.status === 'invalid') {
            statusBadge = `<span class="badge badge-danger">Invalid</span><span class="sub-metric">${escapeHtml(c.note)}</span>`;
          } else {
            statusBadge = `<span class="badge badge-warning">Incomplete</span><span class="sub-metric">${escapeHtml(c.note)}</span>`;
          }

          return `
            <tr data-record-id="${escapeHtml(raw.id)}">
              <td>${c.date ? escapeHtml(c.date) : '<span class="muted">No date</span>'}</td>
              <td>
                <div class="emp-cell">
                  <span class="emp-name">${escapeHtml(c.employeeName || c.employeeId)}</span>
                  ${c.employeeId ? `<span class="emp-id">${escapeHtml(c.employeeId)}</span>` : ''}
                </div>
              </td>
              <td>${calc.formatPunchTime(c.inTime, settings.timeFormat) || '<span class="muted">--:--</span>'}</td>
              <td>${calc.formatPunchTime(c.lunchOutTime, settings.timeFormat) || '<span class="muted">--:--</span>'}</td>
              <td>${calc.formatPunchTime(c.lunchInTime, settings.timeFormat) || '<span class="muted">--:--</span>'}</td>
              <td>${calc.formatPunchTime(c.homeOutTime, settings.timeFormat) || '<span class="muted">--:--</span>'}</td>
              <td class="num">${c.status === 'valid' ? calc.formatDuration(c.lunchMinutes) : '<span class="muted">--</span>'}</td>
              <td class="num">
                ${c.status === 'valid' ? `<span class="strong-metric">${calc.formatDuration(c.workMinutes)}</span><span class="sub-metric">${calc.formatDecimalHours(c.workMinutes)} hrs</span>` : '<span class="muted">0h 00m</span>'}
              </td>
              <td class="num">${c.overtimeMinutes > 0 ? `+${calc.formatDuration(c.overtimeMinutes)}` : '<span class="muted">--</span>'}</td>
              <td>${statusBadge}</td>
              <td class="actions-col">
                <div class="row-actions">
                  <button type="button" class="btn-link btn-edit-row" data-record-id="${escapeHtml(raw.id)}">Edit</button>
                  <button type="button" class="btn-link danger btn-del-row" data-record-id="${escapeHtml(raw.id)}">Delete</button>
                </div>
              </td>
            </tr>
          `;
        })
        .join('');

      el.summaryTfoot.innerHTML = `
        <tr>
          <td>GRAND TOTAL (${totalEmployees} Employee${totalEmployees === 1 ? '' : 's'})</td>
          <td class="num">
            <span>${calc.formatDays(totalWorkingDays)}</span>
            <span class="sub-metric">Present: ${totalPresentDays}d</span>
          </td>
          <td class="num">${totalFullDays}F / ${totalHalfDays}H / ${totalShortDays}S</td>
          <td class="num">
            <span>${calc.formatDuration(totalWorkMinutes)}</span>
            <span class="sub-metric">${calc.formatDecimalHours(totalWorkMinutes)} hrs</span>
          </td>
          <td class="num">${calc.formatDuration(totalLunchMinutes)}</td>
          <td class="num">${calc.formatDuration(avgMinutes)}</td>
          <td class="num">${totalOvertimeMinutes > 0 ? `+${calc.formatDuration(totalOvertimeMinutes)}` : '0h 00m'}</td>
          <td colspan="2"><span class="sub-metric">Std Full Day: ${settings.fullDayHours}h · Excess = OT</span></td>
        </tr>
      `;
    }
  }

  function getManualTimeValue(inputEl, periodEl) {
    return calc.combine12hParts(inputEl.value, periodEl.value);
  }

  function setManualTimeValue(inputEl, periodEl, value, defaultPeriod) {
    if (!value) {
      inputEl.value = '';
      periodEl.value = defaultPeriod || 'AM';
      return;
    }
    const parts = calc.minutesTo12hParts(value);
    inputEl.value = parts.time12;
    periodEl.value = parts.period;
  }

  function autoNormalizeTimeField(inputEl, periodEl) {
    const raw = inputEl.value.trim();
    if (!raw) return;
    const combined = calc.combine12hParts(raw, periodEl.value);
    if (combined) {
      const parts = calc.minutesTo12hParts(combined);
      inputEl.value = parts.time12;
      periodEl.value = parts.period;
    }
  }

  function updateLiveFormPreview() {
    const draft = {
      employeeId: el.inputEmpId.value,
      employeeName: el.inputEmpName.value || 'Preview',
      date: el.inputDate.value,
      inTime: getManualTimeValue(el.inputIn, el.inputInPeriod),
      lunchOutTime: getManualTimeValue(el.inputLunchOut, el.inputLunchOutPeriod),
      lunchInTime: getManualTimeValue(el.inputLunchIn, el.inputLunchInPeriod),
      homeOutTime: getManualTimeValue(el.inputHomeOut, el.inputHomeOutPeriod),
      dayTypeOverride: el.inputDayType.value,
    };

    if (!draft.inTime && !draft.homeOutTime) {
      el.liveCalcPreview.textContent = 'Net: --';
      el.liveCalcPreview.classList.remove('error');
      return;
    }

    const res = calc.calculateRecord(draft, settings);
    if (res.status === 'valid') {
      const dayLabel = res.dayType === 'half' ? 'Half Day (0.5d)' : res.dayType === 'full' ? 'Full Day (1d)' : 'Short';
      const otText = res.overtimeMinutes > 0 ? ` · OT: +${calc.formatDuration(res.overtimeMinutes)}` : '';
      el.liveCalcPreview.textContent = `Net: ${calc.formatDuration(res.workMinutes)} · ${dayLabel}${otText}`;
      el.liveCalcPreview.classList.remove('error');
    } else {
      el.liveCalcPreview.textContent = res.note || 'Incomplete';
      el.liveCalcPreview.classList.add('error');
    }
  }

  function resetManualForm(keepEmployee) {
    el.editingRecordId.value = '';
    el.formHeading.textContent = 'Manual Attendance Entry';
    el.btnSubmitEntry.textContent = 'Add Attendance';
    el.btnCancelEdit.classList.add('hidden');

    if (keepEmployee) {
      el.inputDate.value = nextDayISO(el.inputDate.value);
    } else {
      el.selectMasterEmployee.value = '';
      el.inputEmpId.value = '';
      el.inputEmpName.value = '';
      el.inputDate.value = todayISO();
    }

    setManualTimeValue(el.inputIn, el.inputInPeriod, '09:00', 'AM');
    setManualTimeValue(el.inputLunchOut, el.inputLunchOutPeriod, '13:00', 'PM');
    setManualTimeValue(el.inputLunchIn, el.inputLunchInPeriod, '14:00', 'PM');
    setManualTimeValue(el.inputHomeOut, el.inputHomeOutPeriod, '18:00', 'PM');
    el.inputDayType.value = 'auto';
    updateLiveFormPreview();
  }

  function startEditRecord(recordId) {
    const rec = records.find((r) => r.id === recordId);
    if (!rec) return;
    const c = calc.calculateRecord(rec, settings);

    el.editingRecordId.value = rec.id;
    el.formHeading.textContent = 'Edit Attendance Entry';
    el.btnSubmitEntry.textContent = 'Save Changes';
    el.btnCancelEdit.classList.remove('hidden');

    el.inputEmpId.value = c.employeeId || '';
    el.inputEmpName.value = c.employeeName || '';
    el.selectMasterEmployee.value = calc.getEmployeeKey(c);
    el.inputDate.value = c.date || todayISO();
    setManualTimeValue(el.inputIn, el.inputInPeriod, c.inTime, 'AM');
    setManualTimeValue(el.inputLunchOut, el.inputLunchOutPeriod, c.lunchOutTime, 'PM');
    setManualTimeValue(el.inputLunchIn, el.inputLunchInPeriod, c.lunchInTime, 'PM');
    setManualTimeValue(el.inputHomeOut, el.inputHomeOutPeriod, c.homeOutTime, 'PM');
    el.inputDayType.value = c.dayTypeOverride || 'auto';
    updateLiveFormPreview();

    el.manualForm.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }

  function handleManualSubmit(e) {
    e.preventDefault();
    const inVal = getManualTimeValue(el.inputIn, el.inputInPeriod);
    const lunchOutVal = getManualTimeValue(el.inputLunchOut, el.inputLunchOutPeriod);
    const lunchInVal = getManualTimeValue(el.inputLunchIn, el.inputLunchInPeriod);
    const homeOutVal = getManualTimeValue(el.inputHomeOut, el.inputHomeOutPeriod);

    if (!inVal || !homeOutVal) {
      showToast('Please enter valid In and Home Out times (e.g. 09:00 AM, 06:00 PM).', 'error');
      return;
    }

    const entry = {
      id: el.editingRecordId.value || uid(),
      employeeId: el.inputEmpId.value.trim(),
      employeeName: el.inputEmpName.value.trim(),
      date: el.inputDate.value,
      inTime: inVal,
      lunchOutTime: lunchOutVal,
      lunchInTime: lunchInVal,
      homeOutTime: homeOutVal,
      dayTypeOverride: el.inputDayType.value,
    };

    const evaluated = calc.calculateRecord(entry, settings);
    if (evaluated.status === 'invalid') {
      showToast(evaluated.note || 'Invalid punch sequence.', 'error');
      return;
    }

    if (el.editingRecordId.value) {
      const idx = records.findIndex((r) => r.id === el.editingRecordId.value);
      if (idx !== -1) {
        records[idx] = entry;
      }
      showToast(`Updated attendance for ${evaluated.employeeName}`, 'success');
      resetManualForm(false);
    } else {
      records.push(entry);
      showToast(`Added ${evaluated.employeeName} (${calc.formatDuration(evaluated.workMinutes)})`, 'success');
      resetManualForm(el.chkKeepEmployee.checked);
    }

    saveState();
    render();
  }

  // Excel / CSV Handling
  function extractSheetTable(workbook, sheetName) {
    const sheet = workbook.Sheets[sheetName];
    const aoa = window.XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '' });

    // Find first row with at least 2 non-empty cells as header
    let headerIdx = aoa.findIndex((row) => row.filter((cell) => String(cell).trim() !== '').length >= 2);
    if (headerIdx === -1) headerIdx = 0;

    const rawHeaders = aoa[headerIdx] || [];
    const seen = new Map();
    const headers = rawHeaders.map((h, i) => {
      let label = String(h == null ? '' : h).trim() || `Column_${i + 1}`;
      if (seen.has(label)) {
        const count = seen.get(label) + 1;
        seen.set(label, count);
        label = `${label}_${count}`;
      } else {
        seen.set(label, 1);
      }
      return label;
    });

    const rows = [];
    for (let i = headerIdx + 1; i < aoa.length; i++) {
      const rowArr = aoa[i];
      if (!rowArr || rowArr.every((cell) => String(cell).trim() === '')) continue;
      const obj = {};
      headers.forEach((h, colIdx) => {
        obj[h] = rowArr[colIdx] !== undefined ? rowArr[colIdx] : '';
      });
      rows.push(obj);
    }

    return { headers, rows };
  }

  function populateMappingModal(sheetName) {
    const { headers, rows } = extractSheetTable(pendingImport.workbook, sheetName);
    pendingImport.sheetName = sheetName;
    pendingImport.headers = headers;
    pendingImport.rows = rows;

    el.mappingRowCount.textContent = `${rows.length} row${rows.length === 1 ? '' : 's'} detected`;
    const autoMap = calc.autoMapColumns(headers);

    const selects = el.mappingModal.querySelectorAll('select[data-map-field]');
    selects.forEach((sel) => {
      const field = sel.getAttribute('data-map-field');
      sel.innerHTML = '<option value="">-- Not Mapped --</option>';
      headers.forEach((h) => {
        const opt = document.createElement('option');
        opt.value = h;
        opt.textContent = h;
        sel.appendChild(opt);
      });
      sel.value = autoMap[field] || '';
    });

    renderMappingPreview();
  }

  function formatCellForPreview(val) {
    if (val === null || val === undefined || val === '') return '';
    return String(val);
  }

  function renderMappingPreview() {
    const thead = el.mappingPreviewTable.querySelector('thead');
    const tbody = el.mappingPreviewTable.querySelector('tbody');

    const headers = pendingImport ? pendingImport.headers : [];
    const rows = pendingImport ? pendingImport.rows.slice(0, 5) : [];

    if (headers.length === 0) {
      thead.innerHTML = '';
      tbody.innerHTML = '<tr><td class="empty-cell">No columns found in this sheet.</td></tr>';
      return;
    }

    thead.innerHTML = '<tr>' + headers.map((h) => `<th>${escapeHtml(h)}</th>`).join('') + '</tr>';
    if (rows.length === 0) {
      tbody.innerHTML = `<tr><td colspan="${headers.length}" class="empty-cell">No data rows found.</td></tr>`;
    } else {
      tbody.innerHTML = rows
        .map((r) => '<tr>' + headers.map((h) => `<td>${escapeHtml(formatCellForPreview(r[h]))}</td>`).join('') + '</tr>')
        .join('');
    }
  }

  function handleFileUpload(file) {
    if (!file) return;
    if (typeof window.XLSX === 'undefined') {
      showToast('Excel parser failed to load.', 'error');
      return;
    }

    const reader = new FileReader();
    reader.onload = function (evt) {
      try {
        const data = new Uint8Array(evt.target.result);
        const workbook = window.XLSX.read(data, { type: 'array', cellDates: false });
        if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
          showToast('No sheets found in uploaded file.', 'error');
          return;
        }

        pendingImport = {
          fileName: file.name,
          workbook,
          sheetName: workbook.SheetNames[0],
          headers: [],
          rows: [],
        };

        el.mappingFileName.textContent = file.name;
        el.sheetSelect.innerHTML = workbook.SheetNames.map(
          (name) => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`
        ).join('');
        el.sheetSelect.value = workbook.SheetNames[0];
        el.sheetPickerWrap.style.display = workbook.SheetNames.length > 1 ? 'flex' : 'flex';

        populateMappingModal(workbook.SheetNames[0]);
        el.mappingModal.classList.remove('hidden');
      } catch (err) {
        console.error(err);
        showToast('Could not read file. Ensure it is a valid .xlsx, .xls, or .csv file.', 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function confirmExcelImport() {
    if (!pendingImport) return;

    const map = {};
    el.mappingModal.querySelectorAll('select[data-map-field]').forEach((sel) => {
      map[sel.getAttribute('data-map-field')] = sel.value;
    });

    if (!map.employeeName && !map.employeeId) {
      showToast('Please map at least Employee Name or Employee ID.', 'error');
      return;
    }

    const imported = [];
    for (const row of pendingImport.rows) {
      const empName = map.employeeName ? String(row[map.employeeName] ?? '').trim() : '';
      const empId = map.employeeId ? String(row[map.employeeId] ?? '').trim() : '';
      if (!empName && !empId) continue;

      imported.push({
        id: uid(),
        employeeId: empId,
        employeeName: empName || empId,
        date: map.date ? row[map.date] : '',
        inTime: map.inTime ? row[map.inTime] : '',
        lunchOutTime: map.lunchOutTime ? row[map.lunchOutTime] : '',
        lunchInTime: map.lunchInTime ? row[map.lunchInTime] : '',
        homeOutTime: map.homeOutTime ? row[map.homeOutTime] : '',
        dayTypeOverride: map.dayTypeOverride ? row[map.dayTypeOverride] : 'auto',
      });
    }

    const importMode = document.querySelector('input[name="importMode"]:checked').value;
    if (importMode === 'replace') {
      records = imported;
    } else {
      records = records.concat(imported);
    }

    el.lastUploadInfo.textContent = `Last import: ${pendingImport.fileName} (${imported.length} rows)`;
    closeMappingModal();
    saveState();
    render();
    showToast(`Imported ${imported.length} attendance rows (${importMode}).`, 'success');
  }

  function closeMappingModal() {
    el.mappingModal.classList.add('hidden');
    pendingImport = null;
    el.fileInput.value = '';
  }

  function downloadSampleExcel() {
    if (typeof window.XLSX === 'undefined') {
      showToast('Excel exporter unavailable.', 'error');
      return;
    }
    const sampleRows = [
      ['Employee ID', 'Employee Name', 'Date', 'In', 'Lunch Out', 'Lunch In', 'Home Out'],
      ['EMP-01', 'Rahul Sharma', '2026-12-01', '9:00 AM', '1:00 PM', '1:45 PM', '6:15 PM'],
      ['EMP-01', 'Rahul Sharma', '2026-12-02', '9:10 AM', '1:05 PM', '1:50 PM', '6:05 PM'],
      ['EMP-02', 'Priya Verma', '2026-12-01', '9:30 AM', '1:30 PM', '2:15 PM', '6:45 PM'],
      ['EMP-02', 'Priya Verma', '2026-12-02', '9:15 AM', '', '', '1:45 PM'],
      ['EMP-03', 'Amit Patel', '2026-12-01', '8:55 AM', '12:50 PM', '1:35 PM', '7:10 PM'],
    ];
    const ws = window.XLSX.utils.aoa_to_sheet(sampleRows);
    ws['!cols'] = [{ wch: 13 }, { wch: 18 }, { wch: 13 }, { wch: 11 }, { wch: 11 }, { wch: 11 }, { wch: 11 }];
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, 'Attendance');
    window.XLSX.writeFile(wb, 'sample_attendance_template.xlsx');
    showToast('Downloaded sample_attendance_template.xlsx', 'success');
  }

  function exportMonthlySheetsExcel(targetEmpKey) {
    if (typeof window.XLSX === 'undefined') return;
    let sourcePairs = getFilteredRecords();
    if (targetEmpKey) {
      sourcePairs = records
        .map((r) => ({ raw: r, calc: calc.calculateRecord(r, settings) }))
        .filter(({ calc: c }) => {
          if (calc.getEmployeeKey(c) !== targetEmpKey) return false;
          if (el.filterMonth.value && (!c.date || !c.date.startsWith(el.filterMonth.value + '-'))) return false;
          return true;
        });
    }

    const sourceRaw = sourcePairs.map((p) => p.raw);
    const selectedMonth = el.filterMonth.value || '';
    const userSheets = calc.buildMonthlyUserSheets(sourceRaw, selectedMonth, settings);

    if (userSheets.length === 0) {
      showToast('No dated records found for Monthly Sheet export.', 'error');
      return;
    }

    const wb = window.XLSX.utils.book_new();
    const usedNames = new Set();

    // 1. Overview tab with every user's monthly totals + Grand Total row
    const overviewRows = userSheets.map((s) => ({
      'Month': s.monthLabel,
      'Employee ID': s.employee.employeeId,
      'Employee Name': s.employee.employeeName,
      'Present Days': s.totals.presentDays,
      'Full Days (1.0)': s.totals.fullDays,
      'Half Days (0.5)': s.totals.halfDays,
      'Short Days': s.totals.shortDays,
      'Total Working Days': Number(calc.formatDays(s.totals.totalWorkingDays)),
      'Total Working Hours': calc.formatDuration(s.totals.totalWorkMinutes),
      'Total Working Hrs (Decimal)': Number(calc.formatDecimalHours(s.totals.totalWorkMinutes)),
      'Total Lunch Break': calc.formatDuration(s.totals.totalLunchMinutes),
      'Avg Hours / Day': calc.formatDuration(s.totals.avgMinutesPerDay),
      'Total Overtime': calc.formatDuration(s.totals.totalOvertimeMinutes),
    }));
    if (userSheets.length > 0) {
      const grandPresent = userSheets.reduce((acc, s) => acc + s.totals.presentDays, 0);
      const grandFull = userSheets.reduce((acc, s) => acc + s.totals.fullDays, 0);
      const grandHalf = userSheets.reduce((acc, s) => acc + s.totals.halfDays, 0);
      const grandShort = userSheets.reduce((acc, s) => acc + s.totals.shortDays, 0);
      const grandDays = userSheets.reduce((acc, s) => acc + s.totals.totalWorkingDays, 0);
      const grandWorkMins = userSheets.reduce((acc, s) => acc + s.totals.totalWorkMinutes, 0);
      const grandLunchMins = userSheets.reduce((acc, s) => acc + s.totals.totalLunchMinutes, 0);
      const grandOtMins = userSheets.reduce((acc, s) => acc + s.totals.totalOvertimeMinutes, 0);
      overviewRows.push({
        'Month': 'GRAND TOTAL',
        'Employee ID': '',
        'Employee Name': `All (${userSheets.length})`,
        'Present Days': grandPresent,
        'Full Days (1.0)': grandFull,
        'Half Days (0.5)': grandHalf,
        'Short Days': grandShort,
        'Total Working Days': Number(calc.formatDays(grandDays)),
        'Total Working Hours': calc.formatDuration(grandWorkMins),
        'Total Working Hrs (Decimal)': Number(calc.formatDecimalHours(grandWorkMins)),
        'Total Lunch Break': calc.formatDuration(grandLunchMins),
        'Avg Hours / Day': grandPresent > 0 ? calc.formatDuration(Math.round(grandWorkMins / grandPresent)) : '0h 00m',
        'Total Overtime': calc.formatDuration(grandOtMins),
      });
    }
    const wsOverview = window.XLSX.utils.json_to_sheet(overviewRows);
    wsOverview['!cols'] = [
      { wch: 16 }, { wch: 13 }, { wch: 20 }, { wch: 13 }, { wch: 14 }, { wch: 14 },
      { wch: 11 }, { wch: 18 }, { wch: 20 }, { wch: 24 }, { wch: 18 }, { wch: 16 }, { wch: 16 },
    ];
    usedNames.add('monthly summary');
    window.XLSX.utils.book_append_sheet(wb, wsOverview, 'Monthly Summary');

    const multipleMonths = new Set(userSheets.map((s) => s.month)).size > 1;

    // 2. Individual full-month sheet per user with Total Working Days & Total Working Hrs at bottom
    for (const s of userSheets) {
      const aoa = [
        ['Employee Monthly Attendance Sheet'],
        ['Employee Name:', s.employee.employeeName, 'Employee ID:', s.employee.employeeId || '-', 'Month:', s.monthLabel],
        [],
        ['Date', 'Day', 'In', 'Lunch Out', 'Lunch In', 'Home Out', 'Lunch Break', 'Working Hrs', 'Working Hrs (Dec)', 'Overtime', 'Day Count', 'Status', 'Note'],
      ];

      for (const r of s.rows) {
        aoa.push([
          r.date,
          r.day,
          r.inTime || '-',
          r.lunchOutTime || '-',
          r.lunchInTime || '-',
          r.homeOutTime || '-',
          r.workMinutes > 0 ? calc.formatDuration(r.lunchMinutes) : '-',
          r.workMinutes > 0 ? calc.formatDuration(r.workMinutes) : '0h 00m',
          r.workMinutes > 0 ? Number(calc.formatDecimalHours(r.workMinutes)) : 0,
          r.overtimeMinutes > 0 ? calc.formatDuration(r.overtimeMinutes) : '-',
          r.dayValue,
          r.status,
          r.note || '',
        ]);
      }

      aoa.push([]);
      aoa.push([
        'MONTHLY TOTAL',
        `${calc.formatDays(s.totals.totalWorkingDays)} Working Days`,
        '',
        '',
        '',
        'Full Month Totals ->',
        calc.formatDuration(s.totals.totalLunchMinutes),
        calc.formatDuration(s.totals.totalWorkMinutes),
        Number(calc.formatDecimalHours(s.totals.totalWorkMinutes)),
        calc.formatDuration(s.totals.totalOvertimeMinutes),
        Number(calc.formatDays(s.totals.totalWorkingDays)),
        `${s.totals.fullDays} Full + ${s.totals.halfDays} Half + ${s.totals.shortDays} Short`,
        `Present: ${s.totals.presentDays}d | Avg: ${calc.formatDuration(s.totals.avgMinutesPerDay)}/day`,
      ]);

      const ws = window.XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = [
        { wch: 13 }, { wch: 8 }, { wch: 11 }, { wch: 11 }, { wch: 11 }, { wch: 11 },
        { wch: 13 }, { wch: 14 }, { wch: 17 }, { wch: 12 }, { wch: 11 }, { wch: 16 }, { wch: 24 },
      ];

      const rawLabel = multipleMonths ? `${s.employee.employeeName} ${s.month}` : s.employee.employeeName;
      const sheetName = calc.makeSafeSheetName(rawLabel, usedNames);
      window.XLSX.utils.book_append_sheet(wb, ws, sheetName);
    }

    const filePrefix = targetEmpKey && userSheets.length === 1
      ? `monthly_sheet_${userSheets[0].employee.employeeName.replace(/[^a-z0-9]+/gi, '_')}_${userSheets[0].month}`
      : `monthly_attendance_${selectedMonth || todayISO().slice(0, 7)}`;

    window.XLSX.writeFile(wb, `${filePrefix}.xlsx`);
    showToast(`Exported ${filePrefix}.xlsx (${userSheets.length} user sheet${userSheets.length === 1 ? '' : 's'})`, 'success');
  }

  function exportSummaryExcel() {
    if (typeof window.XLSX === 'undefined') return;
    const filteredRaw = getFilteredRecords().map((p) => p.raw);
    const summaries = calc.summarizeEmployees(filteredRaw, settings);
    if (summaries.length === 0) {
      showToast('No summary data to export.', 'error');
      return;
    }

    const summarySheetRows = summaries.map((e) => ({
      'Employee ID': e.employeeId,
      'Employee Name': e.employeeName,
      'Present Days': e.presentDays,
      'Total Working Days': Number(calc.formatDays(e.totalWorkingDays)),
      'Full Days': e.fullDays,
      'Half Days': e.halfDays,
      'Short Days': e.shortDays,
      'Total Working Hours (HH:MM)': calc.formatClock(e.totalWorkMinutes),
      'Total Working Hours (Decimal)': Number(calc.formatDecimalHours(e.totalWorkMinutes)),
      'Total Lunch Break': calc.formatClock(e.totalLunchMinutes),
      'Avg Hours Per Day': calc.formatClock(e.avgMinutesPerDay),
      'Overtime Hours': calc.formatClock(e.totalOvertimeMinutes),
      'Incomplete Records': e.incompleteCount,
      'Invalid Records': e.invalidCount,
    }));

    const grandPresent = summaries.reduce((acc, e) => acc + e.presentDays, 0);
    const grandDays = summaries.reduce((acc, e) => acc + e.totalWorkingDays, 0);
    const grandFull = summaries.reduce((acc, e) => acc + e.fullDays, 0);
    const grandHalf = summaries.reduce((acc, e) => acc + e.halfDays, 0);
    const grandShort = summaries.reduce((acc, e) => acc + e.shortDays, 0);
    const grandWork = summaries.reduce((acc, e) => acc + e.totalWorkMinutes, 0);
    const grandLunch = summaries.reduce((acc, e) => acc + e.totalLunchMinutes, 0);
    const grandOt = summaries.reduce((acc, e) => acc + e.totalOvertimeMinutes, 0);
    summarySheetRows.push({
      'Employee ID': 'TOTAL',
      'Employee Name': `All (${summaries.length} Employees)`,
      'Present Days': grandPresent,
      'Total Working Days': Number(calc.formatDays(grandDays)),
      'Full Days': grandFull,
      'Half Days': grandHalf,
      'Short Days': grandShort,
      'Total Working Hours (HH:MM)': calc.formatClock(grandWork),
      'Total Working Hours (Decimal)': Number(calc.formatDecimalHours(grandWork)),
      'Total Lunch Break': calc.formatClock(grandLunch),
      'Avg Hours Per Day': grandPresent > 0 ? calc.formatClock(Math.round(grandWork / grandPresent)) : '00:00',
      'Overtime Hours': calc.formatClock(grandOt),
      'Incomplete Records': summaries.reduce((acc, e) => acc + e.incompleteCount, 0),
      'Invalid Records': summaries.reduce((acc, e) => acc + e.invalidCount, 0),
    });

    const detailSheetRows = getFilteredRecords().map(({ calc: c }) => ({
      'Date': c.date,
      'Employee ID': c.employeeId,
      'Employee Name': c.employeeName,
      'In': calc.formatPunchTime(c.inTime, settings.timeFormat),
      'Lunch Out': calc.formatPunchTime(c.lunchOutTime, settings.timeFormat),
      'Lunch In': calc.formatPunchTime(c.lunchInTime, settings.timeFormat),
      'Home Out': calc.formatPunchTime(c.homeOutTime, settings.timeFormat),
      'Lunch Break': calc.formatClock(c.lunchMinutes),
      'Working Hours (HH:MM)': calc.formatClock(c.workMinutes),
      'Working Hours (Decimal)': Number(calc.formatDecimalHours(c.workMinutes)),
      'Overtime': calc.formatClock(c.overtimeMinutes),
      'Status': c.status,
      'Day Type': c.dayType,
      'Note': c.note,
    }));

    const wb = window.XLSX.utils.book_new();
    const wsSummary = window.XLSX.utils.json_to_sheet(summarySheetRows);
    const wsDetail = window.XLSX.utils.json_to_sheet(detailSheetRows);
    window.XLSX.utils.book_append_sheet(wb, wsSummary, 'Employee Summary');
    window.XLSX.utils.book_append_sheet(wb, wsDetail, 'Daily Logs');
    window.XLSX.writeFile(wb, `attendance_report_${todayISO()}.xlsx`);
    showToast('Exported attendance_report.xlsx (Summary + Daily Logs)', 'success');
  }

  function exportDetailedOnlyExcel() {
    if (typeof window.XLSX === 'undefined') return;
    const filtered = getFilteredRecords();
    if (filtered.length === 0) {
      showToast('No daily records to export.', 'error');
      return;
    }

    const rows = filtered.map(({ calc: c }) => ({
      'Date': c.date,
      'Employee ID': c.employeeId,
      'Employee Name': c.employeeName,
      'In': calc.formatPunchTime(c.inTime, settings.timeFormat),
      'Lunch Out': calc.formatPunchTime(c.lunchOutTime, settings.timeFormat),
      'Lunch In': calc.formatPunchTime(c.lunchInTime, settings.timeFormat),
      'Home Out': calc.formatPunchTime(c.homeOutTime, settings.timeFormat),
      'Lunch Break': calc.formatClock(c.lunchMinutes),
      'Working Hours (HH:MM)': calc.formatClock(c.workMinutes),
      'Working Hours (Decimal)': Number(calc.formatDecimalHours(c.workMinutes)),
      'Overtime': calc.formatClock(c.overtimeMinutes),
      'Status': c.status,
      'Note': c.note,
    }));

    const wb = window.XLSX.utils.book_new();
    const ws = window.XLSX.utils.json_to_sheet(rows);
    window.XLSX.utils.book_append_sheet(wb, ws, 'Daily Logs');
    window.XLSX.writeFile(wb, `daily_attendance_logs_${todayISO()}.xlsx`);
    showToast('Exported daily_attendance_logs.xlsx', 'success');
  }

  function loadDemoData() {
    records = [
      { id: uid(), employeeId: 'EMP-01', employeeName: 'Rahul Sharma', date: '2026-12-01', inTime: '09:00', lunchOutTime: '13:00', lunchInTime: '13:45', homeOutTime: '18:15' },
      { id: uid(), employeeId: 'EMP-01', employeeName: 'Rahul Sharma', date: '2026-12-02', inTime: '09:05', lunchOutTime: '13:10', lunchInTime: '13:50', homeOutTime: '18:05' },
      { id: uid(), employeeId: 'EMP-01', employeeName: 'Rahul Sharma', date: '2026-12-03', inTime: '08:55', lunchOutTime: '13:00', lunchInTime: '13:40', homeOutTime: '19:00' },
      { id: uid(), employeeId: 'EMP-02', employeeName: 'Priya Verma', date: '2026-12-01', inTime: '09:30', lunchOutTime: '13:30', lunchInTime: '14:15', homeOutTime: '18:30' },
      { id: uid(), employeeId: 'EMP-02', employeeName: 'Priya Verma', date: '2026-12-02', inTime: '09:20', lunchOutTime: '', lunchInTime: '', homeOutTime: '13:50' },
      { id: uid(), employeeId: 'EMP-03', employeeName: 'Amit Patel', date: '2026-12-01', inTime: '09:00', lunchOutTime: '13:00', lunchInTime: '14:00', homeOutTime: '18:30' },
      { id: uid(), employeeId: 'EMP-03', employeeName: 'Amit Patel', date: '2026-12-02', inTime: '09:00', lunchOutTime: '13:00', lunchInTime: '13:45', homeOutTime: '18:00' },
    ];
    saveState();
    render();
    showToast('Loaded 7 demo attendance records for 3 employees.', 'success');
  }

  function attachEvents() {
    // Form live preview & 12h auto-normalization
    const timePairs = [
      [el.inputIn, el.inputInPeriod],
      [el.inputLunchOut, el.inputLunchOutPeriod],
      [el.inputLunchIn, el.inputLunchInPeriod],
      [el.inputHomeOut, el.inputHomeOutPeriod],
    ];
    timePairs.forEach(([txtEl, perEl]) => {
      txtEl.addEventListener('input', updateLiveFormPreview);
      perEl.addEventListener('change', updateLiveFormPreview);
      txtEl.addEventListener('blur', () => {
        autoNormalizeTimeField(txtEl, perEl);
        updateLiveFormPreview();
      });
    });
    el.inputDayType.addEventListener('change', updateLiveFormPreview);

    el.manualForm.addEventListener('submit', handleManualSubmit);
    el.btnCancelEdit.addEventListener('click', () => resetManualForm(false));

    // Quick Select Saved Employee dropdown -> auto-fill ID & Name
    el.selectMasterEmployee.addEventListener('change', () => {
      const key = el.selectMasterEmployee.value;
      if (!key) {
        el.inputEmpId.value = '';
        el.inputEmpName.value = '';
        return;
      }
      const emp = getMergedMasterEmployees().find((e) => e.key === key);
      if (emp) {
        el.inputEmpId.value = emp.employeeId || '';
        el.inputEmpName.value = emp.employeeName || '';
      }
    });

    const openSettingsModal = () => {
      el.settingFullDay.value = settings.fullDayHours;
      el.settingHalfDay.value = settings.halfDayHours;
      el.settingTimeFormat.value = settings.timeFormat || '12h';
      el.settingOvernight.checked = Boolean(settings.allowOvernight);
      renderDirectoryList();
      el.settingsModal.classList.remove('hidden');
    };
    el.btnManageEmployeesQuick.addEventListener('click', openSettingsModal);

    // Dropzone & file input
    el.dropZone.addEventListener('click', () => el.fileInput.click());
    el.dropZone.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        el.fileInput.click();
      }
    });
    el.fileInput.addEventListener('change', (e) => {
      if (e.target.files && e.target.files[0]) {
        handleFileUpload(e.target.files[0]);
      }
    });
    el.dropZone.addEventListener('dragover', (e) => {
      e.preventDefault();
      el.dropZone.classList.add('dragover');
    });
    el.dropZone.addEventListener('dragleave', () => {
      el.dropZone.classList.remove('dragover');
    });
    el.dropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      el.dropZone.classList.remove('dragover');
      if (e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleFileUpload(e.dataTransfer.files[0]);
      }
    });

    // Filters
    [el.filterSearch, el.filterEmployee, el.filterMonth, el.filterFrom, el.filterTo, el.filterStatus].forEach((ctrl) => {
      ctrl.addEventListener('input', render);
      ctrl.addEventListener('change', render);
    });

    el.btnResetFilters.addEventListener('click', () => {
      el.filterSearch.value = '';
      el.filterEmployee.value = '';
      el.filterMonth.value = '';
      el.filterFrom.value = '';
      el.filterTo.value = '';
      el.filterStatus.value = '';
      render();
    });

    // Summary row click -> toggle focus on specific employee OR export monthly sheet
    el.summaryTbody.addEventListener('click', (e) => {
      const monthBtn = e.target.closest('.btn-export-emp-month');
      if (monthBtn) {
        e.stopPropagation();
        exportMonthlySheetsExcel(monthBtn.getAttribute('data-emp-key'));
        return;
      }
      const btn = e.target.closest('.btn-focus-emp');
      const row = e.target.closest('tr[data-emp-key]');
      const key = (btn || row)?.getAttribute('data-emp-key');
      if (!key) return;
      el.filterEmployee.value = el.filterEmployee.value === key ? '' : key;
      render();
    });

    // Daily log edit / delete
    el.logTbody.addEventListener('click', (e) => {
      const editBtn = e.target.closest('.btn-edit-row');
      if (editBtn) {
        startEditRecord(editBtn.getAttribute('data-record-id'));
        return;
      }
      const delBtn = e.target.closest('.btn-del-row');
      if (delBtn) {
        const id = delBtn.getAttribute('data-record-id');
        records = records.filter((r) => r.id !== id);
        if (el.editingRecordId.value === id) resetManualForm(false);
        saveState();
        render();
        showToast('Attendance entry deleted.');
      }
    });

    // Header actions
    el.btnSampleExcel.addEventListener('click', downloadSampleExcel);
    el.btnDemoData.addEventListener('click', loadDemoData);
    el.btnExportMonthly.addEventListener('click', () => exportMonthlySheetsExcel());
    el.btnExportSummary.addEventListener('click', exportSummaryExcel);
    el.btnExportDetailed.addEventListener('click', exportDetailedOnlyExcel);

    el.btnClearAll.addEventListener('click', () => {
      if (records.length === 0) return;
      if (!window.confirm(`Clear all ${records.length} attendance records?`)) return;
      records = [];
      resetManualForm(false);
      saveState();
      render();
      showToast('All attendance records cleared.');
    });

    // Mapping Modal
    el.sheetSelect.addEventListener('change', () => {
      if (pendingImport) populateMappingModal(el.sheetSelect.value);
    });
    el.btnCloseMapping.addEventListener('click', closeMappingModal);
    el.btnCancelMapping.addEventListener('click', closeMappingModal);
    el.btnConfirmImport.addEventListener('click', confirmExcelImport);

    // Settings & Employee Directory Modal
    el.btnSettings.addEventListener('click', openSettingsModal);
    const closeSettings = () => el.settingsModal.classList.add('hidden');
    el.btnCloseSettings.addEventListener('click', closeSettings);
    el.btnCancelSettings.addEventListener('click', closeSettings);

    el.btnDirAdd.addEventListener('click', () => {
      const name = el.dirInputName.value.trim();
      const id = el.dirInputId.value.trim();
      if (!name) {
        showToast('Please enter an employee name.', 'error');
        return;
      }
      const added = addEmployeeToDirectory(id, name);
      el.dirInputId.value = '';
      el.dirInputName.value = '';
      saveState();
      renderDirectoryList();
      updateEmployeeSelectors();
      showToast(added ? `Saved "${name}" to employee directory.` : `Updated "${name}" in directory.`, 'success');
    });

    el.dirInputName.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        el.btnDirAdd.click();
      }
    });

    el.btnDirBulkAdd.addEventListener('click', () => {
      const raw = el.dirBulkInput.value;
      const lines = raw.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
      if (lines.length === 0) {
        showToast('Paste at least one employee name.', 'error');
        return;
      }
      let addedCount = 0;
      for (const line of lines) {
        const parts = line.split(',');
        if (parts.length >= 2) {
          if (addEmployeeToDirectory(parts[0].trim(), parts.slice(1).join(',').trim())) addedCount += 1;
        } else {
          if (addEmployeeToDirectory('', line)) addedCount += 1;
        }
      }
      el.dirBulkInput.value = '';
      saveState();
      renderDirectoryList();
      updateEmployeeSelectors();
      showToast(`Added ${addedCount} new employee${addedCount === 1 ? '' : 's'} to directory.`, 'success');
    });

    el.btnSyncDirectoryFromLogs.addEventListener('click', () => {
      const fromLogs = calc.summarizeEmployees(records, settings);
      let addedCount = 0;
      for (const emp of fromLogs) {
        if (addEmployeeToDirectory(emp.employeeId, emp.employeeName)) addedCount += 1;
      }
      saveState();
      renderDirectoryList();
      updateEmployeeSelectors();
      showToast(`Synced ${addedCount} employee${addedCount === 1 ? '' : 's'} from existing logs.`, 'success');
    });

    el.dirListWrap.addEventListener('click', (e) => {
      const btn = e.target.closest('.btn-dir-remove');
      if (!btn) return;
      const key = btn.getAttribute('data-dir-key');
      employeeDirectory = employeeDirectory.filter((d) => d.key !== key);
      saveState();
      renderDirectoryList();
      updateEmployeeSelectors();
    });

    el.settingsForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const fullDay = parseFloat(el.settingFullDay.value) || 8;
      const halfDay = parseFloat(el.settingHalfDay.value) || 4;
      if (halfDay > fullDay) {
        showToast('Half day hours cannot exceed full day hours.', 'error');
        return;
      }
      settings = {
        fullDayHours: fullDay,
        halfDayHours: halfDay,
        timeFormat: el.settingTimeFormat.value || '12h',
        allowOvernight: el.settingOvernight.checked,
      };
      saveState();
      render();
      updateLiveFormPreview();
      closeSettings();
      showToast('Shift rules updated.', 'success');
    });
  }

  function init() {
    loadState();
    resetManualForm(false);
    attachEvents();
    render();
  }

  init();
})();
