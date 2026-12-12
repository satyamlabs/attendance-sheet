(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.AttendanceCalc = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const DEFAULT_SETTINGS = {
    fullDayHours: 8,
    halfDayHours: 4,
    allowOvernight: false,
    timeFormat: '12h', // '12h' (1:00 PM) or '24h' (13:00)
  };

  function pad2(n) {
    return String(Math.floor(n)).padStart(2, '0');
  }

  /**
   * Parse various time formats into minutes since 00:00 (0..1439) and normalized HH:MM.
   * Supports: "09:30", "9:30:45", "9:30 AM", "06:15 PM", Excel serial numbers (0.375 or 46000.375), Date objects.
   */
  function parseTimeToMinutes(value) {
    if (value === null || value === undefined) return null;

    if (value instanceof Date && !isNaN(value.getTime())) {
      const mins = value.getHours() * 60 + value.getMinutes();
      return { minutes: mins, normalized: `${pad2(Math.floor(mins / 60))}:${pad2(mins % 60)}` };
    }

    if (typeof value === 'number' && !isNaN(value)) {
      if (value < 0) return null;
      // Excel stores time as fraction of 24h day (e.g., 0.375 = 09:00)
      const fraction = value >= 1 ? value % 1 : value;
      let totalMins = Math.round(fraction * 24 * 60);
      if (totalMins >= 1440) totalMins = totalMins % 1440;
      return { minutes: totalMins, normalized: `${pad2(Math.floor(totalMins / 60))}:${pad2(totalMins % 60)}` };
    }

    const str = String(value).trim();
    if (!str || str === '-' || str === '--:--' || str.toLowerCase() === 'na' || str.toLowerCase() === 'n/a') {
      return null;
    }

    // Numeric string (e.g. "0.375")
    if (/^\d*(\.\d+)?$/.test(str) && str.includes('.')) {
      const num = parseFloat(str);
      if (!isNaN(num)) return parseTimeToMinutes(num);
    }

    // Match HH:MM(:SS)? (AM|PM)?
    const m = str.match(/^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\s*(am|pm)?$/i);
    if (!m) {
      // Also support full ISO/datetime string like "2026-12-12 09:15:00"
      const dtMatch = str.match(/\b(\d{1,2}):(\d{2})(?::\d{2})?\s*(am|pm)?$/i);
      if (!dtMatch) return null;
      return parseMatchedTime(dtMatch[1], dtMatch[2], dtMatch[3]);
    }

    return parseMatchedTime(m[1], m[2], m[4]);
  }

  function parseMatchedTime(hourStr, minStr, ampm) {
    let h = parseInt(hourStr, 10);
    const min = parseInt(minStr, 10);
    if (isNaN(h) || isNaN(min) || min < 0 || min > 59) return null;

    if (ampm) {
      const period = ampm.toLowerCase();
      if (h < 1 || h > 12) return null;
      if (period === 'am') {
        if (h === 12) h = 0;
      } else if (period === 'pm') {
        if (h !== 12) h += 12;
      }
    } else {
      if (h < 0 || h > 23) return null;
    }

    const totalMins = h * 60 + min;
    return { minutes: totalMins, normalized: `${pad2(h)}:${pad2(min)}` };
  }

  /**
   * Parse Excel serial dates, JS Date, ISO dates, DD/MM/YYYY, DD-MM-YYYY, or textual dates into YYYY-MM-DD.
   */
  function parseDateValue(value) {
    if (value === null || value === undefined || value === '') return '';

    if (value instanceof Date && !isNaN(value.getTime())) {
      return `${value.getFullYear()}-${pad2(value.getMonth() + 1)}-${pad2(value.getDate())}`;
    }

    if (typeof value === 'number' && !isNaN(value) && value > 1) {
      // Excel epoch starts 1899-12-30 (accounting for 1900 leap year bug)
      const utcDays = Math.floor(value - 25569);
      const d = new Date(utcDays * 86400 * 1000);
      if (!isNaN(d.getTime())) {
        return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`;
      }
    }

    const str = String(value).trim();
    if (!str) return '';

    // Numeric Excel serial as string
    if (/^\d{5}(\.\d+)?$/.test(str)) {
      return parseDateValue(parseFloat(str));
    }

    // YYYY-MM-DD or YYYY/MM/DD
    let m = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\s.*)?$/);
    if (m) {
      const y = parseInt(m[1], 10);
      const mo = parseInt(m[2], 10);
      const d = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return `${y}-${pad2(mo)}-${pad2(d)}`;
      }
    }

    // DD/MM/YYYY or DD-MM-YYYY or MM/DD/YYYY
    m = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})(?:\s.*)?$/);
    if (m) {
      const p1 = parseInt(m[1], 10);
      const p2 = parseInt(m[2], 10);
      let y = parseInt(m[3], 10);
      if (y < 100) y += 2000;

      // Default to DD/MM/YYYY (standard in India & most regions), swap if p2 > 12 and p1 <= 12
      let day = p1;
      let month = p2;
      if (p2 > 12 && p1 <= 12) {
        month = p1;
        day = p2;
      }
      if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
        return `${y}-${pad2(month)}-${pad2(day)}`;
      }
    }

    // Fallback native Date parse (e.g. "12 Dec 2026")
    const parsed = new Date(str);
    if (!isNaN(parsed.getTime())) {
      return `${parsed.getFullYear()}-${pad2(parsed.getMonth() + 1)}-${pad2(parsed.getDate())}`;
    }

    return str;
  }

  function formatDuration(minutes) {
    if (minutes === null || minutes === undefined || isNaN(minutes)) return '0h 00m';
    const sign = minutes < 0 ? '-' : '';
    const abs = Math.round(Math.abs(minutes));
    const h = Math.floor(abs / 60);
    const m = abs % 60;
    return `${sign}${h}h ${pad2(m)}m`;
  }

  function formatDecimalHours(minutes) {
    if (!minutes || isNaN(minutes)) return '0.00';
    return (minutes / 60).toFixed(2);
  }

  function formatClock(minutes) {
    if (minutes === null || minutes === undefined || isNaN(minutes)) return '00:00';
    const abs = Math.round(Math.max(0, minutes));
    return `${pad2(Math.floor(abs / 60))}:${pad2(abs % 60)}`;
  }

  function formatDays(days) {
    if (days === null || days === undefined || isNaN(days)) return '0';
    const rounded = Math.round(days * 10) / 10;
    return rounded % 1 === 0 ? String(rounded) : rounded.toFixed(1);
  }

  /**
   * Parse optional manual/Excel day-type override ('half', 'full', or 'auto').
   */
  function parseDayTypeOverride(value) {
    const s = String(value || '').trim().toLowerCase();
    if (!s || s === 'auto') return 'auto';
    if (s === 'half' || s === 'half day' || s === 'halfday' || s === 'hd' || s === '0.5') return 'half';
    if (s === 'full' || s === 'full day' || s === 'fullday' || s === 'fd' || s === '1' || s === '1.0') return 'full';
    return 'auto';
  }

  /**
   * Calculate work duration, break duration, overtime, and status for a single attendance record.
   */
  function calculateRecord(rawRecord, customSettings) {
    const settings = Object.assign({}, DEFAULT_SETTINGS, customSettings || {});
    const fullMins = Math.max(0.5, Number(settings.fullDayHours) || 8) * 60;
    const halfMins = Math.max(0.25, Number(settings.halfDayHours) || 4) * 60;

    const inParsed = parseTimeToMinutes(rawRecord.inTime);
    const lunchOutParsed = parseTimeToMinutes(rawRecord.lunchOutTime);
    const lunchInParsed = parseTimeToMinutes(rawRecord.lunchInTime);
    const homeOutParsed = parseTimeToMinutes(rawRecord.homeOutTime);
    const dayTypeOverride = parseDayTypeOverride(rawRecord.dayTypeOverride || rawRecord.dayType);

    const normalized = {
      id: rawRecord.id || '',
      employeeId: (rawRecord.employeeId || '').toString().trim(),
      employeeName: (rawRecord.employeeName || '').toString().trim(),
      date: parseDateValue(rawRecord.date),
      inTime: inParsed ? inParsed.normalized : '',
      lunchOutTime: lunchOutParsed ? lunchOutParsed.normalized : '',
      lunchInTime: lunchInParsed ? lunchInParsed.normalized : '',
      homeOutTime: homeOutParsed ? homeOutParsed.normalized : '',
      dayTypeOverride,
      workMinutes: 0,
      lunchMinutes: 0,
      overtimeMinutes: 0,
      status: 'incomplete', // 'valid' | 'incomplete' | 'invalid'
      dayType: 'absent', // 'full' | 'half' | 'short' | 'absent'
      dayValue: 0, // 1 | 0.5 | 0
      note: '',
    };

    if (!normalized.employeeName && !normalized.employeeId) {
      normalized.status = 'invalid';
      normalized.note = 'Missing employee name/ID';
      return normalized;
    }

    if (!inParsed && !homeOutParsed && !lunchOutParsed && !lunchInParsed) {
      normalized.status = 'incomplete';
      normalized.note = 'No punch times';
      return normalized;
    }

    if (!inParsed) {
      normalized.status = 'incomplete';
      normalized.note = 'Missing In time';
      return normalized;
    }

    if (!homeOutParsed) {
      normalized.status = 'incomplete';
      normalized.note = 'Missing Home Out time';
      return normalized;
    }

    // One lunch punch missing
    if ((lunchOutParsed && !lunchInParsed) || (!lunchOutParsed && lunchInParsed)) {
      normalized.status = 'incomplete';
      normalized.note = lunchOutParsed ? 'Missing Lunch In time' : 'Missing Lunch Out time';
      return normalized;
    }

    const tIn = inParsed.minutes;
    let tOut = homeOutParsed.minutes;

    if (lunchOutParsed && lunchInParsed) {
      let tLunchOut = lunchOutParsed.minutes;
      let tLunchIn = lunchInParsed.minutes;

      if (settings.allowOvernight) {
        if (tLunchOut < tIn) tLunchOut += 1440;
        if (tLunchIn < tLunchOut) tLunchIn += 1440;
        if (tOut < tLunchIn) tOut += 1440;
      } else {
        if (tLunchOut < tIn) {
          normalized.status = 'invalid';
          normalized.note = 'Lunch Out is before In time';
          return normalized;
        }
        if (tLunchIn < tLunchOut) {
          normalized.status = 'invalid';
          normalized.note = 'Lunch In is before Lunch Out';
          return normalized;
        }
        if (tOut < tLunchIn) {
          normalized.status = 'invalid';
          normalized.note = 'Home Out is before Lunch In';
          return normalized;
        }
      }

      const morning = tLunchOut - tIn;
      const afternoon = tOut - tLunchIn;
      const lunch = tLunchIn - tLunchOut;

      normalized.workMinutes = morning + afternoon;
      normalized.lunchMinutes = lunch;
    } else {
      // No lunch punches recorded: direct Home Out - In
      if (settings.allowOvernight) {
        if (tOut < tIn) tOut += 1440;
      } else if (tOut < tIn) {
        normalized.status = 'invalid';
        normalized.note = 'Home Out is before In time';
        return normalized;
      }

      normalized.workMinutes = tOut - tIn;
      normalized.lunchMinutes = 0;
      normalized.note = 'No lunch punch';
    }

    if (normalized.workMinutes <= 0) {
      normalized.status = 'incomplete';
      normalized.dayType = 'absent';
      normalized.note = normalized.note || '0 working minutes';
      return normalized;
    }

    normalized.status = 'valid';

    if (dayTypeOverride === 'half') {
      normalized.dayType = 'half';
      normalized.dayValue = 0.5;
      normalized.overtimeMinutes = 0;
      normalized.note = normalized.note ? `${normalized.note} · Marked Half Day` : 'Marked Half Day';
    } else if (dayTypeOverride === 'full') {
      normalized.dayType = 'full';
      normalized.dayValue = 1;
      normalized.overtimeMinutes = Math.max(0, normalized.workMinutes - fullMins);
      normalized.note = normalized.note ? `${normalized.note} · Marked Full Day` : 'Marked Full Day';
    } else {
      normalized.overtimeMinutes = Math.max(0, normalized.workMinutes - fullMins);
      if (normalized.workMinutes >= fullMins) {
        normalized.dayType = 'full';
        normalized.dayValue = 1;
      } else if (normalized.workMinutes >= halfMins) {
        normalized.dayType = 'half';
        normalized.dayValue = 0.5;
      } else {
        normalized.dayType = 'short';
        normalized.dayValue = 0;
      }
    }

    return normalized;
  }

  function getEmployeeKey(rec) {
    const id = (rec.employeeId || '').trim().toLowerCase();
    const name = (rec.employeeName || '').trim().toLowerCase();
    if (id) return `id:${id}`;
    return `name:${name}`;
  }

  /**
   * Aggregate all records into per-employee totals:
   * - Total Working Days (unique valid dates with >0 worked mins)
   * - Full Days, Half Days, Short Days, Equivalent Days
   * - Total Working Minutes / Hours
   * - Total Lunch Minutes
   * - Total Overtime Minutes
   * - Average Minutes per Working Day
   */
  function summarizeEmployees(records, customSettings) {
    const settings = Object.assign({}, DEFAULT_SETTINGS, customSettings || {});
    const fullMins = Math.max(0.5, Number(settings.fullDayHours) || 8) * 60;
    const halfMins = Math.max(0.25, Number(settings.halfDayHours) || 4) * 60;

    const map = new Map();

    for (const raw of records) {
      const rec = calculateRecord(raw, settings);
      if (!rec.employeeName && !rec.employeeId) continue;

      const key = getEmployeeKey(rec);
      if (!map.has(key)) {
        map.set(key, {
          key,
          employeeId: rec.employeeId,
          employeeName: rec.employeeName || rec.employeeId,
          recordsCount: 0,
          validRecordsCount: 0,
          incompleteCount: 0,
          invalidCount: 0,
          totalWorkMinutes: 0,
          totalLunchMinutes: 0,
          totalOvertimeMinutes: 0,
          dateWorkMap: new Map(), // date -> { workMinutes, override }
          undatedEntries: [],
        });
      }

      const emp = map.get(key);
      if (!emp.employeeId && rec.employeeId) emp.employeeId = rec.employeeId;
      if ((!emp.employeeName || emp.employeeName === emp.employeeId) && rec.employeeName) {
        emp.employeeName = rec.employeeName;
      }

      emp.recordsCount += 1;

      if (rec.status === 'valid' && rec.workMinutes > 0) {
        emp.validRecordsCount += 1;
        emp.totalWorkMinutes += rec.workMinutes;
        emp.totalLunchMinutes += rec.lunchMinutes;

        if (rec.date) {
          const prev = emp.dateWorkMap.get(rec.date) || { workMinutes: 0, override: 'auto' };
          prev.workMinutes += rec.workMinutes;
          if (rec.dayTypeOverride && rec.dayTypeOverride !== 'auto') {
            prev.override = rec.dayTypeOverride;
          }
          emp.dateWorkMap.set(rec.date, prev);
        } else {
          emp.undatedEntries.push({ workMinutes: rec.workMinutes, override: rec.dayTypeOverride || 'auto' });
        }
      } else if (rec.status === 'invalid') {
        emp.invalidCount += 1;
      } else {
        emp.incompleteCount += 1;
      }
    }

    const result = [];
    for (const emp of map.values()) {
      let fullDays = 0;
      let halfDays = 0;
      let shortDays = 0;
      let totalOvertimeMinutes = 0;

      const allDayEntries = Array.from(emp.dateWorkMap.values()).concat(emp.undatedEntries);
      for (const entry of allDayEntries) {
        const dayMins = entry.workMinutes;
        if (entry.override === 'half') {
          halfDays += 1;
        } else if (entry.override === 'full') {
          fullDays += 1;
          totalOvertimeMinutes += Math.max(0, dayMins - fullMins);
        } else if (dayMins >= fullMins) {
          fullDays += 1;
          totalOvertimeMinutes += Math.max(0, dayMins - fullMins);
        } else if (dayMins >= halfMins) {
          halfDays += 1;
        } else {
          shortDays += 1;
        }
      }

      const presentDays = allDayEntries.length;
      const totalWorkingDays = fullDays + halfDays * 0.5;
      const equivalentDays = totalWorkingDays;
      const avgMinutesPerDay = presentDays > 0 ? Math.round(emp.totalWorkMinutes / presentDays) : 0;

      result.push({
        key: emp.key,
        employeeId: emp.employeeId,
        employeeName: emp.employeeName,
        presentDays,
        totalWorkingDays,
        fullDays,
        halfDays,
        shortDays,
        equivalentDays,
        recordsCount: emp.recordsCount,
        validRecordsCount: emp.validRecordsCount,
        incompleteCount: emp.incompleteCount,
        invalidCount: emp.invalidCount,
        totalWorkMinutes: emp.totalWorkMinutes,
        totalLunchMinutes: emp.totalLunchMinutes,
        totalOvertimeMinutes,
        avgMinutesPerDay,
      });
    }

    result.sort((a, b) => a.employeeName.localeCompare(b.employeeName));
    return result;
  }

  /**
   * Smart auto-mapping of Excel/CSV column headers to internal attendance fields.
   */
  function autoMapColumns(headers) {
    const clean = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');

    const mapping = {
      employeeId: '',
      employeeName: '',
      date: '',
      inTime: '',
      lunchOutTime: '',
      lunchInTime: '',
      homeOutTime: '',
      dayTypeOverride: '',
    };

    const used = new Set();

    function findMatch(patterns) {
      for (const pattern of patterns) {
        for (const h of headers) {
          if (used.has(h)) continue;
          const c = clean(h);
          if (pattern.test(c)) {
            used.add(h);
            return h;
          }
        }
      }
      return '';
    }

    // Order matters so "lunch in" doesn't get swallowed by "in"
    mapping.lunchOutTime = findMatch([
      /^lunchout$/,
      /^breakout$/,
      /^lunchstart$/,
      /^outlunch$/,
      /lunch.*out|break.*out/,
    ]);
    mapping.lunchInTime = findMatch([
      /^lunchin$/,
      /^breakin$/,
      /^lunchend$/,
      /^inlunch$/,
      /lunch.*in|break.*in/,
    ]);
    mapping.homeOutTime = findMatch([
      /^homeout$/,
      /^checkout$/,
      /^punchout$/,
      /^timeout$/,
      /^clockout$/,
      /^outtime$/,
      /^out$/,
      /^exit$/,
      /home.*out|shift.*out|check.*out/,
    ]);
    mapping.inTime = findMatch([
      /^in$/,
      /^checkin$/,
      /^punchin$/,
      /^timein$/,
      /^clockin$/,
      /^intime$/,
      /^shiftin$/,
      /check.*in|punch.*in|shift.*in/,
    ]);
    mapping.employeeId = findMatch([
      /^employeeid$/,
      /^empid$/,
      /^employeecode$/,
      /^empcode$/,
      /^userid$/,
      /^staffid$/,
      /^id$/,
      /^code$/,
    ]);
    mapping.employeeName = findMatch([
      /^employeename$/,
      /^empname$/,
      /^username$/,
      /^staffname$/,
      /^fullname$/,
      /^employee$/,
      /^name$/,
      /^user$/,
      /^staff$/,
    ]);
    mapping.date = findMatch([
      /^date$/,
      /^attendancedate$/,
      /^attdate$/,
      /^workdate$/,
      /^shiftdate$/,
      /^day$/,
      /date/,
    ]);
    mapping.dayTypeOverride = findMatch([
      /^daytype$/,
      /^attendancetype$/,
      /^halfday$/,
      /^daystatus$/,
      /^leavetype$/,
      /^type$/,
    ]);

    return mapping;
  }

  /**
   * Format minutes or a time string into 12-hour AM/PM format (e.g. "9:00 AM", "1:00 PM").
   */
  function formatTime12h(value) {
    if (value === null || value === undefined || value === '') return '';
    let totalMins = null;
    if (typeof value === 'number' && !isNaN(value) && value >= 0 && value < 1440 && Number.isInteger(value)) {
      totalMins = value;
    } else {
      const parsed = parseTimeToMinutes(value);
      if (!parsed) return '';
      totalMins = parsed.minutes;
    }
    const h24 = Math.floor(totalMins / 60) % 24;
    const min = totalMins % 60;
    const period = h24 >= 12 ? 'PM' : 'AM';
    let h12 = h24 % 12;
    if (h12 === 0) h12 = 12;
    return `${h12}:${pad2(min)} ${period}`;
  }

  /**
   * Split a time value into 12-hour input parts: { time12: "01:00", period: "PM" }.
   */
  function minutesTo12hParts(value) {
    const parsed = parseTimeToMinutes(value);
    if (!parsed) return { time12: '', period: 'AM' };
    const h24 = Math.floor(parsed.minutes / 60) % 24;
    const min = parsed.minutes % 60;
    const period = h24 >= 12 ? 'PM' : 'AM';
    let h12 = h24 % 12;
    if (h12 === 0) h12 = 12;
    return { time12: `${pad2(h12)}:${pad2(min)}`, period };
  }

  /**
   * Combine a 12-hour text input (e.g. "1:30" or "13:30") and period ("AM" | "PM") into normalized 24h "HH:MM".
   */
  function combine12hParts(timeText, period) {
    const raw = String(timeText || '').trim();
    if (!raw) return '';
    // If user typed AM/PM directly inside the text box, parse directly
    if (/\b(am|pm)\b/i.test(raw)) {
      const p = parseTimeToMinutes(raw);
      return p ? p.normalized : '';
    }
    const m = raw.match(/^(\d{1,2})(?::(\d{1,2}))?$/);
    if (!m) return '';
    let h = parseInt(m[1], 10);
    const min = m[2] !== undefined ? parseInt(m[2], 10) : 0;
    if (isNaN(h) || isNaN(min) || min < 0 || min > 59) return '';

    // If user entered 13..23 in 24h style, respect it directly
    if (h >= 13 && h <= 23) {
      return `${pad2(h)}:${pad2(min)}`;
    }
    if (h === 0) {
      return `00:${pad2(min)}`;
    }
    if (h < 1 || h > 12) return '';

    const per = String(period || 'AM').toUpperCase();
    if (per === 'AM') {
      if (h === 12) h = 0;
    } else if (per === 'PM') {
      if (h !== 12) h += 12;
    }
    return `${pad2(h)}:${pad2(min)}`;
  }

  /**
   * Format a punch time according to settings.timeFormat ('12h' default, or '24h').
   */
  function formatPunchTime(value, timeFormat) {
    if (!value) return '';
    if (timeFormat === '24h') {
      const p = parseTimeToMinutes(value);
      return p ? p.normalized : '';
    }
    return formatTime12h(value);
  }

  /**
   * Return sorted unique YYYY-MM strings present in records.
   */
  function getDistinctMonths(records) {
    const set = new Set();
    for (const r of records) {
      const d = parseDateValue(r.date);
      if (d && /^\d{4}-\d{2}-\d{2}$/.test(d)) {
        set.add(d.slice(0, 7));
      }
    }
    return Array.from(set).sort();
  }

  function formatMonthLabel(monthYYYYMM) {
    const m = String(monthYYYYMM || '').match(/^(\d{4})-(\d{2})$/);
    if (!m) return monthYYYYMM || '';
    const dt = new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, 1);
    return dt.toLocaleString('en-US', { month: 'long', year: 'numeric' });
  }

  function makeSafeSheetName(rawName, usedNames) {
    let base = String(rawName || 'Employee')
      .replace(/[\\/*?:[\]]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (!base) base = 'Employee';
    base = base.slice(0, 31);

    let candidate = base;
    let counter = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      const suffix = `_${counter}`;
      candidate = base.slice(0, 31 - suffix.length) + suffix;
      counter += 1;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  }

  /**
   * Build full-month daily sheets for every employee in the target month (YYYY-MM).
   * Each employee gets every calendar day of the month + monthly total working days & total working hrs at the bottom.
   */
  function buildMonthlyUserSheets(records, monthYYYYMM, customSettings) {
    const settings = Object.assign({}, DEFAULT_SETTINGS, customSettings || {});
    const timeFmt = settings.timeFormat || '12h';
    const months = monthYYYYMM ? [monthYYYYMM] : getDistinctMonths(records);
    if (months.length === 0) return [];

    const weekdayNames = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
    const allEmployees = summarizeEmployees(records, settings);
    const sheets = [];

    for (const month of months) {
      const match = month.match(/^(\d{4})-(\d{2})$/);
      if (!match) continue;
      const year = parseInt(match[1], 10);
      const mon = parseInt(match[2], 10);
      const daysInMonth = new Date(year, mon, 0).getDate();
      const monthLabel = formatMonthLabel(month);

      // Filter records belonging to this month
      const monthRecords = records
        .map((r) => calculateRecord(r, settings))
        .filter((c) => c.date && c.date.startsWith(month + '-'));

      // Group month records by employee key, keeping employees who have records in this month
      // (or all employees if none in month? Better: employees who have records in this month, falling back to allEmployees if filtering explicitly)
      const byEmp = new Map();
      for (const rec of monthRecords) {
        const key = getEmployeeKey(rec);
        if (!byEmp.has(key)) byEmp.set(key, []);
        byEmp.get(key).push(rec);
      }

      const targetEmployees = allEmployees.filter((e) => byEmp.has(e.key));

      for (const empMeta of targetEmployees) {
        const empMonthRecords = byEmp.get(empMeta.key) || [];
        const empSummaryList = summarizeEmployees(empMonthRecords, settings);
        const empTotals = empSummaryList[0] || {
          presentDays: 0,
          totalWorkingDays: 0,
          fullDays: 0,
          halfDays: 0,
          shortDays: 0,
          equivalentDays: 0,
          totalWorkMinutes: 0,
          totalLunchMinutes: 0,
          totalOvertimeMinutes: 0,
          avgMinutesPerDay: 0,
        };

        const dateMap = new Map();
        for (const rec of empMonthRecords) {
          if (!dateMap.has(rec.date)) dateMap.set(rec.date, []);
          dateMap.get(rec.date).push(rec);
        }

        const rows = [];
        for (let d = 1; d <= daysInMonth; d++) {
          const isoDate = `${year}-${pad2(mon)}-${pad2(d)}`;
          const dayOfWeek = weekdayNames[new Date(year, mon - 1, d).getDay()];
          const dayRecs = dateMap.get(isoDate);

          if (!dayRecs || dayRecs.length === 0) {
            rows.push({
              date: isoDate,
              day: dayOfWeek,
              inTime: '',
              lunchOutTime: '',
              lunchInTime: '',
              homeOutTime: '',
              lunchMinutes: 0,
              workMinutes: 0,
              overtimeMinutes: 0,
              dayValue: 0,
              status: 'Absent / Off',
              note: '',
            });
          } else {
            for (const r of dayRecs) {
              let statusText = 'Incomplete';
              if (r.status === 'valid') {
                statusText = r.dayType === 'full' ? 'Full Day' : r.dayType === 'half' ? 'Half Day' : 'Short Day';
              } else if (r.status === 'invalid') {
                statusText = 'Invalid';
              }
              rows.push({
                date: isoDate,
                day: dayOfWeek,
                inTime: formatPunchTime(r.inTime, timeFmt),
                lunchOutTime: formatPunchTime(r.lunchOutTime, timeFmt),
                lunchInTime: formatPunchTime(r.lunchInTime, timeFmt),
                homeOutTime: formatPunchTime(r.homeOutTime, timeFmt),
                lunchMinutes: r.lunchMinutes,
                workMinutes: r.workMinutes,
                overtimeMinutes: r.overtimeMinutes,
                dayValue: r.dayValue || 0,
                status: statusText,
                note: r.note || '',
              });
            }
          }
        }

        sheets.push({
          month,
          monthLabel,
          employee: {
            key: empMeta.key,
            employeeId: empMeta.employeeId,
            employeeName: empMeta.employeeName,
          },
          rows,
          totals: empTotals,
        });
      }
    }

    return sheets;
  }

  return {
    DEFAULT_SETTINGS,
    parseTimeToMinutes,
    parseDateValue,
    formatDuration,
    formatDecimalHours,
    formatClock,
    formatDays,
    parseDayTypeOverride,
    formatTime12h,
    minutesTo12hParts,
    combine12hParts,
    formatPunchTime,
    getDistinctMonths,
    formatMonthLabel,
    makeSafeSheetName,
    buildMonthlyUserSheets,
    calculateRecord,
    getEmployeeKey,
    summarizeEmployees,
    autoMapColumns,
  };
});
