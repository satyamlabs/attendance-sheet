const assert = require('assert');
const XLSX = require('xlsx');
const calc = require('./calculator');

// 1. Time parsing tests
assert.deepStrictEqual(calc.parseTimeToMinutes('09:00'), { minutes: 540, normalized: '09:00' });
assert.deepStrictEqual(calc.parseTimeToMinutes('9:30 AM'), { minutes: 570, normalized: '09:30' });
assert.deepStrictEqual(calc.parseTimeToMinutes('06:15 PM'), { minutes: 1095, normalized: '18:15' });
assert.deepStrictEqual(calc.parseTimeToMinutes('12:00 PM'), { minutes: 720, normalized: '12:00' });
assert.deepStrictEqual(calc.parseTimeToMinutes('12:30 AM'), { minutes: 30, normalized: '00:30' });
assert.deepStrictEqual(calc.parseTimeToMinutes(0.375), { minutes: 540, normalized: '09:00' }); // 9 AM Excel fraction
assert.strictEqual(calc.parseTimeToMinutes(''), null);

// 2. Date parsing tests
assert.strictEqual(calc.parseDateValue('2026-12-05'), '2026-12-05');
assert.strictEqual(calc.parseDateValue('05/12/2026'), '2026-12-05');
assert.strictEqual(calc.parseDateValue('25-12-2026'), '2026-12-25');
// Excel serial 46000 -> 2025-12-09
assert.strictEqual(calc.parseDateValue(46000), '2025-12-09');

// 3. Single record calculation: 4 punches (In, Lunch Out, Lunch In, Home Out)
const rec4 = calc.calculateRecord({
  employeeId: 'E01',
  employeeName: 'Rahul',
  date: '2026-12-01',
  inTime: '09:00',
  lunchOutTime: '13:00',
  lunchInTime: '13:45',
  homeOutTime: '18:15',
});
assert.strictEqual(rec4.status, 'valid');
assert.strictEqual(rec4.lunchMinutes, 45);
// (13:00 - 09:00) + (18:15 - 13:45) = 240 + 270 = 510 mins (8h 30m)
assert.strictEqual(rec4.workMinutes, 510);
assert.strictEqual(rec4.overtimeMinutes, 30);
assert.strictEqual(rec4.dayType, 'full');

// 4. Single record calculation: Half day without lunch punches
const recHalf = calc.calculateRecord({
  employeeId: 'E01',
  employeeName: 'Rahul',
  date: '2026-12-02',
  inTime: '09:00',
  lunchOutTime: '',
  lunchInTime: '',
  homeOutTime: '13:30',
});
assert.strictEqual(recHalf.status, 'valid');
assert.strictEqual(recHalf.workMinutes, 270); // 4h 30m
assert.strictEqual(recHalf.lunchMinutes, 0);
assert.strictEqual(recHalf.dayType, 'half');
assert.strictEqual(recHalf.note, 'No lunch punch');

// 5. Invalid time order & incomplete punch detection
const recInvalid = calc.calculateRecord({
  employeeName: 'Priya',
  date: '2026-12-01',
  inTime: '10:00',
  lunchOutTime: '09:30',
  lunchInTime: '10:15',
  homeOutTime: '18:00',
});
assert.strictEqual(recInvalid.status, 'invalid');

const recIncomplete = calc.calculateRecord({
  employeeName: 'Priya',
  date: '2026-12-02',
  inTime: '09:00',
  lunchOutTime: '13:00',
  lunchInTime: '',
  homeOutTime: '18:00',
});
assert.strictEqual(recIncomplete.status, 'incomplete');

// 6. Overnight shift support
const recNight = calc.calculateRecord(
  {
    employeeName: 'Vikram',
    date: '2026-12-01',
    inTime: '22:00',
    lunchOutTime: '02:00',
    lunchInTime: '02:30',
    homeOutTime: '06:30',
  },
  { fullDayHours: 8, halfDayHours: 4, allowOvernight: true }
);
assert.strictEqual(recNight.status, 'valid');
assert.strictEqual(recNight.lunchMinutes, 30);
assert.strictEqual(recNight.workMinutes, 480); // 4h + 4h = 8h

// 7. Per-employee summary aggregation (unique dates, total hours, mixed valid/incomplete)
const summaries = calc.summarizeEmployees([
  { employeeId: 'E01', employeeName: 'Rahul', date: '2026-12-01', inTime: '09:00', lunchOutTime: '13:00', lunchInTime: '13:45', homeOutTime: '18:15' },
  { employeeId: 'E01', employeeName: 'Rahul', date: '2026-12-02', inTime: '09:00', lunchOutTime: '', lunchInTime: '', homeOutTime: '13:30' },
  { employeeId: 'E02', employeeName: 'Priya', date: '2026-12-01', inTime: '09:30', lunchOutTime: '13:00', lunchInTime: '13:30', homeOutTime: '18:00' },
  { employeeId: 'E02', employeeName: 'Priya', date: '2026-12-02', inTime: '09:30', lunchOutTime: '13:00', lunchInTime: '', homeOutTime: '18:00' },
]);

assert.strictEqual(summaries.length, 2);
const priya = summaries.find((s) => s.employeeName === 'Priya');
const rahul = summaries.find((s) => s.employeeName === 'Rahul');

assert.strictEqual(rahul.presentDays, 2);
assert.strictEqual(rahul.totalWorkingDays, 1.5); // 1 Full (1.0) + 1 Half (0.5)
assert.strictEqual(rahul.fullDays, 1);
assert.strictEqual(rahul.halfDays, 1);
assert.strictEqual(rahul.equivalentDays, 1.5);
assert.strictEqual(rahul.totalWorkMinutes, 780); // 510 + 270 = 13h 00m
assert.strictEqual(calc.formatDuration(rahul.totalWorkMinutes), '13h 00m');
assert.strictEqual(calc.formatDays(rahul.totalWorkingDays), '1.5');
assert.strictEqual(calc.formatDays(2.0), '2');

assert.strictEqual(priya.totalWorkingDays, 1);
assert.strictEqual(priya.incompleteCount, 1);
assert.strictEqual(priya.totalWorkMinutes, 480); // 8h 00m

// 8. Column auto-mapping + SheetJS round-trip
const headers = ['Emp Code', 'Staff Name', 'Att Date', 'Punch In', 'Break Out', 'Break In', 'Home Out'];
const mapped = calc.autoMapColumns(headers);
assert.deepStrictEqual(mapped, {
  employeeId: 'Emp Code',
  employeeName: 'Staff Name',
  date: 'Att Date',
  inTime: 'Punch In',
  lunchOutTime: 'Break Out',
  lunchInTime: 'Break In',
  homeOutTime: 'Home Out',
  dayTypeOverride: '',
});

// Round-trip XLSX buffer generation & parsing
const wb = XLSX.utils.book_new();
const ws = XLSX.utils.aoa_to_sheet([
  headers,
  ['E10', 'Neha', '2026-12-10', 0.375, 0.5416666667, 0.5729166667, 0.75], // 09:00, 13:00, 13:45, 18:00
]);
XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
const parsedWb = XLSX.read(buf, { type: 'buffer', cellDates: false });
const aoa = XLSX.utils.sheet_to_json(parsedWb.Sheets.Sheet1, { header: 1, raw: true });
const rowObj = {};
aoa[0].forEach((h, i) => (rowObj[h] = aoa[1][i]));
const xlCalc = calc.calculateRecord({
  employeeId: rowObj[mapped.employeeId],
  employeeName: rowObj[mapped.employeeName],
  date: rowObj[mapped.date],
  inTime: rowObj[mapped.inTime],
  lunchOutTime: rowObj[mapped.lunchOutTime],
  lunchInTime: rowObj[mapped.lunchInTime],
  homeOutTime: rowObj[mapped.homeOutTime],
});
assert.strictEqual(xlCalc.status, 'valid');
assert.strictEqual(xlCalc.inTime, '09:00');
assert.strictEqual(xlCalc.lunchOutTime, '13:00');
assert.strictEqual(xlCalc.lunchInTime, '13:45');
assert.strictEqual(xlCalc.homeOutTime, '18:00');
assert.strictEqual(xlCalc.workMinutes, 495); // 8h 15m

// 9. 12-hour AM/PM formatting & input helpers (12 ke baad 1 PM, not 13)
assert.strictEqual(calc.formatTime12h('00:00'), '12:00 AM');
assert.strictEqual(calc.formatTime12h('09:05'), '9:05 AM');
assert.strictEqual(calc.formatTime12h('12:00'), '12:00 PM');
assert.strictEqual(calc.formatTime12h('13:00'), '1:00 PM');
assert.strictEqual(calc.formatTime12h('18:45'), '6:45 PM');
assert.deepStrictEqual(calc.minutesTo12hParts('13:45'), { time12: '01:45', period: 'PM' });
assert.deepStrictEqual(calc.minutesTo12hParts('09:00'), { time12: '09:00', period: 'AM' });
assert.strictEqual(calc.combine12hParts('1:00', 'PM'), '13:00');
assert.strictEqual(calc.combine12hParts('12:00', 'AM'), '00:00');
assert.strictEqual(calc.combine12hParts('12:30', 'PM'), '12:30');
assert.strictEqual(calc.combine12hParts('13:45', 'AM'), '13:45');

// 10. Monthly user sheets generation (full month days + half day = 0.5 + monthly totals + 12h timing)
const monthlyRecords = [
  { employeeId: 'E01', employeeName: 'Rahul Sharma', date: '2026-12-01', inTime: '09:00', lunchOutTime: '13:00', lunchInTime: '13:45', homeOutTime: '18:15' },
  { employeeId: 'E01', employeeName: 'Rahul Sharma', date: '2026-12-02', inTime: '09:00', lunchOutTime: '', lunchInTime: '', homeOutTime: '13:30' }, // Half Day (4h 30m -> 0.5d)
  { employeeId: 'E01', employeeName: 'Rahul Sharma', date: '2026-12-03', inTime: '09:00', lunchOutTime: '13:00', lunchInTime: '13:30', homeOutTime: '18:00' },
  { employeeId: 'E02', employeeName: 'Priya Verma', date: '2026-12-01', inTime: '09:30', lunchOutTime: '13:30', lunchInTime: '14:15', homeOutTime: '18:30' },
  { employeeId: 'E02', employeeName: 'Priya Verma', date: '2026-12-02', inTime: '09:30', lunchOutTime: '13:30', lunchInTime: '14:00', homeOutTime: '18:00', dayTypeOverride: 'half' }, // Explicit Half Day override
  { employeeId: 'E01', employeeName: 'Rahul Sharma', date: '2024-02-15', inTime: '09:00', lunchOutTime: '13:00', lunchInTime: '14:00', homeOutTime: '18:00' },
];

const decSheets = calc.buildMonthlyUserSheets(monthlyRecords, '2026-12');
assert.strictEqual(decSheets.length, 2);
const rahulDec = decSheets.find((s) => s.employee.employeeName === 'Rahul Sharma');
const priyaDec = decSheets.find((s) => s.employee.employeeName === 'Priya Verma');

assert.strictEqual(rahulDec.rows.length, 31); // December has 31 days
assert.strictEqual(rahulDec.rows[0].date, '2026-12-01');
assert.strictEqual(rahulDec.rows[0].inTime, '9:00 AM');
assert.strictEqual(rahulDec.rows[0].lunchOutTime, '1:00 PM');
assert.strictEqual(rahulDec.rows[0].lunchInTime, '1:45 PM');
assert.strictEqual(rahulDec.rows[0].homeOutTime, '6:15 PM');
assert.strictEqual(rahulDec.rows[0].dayValue, 1);
assert.strictEqual(rahulDec.rows[1].status, 'Half Day');
assert.strictEqual(rahulDec.rows[1].dayValue, 0.5);
assert.strictEqual(rahulDec.rows[3].status, 'Absent / Off');
assert.strictEqual(rahulDec.rows[3].dayValue, 0);
assert.strictEqual(rahulDec.totals.presentDays, 3);
assert.strictEqual(rahulDec.totals.fullDays, 2);
assert.strictEqual(rahulDec.totals.halfDays, 1);
assert.strictEqual(rahulDec.totals.totalWorkingDays, 2.5); // 2 Full + 1 Half = 2.5 days
assert.strictEqual(rahulDec.totals.totalWorkMinutes, 1290); // 510 + 270 + 510 = 21h 30m

assert.strictEqual(priyaDec.rows.length, 31);
assert.strictEqual(priyaDec.totals.presentDays, 2);
assert.strictEqual(priyaDec.totals.fullDays, 1);
assert.strictEqual(priyaDec.totals.halfDays, 1);
assert.strictEqual(priyaDec.totals.totalWorkingDays, 1.5); // 1 Full + 1 Half (override) = 1.5 days
assert.strictEqual(priyaDec.totals.totalWorkMinutes, 975); // 495 + 480 = 16h 15m

// Leap year February check
const febSheets = calc.buildMonthlyUserSheets(monthlyRecords, '2024-02');
assert.strictEqual(febSheets.length, 1);
assert.strictEqual(febSheets[0].rows.length, 29);

// Sheet name sanitization & uniqueness
const used = new Set();
assert.strictEqual(calc.makeSafeSheetName('Rahul: [EMP/01]?*', used), 'Rahul EMP 01');
assert.strictEqual(calc.makeSafeSheetName('Rahul: [EMP/01]?*', used), 'Rahul EMP 01_2');
assert.strictEqual(calc.makeSafeSheetName('Very Long Employee Name Exceeding Thirty One Characters', used).length, 31);

console.log('ALL TESTS PASSED!');
