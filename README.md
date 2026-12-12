# Attendance Sheet — Employee Attendance & Working Hours Calculator

A browser-based employee attendance and working hours calculator supporting **In**, **Lunch Out**, **Lunch In**, and **Home Out** punches with both **Manual Entry** and **Excel / CSV Upload**.

## Features

- **4-Punch Net Working Hours**: Calculates `(Lunch Out - In) + (Home Out - Lunch In)` and Lunch Break duration (`Lunch In - Lunch Out`), plus supports direct shifts with no lunch punch.
- **8-Hour Full Day & Overtime**: Standard 8-hour full day (`1.0` day); worked hours beyond 8 hours count as **Overtime** (`+OT`), with Regular vs Overtime totals displayed in KPI cards and the `GRAND TOTAL` table footer.
- **Half-Day Tracking (`0.5` day)**: Automatically classifies half-days (`>= 4h` and `< 8h`, configurable) or explicit `Full Day (1.0)` / `Half Day (0.5)` selection, adjusting total working days accordingly.
- **12-Hour AM/PM Timing**: Manual entry, daily logs, and Excel exports display 12-hour AM/PM times (`9:00 AM`, `1:00 PM`, `6:00 PM`), with an option in Settings to toggle 24-hour display.
- **Saved Employee Directory**: Save employees once (individually, bulk paste, or synced from logs) in **Settings** and select them from the dropdown in Manual Entry.
- **Excel / CSV Upload & Column Mapping**: Upload `.xlsx`, `.xls`, or `.csv` files with automatic header detection, interactive column mapping, and Merge/Replace modes.
- **Monthly & Summary Excel Exports**:
  - **Export Monthly Sheet (`.xlsx`)**: Generates a `Monthly Summary` tab plus one full-month sheet per employee with all calendar days and a `MONTHLY TOTAL` row at the bottom.
  - **Export Summary / Daily Logs (`.xlsx`)**: Includes per-employee metrics and a `GRAND TOTAL` summary row.

## Running Locally

Open `index.html` directly in your browser, or start a static HTTP server:

```powershell
python -m http.server 8765 --bind 127.0.0.1
```

Then visit `http://127.0.0.1:8765/`.

## Running Tests

```powershell
npm install
npm test
```
