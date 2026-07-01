# LNJ Corporate Attendance Report Generator

A local, deterministic Python automation tool to generate formatted, structured Excel attendance reports from raw check-in/check-out CSV logs. It matches the original spreadsheet design, fonts, border styles, cell sizes, and calculations without requiring AI.

---

## 🚀 Standalone Desktop App (No Python Required!)

A compiled, standalone Windows executable is included in the project root:
* **Standalone Application**: [Attendance_Report_Generator.exe](file:///Y:/from%20w11/attendance/Attendance_Report_Generator.exe)

**Simply double-click `Attendance_Report_Generator.exe`** to launch the GUI. You do not need to install Python, `pandas`, `openpyxl`, or any other libraries to run the tool.

---

## 📂 Project Structure

```text
attendance/
├── inputs/           # Place your raw check-in/check-out CSV logs here (CLI only)
├── outputs/          # Generated Excel reports will be saved here
├── src/
│   ├── generate_report.py  # Core Python calculation and Excel writing logic
│   └── generate_report_gui.py # Desktop Tkinter GUI script (source)
├── templates/
│   └── Attendance_Report_LNJ_Corporate.xlsx  # Reference template used to copy styling
├── README.md         # Setup and usage instructions (this file)
├── Attendance_Report_Generator.exe  # Standalone Desktop GUI Application (no Python needed)
├── run_report.bat    # Windows batch script to run the program interactively in console
└── run_gui.bat       # Windows batch script to run the GUI from Python source
```

---

## ⚙️ Developer Setup (Running from Source)

If you wish to run or modify the Python source code directly:
1. **Python**: Ensure Python (3.7+) is installed and on your PATH.
2. **Launch CLI**: Double-click `run_report.bat`. (It will auto-install dependencies like `pandas` and `openpyxl` on first run).
3. **Launch GUI**: Double-click `run_gui.bat`.

---

## 🛠️ Automated Processing Logic

* **Dynamic Period Detection**: The script reads the dates in the CSV and automatically calculates the report start and end dates.
* **Incomplete Date Truncation**: If the CSV contains an incomplete boundary day (like a July 1st export containing only morning check-ins and no check-outs), the script automatically truncates the period to the end of the previous month.
* **Chronological Sorting**: Timestamps are parsed and ordered chronologically to match the first daily check-in and last check-out, ensuring correct working hours even if records are out-of-order in the CSV.
* **Sunday Work**: The script styles Sundays yellow. If check-ins are recorded on a Sunday, they are automatically designated as `PRESENT` (green status) and credited as present days in the final statistics.
* **Pixel-Perfect Styles**: Fills, fonts, table headers, column widths, alignments, and statistical summary grids are copied from the original spreadsheet.
