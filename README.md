# LNJ Corporate Attendance Report Generator

A local, deterministic Python automation tool to generate formatted, structured Excel attendance reports from raw check-in/check-out CSV logs. It matches the original spreadsheet design, fonts, border styles, cell sizes, and calculations without requiring AI.

Includes both an **interactive CLI/batch runner** and a **Desktop GUI Application**.

---

## 📂 Project Structure

```text
attendance/
├── inputs/           # Place your raw check-in/check-out CSV logs here
├── outputs/          # Generated Excel reports will be saved here
├── src/
│   ├── generate_report.py  # Core Python calculation and Excel writing logic
│   └── generate_report_gui.py # Desktop Tkinter GUI script
├── templates/
│   └── Attendance_Report_LNJ_Corporate.xlsx  # Reference template used to copy styling
├── README.md         # Setup and usage instructions (this file)
├── run_report.bat    # Windows batch script to run the program interactively in console
└── run_gui.bat       # Windows batch script to run the Desktop GUI application
```

---

## ⚙️ Prerequisites

1. **Python**: Make sure Python (version 3.7 or higher) is installed on your Windows machine and added to your system `PATH`.
2. **First Run Setup**: The execution scripts (`run_report.bat` and `run_gui.bat`) will automatically check for and install the required Python packages (`pandas` and `openpyxl`) when you run them for the first time.

---

## 🚀 How to Use

### Option 1: Desktop GUI App (Recommended)
1. **Double-click `run_gui.bat`**. This launches a clean desktop window.
2. Click **Browse...** to select your raw CSV file (located anywhere on your computer).
3. Click **Generate Report**. The status log box will display detailed real-time updates of the processing steps in the background.
4. Once completed, a pop-up will ask if you want to open the report. You can also click **Open Generated File** or **Open Folder** to locate the spreadsheet in the `outputs/` folder.

### Option 2: Interactive CLI/Batch Script
1. **Move CSV to Inputs**: Place the CSV file inside the `inputs/` folder.
2. **Double-click `run_report.bat`**.
3. Follow the interactive console menu to choose your file and generate the report.
4. The completed report will be saved inside the `outputs/` folder.

---

## 🛠️ Automated Processing Logic

* **Dynamic Period Detection**: The script reads the dates in the CSV and automatically calculates the report start and end dates.
* **Incomplete Date Truncation**: If the CSV contains an incomplete boundary day (like a July 1st export containing only morning check-ins and no check-outs), the script automatically truncates the period to the end of the previous month.
* **Chronological Sorting**: Timestamps are parsed and ordered chronologically to match the first daily check-in and last check-out, ensuring correct working hours even if records are out-of-order in the CSV.
* **Sunday Work**: The script styles Sundays yellow. If check-ins are recorded on a Sunday, they are automatically designated as `PRESENT` (green status) and credited as present days in the final statistics.
* **Pixel-Perfect Styles**: Fills, fonts, table headers, column widths, alignments, and statistical summary grids are copied from the original spreadsheet.
