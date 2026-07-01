# LNJ Corporate Attendance Report Generator

A local, deterministic Python automation tool to generate formatted, structured Excel attendance reports from raw check-in/check-out CSV logs. It matches the original spreadsheet design, fonts, border styles, cell sizes, and calculations without requiring AI.

---

## 📂 Project Structure

```text
attendance/
├── inputs/           # Place your raw check-in/check-out CSV logs here
├── outputs/          # Generated Excel reports will be saved here
├── src/
│   └── generate_report.py  # Core Python calculation and Excel writing logic
├── templates/
│   └── Attendance_Report_LNJ_Corporate.xlsx  # Reference template used to copy styling
├── README.md         # Setup and usage instructions (this file)
└── run_report.bat    # Windows batch script to run the program interactively
```

---

## ⚙️ Prerequisites

1. **Python**: Make sure Python (version 3.7 or higher) is installed on your Windows machine and added to your system `PATH`.
2. **First Run Setup**: The `run_report.bat` script will automatically check for and install the required Python packages (`pandas` and `openpyxl`) when you run it for the first time.

---

## 🚀 How to Use

1. **Download CSV Log**: Export/download your raw check-in/check-out CSV file.
2. **Move CSV to Inputs**: Place the CSV file inside the `inputs/` folder.
3. **Run the Script**: Double-click `run_report.bat`.
4. **Follow Interactive Menu**:
   - If there is only one CSV in `inputs/`, the script will automatically select it.
   - If multiple CSV files are present, you will be prompted to enter the number of the CSV you want to run.
   - You can hit **Enter** to save the file with the default name, or type a custom filename.
5. **View Outputs**: The completed report will be saved inside the `outputs/` folder (e.g. `outputs/Attendance_Report_LNJ_Corporate_AllCheckInCheckOutData5095089_01072026_061428PM.xlsx`).

---

## 🛠️ Automated Processing Logic

* **Dynamic Period Detection**: The script reads the dates in the CSV and automatically calculates the report start and end dates.
* **Incomplete Date Truncation**: If the CSV contains an incomplete boundary day (like a July 1st export containing only morning check-ins and no check-outs), the script automatically truncates the period to the end of the previous month.
* **Chronological Sorting**: Timestamps are parsed and ordered chronologically to match the first daily check-in and last check-out, ensuring correct working hours even if records are out-of-order in the CSV.
* **Sunday Work**: The script styles Sundays yellow. If check-ins are recorded on a Sunday, they are automatically designated as `PRESENT` (green status) and credited as present days in the final statistics.
* **Pixel-Perfect Styles**: Fills, fonts, table headers, column widths, alignments, and statistical summary grids are copied from the original spreadsheet.
