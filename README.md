# 📅 ICET Lab Schedule Automation Tool (`sched_tool.xlsm`)

**Author:** Jessica Marie Hernandez  
**Type:** Excel Macro-Enabled Workbook (VBA-powered)  
**Purpose:** Automates the processing of ICET Lab schedules for integration with the **Daily Dashboard** and **ICET Lab Checksheet** systems.

![Schedule Tool Interface](sched_tool_image.png)

---

## 📖 Overview

The **ICET Lab Schedule Automation Tool** streamlines the process of converting the official ICET lab schedule into multiple usable formats:

- **Google Calendar CSVs** for the **Daily Dashboard** (Magic Mirror) to display in-lab events and reminders.
- **`master.json`** for the **ICET Lab Checksheet** web app to track end-of-day lab checks in real time.
- **Summary and EOD reports** for internal lab management.

This eliminates repetitive manual data entry, reduces human error, and ensures **synchronized, accurate schedules** across all platforms.

### System Architecture

![System Architecture](system-architecture.png)

### End-to-End Data Flow

![End-to-End Data Flow](end-to-end_dataflow.png)

### Lab Automation Process

![Lab Automation Diagram](lab-automation-diagram.png)

---

## ⚙️ Key Features

- **Upload & Parse**  
  Load the official ICET lab schedule (Excel) and automatically extract lab events.
  
- **Daily Processing**  
  Generate per-day schedules (`mon`–`sat`) for operational use.

- **Summary Reports**  
  Include course, professor, and lab utilization details.

- **End-of-Day (EOD) Reports**  
  Identify last classes and empty labs for closing procedures.

- **Multi-Format Export**  
  - **CSV** → Google Calendar import for Daily Dashboard  
  - **JSON** → ICET Lab Checksheet integration

- **Error Prevention**  
  Built-in checks for sheet naming, date ranges, and formatting to avoid breaking downstream systems.

---

## 📂 Workbook Structure

The VBA code relies on **fixed worksheet names** (⚠️ do not rename):

| Sheet Name  | Purpose |
|-------------|---------|
| `how to use` | User interface for uploading schedules and setting semester dates |
| `mon`–`sat` | Daily schedules |
| `summary` | Aggregated lab usage data |
| `eod` | End-of-day last class times |
| `master` | Combined dataset for export |

---

## ▶️ Usage Workflow

### 1. Prepare the Source File
- Obtain the official ICET lab schedule from the ICET Co-op Team Channel.
- Ensure **only valid schedule sheets** remain (names like `A3-55`).  
  ❗ Non-standard sheets will break the VBA parsing logic.

### 2. Upload the Schedule
- Open `sched_tool.xlsm` and enable macros.
- On the **how to use** sheet:
  - Set semester **start** and **end** dates.
  - Click **Upload** → select the schedule file.
  - Click **Get Schedule**.

### 3. Processing
- VBA parses each sheet, extracts events, and populates:
  - Daily sheets (`mon`–`sat`)
  - `summary` and `eod`
  - `master` (merged dataset)

### 4. Export
- VBA automatically saves:
  - `master.json` → for ICET Lab Checksheet
  - `importToGoogleCalendar_[LAB].csv` → for Daily Dashboard

---

## 🛠️ Technical Details & VBA Design Considerations

### **1. Strict Sheet Naming**
- **Why:** The parsing logic loops through sheets expecting names in the `A[building][floor][room]` format.  
- **Impact:** Prevents runtime errors and ensures correct lab mapping for both JSON and CSV outputs.

### **2. Color Code Parsing**
- **Why:** The official schedule uses cell fill colors to distinguish course types (e.g., `14277081` for courses, `8421504` for Open Lab).  
- **Impact:** VBA reads `.Interior.Color` to classify events without relying on inconsistent text labels.

### **3. Semester Date Filtering**
- **Why:** Avoids generating events outside the operational semester.  
- **Impact:** Reduces clutter in Google Calendar and prevents outdated events from appearing in the Daily Dashboard.

### **4. JSON Export (`master.json`)**
- **Why:** The ICET Lab Checksheet server expects a specific JSON schema for direct MongoDB insertion.  
- **Impact:** Any deviation in structure would break the API's `Create Schedule` route.

### **5. CSV Export for Google Calendar**
- **Why:** The Daily Dashboard's Magic Mirror modules (`MMM-CalendarExt3`, `MMM-CalendarNotifications`) require `.csv` imports for each lab.  
- **Impact:** VBA generates one CSV per lab to allow color-coded, per-room event tracking.

### **6. Desktop Path Resolution**
- **Why:** Uses `WScript.Shell.SpecialFolders("Desktop")` to save exports where users can easily find them.  
- **Impact:** Avoids confusion over file locations and supports non-technical users.

### **7. Error Handling**
- **Why:** Prevents partial or corrupted exports when:
  - Non-standard sheets exist
  - Missing semester dates
  - Source file format changes
- **Impact:** Ensures reliability and reduces troubleshooting time.

---

## 📑 Key VBA Modules

| Module | Purpose |
|--------|---------|
| `InitializeGlobals` | Sets references, resets variables |
| `browseFile` | File picker dialog |
| `getSched` | Main parsing routine |
| `summarize` | Builds `summary` sheet |
| `lastClass` | Populates `eod` sheet |
| `combineSheets` | Merges `summary` + `eod` into `master` |
| `saveFile` | Exports `master.json` |
| `ExportToGoogleCalendarCSV` | Creates per-lab CSVs |

---

## ⚠️ Operational Notes

- **Do not rename worksheets** — VBA references them directly.
- **Always clean the source file** — remove any non-schedule sheets.
- **Exports overwrite existing files** with the same name on the desktop.
- **Google Calendar imports** must be done per-lab for correct color coding.
- **ICET Lab Checksheet uploads** require the file to be named exactly `master.json`.

---

## 📌 Example Integration Flow

1. **sched_tool.xlsm** processes the official schedule → outputs CSV + JSON.
2. CSVs imported into **Google Calendar** → displayed on **Daily Dashboard**.
3. JSON uploaded to **ICET Lab Checksheet** → real-time end-of-day tracking.

---
