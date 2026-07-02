<<<<<<< HEAD
<<<<<<< HEAD
# ILC-Vs-Invoice
This helps to find out the data mismatch betweek ILC and Invoice data
=======
# ILC vs Invoice Analyzer

A React-based web application for comparing ILC (IBM Labour Costing) data with Prebilling invoices.

## How to Run

**Option 1 — Double-click `start.bat`** (Windows)
```
start.bat
```
Then open your browser to: **http://localhost:8080**

**Option 2 — Python HTTP Server**
```bash
python -m http.server 8080
```
Open: http://localhost:8080

**Option 3 — Node HTTP Server** (if http-server is available)
```bash
npx http-server -p 8080
```

---

## Usage

### Step 1 — Upload Files
| File | Which sheet is used |
|---|---|
| **ILC Data** | Sheet named `ILC data` (or first sheet if not found) |
| **Pre-Billing File** | Sheet named `Pre-Billing File` (or first sheet if not found) |

Supported format: `.xlsx` or `.xls`

### Step 2 — Generate Reports
Click **⚡ Generate Reports** to process both files.

### Step 3 — View Tabs

#### 📋 ILC Pivot
Pivot table of ILC data grouped by:
- **Emp ID** | **Name** | **Workitem Title** | **WBS ID**
- Columns: one per week-ending date + Grand Total
- Shows net hours per resource per week (sum of `Hours performed`)

#### 📄 Prebilling Pivot
Pivot table of Prebilling data grouped by:
- **Portfolio** | **Emp Serial** | **Emp Name** | **Project**
- Columns: one per week-ending date + Grand Total
- Shows sum of hours per resource per week

#### ⚖ ILC vs Invoice
Side-by-side comparison matching resources by Emp ID + Project/Workitem:
- **Summary view** — ILC Total | Prebill Total | Variance | Status badge
- **Weekly Detail view** — ILC hours, Prebill hours, Δ Variance for each week

| Status | Meaning |
|---|---|
| ✓ Match | ILC hours = Prebill hours |
| ⚠ Variance | Difference between ILC and Prebill |
| ILC Only | Resource in ILC but not in Prebilling |
| Prebill Only | Resource in Prebilling but not in ILC |

### Step 4 — Export
Each tab has a **⬇ Export CSV** button to download the current filtered view.

---

## Files
```
ilc-invoice-app/
├── index.html          ← Entry point
├── start.bat           ← Windows launcher
├── README.md           ← This file
└── src/
    ├── app.js          ← All React components & business logic
    ├── styles.css      ← Stylesheet
    ├── react.min.js    ← React 18 UMD (offline)
    ├── react-dom.min.js← ReactDOM 18 UMD (offline)
    └── xlsx.full.min.js← SheetJS (offline Excel parsing)
```

## No Internet Required
All dependencies are bundled locally — no CDN, no npm install needed.
>>>>>>> 388a132 (Initial commit - ILC vs Invoice project)
=======
# ILC-Vs-Invoice
To Find discrepancies
>>>>>>> a05b8e2a81211eddc5576b773bf61c9657335b0c
