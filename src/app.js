/**
 * ILC vs Invoice Analyzer
 * Main application — vanilla JS + React (UMD) + SheetJS
 *
 * Data Flow:
 *   1. User uploads ILC Data (.xlsx) — maps to ILC data tab (1761 rows, 48 cols)
 *   2. User uploads Pre-Billing File (.xlsx) — maps to Pre-Billing File tab (123 rows, 21 cols)
 *   3. App builds:
 *      a. ILC Pivot   — Emp ID from TalentID(CNUM) first 6 chars, Name, Workitem title, WBS ID × week-ending dates
 *      b. Prebilling Pivot — pivot by (Portfolio I, Employee Serial, Emp Name, Project Name) × Week Ending Date
 *      c. ILC vs Invoice — join on (Emp Serial / Emp id) + (Project/Workitem) + week, side-by-side with variance
 */

// ─── Utility: normalise any date value to "YYYY-MM-DD" string ────────────────
// SheetJS with raw:false + dateNF:'yyyy-mm-dd' returns dates as "2026-06-19" strings.
// SheetJS with cellDates:true + raw:true returns JS Date objects.
// This function handles all three forms safely.
function formatDate(val) {
  if (!val) return null;
  // JS Date object (from cellDates:true + raw:true)
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return null;
    const y = val.getUTCFullYear();
    const m = String(val.getUTCMonth() + 1).padStart(2, '0');
    const d = String(val.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  const s = String(val).trim();
  if (!s || s === 'null' || s === 'undefined') return null;
  // Already "YYYY-MM-DD" (from dateNF:'yyyy-mm-dd')
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  // ISO string like "2026-06-19T00:00:00.000Z"
  if (s.includes('T')) return s.slice(0, 10);
  // Excel serial number stored as string (e.g. "46231")
  if (/^\d{5}$/.test(s)) {
    const d = new Date(Math.round((Number(s) - 25569) * 86400 * 1000));
    return formatDate(d);
  }
  return null;
}

// Display "YYYY-MM-DD" as "19 Jun 2026"
function displayDate(isoStr) {
  if (!isoStr) return '';
  // Already "YYYY-MM-DD" — append time to avoid timezone shift
  const d = new Date(isoStr + 'T00:00:00Z');
  if (isNaN(d.getTime())) return isoStr; // fallback: show as-is
  return d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', timeZone: 'UTC' });
}

function numFmt(n) {
  if (n == null || n === '') return '';
  const v = typeof n === 'number' ? n : Number(n);
  if (isNaN(v)) return '';
  return v % 1 === 0 ? v.toLocaleString() : v.toFixed(2);
}

// ─── Parse uploaded XLSX file ─────────────────────────────────────────────────
// Use raw:true + cellDates:true so dates arrive as JS Date objects (not strings).
// This is the most reliable mode — formatDate() handles Date objects correctly.
function parseXlsx(file, sheetName) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        // cellDates:true → date cells become JS Date objects
        // raw:true       → numbers stay as numbers (not string-formatted)
        const wb = XLSX.read(data, { type: 'array', cellDates: true, raw: true });
        // If sheetName given use it, else first sheet
        const sn = sheetName && wb.SheetNames.includes(sheetName) ? sheetName : wb.SheetNames[0];
        const ws = wb.Sheets[sn];
        // defval:null keeps missing cells as null; raw:true preserves types
        const rows = XLSX.utils.sheet_to_json(ws, { defval: null, raw: true });
        resolve({ rows, sheetName: sn, allSheets: wb.SheetNames });
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

// ─── Build ILC Pivot ──────────────────────────────────────────────────────────
// Emp ID: taken from column "TalentID (CNUM)" — first 6 characters (e.g. "0004XL744 " → "0004XL")
// Groups by (empId, name, workitemTitle, wbsId) and sums "Hours performed" per "Hours performed for W/E" date
function buildIlcPivot(ilcRows) {
  const weekDatesSet = new Set();
  const grouped = new Map();  // key → { empId, name, workitem, wbs, weeks: {date: hours} }

  for (const row of ilcRows) {
    // Emp ID: first 6 chars of TalentID (CNUM), fallback to Emp id column
    const talentRaw = (row['TalentID (CNUM)'] || row['TalentID(CNUM)'] || row['Emp id'] || row['Emp ID'] || '').toString().trim();
    const empId     = talentRaw.substring(0, 6);

    const name     = (row['Name']           || '').toString().trim();
    const workitem = (row['Workitem title'] || row['Workitem Title'] || '').toString().trim();
    const wbs      = (row['WBS ID']         || '').toString().trim();
    const hoursRaw = row['Hours performed'];
    const weekRaw  = row['Hours performed for W/E'];

    const hours = Number(hoursRaw);
    if (isNaN(hours) || !weekRaw) continue;

    const weekDate = formatDate(weekRaw);
    if (!weekDate) continue;

    weekDatesSet.add(weekDate);

    const key = `${empId}|||${workitem}|||${wbs}`;
    if (!grouped.has(key)) {
      grouped.set(key, { empId, name, workitem, wbs, weeks: {} });
    }
    const rec = grouped.get(key);
    rec.weeks[weekDate] = (rec.weeks[weekDate] || 0) + hours;
  }

  const weekDates = [...weekDatesSet].sort();
  const pivotRows = [];
  for (const rec of grouped.values()) {
    const totalHours = weekDates.reduce((s, w) => s + (rec.weeks[w] || 0), 0);
    if (totalHours === 0) continue;
    pivotRows.push({ ...rec, totalHours });
  }

  // Sort: empId asc, then workitem asc
  pivotRows.sort((a, b) => a.empId.localeCompare(b.empId) || a.workitem.localeCompare(b.workitem));

  return { pivotRows, weekDates };
}

// ─── Build Prebilling Pivot ───────────────────────────────────────────────────
// Source columns: Portfolio I, Employee Serial (IBM), Emp Name, Project Name / Workitem Title
//                 Week Ending Date, Sum of Hours
// allowedWeekDates: when provided (from ILC pivot), only those week columns are shown.
//                   Prebilling rows for other weeks are still accumulated but columns are hidden.
function buildPrebillingPivot(prebillRows, allowedWeekDates) {
  const weekDatesSet = new Set();
  const grouped = new Map();

  for (const row of prebillRows) {
    const portfolio = (row['Portfolio I']           || '').toString().trim();
    const empSerial = (row['Employee Serial (IBM)'] || row['Emp Serial'] || '').toString().trim();
    const empName   = (row['Emp Name']              || '').toString().trim();
    const project   = (row['Project Name / Workitem Title'] || '').toString().trim();
    const weekRaw   = row['Week Ending Date'];
    const hoursRaw  = row['Sum of Hours'];

    const hours = Number(hoursRaw);
    if (isNaN(hours) || !weekRaw) continue;

    const weekDate = formatDate(weekRaw);
    if (!weekDate) continue;

    weekDatesSet.add(weekDate);

    const key = `${empSerial}|||${project}|||${portfolio}`;
    if (!grouped.has(key)) {
      grouped.set(key, { portfolio, empSerial, empName, project, weeks: {} });
    }
    const rec = grouped.get(key);
    rec.weeks[weekDate] = (rec.weeks[weekDate] || 0) + hours;
  }

  // If ILC week dates are provided, restrict columns to only those weeks.
  // Any prebilling week not in ILC pivot is excluded from columns (but hours
  // are still captured in rec.weeks for the ILC vs Invoice join).
  const allWeekDates = [...weekDatesSet].sort();
  const weekDates = allowedWeekDates
    ? allWeekDates.filter(w => allowedWeekDates.includes(w))
    : allWeekDates;

  const pivotRows = [];
  for (const rec of grouped.values()) {
    // Grand total only over the visible (allowed) week columns
    const totalHours = weekDates.reduce((s, w) => s + (rec.weeks[w] || 0), 0);
    pivotRows.push({ ...rec, totalHours });
  }

  pivotRows.sort((a, b) =>
    a.portfolio.localeCompare(b.portfolio) ||
    a.empSerial.localeCompare(b.empSerial) ||
    a.project.localeCompare(b.project)
  );

  return { pivotRows, weekDates };
}

// ─── Build ILC vs Invoice ─────────────────────────────────────────────────────
// Join ILC pivot (by empId + workitem) with Prebilling pivot (by empSerial + project)
// The link is: ILC.empId ≡ Prebilling.empSerial  AND workitem title ~ project name (same SOW text)
function buildIlcVsInvoice(ilcPivot, prebillPivot) {
  const allWeeks = [...new Set([...ilcPivot.weekDates, ...prebillPivot.weekDates])].sort();

  // Build lookup: empSerial → prebill record(s)
  const pbMap = new Map(); // empSerial|project → prebill rec
  for (const r of prebillPivot.pivotRows) {
    const k = `${r.empSerial}|||${r.project}`;
    pbMap.set(k, r);
  }

  const rows = [];
  const matched = new Set();

  // For each ILC row, try to find matching prebill
  for (const ilcRow of ilcPivot.pivotRows) {
    // Try exact project name match first
    let pbKey = `${ilcRow.empId}|||${ilcRow.workitem}`;
    let pbRow = pbMap.get(pbKey);

    // Fuzzy: strip trailing spaces and compare
    if (!pbRow) {
      for (const [k, v] of pbMap.entries()) {
        if (v.empSerial === ilcRow.empId) {
          // Check if workitem title is similar enough (compare first 30 chars)
          const wt = ilcRow.workitem.trim().substring(0, 35).toLowerCase();
          const pt = v.project.trim().substring(0, 35).toLowerCase();
          if (wt === pt || wt.startsWith(pt.substring(0,20)) || pt.startsWith(wt.substring(0,20))) {
            pbRow = v;
            pbKey = k;
            break;
          }
        }
      }
    }

    const weekData = {};
    for (const w of allWeeks) {
      const ilcH = ilcRow.weeks[w] || 0;
      const pbH  = pbRow ? (pbRow.weeks[w] || 0) : null;
      const variance = pbH != null ? ilcH - pbH : null;
      weekData[w] = { ilc: ilcH, prebill: pbH, variance };
    }

    const totalIlc  = allWeeks.reduce((s, w) => s + (weekData[w].ilc || 0), 0);
    const totalPb   = pbRow ? allWeeks.reduce((s, w) => s + (weekData[w].prebill || 0), 0) : null;
    const totalVar  = totalPb != null ? totalIlc - totalPb : null;

    rows.push({
      empId:     ilcRow.empId,
      name:      ilcRow.name,
      wbs:       ilcRow.wbs,
      workitem:  ilcRow.workitem,
      portfolio: pbRow ? pbRow.portfolio : '',
      project:   pbRow ? pbRow.project : ilcRow.workitem,
      hasPrebill: !!pbRow,
      weekData,
      totalIlc,
      totalPrebill: totalPb,
      totalVariance: totalVar,
    });

    if (pbRow) matched.add(pbKey);
  }

  // Add prebill-only rows (no ILC match)
  for (const [k, pbRow] of pbMap.entries()) {
    if (!matched.has(k)) {
      const weekData = {};
      for (const w of allWeeks) {
        weekData[w] = { ilc: 0, prebill: pbRow.weeks[w] || 0, variance: -(pbRow.weeks[w] || 0) };
      }
      const totalPb = allWeeks.reduce((s, w) => s + (weekData[w].prebill || 0), 0);
      rows.push({
        empId:     pbRow.empSerial,
        name:      pbRow.empName,
        wbs:       '',
        workitem:  pbRow.project,
        portfolio: pbRow.portfolio,
        project:   pbRow.project,
        hasPrebill: true,
        hasIlc: false,
        weekData,
        totalIlc: 0,
        totalPrebill: totalPb,
        totalVariance: -totalPb,
      });
    }
  }

  rows.sort((a, b) => a.empId.localeCompare(b.empId));

  return { rows, allWeeks };
}

// ─── Export to CSV ────────────────────────────────────────────────────────────
function exportToCsv(headers, dataRows, filename) {
  const escape = (v) => {
    if (v == null) return '';
    const s = String(v);
    return s.includes(',') || s.includes('"') || s.includes('\n')
      ? `"${s.replace(/"/g, '""')}"`
      : s;
  };
  const lines = [headers.map(escape).join(',')];
  for (const row of dataRows) {
    lines.push(row.map(escape).join(','));
  }
  const blob = new Blob([lines.join('\n')], { type: 'text/csv' });
  const url  = URL.createObjectURL(blob);
  const a    = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

// ────────────────────────────────────────────────────────────────────────────
// REACT COMPONENTS
// ────────────────────────────────────────────────────────────────────────────
const { useState, useEffect, useCallback, useMemo, useRef } = React;

// ── Toast system ─────────────────────────────────────────────────────────────
function useToast() {
  const [toasts, setToasts] = useState([]);
  const add = useCallback((msg, type = 'info') => {
    const id = Date.now();
    setToasts(t => [...t, { id, msg, type }]);
    setTimeout(() => setToasts(t => t.filter(x => x.id !== id)), 3500);
  }, []);
  return { toasts, add };
}

function ToastContainer({ toasts }) {
  return React.createElement('div', { className: 'toast-container' },
    toasts.map(t =>
      React.createElement('div', { key: t.id, className: `toast toast-${t.type}` }, t.msg)
    )
  );
}

// ── Upload Card ───────────────────────────────────────────────────────────────
function UploadCard({ title, description, icon, file, rowCount, sheetName, onFile, onClear }) {
  const inputRef = useRef(null);
  const [dragging, setDragging] = useState(false);

  const handleDrop = (e) => {
    e.preventDefault();
    setDragging(false);
    const f = e.dataTransfer.files[0];
    if (f) onFile(f);
  };

  const loaded = !!file;

  return React.createElement('div', {
    className: `upload-card${loaded ? ' loaded' : ''}${dragging ? ' dragover' : ''}`,
    onDragOver: (e) => { e.preventDefault(); setDragging(true); },
    onDragLeave: () => setDragging(false),
    onDrop: handleDrop,
    onClick: () => !loaded && inputRef.current.click(),
  },
    React.createElement('span', { className: 'upload-icon' }, icon),
    React.createElement('h3', null, title),
    React.createElement('p', null, description),
    !loaded && React.createElement('button', {
      className: 'btn btn-primary btn-sm',
      onClick: (e) => { e.stopPropagation(); inputRef.current.click(); }
    }, '📂 Browse file'),
    loaded && React.createElement('div', null,
      React.createElement('div', { className: 'file-name' }, '✓ ' + file.name),
      React.createElement('div', { className: 'row-count' }, `${rowCount?.toLocaleString()} rows • Sheet: ${sheetName}`),
      React.createElement('div', { className: 'btn-row' },
        React.createElement('button', {
          className: 'btn btn-secondary btn-sm',
          onClick: (e) => { e.stopPropagation(); inputRef.current.click(); }
        }, '↺ Replace'),
        React.createElement('button', {
          className: 'btn btn-danger btn-sm',
          onClick: (e) => { e.stopPropagation(); onClear(); }
        }, '✕ Remove'),
      )
    ),
    React.createElement('input', {
      ref: inputRef,
      type: 'file',
      accept: '.xlsx,.xls',
      style: { display: 'none' },
      onChange: (e) => { if (e.target.files[0]) onFile(e.target.files[0]); }
    })
  );
}

// ── KPI Bar ───────────────────────────────────────────────────────────────────
function KpiBar({ ilcPivot, prebillPivot, vsRows }) {
  const totalIlcHours = useMemo(() =>
    ilcPivot ? ilcPivot.pivotRows.reduce((s, r) => s + r.totalHours, 0) : null,
    [ilcPivot]
  );
  const totalPbHours = useMemo(() =>
    prebillPivot ? prebillPivot.pivotRows.reduce((s, r) => s + r.totalHours, 0) : null,
    [prebillPivot]
  );
  const matched = useMemo(() =>
    vsRows ? vsRows.filter(r => r.hasPrebill && r.hasIlc !== false && r.totalVariance === 0).length : null,
    [vsRows]
  );
  const mismatched = useMemo(() =>
    vsRows ? vsRows.filter(r => r.totalVariance != null && r.totalVariance !== 0).length : null,
    [vsRows]
  );
  const uniqueResources = useMemo(() =>
    ilcPivot ? new Set(ilcPivot.pivotRows.map(r => r.empId)).size : null,
    [ilcPivot]
  );

  const cards = [
    { label: 'ILC Total Hours',   value: totalIlcHours != null ? numFmt(totalIlcHours) : '—',  cls: 'blue' },
    { label: 'Prebill Total Hours', value: totalPbHours != null ? numFmt(totalPbHours) : '—',  cls: 'blue' },
    { label: 'Resources',         value: uniqueResources != null ? uniqueResources : '—',       cls: '' },
    { label: '✓ Matched',         value: matched != null ? matched : '—',                       cls: 'green' },
    { label: '⚠ Variance',        value: mismatched != null ? mismatched : '—',                 cls: mismatched > 0 ? 'red' : 'green' },
  ];

  return React.createElement('div', { className: 'kpi-bar' },
    cards.map((c, i) =>
      React.createElement('div', { key: i, className: `kpi-card ${c.cls}` },
        React.createElement('div', { className: 'kpi-value' }, c.value),
        React.createElement('div', { className: 'kpi-label' }, c.label),
      )
    )
  );
}

// ── Sortable Table Header ─────────────────────────────────────────────────────
function Th({ children, col, sortState, onSort, num }) {
  const active = sortState.col === col;
  const icon = active ? (sortState.dir === 'asc' ? '▲' : '▼') : '⇅';
  return React.createElement('th', {
    className: `sortable${num ? ' num' : ''}`,
    onClick: () => onSort(col),
  },
    children,
    React.createElement('span', { className: 'sort-icon' }, icon)
  );
}

// ── Pagination Controls ───────────────────────────────────────────────────────
function Pagination({ page, totalPages, onPage }) {
  if (totalPages <= 1) return null;
  const pages = [];
  const start = Math.max(1, page - 2);
  const end   = Math.min(totalPages, page + 2);
  for (let i = start; i <= end; i++) pages.push(i);

  return React.createElement('div', { className: 'pagination' },
    `Page ${page} of ${totalPages}  `,
    React.createElement('button', { disabled: page <= 1, onClick: () => onPage(1) }, '«'),
    React.createElement('button', { disabled: page <= 1, onClick: () => onPage(page - 1) }, '‹'),
    pages.map(p => React.createElement('button', {
      key: p,
      className: p === page ? 'current' : '',
      onClick: () => onPage(p),
    }, p)),
    React.createElement('button', { disabled: page >= totalPages, onClick: () => onPage(page + 1) }, '›'),
    React.createElement('button', { disabled: page >= totalPages, onClick: () => onPage(totalPages) }, '»'),
  );
}

// ── ILC Pivot Tab ─────────────────────────────────────────────────────────────
function IlcPivotTab({ ilcPivot }) {
  const [search, setSearch] = useState('');
  const [filterEmp, setFilterEmp] = useState('');
  const [filterWbs, setFilterWbs] = useState('');
  const [sort, setSort] = useState({ col: 'empId', dir: 'asc' });
  const [page, setPage] = useState(1);
  const PAGE_SIZE = 50;

  if (!ilcPivot) {
    return React.createElement('div', { className: 'empty-state' },
      React.createElement('div', { className: 'empty-icon' }, '📋'),
      React.createElement('h3', null, 'No ILC Data loaded'),
      React.createElement('p', null, 'Upload an ILC Data (.xlsx) file to see the pivot table'),
    );
  }

  const { pivotRows, weekDates } = ilcPivot;

  // Unique filters
  const empIds = useMemo(() => [...new Set(pivotRows.map(r => r.empId))].sort(), [pivotRows]);
  const wbsIds = useMemo(() => [...new Set(pivotRows.map(r => r.wbs))].sort(), [pivotRows]);

  const filtered = useMemo(() => {
    let rows = pivotRows;
    if (search) {
      const q = search.toLowerCase();
      rows = rows.filter(r =>
        r.empId.toLowerCase().includes(q) ||
        r.name.toLowerCase().includes(q) ||
        r.workitem.toLowerCase().includes(q)
      );
    }
    if (filterEmp) rows = rows.filter(r => r.empId === filterEmp);
    if (filterWbs) rows = rows.filter(r => r.wbs === filterWbs);
    return rows;
  }, [pivotRows, search, filterEmp, filterWbs]);

  const sorted = useMemo(() => {
    const s = [...filtered];
    s.sort((a, b) => {
      let av = a[sort.col], bv = b[sort.col];
      if (sort.col === 'totalHours') { av = Number(av); bv = Number(bv); }
      if (typeof av === 'number') return sort.dir === 'asc' ? av - bv : bv - av;
      return sort.dir === 'asc'
        ? String(av).localeCompare(String(bv))
        : String(bv).localeCompare(String(av));
    });
    return s;
  }, [filtered, sort]);

  const totalPages = Math.ceil(sorted.length / PAGE_SIZE);
  const pageRows = sorted.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

  const handleSort = (col) => {
    setSort(s => ({ col, dir: s.col === col && s.dir === 'asc' ? 'desc' : 'asc' }));
    setPage(1);
  };

  // Footer totals
  const footerWeeks = weekDates.map(w => filtered.reduce((s, r) => s + (r.weeks[w] || 0), 0));
  const footerTotal = filtered.reduce((s, r) => s + r.totalHours, 0);

  const exportIlcPivot = () => {
    const hdrs = ['Emp ID', 'Name', 'Workitem Title', 'WBS ID', ...weekDates.map(displayDate), 'Grand Total'];
    const dataRows = sorted.map(r => [
      r.empId, r.name, r.workitem, r.wbs,
      ...weekDates.map(w => r.weeks[w] || 0),
      r.totalHours
    ]);
    exportToCsv(hdrs, dataRows, 'ILC_Pivot.csv');
  };

  return React.createElement('div', null,
    React.createElement('div', { className: 'filter-bar' },
      React.createElement('label', null, '🔍'),
      React.createElement('input', {
        placeholder: 'Search emp, name, workitem…',
        value: search,
        onChange: e => { setSearch(e.target.value); setPage(1); },
        style: { width: 220 }
      }),
      React.createElement('label', null, 'Emp ID:'),
      React.createElement('select', { value: filterEmp, onChange: e => { setFilterEmp(e.target.value); setPage(1); } },
        React.createElement('option', { value: '' }, 'All'),
        empIds.map(e => React.createElement('option', { key: e, value: e }, e))
      ),
      React.createElement('label', null, 'WBS:'),
      React.createElement('select', { value: filterWbs, onChange: e => { setFilterWbs(e.target.value); setPage(1); } },
        React.createElement('option', { value: '' }, 'All'),
        wbsIds.map(w => React.createElement('option', { key: w, value: w }, w))
      ),
      React.createElement('button', {
        className: 'btn btn-secondary btn-sm clear-btn',
        onClick: () => { setSearch(''); setFilterEmp(''); setFilterWbs(''); setPage(1); }
      }, '✕ Clear'),
      React.createElement('span', { style: { marginLeft: 'auto', fontSize: 12, color: '#57606a' } },
        `${filtered.length} rows`
      )
    ),
    React.createElement('div', { className: 'export-row' },
      React.createElement('button', { className: 'btn btn-success btn-sm', onClick: exportIlcPivot }, '⬇ Export CSV')
    ),
    React.createElement('div', { className: 'table-container' },
      React.createElement('table', null,
        React.createElement('thead', null,
          React.createElement('tr', null,
            React.createElement(Th, { col: 'empId', sortState: sort, onSort: handleSort }, 'Emp ID'),
            React.createElement(Th, { col: 'name', sortState: sort, onSort: handleSort }, 'Name'),
            React.createElement(Th, { col: 'workitem', sortState: sort, onSort: handleSort }, 'Workitem Title'),
            React.createElement(Th, { col: 'wbs', sortState: sort, onSort: handleSort }, 'WBS ID'),
            ...weekDates.map(w =>
              React.createElement('th', { key: w, className: 'num' }, displayDate(w))
            ),
            React.createElement(Th, { col: 'totalHours', sortState: sort, onSort: handleSort, num: true }, 'Grand Total'),
          )
        ),
        React.createElement('tbody', null,
          pageRows.map((r, i) =>
            React.createElement('tr', { key: i },
              React.createElement('td', null, r.empId),
              React.createElement('td', null, r.name),
              React.createElement('td', { style: { maxWidth: 260, overflow: 'hidden', textOverflow: 'ellipsis' }, title: r.workitem }, r.workitem),
              React.createElement('td', null, r.wbs),
              ...weekDates.map(w =>
                React.createElement('td', { key: w, className: 'num' }, r.weeks[w] ? numFmt(r.weeks[w]) : '')
              ),
              React.createElement('td', { className: 'num', style: { fontWeight: 600 } }, numFmt(r.totalHours)),
            )
          )
        ),
        React.createElement('tfoot', null,
          React.createElement('tr', null,
            React.createElement('td', { colSpan: 4 }, `Grand Total (${filtered.length} records)`),
            ...footerWeeks.map((h, i) =>
              React.createElement('td', { key: i, className: 'num' }, numFmt(h))
            ),
            React.createElement('td', { className: 'num' }, numFmt(footerTotal)),
          )
        )
      )
    ),
    React.createElement(Pagination, { page, totalPages, onPage: setPage })
  );
}

// ── Prebilling Pivot Tab ──────────────────────────────────────────────────────
function PrebillPivotTab({ prebillPivot }) {
  const [search, setSearch] = useState('');
  const [filterPortfolio, setFilterPortfolio] = useState('');
  const [sort, setSort] = useState({ col: 'portfolio', dir: 'asc' });
  const [page, setPage] = useState(1);
  const PAGE_SIZE = 50;

  if (!prebillPivot) {
    return React.createElement('div', { className: 'empty-state' },
      React.createElement('div', { className: 'empty-icon' }, '📄'),
      React.createElement('h3', null, 'No Prebilling Data loaded'),
      React.createElement('p', null, 'Upload a Pre-Billing (.xlsx) file to see the pivot table'),
    );
  }

  const { pivotRows, weekDates } = prebillPivot;

  const portfolios = useMemo(() => [...new Set(pivotRows.map(r => r.portfolio))].sort(), [pivotRows]);

  const filtered = useMemo(() => {
    let rows = pivotRows;
    if (search) {
      const q = search.toLowerCase();
      rows = rows.filter(r =>
        r.empSerial.toLowerCase().includes(q) ||
        r.empName.toLowerCase().includes(q) ||
        r.project.toLowerCase().includes(q)
      );
    }
    if (filterPortfolio) rows = rows.filter(r => r.portfolio === filterPortfolio);
    return rows;
  }, [pivotRows, search, filterPortfolio]);

  const sorted = useMemo(() => {
    const s = [...filtered];
    s.sort((a, b) => {
      let av = a[sort.col], bv = b[sort.col];
      if (sort.col === 'totalHours') { av = Number(av); bv = Number(bv); }
      if (typeof av === 'number') return sort.dir === 'asc' ? av - bv : bv - av;
      return sort.dir === 'asc' ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
    });
    return s;
  }, [filtered, sort]);

  const totalPages = Math.ceil(sorted.length / PAGE_SIZE);
  const pageRows = sorted.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

  const handleSort = col => {
    setSort(s => ({ col, dir: s.col === col && s.dir === 'asc' ? 'desc' : 'asc' }));
    setPage(1);
  };

  const footerWeeks = weekDates.map(w => filtered.reduce((s, r) => s + (r.weeks[w] || 0), 0));
  const footerTotal = filtered.reduce((s, r) => s + r.totalHours, 0);

  const exportPb = () => {
    const hdrs = ['Portfolio', 'Emp Serial', 'Emp Name', 'Project', ...weekDates.map(displayDate), 'Grand Total'];
    const dataRows = sorted.map(r => [
      r.portfolio, r.empSerial, r.empName, r.project,
      ...weekDates.map(w => r.weeks[w] || 0),
      r.totalHours
    ]);
    exportToCsv(hdrs, dataRows, 'Prebilling_Pivot.csv');
  };

  return React.createElement('div', null,
    React.createElement('div', { className: 'filter-bar' },
      React.createElement('label', null, '🔍'),
      React.createElement('input', {
        placeholder: 'Search emp, name, project…',
        value: search,
        onChange: e => { setSearch(e.target.value); setPage(1); },
        style: { width: 220 }
      }),
      React.createElement('label', null, 'Portfolio:'),
      React.createElement('select', { value: filterPortfolio, onChange: e => { setFilterPortfolio(e.target.value); setPage(1); } },
        React.createElement('option', { value: '' }, 'All'),
        portfolios.map(p => React.createElement('option', { key: p, value: p }, p))
      ),
      React.createElement('button', {
        className: 'btn btn-secondary btn-sm clear-btn',
        onClick: () => { setSearch(''); setFilterPortfolio(''); setPage(1); }
      }, '✕ Clear'),
      React.createElement('span', { style: { marginLeft: 'auto', fontSize: 12, color: '#57606a' } },
        `${filtered.length} rows`
      )
    ),
    React.createElement('div', { className: 'export-row' },
      React.createElement('button', { className: 'btn btn-success btn-sm', onClick: exportPb }, '⬇ Export CSV')
    ),
    React.createElement('div', { className: 'table-container' },
      React.createElement('table', null,
        React.createElement('thead', null,
          React.createElement('tr', null,
            React.createElement(Th, { col: 'portfolio', sortState: sort, onSort: handleSort }, 'Portfolio'),
            React.createElement(Th, { col: 'empSerial', sortState: sort, onSort: handleSort }, 'Emp Serial'),
            React.createElement(Th, { col: 'empName', sortState: sort, onSort: handleSort }, 'Emp Name'),
            React.createElement(Th, { col: 'project', sortState: sort, onSort: handleSort }, 'Project'),
            ...weekDates.map(w =>
              React.createElement('th', { key: w, className: 'num' }, displayDate(w))
            ),
            React.createElement(Th, { col: 'totalHours', sortState: sort, onSort: handleSort, num: true }, 'Grand Total'),
          )
        ),
        React.createElement('tbody', null,
          pageRows.map((r, i) =>
            React.createElement('tr', { key: i },
              React.createElement('td', null, r.portfolio),
              React.createElement('td', null, r.empSerial),
              React.createElement('td', null, r.empName),
              React.createElement('td', { style: { maxWidth: 260, overflow: 'hidden', textOverflow: 'ellipsis' }, title: r.project }, r.project),
              ...weekDates.map(w =>
                React.createElement('td', { key: w, className: 'num' }, r.weeks[w] ? numFmt(r.weeks[w]) : '')
              ),
              React.createElement('td', { className: 'num', style: { fontWeight: 600 } }, numFmt(r.totalHours)),
            )
          )
        ),
        React.createElement('tfoot', null,
          React.createElement('tr', null,
            React.createElement('td', { colSpan: 4 }, `Grand Total (${filtered.length} records)`),
            ...footerWeeks.map((h, i) =>
              React.createElement('td', { key: i, className: 'num' }, numFmt(h))
            ),
            React.createElement('td', { className: 'num' }, numFmt(footerTotal)),
          )
        )
      )
    ),
    React.createElement(Pagination, { page, totalPages, onPage: setPage })
  );
}

// ── ILC vs Invoice Tab ────────────────────────────────────────────────────────
function IlcVsInvoiceTab({ vsData }) {
  const [search, setSearch] = useState('');
  const [filterStatus, setFilterStatus] = useState('');
  const [filterPortfolio, setFilterPortfolio] = useState('');
  const [sort, setSort] = useState({ col: 'empId', dir: 'asc' });
  const [page, setPage] = useState(1);
  const [viewMode, setViewMode] = useState('summary'); // 'summary' | 'weekly'
  const PAGE_SIZE = 50;

  if (!vsData) {
    return React.createElement('div', { className: 'empty-state' },
      React.createElement('div', { className: 'empty-icon' }, '⚖'),
      React.createElement('h3', null, 'Load both files to see ILC vs Invoice comparison'),
      React.createElement('p', null, 'Upload ILC Data and Pre-Billing File, then click "Generate Reports"'),
    );
  }

  const { rows, allWeeks } = vsData;

  const portfolios = useMemo(() => [...new Set(rows.map(r => r.portfolio).filter(Boolean))].sort(), [rows]);

  const filtered = useMemo(() => {
    let r = rows;
    if (search) {
      const q = search.toLowerCase();
      r = r.filter(x =>
        x.empId.toLowerCase().includes(q) ||
        x.name.toLowerCase().includes(q) ||
        x.workitem.toLowerCase().includes(q)
      );
    }
    if (filterPortfolio) r = r.filter(x => x.portfolio === filterPortfolio);
    if (filterStatus === 'match')    r = r.filter(x => x.totalVariance === 0 && x.totalPrebill != null);
    if (filterStatus === 'variance') r = r.filter(x => x.totalVariance != null && x.totalVariance !== 0);
    if (filterStatus === 'ilc_only') r = r.filter(x => x.totalPrebill == null);
    if (filterStatus === 'pb_only')  r = r.filter(x => x.hasIlc === false);
    return r;
  }, [rows, search, filterPortfolio, filterStatus]);

  const sorted = useMemo(() => {
    const s = [...filtered];
    s.sort((a, b) => {
      let av = a[sort.col], bv = b[sort.col];
      if (['totalIlc','totalPrebill','totalVariance'].includes(sort.col)) { av = Number(av||0); bv = Number(bv||0); }
      if (typeof av === 'number') return sort.dir === 'asc' ? av - bv : bv - av;
      return sort.dir === 'asc' ? String(av||'').localeCompare(String(bv||'')) : String(bv||'').localeCompare(String(av||''));
    });
    return s;
  }, [filtered, sort]);

  const totalPages = Math.ceil(sorted.length / PAGE_SIZE);
  const pageRows = sorted.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

  const handleSort = col => {
    setSort(s => ({ col, dir: s.col === col && s.dir === 'asc' ? 'desc' : 'asc' }));
    setPage(1);
  };

  const varianceClass = (v) => {
    if (v == null) return 'only-prebill';
    if (v === 0) return 'match';
    return 'mismatch';
  };

  const varianceBadge = (v) => {
    if (v == null) return React.createElement('span', { className: 'badge badge-gray' }, 'ILC only');
    if (v === 0)   return React.createElement('span', { className: 'badge badge-green' }, '✓ Match');
    return React.createElement('span', { className: 'badge badge-red' }, v > 0 ? `+${numFmt(v)}` : numFmt(v));
  };

  // Footer
  const totalIlc  = filtered.reduce((s, r) => s + (r.totalIlc || 0), 0);
  const totalPb   = filtered.reduce((s, r) => s + (r.totalPrebill || 0), 0);
  const totalVar  = totalIlc - totalPb;

  const exportVs = () => {
    if (viewMode === 'summary') {
      const hdrs = ['Emp ID','Name','Portfolio','Project / Workitem','WBS','ILC Total Hrs','Prebill Total Hrs','Variance','Status'];
      const dataRows = sorted.map(r => [
        r.empId, r.name, r.portfolio, r.workitem, r.wbs,
        r.totalIlc, r.totalPrebill ?? '', r.totalVariance ?? '',
        r.totalVariance == null ? 'ILC Only' : r.totalVariance === 0 ? 'Match' : 'Variance'
      ]);
      exportToCsv(hdrs, dataRows, 'ILC_vs_Invoice_Summary.csv');
    } else {
      const hdrs = ['Emp ID','Name','Portfolio','Project / Workitem','WBS',
        ...allWeeks.flatMap(w => [`ILC ${displayDate(w)}`, `Prebill ${displayDate(w)}`, `Var ${displayDate(w)}`]),
        'ILC Total','Prebill Total','Total Variance'
      ];
      const dataRows = sorted.map(r => [
        r.empId, r.name, r.portfolio, r.workitem, r.wbs,
        ...allWeeks.flatMap(w => [
          r.weekData[w]?.ilc || 0,
          r.weekData[w]?.prebill ?? '',
          r.weekData[w]?.variance ?? ''
        ]),
        r.totalIlc, r.totalPrebill ?? '', r.totalVariance ?? ''
      ]);
      exportToCsv(hdrs, dataRows, 'ILC_vs_Invoice_Weekly.csv');
    }
  };

  const summaryView = React.createElement('div', { className: 'table-container' },
    React.createElement('table', null,
      React.createElement('thead', null,
        React.createElement('tr', null,
          React.createElement(Th, { col:'empId', sortState:sort, onSort:handleSort }, 'Emp ID'),
          React.createElement(Th, { col:'name', sortState:sort, onSort:handleSort }, 'Name'),
          React.createElement(Th, { col:'portfolio', sortState:sort, onSort:handleSort }, 'Portfolio'),
          React.createElement(Th, { col:'workitem', sortState:sort, onSort:handleSort }, 'Project / Workitem'),
          React.createElement(Th, { col:'wbs', sortState:sort, onSort:handleSort }, 'WBS'),
          React.createElement(Th, { col:'totalIlc', sortState:sort, onSort:handleSort, num:true }, 'ILC Hrs'),
          React.createElement(Th, { col:'totalPrebill', sortState:sort, onSort:handleSort, num:true }, 'Prebill Hrs'),
          React.createElement(Th, { col:'totalVariance', sortState:sort, onSort:handleSort, num:true }, 'Variance'),
          React.createElement('th', null, 'Status'),
        )
      ),
      React.createElement('tbody', null,
        pageRows.map((r, i) =>
          React.createElement('tr', { key: i },
            React.createElement('td', null, r.empId),
            React.createElement('td', null, r.name),
            React.createElement('td', null, r.portfolio),
            React.createElement('td', {
              style: { maxWidth: 240, overflow:'hidden', textOverflow:'ellipsis' },
              title: r.workitem
            }, r.workitem),
            React.createElement('td', null, r.wbs),
            React.createElement('td', { className: 'num' }, numFmt(r.totalIlc)),
            React.createElement('td', { className: 'num' }, r.totalPrebill != null ? numFmt(r.totalPrebill) : React.createElement('span', { style:{color:'#57606a'} }, '—')),
            React.createElement('td', { className: `num ${varianceClass(r.totalVariance)}` },
              r.totalVariance != null ? (r.totalVariance > 0 ? '+' : '') + numFmt(r.totalVariance) : '—'
            ),
            React.createElement('td', null, varianceBadge(r.totalVariance)),
          )
        )
      ),
      React.createElement('tfoot', null,
        React.createElement('tr', null,
          React.createElement('td', { colSpan: 5 }, `Grand Total (${filtered.length} records)`),
          React.createElement('td', { className: 'num' }, numFmt(totalIlc)),
          React.createElement('td', { className: 'num' }, numFmt(totalPb)),
          React.createElement('td', { className: `num ${totalVar === 0 ? 'match' : 'mismatch'}` },
            (totalVar > 0 ? '+' : '') + numFmt(totalVar)
          ),
          React.createElement('td', null),
        )
      )
    )
  );

  const weeklyView = React.createElement('div', { className: 'table-container' },
    React.createElement('table', null,
      React.createElement('thead', null,
        React.createElement('tr', null,
          React.createElement('th', null, 'Emp ID'),
          React.createElement('th', null, 'Name'),
          React.createElement('th', null, 'Portfolio'),
          React.createElement('th', null, 'Project / Workitem'),
          ...allWeeks.flatMap(w => [
            React.createElement('th', { key: `ilc-${w}`, className: 'num' }, `ILC ${displayDate(w)}`),
            React.createElement('th', { key: `pb-${w}`, className: 'num' }, `PB ${displayDate(w)}`),
            React.createElement('th', { key: `var-${w}`, className: 'num', style:{background:'#2a4a6c'} }, `Δ ${displayDate(w)}`),
          ]),
          React.createElement('th', { className: 'num' }, 'ILC Total'),
          React.createElement('th', { className: 'num' }, 'PB Total'),
          React.createElement('th', { className: 'num', style:{background:'#2a4a6c'} }, 'Δ Total'),
        )
      ),
      React.createElement('tbody', null,
        pageRows.map((r, i) =>
          React.createElement('tr', { key: i },
            React.createElement('td', null, r.empId),
            React.createElement('td', null, r.name),
            React.createElement('td', null, r.portfolio),
            React.createElement('td', { style:{maxWidth:180, overflow:'hidden', textOverflow:'ellipsis'}, title:r.workitem }, r.workitem),
            ...allWeeks.flatMap(w => {
              const wd = r.weekData[w] || { ilc: 0, prebill: null, variance: null };
              const varCls = wd.variance == null ? '' : wd.variance === 0 ? 'match' : 'mismatch';
              return [
                React.createElement('td', { key:`ilc-${w}`, className:'num' }, wd.ilc || ''),
                React.createElement('td', { key:`pb-${w}`, className:'num' }, wd.prebill != null ? numFmt(wd.prebill) : '—'),
                React.createElement('td', { key:`var-${w}`, className:`num ${varCls}` },
                  wd.variance != null ? (wd.variance > 0 ? '+' : '') + numFmt(wd.variance) : '—'
                ),
              ];
            }),
            React.createElement('td', { className:'num', style:{fontWeight:600} }, numFmt(r.totalIlc)),
            React.createElement('td', { className:'num', style:{fontWeight:600} }, r.totalPrebill != null ? numFmt(r.totalPrebill) : '—'),
            React.createElement('td', { className:`num ${varianceClass(r.totalVariance)}`, style:{fontWeight:600} },
              r.totalVariance != null ? (r.totalVariance > 0 ? '+' : '') + numFmt(r.totalVariance) : '—'
            ),
          )
        )
      )
    )
  );

  return React.createElement('div', null,
    // Legend
    React.createElement('div', { className: 'legend' },
      React.createElement('span', { className: 'legend-item' },
        React.createElement('span', { className: 'legend-dot', style:{background:'#16a34a'} }),
        'Match (Δ = 0)'
      ),
      React.createElement('span', { className: 'legend-item' },
        React.createElement('span', { className: 'legend-dot', style:{background:'#dc2626'} }),
        'Variance (Δ ≠ 0)'
      ),
      React.createElement('span', { className: 'legend-item' },
        React.createElement('span', { className: 'legend-dot', style:{background:'#d97706'} }),
        'Prebill only'
      ),
      React.createElement('span', { className: 'legend-item' },
        React.createElement('span', { className: 'legend-dot', style:{background:'#7c3aed'} }),
        'ILC only'
      ),
    ),
    // Filters
    React.createElement('div', { className: 'filter-bar' },
      React.createElement('label', null, '🔍'),
      React.createElement('input', {
        placeholder: 'Search emp, name, project…',
        value: search,
        onChange: e => { setSearch(e.target.value); setPage(1); },
        style: { width: 220 }
      }),
      React.createElement('label', null, 'Portfolio:'),
      React.createElement('select', { value: filterPortfolio, onChange: e => { setFilterPortfolio(e.target.value); setPage(1); } },
        React.createElement('option', { value: '' }, 'All'),
        portfolios.map(p => React.createElement('option', { key: p, value: p }, p))
      ),
      React.createElement('label', null, 'Status:'),
      React.createElement('select', { value: filterStatus, onChange: e => { setFilterStatus(e.target.value); setPage(1); } },
        React.createElement('option', { value: '' }, 'All'),
        React.createElement('option', { value: 'match' }, '✓ Match only'),
        React.createElement('option', { value: 'variance' }, '⚠ Variance only'),
        React.createElement('option', { value: 'ilc_only' }, 'ILC only (no prebill)'),
        React.createElement('option', { value: 'pb_only' }, 'Prebill only (no ILC)'),
      ),
      React.createElement('button', {
        className: 'btn btn-secondary btn-sm clear-btn',
        onClick: () => { setSearch(''); setFilterPortfolio(''); setFilterStatus(''); setPage(1); }
      }, '✕ Clear'),
      React.createElement('span', { style: { marginLeft: 'auto', fontSize: 12, color: '#57606a' } },
        `${filtered.length} rows`
      )
    ),
    // View toggle + Export
    React.createElement('div', { className: 'export-row' },
      React.createElement('div', { style: { marginRight: 'auto', display: 'flex', gap: 6 } },
        React.createElement('button', {
          className: `btn btn-sm ${viewMode === 'summary' ? 'btn-primary' : 'btn-secondary'}`,
          onClick: () => setViewMode('summary')
        }, '📊 Summary'),
        React.createElement('button', {
          className: `btn btn-sm ${viewMode === 'weekly' ? 'btn-primary' : 'btn-secondary'}`,
          onClick: () => setViewMode('weekly')
        }, '📅 Weekly Detail'),
      ),
      React.createElement('button', { className: 'btn btn-success btn-sm', onClick: exportVs }, '⬇ Export CSV')
    ),
    viewMode === 'summary' ? summaryView : weeklyView,
    React.createElement(Pagination, { page, totalPages, onPage: setPage })
  );
}

// ── Prebilling Filter Panel ───────────────────────────────────────────────────
// 4 cascading dropdowns: Portfolio I → Project Portfolio → Release/Portfolio 2
//                        → Project Name / Workitem Title
// Each dropdown shows only values that exist in rows surviving upstream selections.
// Selecting a value downstream auto-clears all lower dropdowns (cascade reset).
// Clicking "✔ Create Prebilling File Final" locks the filtered rows for report generation.
function PrebillingFilterPanel({ pbMeta, onFinalize, finalRowCount }) {
  const [f1, setF1] = useState('');  // Portfolio I
  const [f2, setF2] = useState('');  // Project Portfolio
  const [f3, setF3] = useState('');  // Release / Portfolio 2
  const [f4, setF4] = useState('');  // Project Name / Workitem Title

  // Reset all filters whenever a new file is uploaded
  useEffect(() => { setF1(''); setF2(''); setF3(''); setF4(''); }, [pbMeta]);

  const allRows = useMemo(() => (pbMeta ? pbMeta.rows : []), [pbMeta]);

  // ── Cascade: each level filters on upstream selections ──────────────────────
  // Level 1 — Portfolio I
  const opts1 = useMemo(() =>
    [...new Set(allRows.map(r => (r['Portfolio I'] || '').toString().trim()).filter(Boolean))].sort()
  , [allRows]);

  // Level 2 — Project Portfolio (filtered by f1 if set)
  const rows2 = useMemo(() =>
    f1 ? allRows.filter(r => (r['Portfolio I'] || '').toString().trim() === f1) : allRows
  , [allRows, f1]);
  const opts2 = useMemo(() =>
    [...new Set(rows2.map(r => (r['Project Portfolio'] || '').toString().trim()).filter(Boolean))].sort()
  , [rows2]);

  // Level 3 — Release / Portfolio 2 (filtered by f1+f2)
  const rows3 = useMemo(() =>
    f2 ? rows2.filter(r => (r['Project Portfolio'] || '').toString().trim() === f2) : rows2
  , [rows2, f2]);
  const opts3 = useMemo(() =>
    [...new Set(rows3.map(r => (r['Release / Portfolio 2'] || '').toString().trim()).filter(Boolean))].sort()
  , [rows3]);

  // Level 4 — Project Name / Workitem Title (filtered by f1+f2+f3)
  const rows4 = useMemo(() =>
    f3 ? rows3.filter(r => (r['Release / Portfolio 2'] || '').toString().trim() === f3) : rows3
  , [rows3, f3]);
  const opts4 = useMemo(() =>
    [...new Set(rows4.map(r => (r['Project Name / Workitem Title'] || '').toString().trim()).filter(Boolean))].sort()
  , [rows4]);

  // Final filtered set — applying all 4 selections
  const filteredRows = useMemo(() =>
    f4 ? rows4.filter(r => (r['Project Name / Workitem Title'] || '').toString().trim() === f4) : rows4
  , [rows4, f4]);

  // ── Handlers: changing a higher-level filter clears all lower ones ───────────
  const handleF1 = v => { setF1(v); setF2(''); setF3(''); setF4(''); };
  const handleF2 = v => { setF2(v); setF3(''); setF4(''); };
  const handleF3 = v => { setF3(v); setF4(''); };
  const handleF4 = v => { setF4(v); };
  const handleClear = () => { setF1(''); setF2(''); setF3(''); setF4(''); };

  const previewCount = filteredRows.length;
  const totalCount   = allRows.length;
  const isFiltered   = !!(f1 || f2 || f3 || f4);
  const isFinalized  = finalRowCount != null;

  // ── Filter field helper ──────────────────────────────────────────────────────
  const filterField = (label, value, opts, onChange, disabledMsg) => {
    const isDisabled = opts.length === 0;
    return React.createElement('div', { className: 'pb-filter-field' },
      React.createElement('label', null, label),
      React.createElement('div', { className: 'pb-select-wrap' },
        React.createElement('select', {
          value,
          onChange: e => onChange(e.target.value),
          disabled: isDisabled,
          className: value ? 'has-value' : '',
        },
          React.createElement('option', { value: '' }, isDisabled ? '(no options)' : '— All —'),
          opts.map(v => React.createElement('option', { key: v, value: v }, v))
        ),
        value && React.createElement('button', {
          className: 'pb-select-clear',
          title: 'Clear this filter',
          onClick: () => onChange(''),
        }, '×'),
      ),
      value && React.createElement('div', { className: 'pb-selected-tag' }, value),
    );
  };

  return React.createElement('div', { className: 'pb-filter-panel' },
    React.createElement('div', { className: 'pb-filter-card' },

      // ── Header ──────────────────────────────────────────────────────────────
      React.createElement('div', { className: 'pb-filter-header' },
        React.createElement('span', { className: 'pb-filter-icon' }, '🔧'),
        React.createElement('div', null,
          React.createElement('div', { className: 'pb-filter-title' }, 'Filter Prebilling Data'),
          React.createElement('div', { className: 'pb-filter-hint' },
            'Use the dropdowns below to filter the prebilling rows. Each filter narrows the options in the next one.'
          ),
        ),
        isFinalized && React.createElement('span', { className: 'pb-finalized-badge' },
          `✓ Finalized — ${finalRowCount.toLocaleString()} rows`
        ),
      ),

      // ── 4 Cascading Dropdowns ───────────────────────────────────────────────
      React.createElement('div', { className: 'pb-filter-grid' },
        filterField('Portfolio I',                   f1, opts1, handleF1),
        filterField('Project Portfolio',             f2, opts2, handleF2),
        filterField('Release / Portfolio 2',         f3, opts3, handleF3),
        filterField('Project Name / Workitem Title', f4, opts4, handleF4),
      ),

      // ── Active filter summary chips ─────────────────────────────────────────
      isFiltered && React.createElement('div', { className: 'pb-active-filters' },
        React.createElement('span', { className: 'pb-active-label' }, 'Active:'),
        f1 && React.createElement('span', { className: 'pb-chip' }, React.createElement('b', null, 'Portfolio: '), f1),
        f2 && React.createElement('span', { className: 'pb-chip' }, React.createElement('b', null, 'Portfolio: '), f2),
        f3 && React.createElement('span', { className: 'pb-chip' }, React.createElement('b', null, 'Release: '), f3),
        f4 && React.createElement('span', { className: 'pb-chip' }, React.createElement('b', null, 'Project: '), f4),
      ),

      // ── Action Row ──────────────────────────────────────────────────────────
      React.createElement('div', { className: 'pb-filter-actions' },
        React.createElement('div', { className: 'pb-preview-count' },
          React.createElement('span', { className: previewCount < totalCount ? 'highlight' : '' },
            previewCount.toLocaleString()
          ),
          ` of ${totalCount.toLocaleString()} rows match`,
          previewCount < totalCount
            ? React.createElement('span', { className: 'pb-excluded' },
                ` — ${(totalCount - previewCount).toLocaleString()} excluded`
              )
            : null,
        ),
        React.createElement('div', { style: { display: 'flex', gap: 8, marginLeft: 'auto' } },
          React.createElement('button', {
            className: 'btn btn-secondary btn-sm',
            onClick: handleClear,
            disabled: !isFiltered,
          }, '✕ Clear Filters'),
          React.createElement('button', {
            className: 'btn btn-warning btn-finalize',
            onClick: () => onFinalize(filteredRows, { f1, f2, f3, f4 }),
            disabled: previewCount === 0,
          },
            React.createElement('span', null, '✔ Create Prebilling File Final'),
            React.createElement('span', { className: 'btn-count-badge' }, previewCount.toLocaleString() + ' rows'),
          ),
        ),
      ),

    ) // close pb-filter-card
  );
}

// ── Main App ──────────────────────────────────────────────────────────────────
function App() {
  const [ilcFile, setIlcFile]         = useState(null);
  const [pbFile, setPbFile]           = useState(null);
  const [ilcMeta, setIlcMeta]         = useState(null);   // { rows, rowCount, sheetName }
  const [pbMeta, setPbMeta]           = useState(null);
  const [pbFinalRows, setPbFinalRows] = useState(null);   // rows after filter panel finalisation
  const [pbFinalInfo, setPbFinalInfo] = useState(null);   // { f1,f2,f3,f4 } labels for display
  const [ilcPivot, setIlcPivot]       = useState(null);
  const [prebillPivot, setPrebillPivot] = useState(null);
  const [vsData, setVsData]           = useState(null);
  const [loading, setLoading]         = useState(false);
  const [activeTab, setActiveTab]     = useState(0);
  const { toasts, add: addToast }     = useToast();

  const handleIlcFile = useCallback(async (file) => {
    setLoading(true);
    try {
      // Try to find "ILC data" sheet first
      const result = await parseXlsx(file, 'ILC data');
      setIlcFile(file);
      setIlcMeta({ rows: result.rows, rowCount: result.rows.length, sheetName: result.sheetName, allSheets: result.allSheets });
      addToast(`✓ ILC data loaded: ${result.rows.length} rows from "${result.sheetName}"`, 'success');
    } catch (err) {
      addToast('Error reading ILC file: ' + err.message, 'error');
    } finally {
      setLoading(false);
    }
  }, [addToast]);

  const handlePbFile = useCallback(async (file) => {
    setLoading(true);
    try {
      // Try "Pre-Billing File" sheet first
      const result = await parseXlsx(file, 'Pre-Billing File');
      setPbFile(file);
      setPbMeta({ rows: result.rows, rowCount: result.rows.length, sheetName: result.sheetName, allSheets: result.allSheets });
      // Reset finalised rows whenever a new file is loaded
      setPbFinalRows(null);
      setPbFinalInfo(null);
      addToast(`✓ Prebilling data loaded: ${result.rows.length} rows from "${result.sheetName}"`, 'success');
    } catch (err) {
      addToast('Error reading Prebilling file: ' + err.message, 'error');
    } finally {
      setLoading(false);
    }
  }, [addToast]);

  // Called by PrebillingFilterPanel when user clicks "Create Prebilling File Final"
  const handlePbFinalize = useCallback((rows, info) => {
    setPbFinalRows(rows);
    setPbFinalInfo(info);
    const labels = [info.f1, info.f2, info.f3, info.f4].filter(Boolean);
    addToast(`✔ Prebilling Final: ${rows.length} rows locked in${labels.length ? ' — ' + labels.join(' › ') : ''}`, 'success');
  }, [addToast]);

  const handleGenerate = useCallback(() => {
    if (!ilcMeta && !pbMeta) {
      addToast('Please upload at least one file', 'error');
      return;
    }
    // Use finalised rows if available, otherwise all raw rows
    const pbRowsToUse = pbFinalRows !== null ? pbFinalRows : (pbMeta ? pbMeta.rows : null);

    setLoading(true);
    try {
      let ilcP = null, pbP = null;

      if (ilcMeta) {
        ilcP = buildIlcPivot(ilcMeta.rows);
        setIlcPivot(ilcP);
        addToast(`ILC Pivot built: ${ilcP.pivotRows.length} rows × ${ilcP.weekDates.length} weeks`, 'info');
      }

      if (pbRowsToUse) {
        // Pass ILC week dates so Prebilling Pivot only shows the same week columns
        const ilcWeeks = ilcP ? ilcP.weekDates : null;
        pbP = buildPrebillingPivot(pbRowsToUse, ilcWeeks);
        setPrebillPivot(pbP);
        addToast(`Prebilling Pivot built: ${pbP.pivotRows.length} rows × ${pbP.weekDates.length} weeks`, 'info');
      }

      if (ilcP && pbP) {
        const vs = buildIlcVsInvoice(ilcP, pbP);
        setVsData(vs);
        const matched   = vs.rows.filter(r => r.totalVariance === 0 && r.totalPrebill != null).length;
        const varCount  = vs.rows.filter(r => r.totalVariance != null && r.totalVariance !== 0).length;
        addToast(`ILC vs Invoice: ${vs.rows.length} rows | ${matched} matched | ${varCount} with variance`, 'success');
        setActiveTab(2);
      } else if (ilcP) {
        setActiveTab(0);
      } else if (pbP) {
        setActiveTab(1);
      }
    } finally {
      setLoading(false);
    }
  }, [ilcMeta, pbMeta, pbFinalRows, addToast]);

  const tabs = [
    { label: '📋 ILC Pivot',        content: () => React.createElement(IlcPivotTab, { ilcPivot }) },
    { label: '📄 Prebilling Pivot', content: () => React.createElement(PrebillPivotTab, { prebillPivot }) },
    { label: '⚖ ILC vs Invoice',   content: () => React.createElement(IlcVsInvoiceTab, { vsData }) },
  ];

  return React.createElement('div', null,
    // Header
    React.createElement('header', { className: 'app-header' },
      React.createElement('span', { className: 'header-icon' }, '📊'),
      React.createElement('div', null,
        React.createElement('h1', null, 'ILC vs Invoice Analyzer'),
        React.createElement('div', { className: 'subtitle' }, 'Upload ILC Data & Pre-Billing File → Filter → Generate Pivot Reports & Variance Analysis'),
      )
    ),

    // Upload cards
    React.createElement('div', { className: 'upload-section' },
      React.createElement(UploadCard, {
        title: 'ILC Data',
        description: 'Upload the ILC export (.xlsx). Sheet "ILC data" will be used (or first sheet if not found).',
        icon: '📋',
        file: ilcFile,
        rowCount: ilcMeta?.rowCount,
        sheetName: ilcMeta?.sheetName,
        onFile: handleIlcFile,
        onClear: () => { setIlcFile(null); setIlcMeta(null); setIlcPivot(null); setVsData(null); }
      }),
      React.createElement(UploadCard, {
        title: 'Pre-Billing File',
        description: 'Upload the Prebilling export (.xlsx). Sheet "Pre-Billing File" will be used (or first sheet).',
        icon: '📄',
        file: pbFile,
        rowCount: pbMeta?.rowCount,
        sheetName: pbMeta?.sheetName,
        onFile: handlePbFile,
        onClear: () => {
          setPbFile(null); setPbMeta(null); setPrebillPivot(null);
          setPbFinalRows(null); setPbFinalInfo(null); setVsData(null);
        }
      })
    ),

    // Prebilling filter panel — shown as soon as Prebilling file is loaded
    pbMeta && React.createElement(PrebillingFilterPanel, {
      pbMeta,
      onFinalize: handlePbFinalize,
      finalRowCount: pbFinalRows ? pbFinalRows.length : null,
    }),

    // Process button row
    React.createElement('div', { className: 'process-row' },
      React.createElement('button', {
        className: 'btn btn-primary',
        onClick: handleGenerate,
        disabled: loading || (!ilcMeta && !pbMeta),
        style: { minWidth: 180 }
      },
        loading
          ? React.createElement('span', null, React.createElement('span', { className: 'spinner' }), ' Processing…')
          : '⚡ Generate Reports'
      ),
      (ilcMeta || pbMeta) && !loading &&
        React.createElement('span', { className: 'process-status' },
          [
            ilcMeta  && `ILC: ${ilcMeta.rowCount} rows`,
            pbFinalRows ? `Prebill (filtered): ${pbFinalRows.length} rows`
              : pbMeta ? `Prebill: ${pbMeta.rowCount} rows (unfiltered)`
              : null,
          ].filter(Boolean).join(' • ')
        ),
    ),

    // KPI bar (only when data is processed)
    (ilcPivot || prebillPivot) &&
      React.createElement(KpiBar, { ilcPivot, prebillPivot, vsRows: vsData?.rows }),

    // Tabs
    React.createElement('div', { className: 'tabs-wrapper' },
      React.createElement('div', { className: 'tab-nav' },
        tabs.map((t, i) =>
          React.createElement('button', {
            key: i,
            className: `tab-btn${activeTab === i ? ' active' : ''}`,
            onClick: () => setActiveTab(i)
          }, t.label)
        )
      ),
      tabs[activeTab].content()
    ),

    // Toasts
    React.createElement(ToastContainer, { toasts })
  );
}
