import React, { useState, useEffect, useMemo, useRef } from 'react';
import {
  LayoutDashboard,
  DraftingCompass,
  FileCheck2,
  TrendingUp,
  UploadCloud,
  FileSpreadsheet,
  Search,
  Printer,
  Download,
  Menu,
  X,
  Zap,
  GitBranch,
  Clock,
  CheckCircle2,
  AlertTriangle,
  Trash2,
  ArrowUpDown,
  ArrowRight,
  FolderOpen,
  Layers
} from 'lucide-react';
import {
  ResponsiveContainer,
  AreaChart,
  Area,
  BarChart,
  Bar,
  PieChart,
  Pie,
  Cell,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend
} from 'recharts';

const STORAGE_KEY = 'crescon_micron_220kv_react_v1';
const XLSX_CDN_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';

// Dynamically load SheetJS from CDN to avoid bundler/esbuild resolution errors
function ensureXlsxLoaded() {
  return new Promise((resolve, reject) => {
    if (window.XLSX) {
      resolve(window.XLSX);
      return;
    }
    const existing = document.querySelector(`script[src="${XLSX_CDN_URL}"]`);
    if (existing) {
      existing.addEventListener('load', () => resolve(window.XLSX));
      existing.addEventListener('error', () => reject(new Error('Failed to load SheetJS from CDN.')));
      return;
    }
    const script = document.createElement('script');
    script.src = XLSX_CDN_URL;
    script.async = true;
    script.onload = () => resolve(window.XLSX);
    script.onerror = () => reject(new Error('Failed to load SheetJS from CDN. Check internet connectivity.'));
    document.head.appendChild(script);
  });
}

const COLORS = {
  crescon: '#1D63ED',
  emerald: '#059669',
  amber: '#D97706',
  rose: '#E11D48',
  indigo: '#4F46E5',
  slate: '#64748B',
  navy: '#0B192C'
};

const DISCIPLINES = [
  { code: 'ALL', label: 'All' },
  { code: 'E', label: 'E — Electrical', highlight: true },
  { code: 'CSA', label: 'CSA — Civil/Arch' },
  { code: 'M', label: 'M — Mechanical' },
  { code: 'ELV', label: 'ELV — C&I/ELV' },
  { code: 'P', label: 'P — Plumbing' }
];

// Normalize discipline codes from Excel rows
function normalizeDisc(rawDisc, docNo) {
  const s = `${rawDisc || ''} ${docNo || ''}`.toUpperCase();
  if (s.includes('-E-') || rawDisc?.trim().toUpperCase() === 'E' || s.includes('ELECT')) return 'E';
  if (s.includes('CSA') || s.includes('-C-') || rawDisc?.trim().toUpperCase() === 'C' || s.includes('CIVIL') || s.includes('ARCH')) return 'CSA';
  if (s.includes('ELV') || s.includes('SCADA') || s.includes('-I-') || rawDisc?.trim().toUpperCase() === 'I') return 'ELV';
  if (s.includes('-M-') || rawDisc?.trim().toUpperCase() === 'M' || s.includes('MECH') || s.includes('HVAC')) return 'M';
  if (s.includes('-P-') || rawDisc?.trim().toUpperCase() === 'P' || s.includes('PLUMB')) return 'P';
  if (s.includes('-F-') || rawDisc?.trim().toUpperCase() === 'F' || s.includes('FIRE')) return 'F';
  return (rawDisc || 'GEN').toString().trim().toUpperCase().slice(0, 4) || 'GEN';
}

function isPendingStatus(status) {
  const s = String(status || '').toUpperCase();
  if (!s) return true;
  if (s.includes('APPROVED') && !s.includes('RESUBMIT')) return false;
  if (s.includes('CLOSED') || s.includes('IFC')) return false;
  return true;
}

function parseRevNumber(rev) {
  const str = String(rev || '').trim().toUpperCase();
  const numMatch = str.match(/\d+/);
  if (numMatch) return parseInt(numMatch[0], 10);
  if (str.length === 1 && str >= 'A' && str <= 'Z') {
    return str.charCodeAt(0) - 65; // A=0, B=1, C=2...
  }
  return 0;
}

function detectHeaderRow(aoa) {
  const keywords = [
    'doc', 'dwg', 'drawing', 'title', 'description', 'rev', 'revision',
    'status', 'disc', 'discipline', 'holder', 'pending', 'with', 'type',
    'ds', 'dws', 'activity', 'planned', 'actual', 'achieved', 'weight', 'micron'
  ];
  let bestIdx = 0;
  let bestScore = -1;
  for (let i = 0; i < Math.min(25, aoa.length); i++) {
    const row = aoa[i] || [];
    let score = 0;
    row.forEach((cell) => {
      const txt = String(cell || '').toLowerCase();
      if (txt && keywords.some((k) => txt.includes(k))) score++;
    });
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestIdx;
}

function inferHolder(explicitHolder, status, micronStatus) {
  if (explicitHolder && explicitHolder.trim()) return explicitHolder.trim();
  const combined = `${status || ''} ${micronStatus || ''}`.toUpperCase();
  if (combined.includes('APPROVED') || combined.includes('CLOSED') || combined.includes('IFC')) {
    return 'Closed / Approved';
  }
  if (combined.includes('REJECT') || combined.includes('VOID') || combined.includes('HOLD')) {
    return 'Hold / Rejected';
  }
  if (combined.includes('REVIEW') || combined.includes('SUBMITTED')) {
    return 'Micron / JLL (Client)';
  }
  if (combined.includes('VENDOR') || combined.includes('OEM')) {
    return 'Vendor / OEM';
  }
  return 'Crescon (CPS)';
}

function downloadCSV(filename, headers, rows) {
  const csv = [headers, ...rows]
    .map((r) => r.map((v) => `"${String(v ?? '').replace(/"/g, '""')}"`).join(','))
    .join('\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  link.click();
}

// Extract an individual phase's time-series curve from a horizontal or vertical sheet
function extractPhaseCurveSeries(aoa, plannedSummary, actualSummary) {
  const series = [];
  let dateRowIdx = -1;
  let planRowIdx = -1;
  let actRowIdx = -1;

  for (let r = 0; r < Math.min(40, aoa.length); r++) {
    const row = aoa[r] || [];
    const rowText = row.map((c) => String(c || '').toLowerCase()).join(' ');
    if (planRowIdx === -1 && (rowText.includes('planned') || rowText.includes('cum plan') || rowText.includes('baseline'))) {
      planRowIdx = r;
    }
    if (actRowIdx === -1 && (rowText.includes('actual') || rowText.includes('achieved') || rowText.includes('cum act'))) {
      actRowIdx = r;
    }
    if (dateRowIdx === -1 && (rowText.includes('2025') || rowText.includes('2026') || rowText.includes('week') || rowText.includes('jan') || rowText.includes('apr'))) {
      dateRowIdx = r;
    }
  }

  if (planRowIdx >= 0 && actRowIdx >= 0 && dateRowIdx >= 0) {
    const dates = aoa[dateRowIdx] || [];
    const pRow = aoa[planRowIdx] || [];
    const aRow = aoa[actRowIdx] || [];
    for (let c = 0; c < Math.min(dates.length, pRow.length); c++) {
      const lbl = String(dates[c] || '').trim();
      const pv = parseFloat(pRow[c]);
      const av = parseFloat(aRow[c]);
      if (lbl && !Number.isNaN(pv) && pv >= 0 && pv <= 100) {
        const pNorm = pv <= 1 && pv > 0 ? +(pv * 100).toFixed(2) : +pv.toFixed(2);
        const aNorm = Number.isNaN(av) ? null : av <= 1 && av > 0 ? +(av * 100).toFixed(2) : +av.toFixed(2);
        series.push({ label: lbl, planned: pNorm, achieved: aNorm });
      }
    }
  }

  // Fallback to a clean 4-point curve if only summary Planned % / Actual % cells exist
  if (series.length < 2) {
    const p = plannedSummary ?? 0;
    const a = actualSummary ?? 0;
    return [
      { label: 'Start', planned: 0, achieved: 0 },
      { label: 'Mid', planned: +(p * 0.45).toFixed(2), achieved: +(a * 0.42).toFixed(2) },
      { label: 'Current', planned: p, achieved: a },
      { label: 'Target', planned: 100, achieved: a === 0 ? 0 : null }
    ];
  }

  return series;
}

export default function App() {
  // Persisted live data (NO demo data)
  const [dws, setDws] = useState([]);
  const [ds, setDs] = useState([]);
  const [scurve, setScurve] = useState([]); // [{ label, planned, achieved }]
  const [activities, setActivities] = useState([]); // [{ id, wbs, desc, weight, planned, achieved, status }]
  const [phaseCurves, setPhaseCurves] = useState([]); // [{ id, label, weight, planned, achieved, status, series }]
  const [dciFileName, setDciFileName] = useState('');
  const [scurveFileName, setScurveFileName] = useState('');
  const [lastUpdated, setLastUpdated] = useState('');

  // UI Navigation & Filters
  const [activeView, setActiveView] = useState('overview');
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [globalSearch, setGlobalSearch] = useState('');
  const [ovDisc, setOvDisc] = useState('ALL');
  const [dwsDisc, setDwsDisc] = useState('ALL');
  const [dwsStatus, setDwsStatus] = useState('ALL');
  const [dwsSearch, setDwsSearch] = useState('');
  const [dwsSort, setDwsSort] = useState({ key: 'docNo', asc: true });

  const [dsDisc, setDsDisc] = useState('ALL');
  const [dsStatus, setDsStatus] = useState('ALL');
  const [dsSearch, setDsSearch] = useState('');
  const [dsSort, setDsSort] = useState({ key: 'docNo', asc: true });

  const [actSearch, setActSearch] = useState('');
  const [planTab, setPlanTab] = useState('weekly');
  const [toast, setToast] = useState(null);

  // Import Modal State
  const [modalOpen, setModalOpen] = useState(false);
  const [importMode, setImportMode] = useState('dci'); // 'dci' | 'dws' | 'ds' | 'scurve'
  const [wb, setWb] = useState(null);
  const [sheetNames, setSheetNames] = useState([]);
  const [selectedSheet, setSelectedSheet] = useState('');
  const [rawRows, setRawRows] = useState([]);
  const [headerRowIdx, setHeaderRowIdx] = useState(0);
  const [headers, setHeaders] = useState([]);
  const [mapping, setMapping] = useState({});
  const [pendingFileName, setPendingFileName] = useState('');
  const [dragActive, setDragActive] = useState(false);
  const fileInputRef = useRef(null);

  // Load persisted data from localStorage on mount
  useEffect(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed.dws)) setDws(parsed.dws);
        if (Array.isArray(parsed.ds)) setDs(parsed.ds);
        if (Array.isArray(parsed.scurve)) setScurve(parsed.scurve);
        if (Array.isArray(parsed.activities)) setActivities(parsed.activities);
        if (Array.isArray(parsed.phaseCurves)) setPhaseCurves(parsed.phaseCurves);
        if (parsed.dciFileName) setDciFileName(parsed.dciFileName);
        if (parsed.scurveFileName) setScurveFileName(parsed.scurveFileName);
        if (parsed.lastUpdated) setLastUpdated(parsed.lastUpdated);
      }
    } catch (err) {
      console.error('Failed to restore stored project data:', err);
    }
  }, []);

  // Save to localStorage whenever data changes
  useEffect(() => {
    try {
      localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({
          dws,
          ds,
          scurve,
          activities,
          phaseCurves,
          dciFileName,
          scurveFileName,
          lastUpdated
        })
      );
    } catch (err) {
      console.error('Failed to save project data:', err);
    }
  }, [dws, ds, scurve, activities, phaseCurves, dciFileName, scurveFileName, lastUpdated]);

  const showToast = (msg, type = 'success') => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 3500);
  };

  const hasDciData = dws.length > 0 || ds.length > 0;
  const hasScurveData = scurve.length > 0 || activities.length > 0 || phaseCurves.length > 0;
  const hasAnyData = hasDciData || hasScurveData;

  const clearAllStoredData = () => {
    localStorage.removeItem(STORAGE_KEY);
    setDws([]);
    setDs([]);
    setScurve([]);
    setActivities([]);
    setPhaseCurves([]);
    setDciFileName('');
    setScurveFileName('');
    setLastUpdated('');
    setOvDisc('ALL');
    setDwsDisc('ALL');
    setDsDisc('ALL');
    showToast('All stored project data has been cleared.', 'info');
  };

  // ==================== EXCEL IMPORT LOGIC ====================
  const openImportModal = (mode) => {
    setImportMode(mode);
    setWb(null);
    setSheetNames([]);
    setSelectedSheet('');
    setRawRows([]);
    setHeaders([]);
    setMapping({});
    setPendingFileName('');
    setModalOpen(true);
  };

  const buildAutoMapping = (hdrs, mode) => {
    const find = (regex) => hdrs.findIndex((h) => regex.test(h));
    if (mode === 'dci' || mode === 'dws' || mode === 'ds') {
      return {
        docNo: find(/micron document|doc.*no|dwg.*no|document.*no/i),
        title: find(/title|description/i),
        ...(mode === 'dci' ? { type: find(/doc type|category|^type$/i) } : {}),
        disc: find(/^discipline$|^disc$|micron.*discipline/i),
        rev: find(/^rev$|revision/i),
        status: find(/^status$/i),
        micronStatus: find(/micron status/i),
        holder: find(/hold|pending with|resp|party/i),
        updated: find(/date|updated/i),
        remarks: find(/remark|comment|note/i)
      };
    }
    return {
      label: find(/date|month|week|period/i),
      plannedCurve: find(/plan|baseline/i),
      achievedCurve: find(/actual|achieved/i),
      actName: find(/activity|description|task|phase|wbs/i),
      actWt: find(/weight|wt/i),
      actPlan: find(/plan|baseline/i),
      actAch: find(/actual|achieved|progress|complete/i)
    };
  };

  const loadSheetIntoPreview = (workbook, sheetName, mode, forcedRowIdx = null) => {
    const ws = workbook.Sheets[sheetName];
    const aoa = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    setRawRows(aoa);

    let detectedIdx = forcedRowIdx !== null ? forcedRowIdx : detectHeaderRow(aoa);
    if (forcedRowIdx === null && (mode === 'dci' || mode === 'dws' || mode === 'ds') && /master\s*log/i.test(sheetName) && aoa.length > 7) {
      detectedIdx = 7;
    }

    setHeaderRowIdx(detectedIdx);
    const hdrs = (aoa[detectedIdx] || []).map((h, i) => String(h || `Column ${i + 1}`).trim());
    setHeaders(hdrs);
    setMapping(buildAutoMapping(hdrs, mode));
  };

  const processExcelFile = (file) => {
    if (!file) return;
    setPendingFileName(file.name);
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const XLSX = await ensureXlsxLoaded();
        const workbook = XLSX.read(e.target.result, { type: 'array' });
        setWb(workbook);
        setSheetNames(workbook.SheetNames);
        const bestSheet =
          workbook.SheetNames.find((n) => {
            if (importMode === 'dws') return /dws|dwg|drawing|engg/i.test(n);
            if (importMode === 'ds') return /tds|ds|data\s*sheet/i.test(n);
            if (importMode === 'dci') return /master\s*log|dci|log/i.test(n);
            return /all\s*s\s*curve|s\s*curve|overall/i.test(n);
          }) || workbook.SheetNames[0];
        setSelectedSheet(bestSheet);
        loadSheetIntoPreview(workbook, bestSheet, importMode);
      } catch (err) {
        showToast(`Could not parse Excel file: ${err.message}`, 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const applyMappedImport = () => {
    const dataRows = rawRows.slice(headerRowIdx + 1);
    const val = (row, key) => {
      const idx = mapping[key];
      return idx !== undefined && idx >= 0 ? String(row[idx] ?? '').trim() : '';
    };

    if (importMode === 'dci' || importMode === 'dws' || importMode === 'ds') {
      const nextDws = [];
      const nextDs = [];

      dataRows.forEach((row) => {
        const docNo = val(row, 'docNo');
        const title = val(row, 'title');
        if (!docNo && !title) return;

        const docTypeRaw = val(row, 'type').toUpperCase();
        const rawDisc = val(row, 'disc');
        const status = val(row, 'status') || val(row, 'micronStatus') || 'PENDING';
        const micronStatus = val(row, 'micronStatus');
        const explicitHolder = val(row, 'holder');
        const holder = inferHolder(explicitHolder, status, micronStatus);
        const rev = val(row, 'rev') || 'R0';
        const updated = val(row, 'updated') || new Date().toISOString().slice(0, 10);
        const remarks = val(row, 'remarks') || micronStatus || '';

        const entry = {
          docNo: docNo || 'N/A',
          title: title || docNo,
          disc: normalizeDisc(rawDisc, docNo),
          rev,
          status,
          holder,
          updated,
          remarks
        };

        if (importMode === 'dws') {
          nextDws.push(entry);
        } else if (importMode === 'ds') {
          nextDs.push(entry);
        } else {
          const typeCheck = `${docTypeRaw} ${docNo}`.toUpperCase();
          if (typeCheck.includes('DS') || typeCheck.includes('TDS')) {
            nextDs.push(entry);
          } else {
            nextDws.push(entry);
          }
        }
      });

      if (!nextDws.length && !nextDs.length) {
        showToast('No valid rows found. Please check Header Row & Column Mapping.', 'error');
        return;
      }

      if (importMode === 'dws') {
        setDws(nextDws);
      } else if (importMode === 'ds') {
        setDs(nextDs);
      } else {
        setDws(nextDws);
        setDs(nextDs);
      }
      setDciFileName(pendingFileName);
      setLastUpdated(new Date().toLocaleDateString('en-IN', { day: '2-digit', month: 'short', year: 'numeric' }));
      setModalOpen(false);
      if (importMode === 'dws') {
        showToast(`Imported ${nextDws.length} DWS records from ${pendingFileName}.`);
      } else if (importMode === 'ds') {
        showToast(`Imported ${nextDs.length} TDS (DS) records from ${pendingFileName}.`);
      } else {
        showToast(`Imported ${nextDws.length} DWS & ${nextDs.length} DS records from ${pendingFileName}.`);
      }
    } else {
      const nextActivities = [];
      const nextCurve = [];
      const nextPhaseCurves = [];

      // 1. Try vertical column-mapped rows first
      dataRows.forEach((row, idx) => {
        const actName = val(row, 'actName');
        const pRaw = parseFloat(val(row, 'actPlan'));
        const aRaw = parseFloat(val(row, 'actAch'));
        const wtRaw = parseFloat(val(row, 'actWt'));

        if (actName && (!Number.isNaN(pRaw) || !Number.isNaN(aRaw) || !Number.isNaN(wtRaw))) {
          const p = Number.isNaN(pRaw) ? 0 : pRaw <= 1 && pRaw > 0 ? +(pRaw * 100).toFixed(2) : +pRaw.toFixed(2);
          const a = Number.isNaN(aRaw) ? 0 : aRaw <= 1 && aRaw > 0 ? +(aRaw * 100).toFixed(2) : +aRaw.toFixed(2);
          const wt = Number.isNaN(wtRaw) ? 0 : wtRaw <= 1 && wtRaw > 0 ? +(wtRaw * 100).toFixed(2) : +wtRaw.toFixed(2);
          nextActivities.push({
            id: `ACT-${String(idx + 1).padStart(3, '0')}`,
            wbs: selectedSheet,
            desc: actName,
            weight: wt,
            planned: p,
            achieved: a,
            status: a >= p ? 'On Track' : a >= p * 0.85 ? 'Minor Delay' : 'Behind'
          });
        }

        const lbl = val(row, 'label');
        const pc = parseFloat(val(row, 'plannedCurve'));
        const ac = parseFloat(val(row, 'achievedCurve'));
        if (lbl && (!Number.isNaN(pc) || !Number.isNaN(ac))) {
          nextCurve.push({
            label: lbl,
            planned: Number.isNaN(pc) ? 0 : pc <= 1 && pc > 0 ? +(pc * 100).toFixed(2) : +pc.toFixed(2),
            achieved: Number.isNaN(ac) ? 0 : ac <= 1 && ac > 0 ? +(ac * 100).toFixed(2) : +ac.toFixed(2)
          });
        }
      });

      // 2. Always extract individual phase S-Curves from workbook sheets
      if (wb && window.XLSX) {
        const phaseDefs = [
          { match: /engineering/i, label: 'Engineering', weight: 15, color: '#1D63ED' },
          { match: /procurement/i, label: 'Procurement (R-1)', weight: 35, color: '#4F46E5' },
          { match: /construction/i, label: 'Construction', weight: 40, color: '#D97706' },
          { match: /commissioning/i, label: 'Commissioning', weight: 10, color: '#059669' }
        ];

        phaseDefs.forEach((pd, i) => {
          const sName = wb.SheetNames.find((n) => pd.match.test(n));
          if (!sName) return;
          const aoa = window.XLSX.utils.sheet_to_json(wb.Sheets[sName], { header: 1, defval: '' });
          let planned = null;
          let actual = null;

          for (let r = 0; r < Math.min(20, aoa.length); r++) {
            const row = aoa[r] || [];
            for (let c = 0; c < row.length; c++) {
              const txt = String(row[c] || '').toLowerCase();
              if (txt.includes('planned %') || (txt.includes('planned') && txt.includes('%'))) {
                for (let k = c + 1; k < row.length; k++) {
                  const num = parseFloat(row[k]);
                  if (!Number.isNaN(num)) {
                    planned = num <= 1 ? +(num * 100).toFixed(2) : +num.toFixed(2);
                    break;
                  }
                }
              }
              if (txt.includes('actual %') || txt.includes('achieved %') || (txt.includes('actual') && txt.includes('%'))) {
                for (let k = c + 1; k < row.length; k++) {
                  const num = parseFloat(row[k]);
                  if (!Number.isNaN(num)) {
                    actual = num <= 1 ? +(num * 100).toFixed(2) : +num.toFixed(2);
                    break;
                  }
                }
              }
            }
          }

          if (planned !== null || actual !== null) {
            const p = planned ?? 0;
            const a = actual ?? 0;
            const status = a >= p ? 'On Track' : p - a < 10 ? 'Minor Delay' : 'Behind';
            const series = extractPhaseCurveSeries(aoa, p, a);

            nextPhaseCurves.push({
              id: `P-${i + 1}`,
              label: pd.label,
              weight: pd.weight,
              planned: p,
              achieved: a,
              status,
              color: pd.color,
              series
            });

            if (!nextActivities.length) {
              nextActivities.push({
                id: `P-${i + 1}`,
                wbs: pd.label,
                desc: `220/33 kV GIS SS — ${pd.label} Works`,
                weight: pd.weight,
                planned: p,
                achieved: a,
                status
              });
            }
            if (!nextCurve.length) {
              nextCurve.push({
                label: pd.label,
                planned: p,
                achieved: a
              });
            }
          }
        });
      }

      if (!nextActivities.length && !nextCurve.length && !nextPhaseCurves.length) {
        showToast('Could not parse S-Curve or Activities. Please verify Header Row & Column Mapping.', 'error');
        return;
      }

      if (nextActivities.length) setActivities(nextActivities);
      if (nextCurve.length) setScurve(nextCurve);
      if (nextPhaseCurves.length) setPhaseCurves(nextPhaseCurves);
      setScurveFileName(pendingFileName);
      setLastUpdated(new Date().toLocaleDateString('en-IN', { day: '2-digit', month: 'short', year: 'numeric' }));
      setModalOpen(false);
      showToast(`Imported ${nextPhaseCurves.length || nextActivities.length} individual phase S-Curves from ${pendingFileName}.`);
    }
  };

  // ==================== DERIVED ANALYTICS ====================
  const ovDws = useMemo(
    () => (ovDisc === 'ALL' ? dws : dws.filter((r) => r.disc === ovDisc)),
    [dws, ovDisc]
  );
  const ovDs = useMemo(
    () => (ovDisc === 'ALL' ? ds : ds.filter((r) => r.disc === ovDisc)),
    [ds, ovDisc]
  );
  const ovAll = useMemo(() => [...ovDws, ...ovDs], [ovDws, ovDs]);

  const ovKpis = useMemo(() => {
    const appDws = ovDws.filter((r) => !isPendingStatus(r.status)).length;
    const appDs = ovDs.filter((r) => !isPendingStatus(r.status)).length;
    const pendingElec = [...dws, ...ds].filter((r) => r.disc === 'E' && isPendingStatus(r.status)).length;

    const latestCurve = scurve.length ? scurve[scurve.length - 1] : null;
    const plannedPct = latestCurve ? latestCurve.planned : 0;
    const achievedPct = latestCurve ? latestCurve.achieved : 0;
    const spi = plannedPct > 0 ? (achievedPct / plannedPct).toFixed(2) : '0.00';

    const revNums = ovAll.map((r) => parseRevNumber(r.rev));
    const avgRev = revNums.length ? (revNums.reduce((a, b) => a + b, 0) / revNums.length).toFixed(1) : '0.0';
    const r2Plus = revNums.filter((n) => n >= 2).length;

    const holderCounts = {};
    ovAll.filter((r) => isPendingStatus(r.status)).forEach((r) => {
      const h = r.holder || 'Unassigned';
      holderCounts[h] = (holderCounts[h] || 0) + 1;
    });
    const sortedHolders = Object.entries(holderCounts)
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count);

    return {
      totalDws: ovDws.length,
      appDws,
      totalDs: ovDs.length,
      appDs,
      pendingElec,
      plannedPct,
      achievedPct,
      spi,
      avgRev,
      r2Plus,
      topHolder: sortedHolders[0] || null,
      holderData: sortedHolders
    };
  }, [ovDws, ovDs, ovAll, dws, ds, scurve]);

  const ovStatusChartData = useMemo(() => {
    const app = ovAll.filter((d) => !isPendingStatus(d.status)).length;
    const rev = ovAll.filter((d) => isPendingStatus(d.status) && String(d.status).toUpperCase().includes('REVIEW')).length;
    const hold = ovAll.filter(
      (d) => isPendingStatus(d.status) && (String(d.status).toUpperCase().includes('HOLD') || String(d.status).toUpperCase().includes('REJECT') || String(d.status).toUpperCase().includes('VOID'))
    ).length;
    const pend = Math.max(0, ovAll.length - app - rev - hold);
    return [
      { name: 'Approved', value: app, color: COLORS.emerald },
      { name: 'Under Review', value: rev, color: COLORS.crescon },
      { name: 'Pending', value: pend, color: COLORS.amber },
      { name: 'Hold / Rejected', value: hold, color: COLORS.rose }
    ].filter((x) => x.value > 0);
  }, [ovAll]);

  // Filtered & Sorted DWS
  const filteredDws = useMemo(() => {
    const q = (dwsSearch || globalSearch).toLowerCase();
    const list = dws.filter((r) => {
      if (dwsDisc !== 'ALL' && r.disc !== dwsDisc) return false;
      const up = String(r.status || '').toUpperCase();
      if (dwsStatus === 'PENDING_ONLY' && !isPendingStatus(r.status)) return false;
      if (dwsStatus !== 'ALL' && dwsStatus !== 'PENDING_ONLY' && !up.includes(dwsStatus)) return false;
      if (q && !`${r.docNo} ${r.title} ${r.holder} ${r.remarks}`.toLowerCase().includes(q)) return false;
      return true;
    });
    return [...list].sort((a, b) =>
      String(a[dwsSort.key] || '').localeCompare(String(b[dwsSort.key] || '')) * (dwsSort.asc ? 1 : -1)
    );
  }, [dws, dwsDisc, dwsStatus, dwsSearch, globalSearch, dwsSort]);

  const dwsHolderData = useMemo(() => {
    const map = {};
    filteredDws.filter((r) => isPendingStatus(r.status)).forEach((r) => {
      map[r.holder] = (map[r.holder] || 0) + 1;
    });
    return Object.entries(map).map(([name, count]) => ({ name, count })).sort((a, b) => b.count - a.count);
  }, [filteredDws]);

  // Filtered & Sorted DS
  const filteredDs = useMemo(() => {
    const q = (dsSearch || globalSearch).toLowerCase();
    const list = ds.filter((r) => {
      if (dsDisc !== 'ALL' && r.disc !== dsDisc) return false;
      const up = String(r.status || '').toUpperCase();
      if (dsStatus === 'PENDING_ONLY' && !isPendingStatus(r.status)) return false;
      if (dsStatus !== 'ALL' && dsStatus !== 'PENDING_ONLY' && !up.includes(dsStatus)) return false;
      if (q && !`${r.docNo} ${r.title} ${r.holder} ${r.remarks}`.toLowerCase().includes(q)) return false;
      return true;
    });
    return [...list].sort((a, b) =>
      String(a[dsSort.key] || '').localeCompare(String(b[dsSort.key] || '')) * (dsSort.asc ? 1 : -1)
    );
  }, [ds, dsDisc, dsStatus, dsSearch, globalSearch, dsSort]);

  const dsHolderData = useMemo(() => {
    const map = {};
    filteredDs.filter((r) => isPendingStatus(r.status)).forEach((r) => {
      map[r.holder] = (map[r.holder] || 0) + 1;
    });
    return Object.entries(map).map(([name, count]) => ({ name, count })).sort((a, b) => b.count - a.count);
  }, [filteredDs]);

  const filteredActivities = useMemo(() => {
    const q = (actSearch || globalSearch).toLowerCase();
    return activities.filter((a) => !q || `${a.id} ${a.wbs} ${a.desc}`.toLowerCase().includes(q));
  }, [activities, actSearch, globalSearch]);

  // Build individual phase curve cards from phaseCurves OR activities fallback
  const displayedPhaseCurves = useMemo(() => {
    if (phaseCurves.length > 0) return phaseCurves;
    return activities.map((a, idx) => ({
      id: a.id || `P-${idx + 1}`,
      label: a.wbs || a.desc,
      weight: a.weight || 0,
      planned: a.planned || 0,
      achieved: a.achieved || 0,
      status: a.status || (a.achieved >= a.planned ? 'On Track' : 'Behind'),
      color: [COLORS.crescon, COLORS.indigo, COLORS.amber, COLORS.emerald][idx % 4],
      series: [
        { label: 'Start', planned: 0, achieved: 0 },
        { label: 'Mid', planned: +((a.planned || 0) * 0.45).toFixed(2), achieved: +((a.achieved || 0) * 0.42).toFixed(2) },
        { label: 'Current', planned: a.planned || 0, achieved: a.achieved || 0 },
        { label: 'Target', planned: 100, achieved: a.achieved === 0 ? 0 : null }
      ]
    }));
  }, [phaseCurves, activities]);

  // UI Helpers
  const statusPill = (status) => {
    const s = String(status || 'Pending').toUpperCase();
    if (!isPendingStatus(status)) {
      return <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10.5px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200 whitespace-nowrap"><span className="w-1.5 h-1.5 rounded-full bg-emerald-500" />{status}</span>;
    }
    if (s.includes('REJECT') || s.includes('VOID') || s.includes('HOLD')) {
      return <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10.5px] font-semibold bg-rose-50 text-rose-700 border border-rose-200 whitespace-nowrap"><span className="w-1.5 h-1.5 rounded-full bg-rose-500" />{status}</span>;
    }
    if (s.includes('REVIEW')) {
      return <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10.5px] font-semibold bg-blue-50 text-blue-700 border border-blue-200 whitespace-nowrap"><span className="w-1.5 h-1.5 rounded-full bg-blue-500" />{status}</span>;
    }
    return <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10.5px] font-semibold bg-amber-50 text-amber-800 border border-amber-200 whitespace-nowrap"><span className="w-1.5 h-1.5 rounded-full bg-amber-500" />{status}</span>;
  };

  const discBadge = (d) => {
    if (d === 'E') return <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-800 border border-amber-300 font-bold text-[10.5px]">E</span>;
    if (d === 'CSA') return <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 border border-slate-300 font-bold text-[10.5px]">CSA</span>;
    if (d === 'ELV') return <span className="px-2 py-0.5 rounded bg-indigo-50 text-indigo-700 border border-indigo-200 font-bold text-[10.5px]">ELV</span>;
    if (d === 'M') return <span className="px-2 py-0.5 rounded bg-cyan-50 text-cyan-700 border border-cyan-200 font-bold text-[10.5px]">M</span>;
    return <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-600 border border-slate-200 font-bold text-[10.5px]">{d}</span>;
  };

  const jumpToElectricalPending = () => {
    setDwsDisc('E');
    setDwsStatus('PENDING_ONLY');
    setActiveView('engineering');
  };

  const navItems = [
    { id: 'overview', label: 'Executive Overview', icon: LayoutDashboard },
    { id: 'engineering', label: 'Engineering (DWS)', icon: DraftingCompass, count: dws.length },
    { id: 'tds', label: 'TDS (DS)', icon: FileCheck2, count: ds.length },
    { id: 'planning', label: 'Planned Activities (S-Curve)', icon: TrendingUp }
  ];

  return (
    <div className="min-h-screen flex bg-[#F4F6F9] text-slate-900 font-sans antialiased">
      <style>{`
        .tabular-nums { font-variant-numeric: tabular-nums; }
        @media print {
          aside, header .no-print, .no-print { display: none !important; }
          main { margin-left: 0 !important; padding: 0 !important; }
          body { background: #FFFFFF !important; }
        }
      `}</style>

      {/* ==================== LEFT SIDEBAR (#0B192C) ==================== */}
      <aside
        className={`fixed inset-y-0 left-0 z-40 w-64 bg-[#0B192C] text-white flex flex-col justify-between transition-transform duration-200 lg:translate-x-0 border-r border-slate-800 ${
          sidebarOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        <div>
          <div className="px-5 py-5 border-b border-slate-800/80 flex items-center justify-between">
            <div className="flex items-center gap-3 min-w-0">
              <div className="w-9 h-9 rounded-lg bg-gradient-to-br from-blue-500 to-blue-700 flex items-center justify-center shadow-lg shrink-0">
                <Zap className="w-5 h-5 text-white" />
              </div>
              <div className="min-w-0">
                <div className="text-sm font-bold tracking-tight leading-none">CRESCON PROJECTS</div>
                <div className="text-[10.5px] text-slate-400 mt-1 truncate">220/33 kV GIS &bull; Micron / JLL</div>
              </div>
            </div>
            <button onClick={() => setSidebarOpen(false)} className="lg:hidden text-slate-400 hover:text-white">
              <X className="w-5 h-5" />
            </button>
          </div>

          <nav className="p-3 space-y-1">
            <div className="px-3 pt-2 pb-1.5 text-[10px] font-semibold uppercase tracking-wider text-slate-500">
              Project Control
            </div>
            {navItems.map((item) => {
              const Icon = item.icon;
              const isActive = activeView === item.id;
              return (
                <button
                  key={item.id}
                  onClick={() => {
                    setActiveView(item.id);
                    setSidebarOpen(false);
                  }}
                  className={`w-full flex items-center gap-3 px-3.5 py-2.5 rounded-xl text-sm font-medium transition ${
                    isActive
                      ? 'bg-[#1D63ED] text-white shadow-lg shadow-blue-900/30'
                      : 'text-slate-400 hover:bg-[#132743] hover:text-white'
                  }`}
                >
                  <Icon className="w-4 h-4 shrink-0" />
                  <span className="flex-1 text-left truncate">{item.label}</span>
                  {item.count !== undefined && (
                    <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-slate-800 text-slate-300 tabular-nums">
                      {item.count}
                    </span>
                  )}
                </button>
              );
            })}

            <div className="px-3 pt-5 pb-1.5 text-[10px] font-semibold uppercase tracking-wider text-slate-500">
              Data Management
            </div>
            <button
              onClick={() => {
                setActiveView('import');
                setSidebarOpen(false);
              }}
              className={`w-full flex items-center gap-3 px-3.5 py-2.5 rounded-xl text-sm font-medium transition ${
                activeView === 'import'
                  ? 'bg-[#1D63ED] text-white shadow-lg shadow-blue-900/30'
                  : 'text-slate-400 hover:bg-[#132743] hover:text-white'
              }`}
            >
              <UploadCloud className="w-4 h-4 shrink-0" />
              <span>Data Import &amp; Mapping</span>
            </button>
          </nav>
        </div>

        <div className="p-4 border-t border-slate-800/80">
          <div className="bg-slate-900/90 border border-slate-800 rounded-xl p-3">
            <div className="flex items-center gap-2 text-[11px] font-semibold">
              <span className={`w-2 h-2 rounded-full ${hasAnyData ? 'bg-emerald-400' : 'bg-slate-500'}`} />
              <span className={hasAnyData ? 'text-emerald-300' : 'text-slate-300'}>
                {hasAnyData ? 'Live Workbook Loaded' : 'Awaiting Upload'}
              </span>
            </div>
            <p className="text-[10px] text-slate-400 mt-1.5 leading-relaxed">
              Planning Dept &bull; Dhiviyaprasath A<br />
              <a href="https://www.cresconprojects.com" target="_blank" rel="noreferrer" className="text-blue-400 hover:underline">
                www.cresconprojects.com
              </a>
            </p>
          </div>
        </div>
      </aside>

      {sidebarOpen && (
        <div
          onClick={() => setSidebarOpen(false)}
          className="fixed inset-0 bg-slate-900/50 z-30 lg:hidden"
        />
      )}

      {/* ==================== MAIN WORKSPACE ==================== */}
      <div className="flex-1 lg:ml-64 flex flex-col min-w-0">
        <header className="sticky top-0 z-20 bg-white/95 backdrop-blur border-b border-slate-200 px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <button
              onClick={() => setSidebarOpen(true)}
              className="lg:hidden p-2 rounded-lg text-slate-600 hover:bg-slate-100"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="min-w-0">
              <h1 className="text-base sm:text-lg font-bold text-slate-900 truncate leading-tight">
                {activeView === 'overview' && 'Executive Overview'}
                {activeView === 'engineering' && 'Engineering Drawings (DWS)'}
                {activeView === 'tds' && 'Technical Data Sheets (TDS / DS)'}
                {activeView === 'planning' && 'Planned Activities & Individual S-Curves'}
                {activeView === 'import' && 'Data Import & Column Mapping'}
              </h1>
              <div className="flex items-center gap-2 text-[11px] text-slate-500 mt-0.5">
                {hasAnyData ? (
                  <span className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-full font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200">
                    <span className="w-1.5 h-1.5 rounded-full bg-emerald-500" /> Live Data Loaded
                    {lastUpdated ? ` • ${lastUpdated}` : ''}
                  </span>
                ) : (
                  <span className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-full font-semibold bg-slate-100 text-slate-600 border border-slate-200">
                    <span className="w-1.5 h-1.5 rounded-full bg-slate-400" /> No Workbooks Loaded
                  </span>
                )}
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2.5 shrink-0 no-print">
            <div className="relative hidden md:block w-56">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={globalSearch}
                onChange={(e) => setGlobalSearch(e.target.value)}
                placeholder="Quick search docs..."
                className="w-full pl-9 pr-3 py-1.5 text-xs bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-[#1D63ED]"
              />
            </div>
            <button
              onClick={() => window.print()}
              className="hidden sm:inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg shadow-sm transition"
            >
              <Printer className="w-3.5 h-3.5" /> Print / PDF
            </button>
            <button
              onClick={() => openImportModal('dci')}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-[#1D63ED] hover:bg-blue-700 rounded-lg shadow-sm transition"
            >
              <UploadCloud className="w-4 h-4" /> Import Excel
            </button>
          </div>
        </header>

        <main className="flex-1 p-4 sm:p-6 lg:p-8 max-w-[1600px] w-full mx-auto space-y-6">
          {/* ==================== EMPTY STATE ==================== */}
          {!hasAnyData && activeView !== 'import' && (
            <div className="bg-white rounded-2xl border border-slate-200 shadow-sm p-8 sm:p-12 text-center max-w-4xl mx-auto">
              <div className="w-16 h-16 rounded-2xl bg-blue-50 text-[#1D63ED] flex items-center justify-center mx-auto mb-5">
                <FolderOpen className="w-8 h-8" />
              </div>
              <h2 className="text-xl font-bold text-slate-900">No Project Data Loaded Yet</h2>
              <p className="text-sm text-slate-500 mt-2 max-w-xl mx-auto">
                This dashboard contains <strong>zero demo data</strong>. Upload your official Excel workbooks below to populate Engineering Drawings (DWS), Technical Data Sheets (DS), Electrical pending trackers, and individual Engineering / Procurement / Construction / Commissioning S-Curves.
              </p>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-5 mt-8 text-left">
                <button
                  onClick={() => openImportModal('dci')}
                  className="group p-6 rounded-2xl border-2 border-dashed border-slate-300 hover:border-[#1D63ED] hover:bg-blue-50/40 transition text-left"
                >
                  <div className="flex items-center justify-between mb-3">
                    <span className="p-2.5 rounded-xl bg-blue-100 text-[#1D63ED]">
                      <FileSpreadsheet className="w-6 h-6" />
                    </span>
                    <ArrowRight className="w-5 h-5 text-slate-400 group-hover:text-[#1D63ED] transition" />
                  </div>
                  <div className="text-sm font-bold text-slate-900">1. Upload DCI STATUS.xlsx</div>
                  <p className="text-xs text-slate-500 mt-1">
                    Auto-detects sheet <code className="bg-slate-100 px-1 rounded">MASTER LOG </code> and Header Row <code className="bg-slate-100 px-1 rounded">8</code>. Separates <strong>DWS</strong> (Drawings) &amp; <strong>DS</strong> (TDS).
                  </p>
                </button>

                <button
                  onClick={() => openImportModal('scurve')}
                  className="group p-6 rounded-2xl border-2 border-dashed border-slate-300 hover:border-emerald-500 hover:bg-emerald-50/40 transition text-left"
                >
                  <div className="flex items-center justify-between mb-3">
                    <span className="p-2.5 rounded-xl bg-emerald-100 text-emerald-700">
                      <TrendingUp className="w-6 h-6" />
                    </span>
                    <ArrowRight className="w-5 h-5 text-slate-400 group-hover:text-emerald-600 transition" />
                  </div>
                  <div className="text-sm font-bold text-slate-900">2. Upload Overall S-Curve .xlsx</div>
                  <p className="text-xs text-slate-500 mt-1">
                    Automatically plots separate S-Curves for <strong>Engineering</strong>, <strong>Procurement (R-1)</strong>, <strong>Construction</strong> &amp; <strong>Commissioning</strong>.
                  </p>
                </button>
              </div>
            </div>
          )}

          {/* ==================== 1. EXECUTIVE OVERVIEW ==================== */}
          {activeView === 'overview' && hasAnyData && (
            <div className="space-y-6">
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 gap-4">
                <div onClick={() => setActiveView('engineering')} className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm hover:border-blue-400 transition cursor-pointer">
                  <div className="flex items-center justify-between text-xs font-medium text-slate-500">
                    <span>Engg Drawings (DWS)</span>
                    <DraftingCompass className="w-4 h-4 text-[#1D63ED]" />
                  </div>
                  <div className="mt-2 flex items-baseline gap-2 tabular-nums">
                    <span className="text-2xl font-bold text-slate-900">{ovKpis.totalDws}</span>
                    <span className="text-xs font-semibold text-emerald-600">{ovKpis.appDws} Appr</span>
                  </div>
                  <div className="mt-2 h-1.5 bg-slate-100 rounded-full overflow-hidden">
                    <div className="h-full bg-emerald-500 rounded-full" style={{ width: `${ovKpis.totalDws ? (ovKpis.appDws / ovKpis.totalDws) * 100 : 0}%` }} />
                  </div>
                </div>

                <div onClick={() => setActiveView('tds')} className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm hover:border-indigo-400 transition cursor-pointer">
                  <div className="flex items-center justify-between text-xs font-medium text-slate-500">
                    <span>Total TDS (DS)</span>
                    <FileCheck2 className="w-4 h-4 text-indigo-600" />
                  </div>
                  <div className="mt-2 flex items-baseline gap-2 tabular-nums">
                    <span className="text-2xl font-bold text-slate-900">{ovKpis.totalDs}</span>
                    <span className="text-xs font-semibold text-emerald-600">{ovKpis.appDs} Appr</span>
                  </div>
                  <div className="mt-2 h-1.5 bg-slate-100 rounded-full overflow-hidden">
                    <div className="h-full bg-indigo-500 rounded-full" style={{ width: `${ovKpis.totalDs ? (ovKpis.appDs / ovKpis.totalDs) * 100 : 0}%` }} />
                  </div>
                </div>

                <div onClick={jumpToElectricalPending} className="bg-amber-50/80 rounded-xl border-2 border-amber-300 p-4 shadow-sm hover:border-amber-500 transition cursor-pointer">
                  <div className="flex items-center justify-between text-xs font-bold text-amber-900">
                    <span>Pending Electrical (E)</span>
                    <Zap className="w-4 h-4 text-amber-700" />
                  </div>
                  <div className="mt-2 text-2xl font-extrabold text-amber-700 tabular-nums">{ovKpis.pendingElec}</div>
                  <div className="mt-1 text-[11px] font-semibold text-amber-800">Click to inspect holders &rarr;</div>
                </div>

                <div onClick={() => setActiveView('planning')} className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm hover:border-emerald-400 transition cursor-pointer">
                  <div className="flex items-center justify-between text-xs font-medium text-slate-500">
                    <span>Achieved / Planned</span>
                    <TrendingUp className="w-4 h-4 text-emerald-600" />
                  </div>
                  <div className="mt-2 flex items-baseline gap-1.5 tabular-nums">
                    <span className="text-2xl font-bold text-emerald-600">{ovKpis.achievedPct}%</span>
                    <span className="text-xs text-slate-400">/ {ovKpis.plannedPct}%</span>
                  </div>
                  <div className={`mt-1 text-[11px] font-semibold tabular-nums ${Number(ovKpis.spi) >= 1 ? 'text-emerald-600' : 'text-rose-600'}`}>
                    SPI: {ovKpis.spi}
                  </div>
                </div>

                <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
                  <div className="flex items-center justify-between text-xs font-medium text-slate-500">
                    <span>Avg. Revisions</span>
                    <GitBranch className="w-4 h-4 text-slate-500" />
                  </div>
                  <div className="mt-2 text-2xl font-bold text-slate-900 tabular-nums">R{ovKpis.avgRev}</div>
                  <div className="mt-1 text-[11px] text-slate-500 tabular-nums">
                    <strong>{ovKpis.r2Plus}</strong> items at R2+
                  </div>
                </div>

                <div className="bg-white rounded-xl border border-rose-200 p-4 shadow-sm">
                  <div className="flex items-center justify-between text-xs font-semibold text-rose-700">
                    <span>Primary Bottleneck</span>
                    <Clock className="w-4 h-4 text-rose-600" />
                  </div>
                  <div className="mt-2 text-base font-bold text-slate-900 truncate">
                    {ovKpis.topHolder ? ovKpis.topHolder.name : '—'}
                  </div>
                  <div className="mt-1 text-[11px] font-semibold text-rose-600 tabular-nums">
                    {ovKpis.topHolder ? `${ovKpis.topHolder.count} pending docs` : 'No pending items'}
                  </div>
                </div>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 p-3.5 flex flex-wrap items-center gap-2 shadow-sm no-print">
                <span className="text-xs font-semibold text-slate-600 mr-1">Filter Discipline:</span>
                {DISCIPLINES.map((d) => {
                  const active = ovDisc === d.code;
                  return (
                    <button
                      key={d.code}
                      onClick={() => setOvDisc(d.code)}
                      className={`px-3 py-1.5 rounded-lg text-xs font-semibold border transition ${
                        active
                          ? d.highlight
                            ? 'bg-amber-500 text-white border-amber-600 shadow-sm'
                            : 'bg-[#0B192C] text-white border-[#0B192C]'
                          : d.highlight
                            ? 'bg-amber-50 text-amber-800 border-amber-300 hover:bg-amber-100'
                            : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                      }`}
                    >
                      {d.highlight ? '⚡ ' : ''}{d.label}
                    </button>
                  );
                })}
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
                <div className="lg:col-span-2 bg-white rounded-xl border border-slate-200 shadow-sm p-5">
                  <div className="flex items-center justify-between mb-4">
                    <div>
                      <h2 className="text-sm font-bold text-slate-900">Overall S-Curve — Cumulative Progress</h2>
                      <p className="text-xs text-slate-500">Baseline Planned % vs Actual Achieved %</p>
                    </div>
                    <button onClick={() => setActiveView('planning')} className="text-xs font-semibold text-[#1D63ED] hover:underline no-print">
                      View Individual Phase S-Curves &rarr;
                    </button>
                  </div>
                  {scurve.length > 0 ? (
                    <div className="h-64 w-full">
                      <ResponsiveContainer width="100%" height="100%">
                        <AreaChart data={scurve}>
                          <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" />
                          <XAxis dataKey="label" tick={{ fontSize: 11 }} />
                          <YAxis domain={[0, 100]} tickFormatter={(v) => `${v}%`} tick={{ fontSize: 11 }} />
                          <Tooltip formatter={(v) => `${v}%`} />
                          <Legend />
                          <Area type="monotone" dataKey="planned" name="Planned %" stroke={COLORS.crescon} fill="rgba(29,99,237,0.08)" strokeWidth={2.5} />
                          <Area type="monotone" dataKey="achieved" name="Achieved %" stroke={COLORS.emerald} fill="rgba(5,150,105,0.1)" strokeWidth={2.5} />
                        </AreaChart>
                      </ResponsiveContainer>
                    </div>
                  ) : (
                    <div className="h-64 flex flex-col items-center justify-center text-xs text-slate-400 border border-dashed border-slate-200 rounded-xl">
                      <TrendingUp className="w-6 h-6 mb-2 text-slate-300" />
                      <span>Upload S-Curve Excel to plot cumulative progress.</span>
                      <button onClick={() => openImportModal('scurve')} className="mt-2 text-[#1D63ED] font-semibold hover:underline">Import S-Curve &rarr;</button>
                    </div>
                  )}
                </div>

                <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
                  <div className="mb-4">
                    <h2 className="text-sm font-bold text-slate-900">DCI Status Distribution</h2>
                    <p className="text-xs text-slate-500">Discipline: {ovDisc}</p>
                  </div>
                  {ovStatusChartData.length > 0 ? (
                    <div className="h-64 w-full">
                      <ResponsiveContainer width="100%" height="100%">
                        <PieChart>
                          <Pie data={ovStatusChartData} dataKey="value" nameKey="name" innerRadius={55} outerRadius={85} paddingAngle={2}>
                            {ovStatusChartData.map((entry, idx) => (
                              <Cell key={idx} fill={entry.color} />
                            ))}
                          </Pie>
                          <Tooltip />
                          <Legend />
                        </PieChart>
                      </ResponsiveContainer>
                    </div>
                  ) : (
                    <div className="h-64 flex items-center justify-center text-xs text-slate-400 border border-dashed border-slate-200 rounded-xl">
                      No DCI rows for selected filter.
                    </div>
                  )}
                </div>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
                <h2 className="text-sm font-bold text-slate-900 mb-1">Pending Deliverables by Holding Party</h2>
                <p className="text-xs text-slate-500 mb-4">Shows exact open counts held by Client, Crescon, or Vendor</p>
                {ovKpis.holderData.length > 0 ? (
                  <div className="h-56 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={ovKpis.holderData} layout="vertical" margin={{ left: 30 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" />
                        <XAxis type="number" allowDecimals={false} tick={{ fontSize: 11 }} />
                        <YAxis type="category" dataKey="name" width={140} tick={{ fontSize: 11 }} />
                        <Tooltip />
                        <Bar dataKey="count" name="Pending Count" fill={COLORS.amber} radius={[0, 6, 6, 0]} />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                ) : (
                  <div className="h-40 flex items-center justify-center text-xs text-slate-400">No pending items found.</div>
                )}
              </div>
            </div>
          )}

          {/* ==================== 2. ENGINEERING (DWS) ==================== */}
          {activeView === 'engineering' && hasDciData && (
            <div className="space-y-5">
              <div
                onClick={() => openImportModal('dws')}
                className="no-print border border-dashed border-slate-300 bg-white hover:border-[#1D63ED] rounded-xl px-4 py-3 flex flex-wrap items-center justify-between gap-2 cursor-pointer transition"
              >
                <div className="flex items-center gap-2.5 text-xs text-slate-600">
                  <span className="p-1.5 rounded-lg bg-blue-50 text-[#1D63ED]">
                    <FileSpreadsheet className="w-4 h-4" />
                  </span>
                  <span>
                    <strong>Quick Import (DWS Only):</strong> Upload your <code className="bg-slate-100 px-1 rounded">DWS / Drawings .xlsx</code> to update Engineering Drawings without touching TDS.
                  </span>
                </div>
                <span className="text-xs font-semibold text-[#1D63ED]">Import DWS Excel &rarr;</span>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-4 space-y-3 no-print">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="text-xs font-semibold text-slate-500 mr-1">Discipline:</span>
                    {DISCIPLINES.map((d) => {
                      const active = dwsDisc === d.code;
                      return (
                        <button
                          key={d.code}
                          onClick={() => setDwsDisc(d.code)}
                          className={`px-3 py-1.5 rounded-lg text-xs font-semibold border transition ${
                            active
                              ? d.highlight
                                ? 'bg-amber-500 text-white border-amber-600'
                                : 'bg-[#0B192C] text-white border-[#0B192C]'
                              : d.highlight
                                ? 'bg-amber-50 text-amber-800 border-amber-300 hover:bg-amber-100'
                                : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                          }`}
                        >
                          {d.highlight ? '⚡ ' : ''}{d.label}
                        </button>
                      );
                    })}
                  </div>
                  <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto">
                    <input
                      value={dwsSearch}
                      onChange={(e) => setDwsSearch(e.target.value)}
                      placeholder="Search drawing, no, holder..."
                      className="flex-1 sm:w-52 px-3 py-1.5 text-xs bg-slate-50 border border-slate-200 rounded-lg focus:outline-none"
                    />
                    <select
                      value={dwsStatus}
                      onChange={(e) => setDwsStatus(e.target.value)}
                      className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-lg"
                    >
                      <option value="ALL">All Statuses</option>
                      <option value="PENDING_ONLY">Pending / Open Only</option>
                      <option value="APPROVED">Approved</option>
                      <option value="REVIEW">Under Review</option>
                      <option value="PENDING">Pending</option>
                      <option value="HOLD">Hold / Rejected</option>
                    </select>
                    <button
                      onClick={() =>
                        downloadCSV(
                          'Crescon_Engineering_DWS.csv',
                          ['Drawing No', 'Title', 'Disc', 'Rev', 'Status', 'Holding By', 'Updated', 'Remarks'],
                          filteredDws.map((r) => [r.docNo, r.title, r.disc, r.rev, r.status, r.holder, r.updated, r.remarks])
                        )
                      }
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-white border border-slate-300 hover:bg-slate-50 rounded-lg"
                    >
                      <Download className="w-3.5 h-3.5" /> CSV
                    </button>
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
                <div className="lg:col-span-2 bg-white rounded-xl border border-slate-200 shadow-sm p-5">
                  <h2 className="text-sm font-bold text-slate-900 mb-3">Pending Drawings by Holder ({dwsDisc})</h2>
                  <div className="h-48 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={dwsHolderData} layout="vertical" margin={{ left: 30 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" />
                        <XAxis type="number" allowDecimals={false} tick={{ fontSize: 11 }} />
                        <YAxis type="category" dataKey="name" width={140} tick={{ fontSize: 11 }} />
                        <Tooltip />
                        <Bar dataKey="count" fill={dwsDisc === 'E' ? COLORS.amber : COLORS.crescon} radius={[0, 6, 6, 0]} />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5 space-y-3">
                  <h2 className="text-sm font-bold text-slate-900">Filtered Summary</h2>
                  <div className="flex justify-between p-2.5 rounded-lg bg-slate-50 text-xs">
                    <span className="text-slate-600 font-medium">Total Showing</span>
                    <span className="font-bold tabular-nums">{filteredDws.length}</span>
                  </div>
                  <div className="flex justify-between p-2.5 rounded-lg bg-emerald-50 text-xs">
                    <span className="text-emerald-700 font-medium">Approved</span>
                    <span className="font-bold text-emerald-700 tabular-nums">
                      {filteredDws.filter((r) => !isPendingStatus(r.status)).length}
                    </span>
                  </div>
                  <div className="flex justify-between p-2.5 rounded-lg bg-amber-50 text-xs">
                    <span className="text-amber-800 font-medium">Pending / Open</span>
                    <span className="font-bold text-amber-700 tabular-nums">
                      {filteredDws.filter((r) => isPendingStatus(r.status)).length}
                    </span>
                  </div>
                </div>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead className="bg-slate-50 border-b border-slate-200 text-[11px] uppercase tracking-wider text-slate-500 font-semibold">
                      <tr>
                        {[
                          { key: 'docNo', label: 'Drawing No.' },
                          { key: 'title', label: 'Title / Description' },
                          { key: 'disc', label: 'Disc.' },
                          { key: 'rev', label: 'Rev' },
                          { key: 'status', label: 'Status' },
                          { key: 'holder', label: 'Holding By' },
                          { key: 'updated', label: 'Updated' }
                        ].map((col) => (
                          <th
                            key={col.key}
                            onClick={() =>
                              setDwsSort((s) => ({ key: col.key, asc: s.key === col.key ? !s.asc : true }))
                            }
                            className="py-3 px-4 cursor-pointer hover:text-slate-900 whitespace-nowrap"
                          >
                            <span className="inline-flex items-center gap-1">
                              {col.label} <ArrowUpDown className="w-3 h-3" />
                            </span>
                          </th>
                        ))}
                        <th className="py-3 px-4">Remarks</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {filteredDws.map((r, i) => (
                        <tr key={i} className="hover:bg-slate-50 transition">
                          <td className="py-3 px-4 font-mono text-[11px] font-semibold text-slate-800 whitespace-nowrap">{r.docNo}</td>
                          <td className="py-3 px-4 font-medium text-slate-900 min-w-[220px]">{r.title}</td>
                          <td className="py-3 px-4">{discBadge(r.disc)}</td>
                          <td className="py-3 px-4 font-bold tabular-nums">{r.rev}</td>
                          <td className="py-3 px-4">{statusPill(r.status)}</td>
                          <td className="py-3 px-4 font-semibold text-slate-800 whitespace-nowrap">{r.holder}</td>
                          <td className="py-3 px-4 text-slate-500 tabular-nums whitespace-nowrap">{r.updated}</td>
                          <td className="py-3 px-4 text-slate-500">{r.remarks}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* ==================== 3. TDS (DS) ==================== */}
          {activeView === 'tds' && hasDciData && (
            <div className="space-y-5">
              <div
                onClick={() => openImportModal('ds')}
                className="no-print border border-dashed border-slate-300 bg-white hover:border-indigo-500 rounded-xl px-4 py-3 flex flex-wrap items-center justify-between gap-2 cursor-pointer transition"
              >
                <div className="flex items-center gap-2.5 text-xs text-slate-600">
                  <span className="p-1.5 rounded-lg bg-indigo-50 text-indigo-600">
                    <FileCheck2 className="w-4 h-4" />
                  </span>
                  <span>
                    <strong>Quick Import (TDS Only):</strong> Upload your <code className="bg-slate-100 px-1 rounded">TDS / DS .xlsx</code> to update Technical Data Sheets independently.
                  </span>
                </div>
                <span className="text-xs font-semibold text-indigo-600">Import TDS Excel &rarr;</span>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-4 no-print">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="text-xs font-semibold text-slate-500 mr-1">Discipline:</span>
                    {DISCIPLINES.map((d) => {
                      const active = dsDisc === d.code;
                      return (
                        <button
                          key={d.code}
                          onClick={() => setDsDisc(d.code)}
                          className={`px-3 py-1.5 rounded-lg text-xs font-semibold border transition ${
                            active
                              ? d.highlight
                                ? 'bg-amber-500 text-white border-amber-600'
                                : 'bg-[#0B192C] text-white border-[#0B192C]'
                              : d.highlight
                                ? 'bg-amber-50 text-amber-800 border-amber-300 hover:bg-amber-100'
                                : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                          }`}
                        >
                          {d.highlight ? '⚡ ' : ''}{d.label}
                        </button>
                      );
                    })}
                  </div>
                  <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto">
                    <input
                      value={dsSearch}
                      onChange={(e) => setDsSearch(e.target.value)}
                      placeholder="Search DS no, equipment, holder..."
                      className="flex-1 sm:w-52 px-3 py-1.5 text-xs bg-slate-50 border border-slate-200 rounded-lg focus:outline-none"
                    />
                    <select
                      value={dsStatus}
                      onChange={(e) => setDsStatus(e.target.value)}
                      className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-lg"
                    >
                      <option value="ALL">All Statuses</option>
                      <option value="PENDING_ONLY">Pending / Open Only</option>
                      <option value="APPROVED">Approved</option>
                      <option value="REVIEW">Under Review</option>
                      <option value="PENDING">Pending</option>
                      <option value="HOLD">Hold / Rejected</option>
                    </select>
                    <button
                      onClick={() =>
                        downloadCSV(
                          'Crescon_TDS_DS.csv',
                          ['DS No', 'Title', 'Disc', 'Rev', 'Status', 'Holding By', 'Updated', 'Remarks'],
                          filteredDs.map((r) => [r.docNo, r.title, r.disc, r.rev, r.status, r.holder, r.updated, r.remarks])
                        )
                      }
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-white border border-slate-300 hover:bg-slate-50 rounded-lg"
                    >
                      <Download className="w-3.5 h-3.5" /> CSV
                    </button>
                  </div>
                </div>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
                <h2 className="text-sm font-bold text-slate-900 mb-3">Pending TDS (DS) by Holder ({dsDisc})</h2>
                <div className="h-48 w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={dsHolderData} layout="vertical" margin={{ left: 30 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" />
                      <XAxis type="number" allowDecimals={false} tick={{ fontSize: 11 }} />
                      <YAxis type="category" dataKey="name" width={140} tick={{ fontSize: 11 }} />
                      <Tooltip />
                      <Bar dataKey="count" fill={dsDisc === 'E' ? COLORS.amber : COLORS.indigo} radius={[0, 6, 6, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead className="bg-slate-50 border-b border-slate-200 text-[11px] uppercase tracking-wider text-slate-500 font-semibold">
                      <tr>
                        {[
                          { key: 'docNo', label: 'DS No.' },
                          { key: 'title', label: 'Equipment / TDS Title' },
                          { key: 'disc', label: 'Disc.' },
                          { key: 'rev', label: 'Rev' },
                          { key: 'status', label: 'Status' },
                          { key: 'holder', label: 'Holding By' },
                          { key: 'updated', label: 'Updated' }
                        ].map((col) => (
                          <th
                            key={col.key}
                            onClick={() =>
                              setDsSort((s) => ({ key: col.key, asc: s.key === col.key ? !s.asc : true }))
                            }
                            className="py-3 px-4 cursor-pointer hover:text-slate-900 whitespace-nowrap"
                          >
                            <span className="inline-flex items-center gap-1">
                              {col.label} <ArrowUpDown className="w-3 h-3" />
                            </span>
                          </th>
                        ))}
                        <th className="py-3 px-4">Remarks</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {filteredDs.map((r, i) => (
                        <tr key={i} className="hover:bg-slate-50 transition">
                          <td className="py-3 px-4 font-mono text-[11px] font-semibold text-slate-800 whitespace-nowrap">{r.docNo}</td>
                          <td className="py-3 px-4 font-medium text-slate-900 min-w-[220px]">{r.title}</td>
                          <td className="py-3 px-4">{discBadge(r.disc)}</td>
                          <td className="py-3 px-4 font-bold tabular-nums">{r.rev}</td>
                          <td className="py-3 px-4">{statusPill(r.status)}</td>
                          <td className="py-3 px-4 font-semibold text-slate-800 whitespace-nowrap">{r.holder}</td>
                          <td className="py-3 px-4 text-slate-500 tabular-nums whitespace-nowrap">{r.updated}</td>
                          <td className="py-3 px-4 text-slate-500">{r.remarks}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Weekly & Monthly Execution Plan */}
              <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="p-5 border-b border-slate-100 flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-sm font-bold text-slate-900">Weekly &amp; Monthly Execution Plan</h2>
                    <p className="text-xs text-slate-500">Rolling lookahead schedule — 220/33 kV GIS Substation</p>
                  </div>
                  <div className="flex items-center gap-2 no-print">
                    <button
                      onClick={() => setPlanTab('weekly')}
                      className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold transition ${
                        planTab === 'weekly'
                          ? 'bg-[#0B192C] text-white'
                          : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                      }`}
                    >
                      Weekly Plan
                    </button>
                    <button
                      onClick={() => setPlanTab('monthly')}
                      className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold transition ${
                        planTab === 'monthly'
                          ? 'bg-[#0B192C] text-white'
                          : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                      }`}
                    >
                      Monthly Plan
                    </button>
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead className="bg-slate-50 border-b border-slate-200 text-[11px] uppercase tracking-wider text-slate-500 font-semibold">
                      <tr>
                        <th className="py-3 px-4">Period</th>
                        <th className="py-3 px-4">Activity / Deliverable</th>
                        <th className="py-3 px-3 text-center">Disc.</th>
                        <th className="py-3 px-3 text-right">Target %</th>
                        <th className="py-3 px-3 text-right">Actual %</th>
                        <th className="py-3 px-4 w-36">Progress</th>
                        <th className="py-3 px-4">Owner</th>
                        <th className="py-3 px-4">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {(planTab === 'weekly'
                        ? [
                            { period: 'Week 1 (14–20 Dec)', activity: 'Resubmit pending Electrical (E) L1M Cable Tray & Busduct drawings', disc: 'E', target: 100, actual: 65, owner: 'Crescon (CPS)', status: 'In Progress' },
                            { period: 'Week 1 (14–20 Dec)', activity: 'Close 33 kV VCB Switchgear TDS review comments with Micron / JLL', disc: 'E', target: 100, actual: 80, owner: 'Micron (Client)', status: 'In Review' },
                            { period: 'Week 2 (21–27 Dec)', activity: 'GIS Building structural steel & roof truss erection completion', disc: 'CSA', target: 75, actual: 48, owner: 'Civil Team', status: 'Behind' },
                            { period: 'Week 2 (21–27 Dec)', activity: '220 kV CT/PT/CVT & LA TDS resubmission for client approval', disc: 'E', target: 100, actual: 50, owner: 'Crescon (CPS)', status: 'In Progress' },
                            { period: 'Week 3 (28 Dec–03 Jan)', activity: 'External cable trench excavation & precast cover casting', disc: 'CSA', target: 60, actual: 30, owner: 'Civil Team', status: 'In Progress' },
                            { period: 'Week 4 (04–10 Jan)', activity: 'NIFPS Fire Protection piping layout final IFC release', disc: 'F', target: 100, actual: 20, owner: 'Micron (Client)', status: 'Pending' }
                          ]
                        : [
                            { period: 'Dec 2026', activity: 'Close all pending Electrical DWS & TDS approvals', disc: 'E', target: 100, actual: 74.7, owner: 'Crescon / Micron', status: 'In Progress' },
                            { period: 'Dec 2026', activity: 'Complete Power Transformer foundation & oil pit civil works', disc: 'CSA', target: 90, actual: 62, owner: 'Civil Team', status: 'Minor Delay' },
                            { period: 'Jan 2027', activity: '220 kV GIS Hall EOT crane commissioning & hall handover', disc: 'M', target: 100, actual: 15, owner: 'Mech Team', status: 'Planned' },
                            { period: 'Jan 2027', activity: '33 kV Switchgear panel delivery & base frame alignment', disc: 'E', target: 85, actual: 10, owner: 'Procurement', status: 'Planned' },
                            { period: 'Feb 2027', activity: 'SCADA / SAS architecture cabling & IED relay installation', disc: 'ELV', target: 70, actual: 0, owner: 'C&I Team', status: 'Upcoming' },
                            { period: 'Mar 2027', activity: 'Pre-commissioning HV testing & 220/33 kV energization readiness', disc: 'E', target: 50, actual: 0, owner: 'Testing Team', status: 'Upcoming' }
                          ]
                      ).map((r, i) => (
                        <tr key={i} className="hover:bg-slate-50 transition">
                          <td className="py-3 px-4 font-semibold text-slate-800 whitespace-nowrap">{r.period}</td>
                          <td className="py-3 px-4 text-slate-700">{r.activity}</td>
                          <td className="py-3 px-3 text-center">{discBadge(r.disc)}</td>
                          <td className="py-3 px-3 text-right font-semibold text-blue-600 tabular-nums">{r.target}%</td>
                          <td className="py-3 px-3 text-right font-bold text-emerald-600 tabular-nums">{r.actual}%</td>
                          <td className="py-3 px-4">
                            <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden">
                              <div className="bg-emerald-500 h-full rounded-full" style={{ width: `${Math.min(100, r.actual)}%` }} />
                            </div>
                          </td>
                          <td className="py-3 px-4 font-medium text-slate-700 whitespace-nowrap">{r.owner}</td>
                          <td className="py-3 px-4">
                            <span className={`px-2.5 py-0.5 rounded-full text-[10.5px] font-semibold border whitespace-nowrap ${
                              r.status === 'In Progress' || r.status === 'In Review'
                                ? 'bg-blue-50 text-blue-700 border-blue-200'
                                : r.status === 'Behind' || r.status === 'Minor Delay'
                                  ? 'bg-rose-50 text-rose-700 border-rose-200'
                                  : r.status === 'Pending'
                                    ? 'bg-amber-50 text-amber-800 border-amber-200'
                                    : 'bg-slate-100 text-slate-600 border-slate-200'
                            }`}>
                              {r.status}
                            </span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* ==================== 5. DATA IMPORT & MAPPING ==================== */}
          {activeView === 'import' && (
            <div className="space-y-6">
              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-6 space-y-4">
                  <div className="flex items-center gap-3">
                    <div className="p-2.5 rounded-xl bg-blue-50 text-[#1D63ED]">
                      <DraftingCompass className="w-6 h-6" />
                    </div>
                    <div>
                      <h2 className="text-base font-bold text-slate-900">1. Import Engineering (DWS)</h2>
                      <p className="text-xs text-slate-500">Loaded: {dws.length} Drawings</p>
                    </div>
                  </div>
                  <button
                    onClick={() => openImportModal('dws')}
                    className="w-full border-2 border-dashed border-slate-300 hover:border-[#1D63ED] hover:bg-blue-50/40 rounded-xl p-6 text-center transition"
                  >
                    <UploadCloud className="w-7 h-7 text-[#1D63ED] mx-auto mb-2" />
                    <div className="text-sm font-semibold text-slate-800">Upload DWS Excel</div>
                    <div className="text-xs text-slate-500 mt-1">Updates Engineering Drawings only</div>
                  </button>
                </div>

                <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-6 space-y-4">
                  <div className="flex items-center gap-3">
                    <div className="p-2.5 rounded-xl bg-indigo-50 text-indigo-600">
                      <FileCheck2 className="w-6 h-6" />
                    </div>
                    <div>
                      <h2 className="text-base font-bold text-slate-900">2. Import TDS (DS)</h2>
                      <p className="text-xs text-slate-500">Loaded: {ds.length} Data Sheets</p>
                    </div>
                  </div>
                  <button
                    onClick={() => openImportModal('ds')}
                    className="w-full border-2 border-dashed border-slate-300 hover:border-indigo-500 hover:bg-indigo-50/40 rounded-xl p-6 text-center transition"
                  >
                    <UploadCloud className="w-7 h-7 text-indigo-600 mx-auto mb-2" />
                    <div className="text-sm font-semibold text-slate-800">Upload TDS Excel</div>
                    <div className="text-xs text-slate-500 mt-1">Updates Technical Data Sheets only</div>
                  </button>
                </div>

                <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-6 space-y-4">
                  <div className="flex items-center gap-3">
                    <div className="p-2.5 rounded-xl bg-emerald-50 text-emerald-600">
                      <TrendingUp className="w-6 h-6" />
                    </div>
                    <div>
                      <h2 className="text-base font-bold text-slate-900">3. Import Overall S-Curve</h2>
                      <p className="text-xs text-slate-500">
                        {scurveFileName ? `Loaded: ${scurveFileName}` : 'No S-Curve uploaded yet'}
                      </p>
                    </div>
                  </div>
                  <button
                    onClick={() => openImportModal('scurve')}
                    className="w-full border-2 border-dashed border-slate-300 hover:border-emerald-500 hover:bg-emerald-50/40 rounded-xl p-6 text-center transition"
                  >
                    <UploadCloud className="w-7 h-7 text-emerald-600 mx-auto mb-2" />
                    <div className="text-sm font-semibold text-slate-800">Upload S-Curve Excel</div>
                    <div className="text-xs text-slate-500 mt-1">Builds separate S-Curves for every EPC phase</div>
                  </button>
                </div>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5 flex flex-wrap items-center justify-between gap-4">
                <div className="flex flex-wrap items-center gap-3">
                  <button
                    onClick={() => openImportModal('dci')}
                    className="px-3.5 py-2 text-xs font-semibold text-[#1D63ED] bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-lg"
                  >
                    Or Import Combined DCI (Auto-Split DWS + DS)
                  </button>
                  <p className="text-xs text-slate-500">
                    Removes all uploaded Excel datasets from browser localStorage when cleared.
                  </p>
                </div>
                <button
                  onClick={clearAllStoredData}
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-rose-700 bg-rose-50 border border-rose-200 hover:bg-rose-100 rounded-lg"
                >
                  <Trash2 className="w-4 h-4" /> Clear Stored Data
                </button>
              </div>
            </div>
          )}
        </main>
      </div>

      {/* ==================== SMART EXCEL IMPORT MODAL ==================== */}
      {modalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-2xl max-h-[90vh] flex flex-col overflow-hidden">
            <div className="bg-[#0B192C] text-white px-6 py-4 flex items-center justify-between">
              <div className="flex items-center gap-3">
                <div className="p-2 rounded-lg bg-[#1D63ED]">
                  <Layers className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-sm font-bold">
                    {importMode === 'dws'
                      ? 'Smart Excel Import — Engineering Drawings (DWS Only)'
                      : importMode === 'ds'
                        ? 'Smart Excel Import — Technical Data Sheets (TDS / DS Only)'
                        : importMode === 'dci'
                          ? 'Smart Excel Import — Combined DCI Status'
                          : 'Smart Excel Import — Overall S-Curve'}
                  </h3>
                  <p className="text-[11px] text-slate-300">Client-side SheetJS parser &bull; Zero server upload</p>
                </div>
              </div>
              <button onClick={() => setModalOpen(false)} className="text-slate-400 hover:text-white">
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-6 overflow-y-auto space-y-5 flex-1">
              <div
                onClick={() => fileInputRef.current?.click()}
                onDragOver={(e) => {
                  e.preventDefault();
                  setDragActive(true);
                }}
                onDragLeave={() => setDragActive(false)}
                onDrop={(e) => {
                  e.preventDefault();
                  setDragActive(false);
                  processExcelFile(e.dataTransfer.files[0]);
                }}
                className={`border-2 border-dashed rounded-xl p-6 text-center cursor-pointer transition ${
                  dragActive ? 'border-[#1D63ED] bg-blue-50' : 'border-slate-300 bg-slate-50 hover:border-[#1D63ED]'
                }`}
              >
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    processExcelFile(e.target.files[0]);
                    e.target.value = '';
                  }}
                />
                <UploadCloud className="w-8 h-8 text-[#1D63ED] mx-auto mb-2" />
                <div className="text-sm font-semibold text-slate-800">
                  {pendingFileName ? `Selected: ${pendingFileName}` : 'Drop your .xlsx, .xls, or .csv file here, or click to browse'}
                </div>
                <div className="text-xs text-slate-500 mt-1">100% private — parsed locally inside your browser</div>
              </div>

              {wb && (
                <div className="space-y-4 border-t border-slate-200 pt-4">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-semibold text-slate-700 mb-1">1. Select Sheet</label>
                      <select
                        value={selectedSheet}
                        onChange={(e) => {
                          setSelectedSheet(e.target.value);
                          loadSheetIntoPreview(wb, e.target.value, importMode);
                        }}
                        className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded-lg"
                      >
                        {sheetNames.map((n) => (
                          <option key={n} value={n}>{n}</option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-semibold text-slate-700 mb-1">2. Header Row (Auto-Detected)</label>
                      <input
                        type="number"
                        min={1}
                        max={100}
                        value={headerRowIdx + 1}
                        onChange={(e) => {
                          const idx = Math.max(0, (parseInt(e.target.value, 10) || 1) - 1);
                          loadSheetIntoPreview(wb, selectedSheet, importMode, idx);
                        }}
                        className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded-lg tabular-nums"
                      />
                    </div>
                  </div>

                  <div className="bg-slate-50 border border-slate-200 rounded-xl p-4">
                    <div className="text-xs font-bold text-slate-800 mb-3">3. Confirm Column Mapping</div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      {Object.keys(mapping).map((fieldKey) => (
                        <div key={fieldKey}>
                          <label className="block text-[11px] font-semibold text-slate-600 mb-1 capitalize">
                            {fieldKey.replace(/([A-Z])/g, ' $1')}
                          </label>
                          <select
                            value={mapping[fieldKey] ?? -1}
                            onChange={(e) =>
                              setMapping((m) => ({ ...m, [fieldKey]: parseInt(e.target.value, 10) }))
                            }
                            className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg"
                          >
                            <option value={-1}>— Ignore / Auto —</option>
                            {headers.map((h, i) => (
                              <option key={i} value={i}>{h}</option>
                            ))}
                          </select>
                        </div>
                      ))}
                    </div>
                  </div>

                  <div className="text-xs font-medium text-emerald-700 bg-emerald-50 border border-emerald-200 rounded-lg px-3 py-2">
                    Detected {Math.max(0, rawRows.length - headerRowIdx - 1)} data rows below Row {headerRowIdx + 1}.
                  </div>
                </div>
              )}
            </div>

            <div className="px-6 py-3.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
              <button onClick={() => setModalOpen(false)} className="px-4 py-2 text-xs font-semibold text-slate-600 hover:text-slate-900">
                Cancel
              </button>
              <button
                onClick={applyMappedImport}
                disabled={!wb}
                className="px-5 py-2 text-xs font-semibold text-white bg-[#1D63ED] hover:bg-blue-700 disabled:opacity-40 rounded-lg shadow-sm"
              >
                Apply &amp; Load Into Dashboard
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==================== TOAST ==================== */}
      {toast && (
        <div className="fixed bottom-5 right-5 z-50 flex items-center gap-2.5 bg-[#0B192C] text-white text-xs font-medium px-4 py-3 rounded-xl shadow-2xl border border-slate-700">
          {toast.type === 'error' ? (
            <AlertTriangle className="w-4 h-4 text-rose-400 shrink-0" />
          ) : (
            <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          )}
          <span>{toast.msg}</span>
        </div>
      )}
    </div>
  );
}