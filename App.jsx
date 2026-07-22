import React, { useState, useMemo, useRef, useCallback } from "react";
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Cell,
  RadarChart,
  PolarGrid,
  PolarAngleAxis,
  PolarRadiusAxis,
  Radar,
  PieChart,
  Pie,
} from "recharts";
import { Upload, AlertTriangle, TrendingUp, TrendingDown, Activity, ShieldCheck, ChevronRight, FileSpreadsheet, X } from "lucide-react";
import * as XLSX from "xlsx";

// ---------------------------------------------------------------------------
// PALETTE (from uploaded swatch)
// D64933 Cinnabar (red/orange)  — Critical / alert
// F8E750 Corn (yellow)          — Poor / caution
// B5628B Pearly Purple (mauve)  — accent / secondary
// 92DCE5 Middle Blue (cyan)     — Fair / info
// 7E78D2 Violet Blue Crayola    — Excellent-Good / primary
// ---------------------------------------------------------------------------
const PALETTE = {
  red: "#D64933",
  yellow: "#F8E750",
  mauve: "#B5628B",
  cyan: "#92DCE5",
  violet: "#7E78D2",
  ink: "#1C1B29",
  paper: "#FAF9F6",
};

const CONDITION_ORDER = ["Excellent", "Good", "Fair", "Poor", "Critical"];
const CONDITION_COLOR = {
  Excellent: PALETTE.violet,
  Good: "#9B97DE",
  Fair: PALETTE.cyan,
  Poor: PALETTE.yellow,
  Critical: PALETTE.red,
};
const CONDITION_TEXT = {
  Excellent: PALETTE.ink,
  Good: PALETTE.ink,
  Fair: PALETTE.ink,
  Poor: PALETTE.ink,
  Critical: "#FFF5F2",
};

function conditionFromHI(hi) {
  if (hi >= 90) return "Excellent";
  if (hi >= 80) return "Good";
  if (hi >= 70) return "Fair";
  if (hi >= 60) return "Poor";
  return "Critical";
}

// Raw seed data extracted from "All Scoring" sheet of CEK_OLBC_EXCEL.xlsx
// [segment, frame, roof, grating, railing, ballJoint, healthyIndex, condition]
const SEED_RAW = [["114-115",2,0,1,2,1,62.5,"Poor"],["115-116",2,0,1,2,1,62.5,"Poor"],["116-117",2,0,1,2,1,62.5,"Poor"],["117-118",2,1,1,2,1,60,"Poor"],["118-119",2,2,1,2,1,57.5,"Critical"],["119-120",2,1,1,2,1,60,"Poor"],["120-121",2,0,1,2,1,62.5,"Poor"],["121-122",2,0,1,2,1,62.5,"Poor"],["122-123",2,0,1,2,1,62.5,"Poor"],["123-124",2,0,1,2,1,62.5,"Poor"],["124-125",2,0,1,2,1,62.5,"Poor"],["125-126",2,1,1,2,1,60,"Poor"],["126-127",2,0,1,3,1,58.75,"Critical"],["127-128",1,0,1,2,1,73.75,"Fair"],["128-129",2,0,1,2,1,62.5,"Poor"],["129-130",2,0,1,2,3,55,"Critical"],["130-131",4,0,1,2,3,32.5,"Critical"],["131-132",4,0,1,2,3,32.5,"Critical"],["132-133",4,0,1,3,1,36.25,"Critical"],["133-134",1,0,1,3,1,70,"Fair"],["134-135",1,1,1,3,2,63.75,"Poor"],["135-136",2,2,1,0,1,65,"Poor"],["136-137",4,3,1,0,1,40,"Critical"],["137-138",2,1,1,0,1,67.5,"Poor"],["138-139",2,4,0,0,1,63.75,"Poor"],["139-140",4,4,0,0,1,41.25,"Critical"],["140-141",4,0,0,0,1,51.25,"Critical"],["141-142",4,0,0,0,1,51.25,"Critical"],["142-143",4,0,0,0,1,51.25,"Critical"],["143-144",4,0,0,0,1,51.25,"Critical"],["144-145",2,3,0,3,1,55,"Critical"],["145-146",4,3,0,4,1,28.75,"Critical"],["146-147",4,1,3,4,1,22.5,"Critical"],["147-148",4,0,2,3,1,32.5,"Critical"],["148-149",3,4,2,2,1,37.5,"Critical"],["149-150",2,4,2,1,1,52.5,"Critical"],["150-151",2,4,2,4,1,41.25,"Critical"],["151-152",1,0,1,2,1,73.75,"Fair"],["152-153",2,0,1,1,1,66.25,"Poor"]];

function rowsFromRaw(raw) {
  return raw.map((r) => ({
    segment: String(r[0]),
    frame: Number(r[1]),
    roof: Number(r[2]),
    grating: Number(r[3]),
    railing: Number(r[4]),
    ballJoint: Number(r[5]),
    hi: Number(r[6]),
    condition: String(r[7] || conditionFromHI(Number(r[6]))),
  }));
}

const SEED_DATA = rowsFromRaw(SEED_RAW);

// ---------------------------------------------------------------------------
// Minimal CSV parser (handles quoted fields)
// ---------------------------------------------------------------------------
function parseCSV(text) {
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (inQuotes) {
      if (c === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; }
        else inQuotes = false;
      } else field += c;
    } else {
      if (c === '"') inQuotes = true;
      else if (c === ",") { row.push(field); field = ""; }
      else if (c === "\n" || c === "\r") {
        if (c === "\r" && text[i + 1] === "\n") i++;
        row.push(field); field = "";
        if (row.some((f) => f.trim() !== "")) rows.push(row);
        row = [];
      } else field += c;
    }
  }
  if (field !== "" || row.length) { row.push(field); rows.push(row); }
  return rows;
}

function normalizeHeader(h) {
  return String(h || "").trim().toLowerCase().replace(/[^a-z0-9]/g, "");
}

function rowsFromTable(table) {
  if (!table.length) return [];
  const header = table[0].map(normalizeHeader);
  const idx = (names) => header.findIndex((h) => names.includes(h));

  const iSeg = idx(["bridgeframe", "segment", "spaceframe", "frameid", "id"]);
  const iFrame = idx(["framescore", "frame"]);
  const iRoof = idx(["roofscore", "roof"]);
  const iGrating = idx(["gratingscore", "grating"]);
  const iRailing = idx(["railingscore", "railing"]);
  const iBall = idx(["balljointscore", "balljoint"]);
  const iHI = idx(["healthyindex", "hi", "healthindex"]);
  const iCond = idx(["condition"]);

  const out = [];
  for (let r = 1; r < table.length; r++) {
    const row = table[r];
    if (!row || row.every((f) => String(f).trim() === "")) continue;
    const segment = iSeg >= 0 ? String(row[iSeg]).trim() : `Row ${r}`;
    if (!segment) continue;
    const num = (i) => (i >= 0 && row[i] !== undefined && row[i] !== "" ? Number(row[i]) : 0);
    const frame = num(iFrame), roof = num(iRoof), grating = num(iGrating), railing = num(iRailing), ballJoint = num(iBall);
    let hi = iHI >= 0 && row[iHI] !== "" ? Number(row[iHI]) : NaN;
    if (isNaN(hi)) {
      // fallback: derive from average of the four available scores (0-4 scale -> 0-100, inverted)
      const scores = [frame, roof, grating, railing, ballJoint].filter((v) => !isNaN(v));
      const avg = scores.reduce((a, b) => a + b, 0) / (scores.length || 1);
      hi = Math.max(0, 100 - avg * 25);
    }
    const condition = iCond >= 0 && row[iCond] ? String(row[iCond]).trim() : conditionFromHI(hi);
    out.push({ segment, frame, roof, grating, railing, ballJoint, hi: Math.round(hi * 100) / 100, condition });
  }
  return out;
}

// ---------------------------------------------------------------------------
// Small presentational bits
// ---------------------------------------------------------------------------
function Pill({ condition }) {
  return (
    <span
      className="pill"
      style={{ background: CONDITION_COLOR[condition] || "#ccc", color: CONDITION_TEXT[condition] || PALETTE.ink }}
    >
      {condition}
    </span>
  );
}

function KpiCard({ icon: Icon, label, value, sub, accent }) {
  return (
    <div className="kpi-card" style={{ "--accent": accent }}>
      <div className="kpi-icon"><Icon size={18} strokeWidth={2.2} /></div>
      <div className="kpi-body">
        <div className="kpi-label">{label}</div>
        <div className="kpi-value">{value}</div>
        {sub && <div className="kpi-sub">{sub}</div>}
      </div>
    </div>
  );
}

function RankRow({ item, max, rankType }) {
  const pct = Math.max(4, (item.hi / 100) * 100);
  return (
    <div className="rank-row">
      <div className="rank-seg">{item.segment}</div>
      <div className="rank-track">
        <div
          className="rank-fill"
          style={{ width: `${pct}%`, background: CONDITION_COLOR[item.condition] }}
        />
      </div>
      <div className="rank-hi">{item.hi.toFixed(1)}</div>
      <Pill condition={item.condition} />
    </div>
  );
}

// ---------------------------------------------------------------------------
export default function App() {
  const [data, setData] = useState(SEED_DATA);
  const [fileName, setFileName] = useState("CEK_OLBC_EXCEL.xlsx (data awal)");
  const [error, setError] = useState("");
  const [selected, setSelected] = useState(null);
  const fileInputRef = useRef(null);

  const stats = useMemo(() => {
    const n = data.length || 1;
    const avgHI = data.reduce((a, d) => a + d.hi, 0) / n;
    const counts = CONDITION_ORDER.reduce((acc, c) => ({ ...acc, [c]: 0 }), {});
    data.forEach((d) => { counts[d.condition] = (counts[d.condition] || 0) + 1; });
    const critical = counts["Critical"] || 0;
    const poor = counts["Poor"] || 0;
    const healthyPct = ((counts["Excellent"] + counts["Good"] + counts["Fair"]) / n) * 100;
    const sorted = [...data].sort((a, b) => a.hi - b.hi);
    const lowest = sorted.slice(0, 5);
    const highest = [...sorted].reverse().slice(0, 5);

    const componentAvg = {
      Frame: data.reduce((a, d) => a + d.frame, 0) / n,
      Roof: data.reduce((a, d) => a + d.roof, 0) / n,
      Grating: data.reduce((a, d) => a + d.grating, 0) / n,
      Railing: data.reduce((a, d) => a + d.railing, 0) / n,
      "Ball Joint": data.reduce((a, d) => a + d.ballJoint, 0) / n,
    };

    return { avgHI, counts, critical, poor, healthyPct, lowest, highest, componentAvg, n };
  }, [data]);

  const conditionChartData = CONDITION_ORDER.map((c) => ({
    name: c,
    count: stats.counts[c] || 0,
    fill: CONDITION_COLOR[c],
  }));

  const radarData = Object.entries(stats.componentAvg).map(([k, v]) => ({
    component: k,
    score: Math.round(v * 100) / 100,
    fullMark: 4,
  }));

  const handleFile = useCallback((file) => {
    if (!file) return;
    setError("");
    const isCSV = /\.csv$/i.test(file.name);
    const isXLSX = /\.xlsx?$/i.test(file.name);

    if (isCSV) {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const table = parseCSV(String(e.target.result));
          const rows = rowsFromTable(table);
          if (!rows.length) throw new Error("Tidak ada baris data yang terbaca.");
          setData(rows);
          setFileName(file.name);
        } catch (err) {
          setError("Gagal membaca CSV: " + err.message);
        }
      };
      reader.onerror = () => setError("Gagal membaca file CSV.");
      reader.readAsText(file);
    } else if (isXLSX) {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(e.target.result, { type: "array" });
          const preferredNames = ["All Scoring", "AllScoring", "Scoring", "Data"];
          let sheetName = wb.SheetNames.find((n) => preferredNames.includes(n)) || wb.SheetNames[0];
          const ws = wb.Sheets[sheetName];
          const table = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
          const rows = rowsFromTable(table);
          if (!rows.length) throw new Error("Sheet '" + sheetName + "' tidak berisi data yang cocok.");
          setData(rows);
          setFileName(file.name + " (" + sheetName + ")");
        } catch (err) {
          setError("Gagal membaca Excel: " + err.message);
        }
      };
      reader.onerror = () => setError("Gagal membaca file Excel.");
      reader.readAsArrayBuffer(file);
    } else {
      setError("Format tidak didukung. Unggah file .xlsx atau .csv.");
    }
  }, []);

  const onDrop = useCallback((e) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    handleFile(file);
  }, [handleFile]);

  const resetData = () => { setData(SEED_DATA); setFileName("CEK_OLBC_EXCEL.xlsx (data awal)"); setError(""); };

  return (
    <div className="dash">
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');

        * { box-sizing: border-box; }
        .dash {
          --paper: ${PALETTE.paper};
          --ink: ${PALETTE.ink};
          --violet: ${PALETTE.violet};
          --mauve: ${PALETTE.mauve};
          --cyan: ${PALETTE.cyan};
          --yellow: ${PALETTE.yellow};
          --red: ${PALETTE.red};
          font-family: 'Space Grotesk', system-ui, sans-serif;
          background: var(--paper);
          color: var(--ink);
          min-height: 100vh;
          padding: 28px clamp(16px, 4vw, 48px) 60px;
        }
        .mono { font-family: 'IBM Plex Mono', monospace; }

        /* header */
        .topbar {
          display: flex;
          justify-content: space-between;
          align-items: flex-start;
          gap: 24px;
          flex-wrap: wrap;
          border-bottom: 3px solid var(--ink);
          padding-bottom: 18px;
          margin-bottom: 22px;
        }
        .brand-eyebrow {
          font-family: 'IBM Plex Mono', monospace;
          font-size: 11px;
          letter-spacing: 0.18em;
          text-transform: uppercase;
          color: var(--mauve);
          font-weight: 600;
          margin-bottom: 6px;
        }
        h1.title {
          font-size: clamp(28px, 4vw, 42px);
          font-weight: 700;
          line-height: 1;
          margin: 0;
          letter-spacing: -0.01em;
        }
        h1.title span { color: var(--violet); }
        .subtitle {
          margin-top: 8px;
          font-size: 13.5px;
          color: #55536b;
          max-width: 520px;
        }

        .source-box {
          display: flex;
          align-items: center;
          gap: 10px;
          background: #fff;
          border: 1.5px solid var(--ink);
          border-radius: 10px;
          padding: 10px 14px;
          font-size: 12px;
          min-width: 260px;
        }
        .source-box .dot { width: 8px; height: 8px; border-radius: 50%; background: var(--violet); flex-shrink: 0; }
        .source-box .fname { font-family: 'IBM Plex Mono', monospace; font-size: 11.5px; color: #45435a; word-break: break-all; }

        .upload-row { display:flex; gap: 8px; margin-top: 10px; flex-wrap: wrap; }
        .btn {
          display: inline-flex; align-items: center; gap: 6px;
          font-family: 'Space Grotesk', sans-serif;
          font-weight: 600; font-size: 12.5px;
          padding: 9px 14px; border-radius: 8px;
          border: 1.5px solid var(--ink);
          background: var(--ink); color: var(--paper);
          cursor: pointer; transition: transform .12s ease, box-shadow .12s ease;
        }
        .btn:hover { transform: translateY(-1px); box-shadow: 3px 3px 0 var(--violet); }
        .btn.ghost { background: transparent; color: var(--ink); }
        .btn.ghost:hover { box-shadow: 3px 3px 0 var(--mauve); }

        .dropzone {
          border: 1.5px dashed #9c99b3;
          border-radius: 10px;
          padding: 10px 14px;
          font-size: 11.5px;
          color: #6b6883;
          text-align: center;
          margin-top: 8px;
          transition: border-color .15s, background .15s;
        }
        .dropzone.drag { border-color: var(--violet); background: #f1f0fb; }

        .error-box {
          margin-top: 8px;
          background: #fdece7;
          border: 1.5px solid var(--red);
          color: #8a2c1c;
          font-size: 12px;
          padding: 8px 12px;
          border-radius: 8px;
          display: flex; align-items: center; gap: 8px;
        }

        /* KPI grid */
        .kpi-grid {
          display: grid;
          grid-template-columns: repeat(4, 1fr);
          gap: 14px;
          margin-bottom: 26px;
        }
        @media (max-width: 900px) { .kpi-grid { grid-template-columns: repeat(2, 1fr); } }

        .kpi-card {
          background: #fff;
          border: 1.5px solid var(--ink);
          border-radius: 14px;
          padding: 16px 18px;
          display: flex;
          gap: 12px;
          align-items: flex-start;
          position: relative;
          overflow: hidden;
        }
        .kpi-card::before {
          content: '';
          position: absolute; left: 0; top: 0; bottom: 0; width: 5px;
          background: var(--accent);
        }
        .kpi-icon {
          width: 34px; height: 34px; border-radius: 9px;
          background: var(--accent); color: #fff;
          display: flex; align-items: center; justify-content: center;
          flex-shrink: 0;
        }
        .kpi-label { font-size: 11.5px; text-transform: uppercase; letter-spacing: .06em; color: #6b6883; font-weight: 600; }
        .kpi-value { font-size: 26px; font-weight: 700; line-height: 1.15; margin-top: 2px; }
        .kpi-sub { font-size: 11.5px; color: #77748f; margin-top: 3px; font-family: 'IBM Plex Mono', monospace; }

        /* section headers */
        .section-head {
          display: flex; align-items: baseline; gap: 10px;
          margin: 6px 0 14px;
        }
        .section-num {
          font-family: 'IBM Plex Mono', monospace;
          font-size: 12px; color: var(--mauve); font-weight: 700;
        }
        .section-title { font-size: 17px; font-weight: 700; }
        .section-desc { font-size: 12px; color: #77748f; margin-left: auto; }

        .grid-2 {
          display: grid;
          grid-template-columns: 1.1fr 0.9fr;
          gap: 18px;
          margin-bottom: 28px;
        }
        @media (max-width: 900px) { .grid-2 { grid-template-columns: 1fr; } }

        .panel {
          background: #fff;
          border: 1.5px solid var(--ink);
          border-radius: 14px;
          padding: 18px 20px 8px;
        }

        .legend-row { display: flex; gap: 14px; flex-wrap: wrap; margin-top: 10px; font-size: 11px; }
        .legend-item { display: flex; align-items: center; gap: 6px; color: #55536b; }
        .legend-swatch { width: 10px; height: 10px; border-radius: 3px; }

        /* ranking lists */
        .rank-list { display: flex; flex-direction: column; gap: 8px; margin-top: 4px; }
        .rank-row {
          display: grid;
          grid-template-columns: 62px 1fr 48px 74px;
          align-items: center;
          gap: 10px;
          font-size: 12.5px;
          cursor: pointer;
          padding: 4px 2px;
          border-radius: 8px;
        }
        .rank-row:hover { background: #f5f4fa; }
        .rank-seg { font-family: 'IBM Plex Mono', monospace; font-weight: 600; }
        .rank-track { height: 8px; background: #eeecf6; border-radius: 5px; overflow: hidden; }
        .rank-fill { height: 100%; border-radius: 5px; }
        .rank-hi { font-family: 'IBM Plex Mono', monospace; text-align: right; font-weight: 600; }

        .pill {
          font-size: 10px; font-weight: 700; text-transform: uppercase; letter-spacing: .03em;
          padding: 4px 9px; border-radius: 999px; text-align: center;
        }

        .two-col-rank { display: grid; grid-template-columns: 1fr 1fr; gap: 18px; }
        @media (max-width: 780px) { .two-col-rank { grid-template-columns: 1fr; } }

        .rank-panel-title { display:flex; align-items:center; gap:7px; font-weight:700; font-size:13.5px; margin-bottom: 10px; }

        /* fleet table */
        .table-wrap { overflow-x: auto; }
        table.fleet { width: 100%; border-collapse: collapse; font-size: 12px; }
        table.fleet th {
          text-align: left; font-size: 10.5px; text-transform: uppercase; letter-spacing: .05em;
          color: #6b6883; font-weight: 700; padding: 8px 10px; border-bottom: 2px solid var(--ink);
          position: sticky; top: 0; background: #fff;
        }
        table.fleet td { padding: 8px 10px; border-bottom: 1px solid #eeecf6; font-family: 'IBM Plex Mono', monospace; }
        table.fleet tr:hover td { background: #f7f6fc; }
        table.fleet td.seg { font-weight: 700; font-family: 'Space Grotesk', sans-serif; }

        .score-dot { display:inline-flex; align-items:center; justify-content:center; width:20px; height:20px; border-radius:6px; font-size:10.5px; font-weight:700; color:#fff; }

        footer.foot {
          margin-top: 34px; padding-top: 16px; border-top: 1.5px solid #dedbef;
          font-size: 11px; color: #8b88a3; display:flex; justify-content: space-between; flex-wrap: wrap; gap:8px;
        }

        .modal-overlay {
          position: fixed; inset: 0; background: rgba(28,27,41,0.55);
          display:flex; align-items:center; justify-content:center; z-index: 50; padding: 20px;
        }
        .modal {
          background:#fff; border-radius:16px; max-width: 420px; width:100%;
          padding: 22px 24px; border: 1.5px solid var(--ink);
        }
        .modal-close { float:right; cursor:pointer; background:none; border:none; }
        .modal h3 { margin: 0 0 4px; font-size: 20px; }
        .modal .mono-small { font-size: 11px; color:#77748f; margin-bottom: 14px; }
        .modal-grid { display:grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-top: 14px; }
        .modal-stat { background:#f7f6fc; border-radius: 10px; padding: 10px 12px; }
        .modal-stat .k { font-size: 10px; text-transform:uppercase; color:#8b88a3; font-weight:700; letter-spacing:.04em; }
        .modal-stat .v { font-size: 16px; font-weight: 700; margin-top: 2px; }
      `}</style>

      {/* HEADER */}
      <div className="topbar">
        <div>
          <div className="brand-eyebrow">Structural Health &middot; Space Frame Fleet</div>
          <h1 className="title">OLBC <span>Integrity Monitoring</span></h1>
          <p className="subtitle">
            Dashboard pemantauan kondisi struktur space frame berbasis hasil inspeksi dan
            scoring komponen (frame, roof, grating, railing, ball joint). Unggah file baru
            untuk memperbarui data kapan saja.
          </p>
        </div>

        <div>
          <div className="source-box">
            <span className="dot" />
            <FileSpreadsheet size={16} />
            <div>
              <div style={{ fontWeight: 600, fontSize: 12 }}>Sumber data aktif</div>
              <div className="fname">{fileName} &middot; {stats.n} segmen</div>
            </div>
          </div>
          <div className="upload-row">
            <button className="btn" onClick={() => fileInputRef.current?.click()}>
              <Upload size={14} /> Update Data (.xlsx / .csv)
            </button>
            <button className="btn ghost" onClick={resetData}>Reset ke data awal</button>
          </div>
          <div
            className="dropzone"
            onDragOver={(e) => { e.preventDefault(); }}
            onDrop={onDrop}
          >
            atau seret file ke sini &middot; kolom yang dikenali: Bridge Frame, Frame/Roof/Grating/Railing/Ball Joint Score, Healthy Index, Condition
          </div>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            style={{ display: "none" }}
            onChange={(e) => handleFile(e.target.files?.[0])}
          />
          {error && <div className="error-box"><AlertTriangle size={14} /> {error}</div>}
        </div>
      </div>

      {/* KPI OVERVIEW */}
      <div className="section-head">
        <span className="section-num">01</span>
        <span className="section-title">Fleet KPI Overview</span>
        <span className="section-desc">{stats.n} segmen space frame terpantau</span>
      </div>
      <div className="kpi-grid">
        <KpiCard
          icon={Activity}
          label="Average Healthy Index"
          value={stats.avgHI.toFixed(1)}
          sub={conditionFromHI(stats.avgHI)}
          accent={PALETTE.violet}
        />
        <KpiCard
          icon={ShieldCheck}
          label="Kondisi Sehat (Fair+)"
          value={`${stats.healthyPct.toFixed(0)}%`}
          sub={`${stats.n - stats.critical - stats.poor} dari ${stats.n} segmen`}
          accent={PALETTE.cyan}
        />
        <KpiCard
          icon={TrendingDown}
          label="Segmen Poor"
          value={stats.poor}
          sub={`${((stats.poor / stats.n) * 100).toFixed(0)}% dari total`}
          accent={PALETTE.yellow}
        />
        <KpiCard
          icon={AlertTriangle}
          label="Segmen Critical"
          value={stats.critical}
          sub={`${((stats.critical / stats.n) * 100).toFixed(0)}% dari total — perlu tindakan`}
          accent={PALETTE.red}
        />
      </div>

      {/* CONDITION SUMMARY + COMPONENT RADAR */}
      <div className="section-head">
        <span className="section-num">02</span>
        <span className="section-title">Condition Summary</span>
        <span className="section-desc">Distribusi kondisi &amp; rata-rata skor per komponen</span>
      </div>
      <div className="grid-2">
        <div className="panel">
          <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 4 }}>Distribusi Kondisi Segmen</div>
          <ResponsiveContainer width="100%" height={260}>
            <BarChart data={conditionChartData} margin={{ top: 10, right: 10, left: -18, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke="#eeecf6" vertical={false} />
              <XAxis dataKey="name" tick={{ fontSize: 11, fill: PALETTE.ink }} axisLine={{ stroke: "#dedbef" }} tickLine={false} />
              <YAxis allowDecimals={false} tick={{ fontSize: 11, fill: "#8b88a3" }} axisLine={false} tickLine={false} />
              <Tooltip
                cursor={{ fill: "#f5f4fa" }}
                contentStyle={{ borderRadius: 10, border: `1.5px solid ${PALETTE.ink}`, fontSize: 12, fontFamily: "IBM Plex Mono, monospace" }}
              />
              <Bar dataKey="count" radius={[6, 6, 0, 0]} maxBarSize={54}>
                {conditionChartData.map((entry, i) => (<Cell key={i} fill={entry.fill} />))}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <div className="legend-row">
            {CONDITION_ORDER.map((c) => (
              <div className="legend-item" key={c}>
                <span className="legend-swatch" style={{ background: CONDITION_COLOR[c] }} />
                {c} ({stats.counts[c] || 0})
              </div>
            ))}
          </div>
        </div>

        <div className="panel">
          <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 4 }}>Rata-rata Skor Kerusakan per Komponen</div>
          <div style={{ fontSize: 10.5, color: "#8b88a3", marginBottom: 4 }}>Skala 0 (baik) &ndash; 4 (kritikal)</div>
          <ResponsiveContainer width="100%" height={252}>
            <RadarChart data={radarData} outerRadius="72%">
              <PolarGrid stroke="#dedbef" />
              <PolarAngleAxis dataKey="component" tick={{ fontSize: 10.5, fill: PALETTE.ink }} />
              <PolarRadiusAxis angle={30} domain={[0, 4]} tick={{ fontSize: 9, fill: "#a6a3ba" }} tickCount={5} />
              <Radar dataKey="score" stroke={PALETTE.mauve} fill={PALETTE.mauve} fillOpacity={0.35} strokeWidth={2} />
              <Tooltip contentStyle={{ borderRadius: 10, border: `1.5px solid ${PALETTE.ink}`, fontSize: 12, fontFamily: "IBM Plex Mono, monospace" }} />
            </RadarChart>
          </ResponsiveContainer>
        </div>
      </div>

      {/* TOP LOWEST / HIGHEST */}
      <div className="section-head">
        <span className="section-num">03</span>
        <span className="section-title">Top Lowest &amp; Highest Healthy Index</span>
        <span className="section-desc">Klik segmen untuk detail komponen</span>
      </div>
      <div className="two-col-rank" style={{ marginBottom: 28 }}>
        <div className="panel">
          <div className="rank-panel-title" style={{ color: PALETTE.red }}>
            <TrendingDown size={16} /> 5 Healthy Index Terendah
          </div>
          <div className="rank-list">
            {stats.lowest.map((item) => (
              <div key={item.segment} onClick={() => setSelected(item)}>
                <RankRow item={item} />
              </div>
            ))}
          </div>
        </div>
        <div className="panel">
          <div className="rank-panel-title" style={{ color: PALETTE.violet }}>
            <TrendingUp size={16} /> 5 Healthy Index Tertinggi
          </div>
          <div className="rank-list">
            {stats.highest.map((item) => (
              <div key={item.segment} onClick={() => setSelected(item)}>
                <RankRow item={item} />
              </div>
            ))}
          </div>
        </div>
      </div>

      {/* FULL FLEET TABLE */}
      <div className="section-head">
        <span className="section-num">04</span>
        <span className="section-title">Fleet Detail &mdash; Seluruh Segmen</span>
        <span className="section-desc">Urut berdasarkan Healthy Index (rendah &rarr; tinggi)</span>
      </div>
      <div className="panel table-wrap" style={{ paddingBottom: 14 }}>
        <table className="fleet">
          <thead>
            <tr>
              <th>Segmen</th>
              <th>Frame</th>
              <th>Roof</th>
              <th>Grating</th>
              <th>Railing</th>
              <th>Ball Joint</th>
              <th>Healthy Index</th>
              <th>Kondisi</th>
            </tr>
          </thead>
          <tbody>
            {[...data].sort((a, b) => a.hi - b.hi).map((d) => (
              <tr key={d.segment} onClick={() => setSelected(d)} style={{ cursor: "pointer" }}>
                <td className="seg">{d.segment}</td>
                <td><ScoreDot v={d.frame} /></td>
                <td><ScoreDot v={d.roof} /></td>
                <td><ScoreDot v={d.grating} /></td>
                <td><ScoreDot v={d.railing} /></td>
                <td><ScoreDot v={d.ballJoint} /></td>
                <td style={{ fontWeight: 700 }}>{d.hi.toFixed(2)}</td>
                <td><Pill condition={d.condition} /></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <footer className="foot">
        <span>OLBC Integrity Monitoring &middot; data diproses dari inspeksi lapangan</span>
        <span className="mono">Skala skor komponen: 0 baik &rarr; 4 kritikal &middot; Healthy Index: 0&ndash;100</span>
      </footer>

      {selected && (
        <div className="modal-overlay" onClick={() => setSelected(null)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <button className="modal-close" onClick={() => setSelected(null)}><X size={18} /></button>
            <div style={{ fontSize: 11, fontFamily: "IBM Plex Mono, monospace", color: PALETTE.mauve, fontWeight: 700 }}>SEGMEN</div>
            <h3>{selected.segment}</h3>
            <div className="mono-small">Healthy Index {selected.hi.toFixed(2)} &middot; <Pill condition={selected.condition} /></div>
            <div className="modal-grid">
              <div className="modal-stat"><div className="k">Frame</div><div className="v">{selected.frame}</div></div>
              <div className="modal-stat"><div className="k">Roof</div><div className="v">{selected.roof}</div></div>
              <div className="modal-stat"><div className="k">Grating</div><div className="v">{selected.grating}</div></div>
              <div className="modal-stat"><div className="k">Railing</div><div className="v">{selected.railing}</div></div>
              <div className="modal-stat"><div className="k">Ball Joint</div><div className="v">{selected.ballJoint}</div></div>
              <div className="modal-stat"><div className="k">Healthy Index</div><div className="v">{selected.hi.toFixed(2)}</div></div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function ScoreDot({ v }) {
  const colors = { 0: PALETTE.violet, 1: PALETTE.cyan, 2: PALETTE.yellow, 3: PALETTE.mauve, 4: PALETTE.red };
  return <span className="score-dot" style={{ background: colors[v] ?? "#999" }}>{v}</span>;
}
