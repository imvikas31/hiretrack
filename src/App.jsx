import { useState, useEffect, useMemo, useCallback, useRef } from "react";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, PieChart, Pie, Legend } from "recharts";
import * as XLSX from "xlsx";

// ────────────────────────────────────────────────────────────────────────────
// CONSTANTS
// ─────────────────────────────────────────────────────────────────────────────
const uid = () => Math.random().toString(36).slice(2, 10);
const today = () => new Date().toISOString().split("T")[0];
const daysDiff = (d) => d ? Math.floor((Date.now() - new Date(d)) / 86400000) : null;
const fmt = (d) => d ? new Date(d).toLocaleDateString("en-IN", { day:"numeric", month:"short", year:"numeric" }) : "—";
const fmtShort = (d) => d ? new Date(d).toLocaleDateString("en-IN", { day:"numeric", month:"short" }) : "—";

const STAGES = [
  { key:"bookmarked",  label:"Bookmarked",       icon:"🔖", color:"#94A3B8", glow:"#94A3B833", bg:"rgba(148,163,184,0.08)" },
  { key:"applied",     label:"Applied",           icon:"📤", color:"#38BDF8", glow:"#38BDF833", bg:"rgba(56,189,248,0.08)"  },
  { key:"shortlisted", label:"Shortlisted",       icon:"✅", color:"#A78BFA", glow:"#A78BFA33", bg:"rgba(167,139,250,0.08)" },
  { key:"assessment",  label:"Assessment",        icon:"📝", color:"#FCD34D", glow:"#FCD34D33", bg:"rgba(252,211,77,0.08)"  },
  { key:"interview",   label:"Interview",         icon:"🎙️", color:"#FB923C", glow:"#FB923C33", bg:"rgba(251,146,60,0.08)"  },
  { key:"hr_round",    label:"HR Round",          icon:"🤝", color:"#F472B6", glow:"#F472B633", bg:"rgba(244,114,182,0.08)" },
  { key:"offer",       label:"Offer Received",    icon:"🎁", color:"#86EFAC", glow:"#86EFAC33", bg:"rgba(134,239,172,0.08)" },
  { key:"selected",    label:"Selected",          icon:"🏆", color:"#34D399", glow:"#34D39933", bg:"rgba(52,211,153,0.08)"  },
  { key:"rejected",    label:"Rejected",          icon:"❌", color:"#FB7185", glow:"#FB718533", bg:"rgba(251,113,133,0.08)" },
  { key:"ghosted",     label:"Ghosted",           icon:"👻", color:"#64748B", glow:"#64748B33", bg:"rgba(100,116,139,0.08)" },
  { key:"withdrawn",   label:"Withdrawn",         icon:"↩️", color:"#CBD5E1", glow:"#CBD5E133", bg:"rgba(203,213,225,0.08)" },
];

const ACTIVE_STAGES = ["applied","shortlisted","assessment","interview","hr_round","offer"];
const WORK_TYPES    = ["Full-time","Internship","Contract","Part-time","Freelance"];
const LOC_TYPES     = ["Remote","On-site","Hybrid"];
const SOURCES       = ["LinkedIn","Unstop","Naukri","Internshala","AngelList","Referral","Company Website","Campus Drive","Other"];

const EMPTY_FORM = {
  company:"", role:"", location:"", workType:"Full-time", locationType:"Remote",
  stage:"bookmarked", appliedDate:today(), deadline:"", followUpDate:"",
  source:"", ctc:"", jdUrl:"", notes:"", priority:"medium",
};

// ─────────────────────────────────────────────────────────────────────────────
// DESIGN TOKENS & GLOBAL CSS
// ─────────────────────────────────────────────────────────────────────────────
const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800;900&family=JetBrains+Mono:wght@400;600&display=swap');

:root {
  --bg-base:    #F8FAFC;
  --bg-surface: #FFFFFF;
  --bg-card:    #FFFFFF;
  --bg-hover:   #F1F5F9;
  --bg-active:  #E0F2FE;

  --border:     rgba(15,23,42,0.08);
  --border-hi:  rgba(15,23,42,0.14);

  --text-primary:   #0F172A;
  --text-secondary: #475569;
  --text-muted:     #94A3B8;

  --cyan:   #0EA5E9;
  --violet: #8B5CF6;
  --green:  #10B981;
  --red:    #EF4444;
  --amber:  #F59E0B;
  --pink:   #EC4899;

  --sidebar-w: 248px;
  --header-h: 60px;
}

*, *::before, *::after { box-sizing:border-box; margin:0; padding:0; }
html, body, #root { height:100%; overflow:hidden; }
body {
  font-family:'Inter',sans-serif;
  background:#F8FAFC;
  color:var(--text-primary);
}

/* Scrollbar */
::-webkit-scrollbar { width:4px; height:4px; }
::-webkit-scrollbar-track { background:transparent; }
::-webkit-scrollbar-thumb { background:rgba(255,255,255,0.1); border-radius:4px; }
::-webkit-scrollbar-thumb:hover { background:rgba(255,255,255,0.18); }

/* Form elements */
input, select, textarea {
  background:#FFFFFF;
  border:1px solid var(--border-hi);
  color:var(--text-primary);
  border-radius:10px;
  padding:10px 14px;
  font-family:'Inter',sans-serif;
  font-size:13.5px;
  outline:none;
  width:100%;
  transition:border-color 0.2s, box-shadow 0.2s, background 0.2s;
}
input:hover, select:hover, textarea:hover { border-color:rgba(255,255,255,0.18); }
input:focus, select:focus, textarea:focus {
  border-color:#38BDF8;
  background:rgba(56,189,248,0.05);
  box-shadow:0 0 0 3px rgba(56,189,248,0.12);
}
input::placeholder { color:var(--text-muted); }
input[type="date"]::-webkit-calendar-picker-indicator { filter:invert(0.4); cursor:pointer; }
input[type="checkbox"] { width:15px; height:15px; accent-color:var(--cyan); cursor:pointer; flex-shrink:0; }
select option { background:#1E293B; }
textarea { resize:vertical; min-height:80px; }
button { cursor:pointer; font-family:'Inter',sans-serif; border:none; outline:none; transition:all 0.15s; -webkit-font-smoothing:antialiased; }
button:active { transform:scale(0.97); }
a { color:var(--cyan); text-decoration:none; }
a:hover { text-decoration:underline; }

/* Layout */
.app-shell {
  display:grid;
  grid-template-columns:var(--sidebar-w) 1fr;
  grid-template-rows:var(--header-h) 1fr;
  height:100vh;
  overflow:hidden;
}
.topbar {
  grid-column:1 / -1;
  grid-row:1;
  background:rgba(255,255,255,0.95);
  backdrop-filter:blur(20px);
  border-bottom:1px solid var(--border);
  display:flex;
  align-items:center;
  padding:0 20px 0 0;
  gap:12px;
  position:relative;
  z-index:50;
}
.topbar-logo {
  width:var(--sidebar-w);
  padding:0 20px;
  display:flex;
  align-items:center;
  gap:10px;
  flex-shrink:0;
  border-right:1px solid var(--border);
  height:100%;
}
.sidebar {
  grid-column:1;
  grid-row:2;
  background:var(--bg-surface);
  border-right:1px solid var(--border);
  overflow-y:auto;
  padding:12px 10px 20px;
  display:flex;
  flex-direction:column;
  gap:2px;
}
.main-content {
  grid-column:2;
  grid-row:2;
  overflow-y:auto;
  padding:28px 28px 48px;
  background:var(--bg-base);
}

/* Sidebar nav item */
.nav-item {
  display:flex;
  align-items:center;
  gap:10px;
  padding:9px 12px;
  border-radius:10px;
  cursor:pointer;
  transition:all 0.15s;
  color:var(--text-secondary);
  font-size:13px;
  font-weight:500;
  position:relative;
}
.nav-item:hover { background:var(--bg-hover); color:var(--text-primary); }
.nav-item.active {
  background:rgba(56,189,248,0.12);
  color:var(--cyan);
  font-weight:600;
}
.nav-item.active::before {
  content:'';
  position:absolute;
  left:0; top:25%; bottom:25%;
  width:3px;
  background:var(--cyan);
  border-radius:0 3px 3px 0;
}
.nav-section { font-size:10px; color:var(--text-muted); font-weight:700; letter-spacing:0.08em; text-transform:uppercase; padding:14px 12px 6px; }
.nav-badge { background:rgba(56,189,248,0.2); color:var(--cyan); font-size:10px; font-weight:700; border-radius:10px; padding:1px 7px; margin-left:auto; }
.nav-badge.red { background:rgba(251,113,133,0.2); color:var(--red); }

/* Cards */
.card {
  background:#FFFFFF;
  border:1px solid var(--border);
  border-radius:16px;
  transition:border-color 0.2s, box-shadow 0.2s;
}
.card:hover { border-color:var(--border-hi); }
.card-glass {
  background:rgba(255,255,255,0.03);
  backdrop-filter:blur(12px);
  border:1px solid rgba(255,255,255,0.08);
  border-radius:16px;
}

/* Stat cards */
.stat-grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(160px,1fr)); gap:14px; margin-bottom:24px; }
.stat-card {
  background:var(--bg-card);
  border:1px solid var(--border);
  border-radius:16px;
  padding:20px;
  position:relative;
  overflow:hidden;
  cursor:pointer;
  transition:all 0.2s;
}
.stat-card::after {
  content:'';
  position:absolute;
  top:0; right:0;
  width:80px; height:80px;
  border-radius:50%;
  filter:blur(24px);
  opacity:0.18;
  transition:opacity 0.2s;
}
.stat-card:hover::after { opacity:0.32; }
.stat-card:hover { transform:translateY(-2px); box-shadow:0 8px 32px rgba(0,0,0,0.4); }
.stat-val { font-size:32px; font-weight:800; line-height:1; font-variant-numeric:tabular-nums; margin-bottom:6px; }
.stat-lbl { font-size:11px; color:var(--text-secondary); font-weight:600; letter-spacing:0.03em; }
.stat-sub { font-size:10px; color:var(--text-muted); margin-top:3px; }

/* Table */
.data-table { width:100%; border-collapse:collapse; }
.data-table th {
  font-size:10px; font-weight:700; color:var(--text-muted);
  text-transform:uppercase; letter-spacing:0.07em;
  padding:10px 14px; text-align:left;
  border-bottom:1px solid var(--border);
  white-space:nowrap;
}
.data-table td { padding:13px 14px; border-bottom:1px solid rgba(255,255,255,0.04); vertical-align:middle; }
.data-table tr:last-child td { border-bottom:none; }
.data-table tbody tr { transition:background 0.1s; cursor:pointer; }
.data-table tbody tr:hover td { background:var(--bg-hover); }
.data-table tbody tr.selected-row td { background:#E0F2FE; }

/* Buttons */
.btn { display:inline-flex; align-items:center; gap:7px; padding:9px 18px; border-radius:10px; font-size:13px; font-weight:600; transition:all 0.15s; white-space:nowrap; }
.btn-primary { background:var(--cyan); color:#050D1F; }
.btn-primary:hover { background:#7DD3FC; box-shadow:0 4px 20px rgba(56,189,248,0.35); }
.btn-secondary { background:#FFFFFF;
  border:1px solid #CBD5E1;
  color:#0F172A; }
.btn-secondary:hover {background:#F8FAFC; }
.btn-danger { background:rgba(251,113,133,0.12); color:var(--red); border:1px solid rgba(251,113,133,0.25); }
.btn-danger:hover { background:rgba(251,113,133,0.2); }
.btn-sm { padding:6px 13px; font-size:12px; border-radius:8px; }
.btn-icon { width:34px; height:34px; border-radius:9px; display:inline-flex; align-items:center; justify-content:center; background:rgba(255,255,255,0.06); color:var(--text-secondary); font-size:15px; }
.btn-icon:hover { background:rgba(255,255,255,0.1); color:var(--text-primary); }

/* Badges */
.badge { display:inline-flex; align-items:center; gap:4px; padding:3px 10px; border-radius:20px; font-size:11px; font-weight:600; letter-spacing:0.02em; white-space:nowrap; }
.chip { display:inline-flex; align-items:center; gap:4px; padding:3px 9px; border-radius:7px; font-size:11px; font-weight:500; background:rgba(255,255,255,0.06); color:var(--text-secondary); border:1px solid var(--border); }

/* Modal */
.modal-overlay {
  position:fixed; inset:0;
  background:rgba(15,23,42,0.25);
  backdrop-filter:blur(8px);
  z-index:400;
  display:flex; align-items:center; justify-content:center;
  padding:16px;
  animation:fadeIn 0.15s ease;
}
.modal-box {
  background:var(--bg-card);
  border:1px solid var(--border-hi);
  border-radius:20px;
  width:100%; max-height:92vh; overflow-y:auto;
  box-shadow:0 32px 80px rgba(0,0,0,0.7), 0 0 0 1px rgba(255,255,255,0.05);
  animation:slideUp 0.2s ease;
}
@keyframes fadeIn { from{opacity:0} to{opacity:1} }
@keyframes slideUp { from{opacity:0;transform:translateY(16px)} to{opacity:1;transform:translateY(0)} }

/* Form */
.form-grid { display:grid; grid-template-columns:1fr 1fr; gap:16px; }
.form-label { font-size:11px; color:var(--text-secondary); font-weight:600; display:block; margin-bottom:6px; text-transform:uppercase; letter-spacing:0.05em; }
.form-group { display:flex; flex-direction:column; }
.form-group.span2 { grid-column:span 2; }

/* Kanban */
.kanban-wrap { display:flex; gap:12px; padding-bottom:12px; width:max-content; }
.kanban-col { width:220px; background:var(--bg-card); border:1px solid var(--border); border-radius:14px; display:flex; flex-direction:column; max-height:calc(100vh - 200px); }
.kanban-col-header { padding:12px 14px; display:flex; align-items:center; justify-content:space-between; border-bottom:1px solid var(--border); flex-shrink:0; }
.kanban-cards { padding:8px; display:flex; flex-direction:column; gap:7px; overflow-y:auto; flex:1; }
.kanban-card { background:var(--bg-surface); border:1px solid var(--border); border-radius:10px; padding:12px; cursor:pointer; transition:all 0.15s; }
.kanban-card:hover { border-color:var(--border-hi); transform:translateY(-2px); box-shadow:0 6px 20px rgba(0,0,0,0.35); }

/* Timeline */
.timeline { display:flex; flex-direction:column; }
.tl-item { display:flex; gap:12px; padding-bottom:14px; }
.tl-dot { width:8px; height:8px; border-radius:50%; background:var(--cyan); flex-shrink:0; margin-top:4px; box-shadow:0 0 8px rgba(56,189,248,0.6); }
.tl-line { width:1px; flex:1; background:var(--border); margin-top:4px; margin-left:3px; }

/* Priority */
.pri-high   { background:rgba(251,113,133,0.12); color:var(--red);   border:1px solid rgba(251,113,133,0.25); }
.pri-medium { background:rgba(252,211,77,0.12);  color:var(--amber); border:1px solid rgba(252,211,77,0.25);  }
.pri-low    { background:rgba(52,211,153,0.12);  color:var(--green); border:1px solid rgba(52,211,153,0.25);  }

/* Progress bar */
.prog-bar { background:rgba(255,255,255,0.06); border-radius:8px; overflow:hidden; height:6px; }
.prog-fill { height:100%; border-radius:8px; transition:width 0.7s cubic-bezier(0.4,0,0.2,1); }

/* Alert strip */
.alert-item { display:flex; align-items:center; gap:12px; padding:11px 16px; border-radius:10px; border:1px solid; margin-bottom:8px; }

/* Divider */
.divider { height:1px; background:var(--border); margin:12px 0; }

/* Page header */
.page-header { display:flex; align-items:center; justify-content:space-between; margin-bottom:24px; flex-wrap:wrap; gap:12px; }
.page-title { font-size:22px; font-weight:800; letter-spacing:-0.3px; }
.page-subtitle { font-size:13px; color:var(--text-secondary); margin-top:3px; }

/* Filter bar */
.filter-bar { display:flex; gap:10px; flex-wrap:wrap; margin-bottom:16px; align-items:center; }
.filter-bar input { max-width:300px; flex:1; min-width:160px; }
.filter-bar select { width:auto; min-width:130px; }

/* Bulk bar */
.bulk-bar { display:flex; align-items:center; gap:10px; padding:10px 16px; background:rgba(56,189,248,0.08); border:1px solid rgba(56,189,248,0.2); border-radius:12px; margin-bottom:12px; flex-wrap:wrap; }

/* Empty state */
.empty { text-align:center; padding:80px 20px; }
.empty-icon { font-size:56px; margin-bottom:16px; opacity:0.5; }
.empty-title { font-size:18px; font-weight:700; color:var(--text-secondary); }
.empty-sub { font-size:13px; color:var(--text-muted); margin-top:6px; }

/* Tooltip (custom) */
.custom-tooltip { background:var(--bg-card); border:1px solid var(--border-hi); border-radius:10px; padding:10px 14px; font-size:12px; }

/* Animations */
.fade-in { animation:fadeIn 0.25s ease; }

/* Responsive */
@media(max-width:900px) {
  .app-shell { grid-template-columns:1fr; }
  .topbar-logo { display:none; }
  .sidebar { display:none; }
  .main-content { grid-column:1; }
}
@media(max-width:640px) {
  .form-grid { grid-template-columns:1fr; }
  .form-group.span2 { grid-column:1; }
  .hide-sm { display:none!important; }
  .main-content { padding:16px 14px 40px; }
}

/* Gradient text */
.grad-text {
  background:linear-gradient(135deg,var(--cyan),var(--violet));
  -webkit-background-clip:text;
  -webkit-text-fill-color:transparent;
  background-clip:text;
}

/* Glow effects */
.glow-cyan { box-shadow:0 0 24px rgba(56,189,248,0.25); }
.glow-green { box-shadow:0 0 24px rgba(52,211,153,0.25); }

/* Scrollable x */
.scroll-x { overflow-x:auto; }
`;

// ─────────────────────────────────────────────────────────────────────────────
// EXPORT HELPERS
// ─────────────────────────────────────────────────────────────────────────────
const STAGE_XCOLORS = {
  bookmarked:"FF94A3B8",applied:"FF38BDF8",shortlisted:"FFA78BFA",
  assessment:"FFFCD34D",interview:"FFFB923C",hr_round:"FFF472B6",
  offer:"FF86EFAC",selected:"FF34D399",rejected:"FFFB7185",
  ghosted:"FF64748B",withdrawn:"FFCBD5E1",
};
const appToRow = (a) => ({
  "Company": a.company||"", "Role": a.role||"", "Location": a.location||"",
  "Work Type": a.workType||"", "Location Type": a.locationType||"",
  "Stage": STAGES.find(s=>s.key===a.stage)?.label||a.stage||"",
  "Priority": a.priority||"", "Applied Date": a.appliedDate||"",
  "Deadline": a.deadline||"", "Follow-up Date": a.followUpDate||"",
  "Expected CTC": a.ctc||"", "Source": a.source||"",
  "JD URL": a.jdUrl||"",
  "Days Since Applied": a.appliedDate ? daysDiff(a.appliedDate) : "",
  "Notes": (a.notes||"").replace(/\n/g," "),
});

function exportExcel(apps) {
  const wb = XLSX.utils.book_new();
  const allRows = apps.map(appToRow);
  const ws1 = XLSX.utils.json_to_sheet(allRows.length ? allRows : [{}]);
  ws1["!cols"] = [{wch:22},{wch:22},{wch:16},{wch:12},{wch:14},{wch:18},{wch:10},{wch:14},{wch:14},{wch:16},{wch:14},{wch:14},{wch:36},{wch:18},{wch:40}];
  const hStyle = { font:{bold:true,color:{rgb:"FF050D1F"},sz:11}, fill:{fgColor:{rgb:"FF38BDF8"}}, alignment:{horizontal:"center",vertical:"center"} };
  Object.keys(allRows[0]||{}).forEach((_,ci) => { const ca = XLSX.utils.encode_cell({r:0,c:ci}); if(ws1[ca]) ws1[ca].s = hStyle; });
  apps.forEach((a,ri) => {
    const hex = STAGE_XCOLORS[a.stage]||"FF94A3B8";
    const sc = XLSX.utils.encode_cell({r:ri+1,c:5});
    if(ws1[sc]) ws1[sc].s = { fill:{fgColor:{rgb:hex}}, font:{bold:true,color:{rgb:"FF050D1F"}}, alignment:{horizontal:"center"} };
    Object.keys(allRows[0]||{}).forEach((_,ci) => {
      if(ci===5) return;
      const cell = XLSX.utils.encode_cell({r:ri+1,c:ci});
      if(ws1[cell]) ws1[cell].s = { fill:{fgColor:{rgb:ri%2===0?"FF111C33":"FF0D1526"}}, font:{color:{rgb:"FFF0F6FF"}}, alignment:{vertical:"center",wrapText:ci===14} };
    });
  });
  ws1["!freeze"] = {xSplit:0,ySplit:1};
  XLSX.utils.book_append_sheet(wb, ws1, "All Applications");

  const ws2 = XLSX.utils.json_to_sheet(STAGES.map(s=>({ Stage:s.label, Count:apps.filter(a=>a.stage===s.key).length, "% of Total": apps.length ? ((apps.filter(a=>a.stage===s.key).length/apps.length)*100).toFixed(1)+"%" : "0%" })));
  ws2["!cols"] = [{wch:24},{wch:10},{wch:14}];
  XLSX.utils.book_append_sheet(wb, ws2, "Pipeline Summary");

  const activeRows = apps.filter(a=>ACTIVE_STAGES.includes(a.stage)).map(appToRow);
  const ws3 = XLSX.utils.json_to_sheet(activeRows.length ? activeRows : [{Note:"No active applications"}]);
  ws3["!cols"] = ws1["!cols"];
  XLSX.utils.book_append_sheet(wb, ws3, "Active Pipeline");

  const logRows = [];
  apps.forEach(a => (a.timeline||[]).forEach(t => logRows.push({ Company:a.company, Role:a.role, Date:t.date?fmt(t.date):"", Activity:t.note })));
  const ws4 = XLSX.utils.json_to_sheet(logRows.length ? logRows : [{Note:"No activity logged"}]);
  ws4["!cols"] = [{wch:22},{wch:22},{wch:16},{wch:50}];
  XLSX.utils.book_append_sheet(wb, ws4, "Activity Log");

  XLSX.writeFile(wb, `HireTrack-${today()}.xlsx`);
}
function exportCSV(apps) {
  const cols = Object.keys(appToRow(apps[0]||{}));
  const rows = apps.map(a => Object.values(appToRow(a)).map(v=>`"${String(v).replace(/"/g,'""')}"`).join(","));
  const blob = new Blob([[cols.join(","),...rows].join("\n")],{type:"text/csv"});
  Object.assign(document.createElement("a"),{href:URL.createObjectURL(blob),download:`HireTrack-${today()}.csv`}).click();
}

// ─────────────────────────────────────────────────────────────────────────────
// TINY UI COMPONENTS
// ─────────────────────────────────────────────────────────────────────────────
function StageBadge({ stageKey, sm }) {
  const s = STAGES.find(x=>x.key===stageKey)||STAGES[0];
  return (
    <span className="badge" style={{ background:s.bg, color:s.color, border:`1px solid ${s.glow}`, fontSize:sm?10:11 }}>
      <span>{s.icon}</span> {s.label}
    </span>
  );
}

function PriBadge({ p }) {
  const cls = { high:"pri-high", medium:"pri-medium", low:"pri-low" };
  const lbl = { high:"● High", medium:"● Med", low:"● Low" };
  return <span className={`badge ${cls[p]||cls.medium}`} style={{ fontSize:10 }}>{lbl[p]||lbl.medium}</span>;
}

function Avatar({ name, size=32 }) {
  const initials = (name||"?").split(" ").map(w=>w[0]).slice(0,2).join("").toUpperCase();
  const hue = name ? name.charCodeAt(0)*15%360 : 200;
  return (
    <div style={{ width:size, height:size, borderRadius:size*0.28, background:`hsl(${hue},55%,28%)`, border:`1px solid hsl(${hue},55%,38%)`, display:"flex", alignItems:"center", justifyContent:"center", fontSize:size*0.38, fontWeight:700, color:`hsl(${hue},80%,75%)`, flexShrink:0, fontFamily:"'JetBrains Mono',monospace" }}>
      {initials}
    </div>
  );
}

function Lbl({ children }) {
  return <label className="form-label">{children}</label>;
}

function FG({ label, children, span }) {
  return <div className={`form-group${span?" span2":""}`}><Lbl>{label}</Lbl>{children}</div>;
}

function CustomTooltip({ active, payload, label }) {
  if (!active||!payload?.length) return null;
  return (
    <div className="custom-tooltip">
      <div style={{ fontWeight:700, marginBottom:4 }}>{label}</div>
      {payload.map((p,i)=>(
        <div key={i} style={{ color:p.fill||p.color, fontSize:12 }}>{p.name}: <strong>{p.value}</strong></div>
      ))}
    </div>
  );
}

function ExportMenu({ apps }) {
  const [open,setOpen] = useState(false);
  const ref = useRef();
  useEffect(() => {
    const h = e => { if(ref.current&&!ref.current.contains(e.target)) setOpen(false); };
    document.addEventListener("mousedown",h);
    return ()=>document.removeEventListener("mousedown",h);
  },[]);
  return (
    <div ref={ref} style={{ position:"relative" }}>
      <button className="btn btn-secondary btn-sm" onClick={()=>setOpen(o=>!o)}>
        <span>⬇</span> Export <span style={{ color:varSecondary, fontSize:10 }}>▾</span>
      </button>
      {open && (
        <div style={{ position:"absolute", top:"calc(100% + 8px)", right:0, background:"#111C33", border:"1px solid rgba(255,255,255,0.1)", borderRadius:14, padding:6, zIndex:500, minWidth:220, boxShadow:"0 20px 60px rgba(0,0,0,0.6)" }}>
          {[
            { icon:"📊", title:"Excel (.xlsx)", sub:"4 sheets · styled · filterable", fn:()=>exportExcel(apps) },
            { icon:"📄", title:"CSV (.csv)", sub:"Plain text · universal", fn:()=>exportCSV(apps) },
          ].map(opt=>(
            <button key={opt.title} onClick={()=>{opt.fn();setOpen(false);}}
              style={{ width:"100%", display:"flex", alignItems:"center", gap:12, padding:"11px 14px", borderRadius:10, background:"transparent", color:"var(--text-primary)", textAlign:"left", transition:"background 0.1s" }}
              onMouseEnter={e=>e.currentTarget.style.background="rgba(255,255,255,0.06)"}
              onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
              <span style={{ fontSize:22 }}>{opt.icon}</span>
              <div>
                <div style={{ fontWeight:700, fontSize:13 }}>{opt.title}</div>
                <div style={{ fontSize:11, color:"var(--text-muted)", marginTop:1 }}>{opt.sub}</div>
              </div>
            </button>
          ))}
        </div>
      )}
    </div>
  );
}
const varSecondary = "var(--text-secondary)";

// ─────────────────────────────────────────────────────────────────────────────
// APPLICATION FORM
// ─────────────────────────────────────────────────────────────────────────────
function AppForm({ initial, onSave, onCancel }) {
  const [f,setF] = useState({ ...EMPTY_FORM, ...(initial||{}) });
  const set = (k,v) => setF(p=>({...p,[k]:v}));
  return (
    <div style={{ display:"flex", flexDirection:"column", gap:18 }}>
      <div className="form-grid">
        <FG label="Company Name *"><input placeholder="e.g. Razorpay, Zepto" value={f.company} onChange={e=>set("company",e.target.value)} /></FG>
        <FG label="Role / Position *"><input placeholder="e.g. SDE-1, Product Intern" value={f.role} onChange={e=>set("role",e.target.value)} /></FG>
        <FG label="City / Location"><input placeholder="e.g. Bangalore, Delhi" value={f.location} onChange={e=>set("location",e.target.value)} /></FG>
        <FG label="Work Type">
          <select value={f.workType} onChange={e=>set("workType",e.target.value)}>
            {WORK_TYPES.map(t=><option key={t}>{t}</option>)}
          </select>
        </FG>
        <FG label="Location Type">
          <select value={f.locationType} onChange={e=>set("locationType",e.target.value)}>
            {LOC_TYPES.map(t=><option key={t}>{t}</option>)}
          </select>
        </FG>
        <FG label="Current Stage">
          <select value={f.stage} onChange={e=>set("stage",e.target.value)}>
            {STAGES.map(s=><option key={s.key} value={s.key}>{s.icon} {s.label}</option>)}
          </select>
        </FG>
        <FG label="Applied Date"><input type="date" value={f.appliedDate} onChange={e=>set("appliedDate",e.target.value)} /></FG>
        <FG label="Application Deadline"><input type="date" value={f.deadline} onChange={e=>set("deadline",e.target.value)} /></FG>
        <FG label="Follow-up Reminder"><input type="date" value={f.followUpDate} onChange={e=>set("followUpDate",e.target.value)} /></FG>
        <FG label="Priority">
          <select value={f.priority} onChange={e=>set("priority",e.target.value)}>
            <option value="high">🔴 High Priority</option>
            <option value="medium">🟡 Medium Priority</option>
            <option value="low">🟢 Low Priority</option>
          </select>
        </FG>
        <FG label="Expected CTC / Stipend"><input placeholder="e.g. 12 LPA, ₹25,000/month" value={f.ctc} onChange={e=>set("ctc",e.target.value)} /></FG>
        <FG label="Source / Platform">
          <select value={f.source} onChange={e=>set("source",e.target.value)}>
            <option value="">— Select Source —</option>
            {SOURCES.map(s=><option key={s}>{s}</option>)}
          </select>
        </FG>
        <FG label="Job Description URL" span><input placeholder="https://..." value={f.jdUrl} onChange={e=>set("jdUrl",e.target.value)} /></FG>
        <FG label="Notes / Next Steps" span>
          <textarea placeholder="Key contacts, prep notes, what to follow up on…" value={f.notes} onChange={e=>set("notes",e.target.value)} />
        </FG>
      </div>
      <div style={{ display:"flex", gap:10, justifyContent:"flex-end", paddingTop:4, borderTop:"1px solid var(--border)" }}>
        <button className="btn btn-secondary" onClick={onCancel}>Cancel</button>
        <button className="btn btn-primary" onClick={()=>{ if(!f.company.trim()) return alert("Company name is required"); if(!f.role.trim()) return alert("Role is required"); onSave(f); }}>
          {initial?.id ? "Save Changes" : "Add Application"}
        </button>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// DETAIL DRAWER (right-side panel)
// ─────────────────────────────────────────────────────────────────────────────
function DetailDrawer({ app, onClose, onEdit, onDelete, onUpdateStage, onAddNote }) {
  const [note,setNote] = useState("");
  const [tab,setTab]   = useState("info");
  const days     = daysDiff(app.appliedDate);
  const deadDays = app.deadline ? daysDiff(app.deadline) : null;
  const s = STAGES.find(x=>x.key===app.stage)||STAGES[0];

  const logNote = () => { if(note.trim()) { onAddNote(note.trim()); setNote(""); } };

  return (
    <div style={{ position:"fixed", inset:0, zIndex:300, display:"flex" }} onClick={onClose}>
      {/* scrim */}
      <div style={{ flex:1, background:"rgba(4,8,20,0.6)", backdropFilter:"blur(4px)" }} />
      {/* panel */}
      <div onClick={e=>e.stopPropagation()} style={{ width:480, maxWidth:"96vw", background:"var(--bg-card)", borderLeft:"1px solid var(--border-hi)", height:"100%", overflow:"auto", display:"flex", flexDirection:"column", boxShadow:"-24px 0 80px rgba(0,0,0,0.6)", animation:"slideDrawer 0.22s ease" }}>
        <style>{`@keyframes slideDrawer{from{transform:translateX(40px);opacity:0}to{transform:translateX(0);opacity:1}}`}</style>

        {/* Drawer header */}
        <div style={{ padding:"20px 24px 0", flexShrink:0 }}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:16 }}>
            <div style={{ display:"flex", gap:12, alignItems:"flex-start" }}>
              <Avatar name={app.company} size={44} />
              <div>
                <div style={{ fontSize:18, fontWeight:800, letterSpacing:"-0.2px" }}>{app.company}</div>
                <div style={{ color:"var(--text-secondary)", fontSize:13, marginTop:2 }}>{app.role} · {app.workType}</div>
              </div>
            </div>
            <button className="btn-icon" onClick={onClose} style={{ fontSize:18 }}>✕</button>
          </div>

          {/* Stage pill + meta chips */}
          <div style={{ display:"flex", flexWrap:"wrap", gap:7, paddingBottom:16, borderBottom:"1px solid var(--border)" }}>
            <StageBadge stageKey={app.stage} />
            <PriBadge p={app.priority} />
            {app.location && <span className="chip">📍 {app.location} · {app.locationType}</span>}
            {days!==null && <span className="chip">{days===0?"Applied today":`${days}d ago`}</span>}
            {deadDays!==null && (
              <span className="chip" style={{ color:deadDays<0?"var(--red)":deadDays<=3?"var(--amber)":undefined }}>
                {deadDays<0?`⚠ Deadline +${Math.abs(deadDays)}d past`:`⏳ Due in ${deadDays}d`}
              </span>
            )}
          </div>

          {/* Sub-tabs */}
          <div style={{ display:"flex", gap:2, padding:"10px 0" }}>
            {["info","stage","log"].map(t=>(
              <button key={t} onClick={()=>setTab(t)}
                style={{ padding:"7px 14px", borderRadius:8, fontSize:12, fontWeight:600, background:tab===t?"rgba(56,189,248,0.15)":"transparent", color:tab===t?"var(--cyan)":"var(--text-muted)", border:tab===t?"1px solid rgba(56,189,248,0.3)":"1px solid transparent", textTransform:"capitalize" }}>
                {t==="info"?"📋 Info":t==="stage"?"🔄 Stage":"📜 Log"}
              </button>
            ))}
          </div>
        </div>

        {/* Tab content */}
        <div style={{ padding:"0 24px 24px", flex:1, overflow:"auto" }}>
          {tab==="info" && (
            <div style={{ display:"flex", flexDirection:"column", gap:0 }}>
              {[
                ["Applied On",    fmt(app.appliedDate)],
                ["Deadline",      fmt(app.deadline)],
                ["Follow-up",     fmt(app.followUpDate)],
                ["Expected CTC",  app.ctc||"—"],
                ["Source",        app.source||"—"],
              ].map(([k,v])=>(
                <div key={k} style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"11px 0", borderBottom:"1px solid var(--border)" }}>
                  <span style={{ fontSize:12, color:"var(--text-muted)", fontWeight:600, textTransform:"uppercase", letterSpacing:"0.05em" }}>{k}</span>
                  <span style={{ fontSize:13, color:"var(--text-primary)", fontWeight:500 }}>{v}</span>
                </div>
              ))}
              {app.jdUrl && (
                <div style={{ padding:"11px 0", borderBottom:"1px solid var(--border)" }}>
                  <div style={{ fontSize:12, color:"var(--text-muted)", fontWeight:600, textTransform:"uppercase", letterSpacing:"0.05em", marginBottom:5 }}>JD Link</div>
                  <a href={app.jdUrl} target="_blank" rel="noreferrer" style={{ fontSize:12, wordBreak:"break-all" }}>{app.jdUrl}</a>
                </div>
              )}
              {app.notes && (
                <div style={{ padding:"11px 0" }}>
                  <div style={{ fontSize:12, color:"var(--text-muted)", fontWeight:600, textTransform:"uppercase", letterSpacing:"0.05em", marginBottom:8 }}>Notes</div>
                  <p style={{ fontSize:13, color:"var(--text-secondary)", whiteSpace:"pre-wrap", lineHeight:1.7, background:"rgba(255,255,255,0.03)", padding:"12px 14px", borderRadius:10, border:"1px solid var(--border)" }}>{app.notes}</p>
                </div>
              )}
            </div>
          )}

          {tab==="stage" && (
            <div>
              <p style={{ fontSize:12, color:"var(--text-muted)", marginBottom:14 }}>Click any stage to move this application.</p>
              <div style={{ display:"flex", flexDirection:"column", gap:7 }}>
                {STAGES.map(st=>{
                  const active = app.stage===st.key;
                  return (
                    <button key={st.key} onClick={()=>onUpdateStage(st.key)}
                      style={{ display:"flex", alignItems:"center", gap:12, padding:"11px 14px", borderRadius:10, background:active?st.bg:"rgba(255,255,255,0.03)", border:`1px solid ${active?st.glow:"transparent"}`, color:active?st.color:"var(--text-secondary)", textAlign:"left", fontWeight:active?700:500, fontSize:13, transition:"all 0.15s" }}
                      onMouseEnter={e=>!active&&(e.currentTarget.style.background="rgba(255,255,255,0.06)")}
                      onMouseLeave={e=>!active&&(e.currentTarget.style.background="rgba(255,255,255,0.03)")}>
                      <span style={{ fontSize:16 }}>{st.icon}</span>
                      <span style={{ flex:1 }}>{st.label}</span>
                      {active && <span style={{ fontSize:16 }}>✓</span>}
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {tab==="log" && (
            <div>
              <div style={{ display:"flex", gap:8, marginBottom:16 }}>
                <input placeholder="Add a note, update, or reminder…" value={note} onChange={e=>setNote(e.target.value)} onKeyDown={e=>e.key==="Enter"&&logNote()} style={{ flex:1 }} />
                <button className="btn btn-primary btn-sm" onClick={logNote}>Log</button>
              </div>
              <div className="timeline">
                {[...(app.timeline||[])].reverse().map((e,i,arr)=>(
                  <div key={i} className="tl-item">
                    <div style={{ display:"flex", flexDirection:"column", alignItems:"center", width:8 }}>
                      <div className="tl-dot" />
                      {i<arr.length-1 && <div className="tl-line" />}
                    </div>
                    <div style={{ paddingBottom:4 }}>
                      <div style={{ fontSize:13, color:"var(--text-primary)", lineHeight:1.5 }}>{e.note}</div>
                      <div style={{ fontSize:11, color:"var(--text-muted)", marginTop:3 }}>{fmt(e.date)}</div>
                    </div>
                  </div>
                ))}
                {!(app.timeline?.length) && <p style={{ color:"var(--text-muted)", fontSize:13 }}>No activity logged yet.</p>}
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div style={{ padding:"14px 24px", borderTop:"1px solid var(--border)", display:"flex", gap:10, flexShrink:0 }}>
          <button className="btn btn-danger btn-sm" onClick={()=>{if(confirm(`Delete "${app.company}"?`))onDelete();}}>🗑 Delete</button>
          <div style={{ flex:1 }} />
          <button className="btn btn-secondary btn-sm" onClick={onEdit}>✏️ Edit</button>
        </div>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// DASHBOARD PAGE
// ─────────────────────────────────────────────────────────────────────────────
function Dashboard({ apps, stats, onAdd, onCard }) {
  const recent = [...apps].sort((a,b)=>new Date(b.createdAt||0)-new Date(a.createdAt||0)).slice(0,5);
  const deadlineSoon = apps.filter(a=>{ const d=daysDiff(a.deadline); return d!==null&&d>=0&&d<=7&&!["selected","rejected","ghosted","withdrawn"].includes(a.stage); }).sort((a,b)=>daysDiff(a.deadline)-daysDiff(b.deadline));

  const pieData = STAGES.filter(s=>stats.byStage[s.key]>0).map(s=>({ name:s.label, value:stats.byStage[s.key], color:s.color }));

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <div className="page-title">Dashboard</div>
          <div className="page-subtitle">{new Date().toLocaleDateString("en-IN",{weekday:"long",day:"numeric",month:"long",year:"numeric"})}</div>
        </div>
        <button className="btn btn-primary" onClick={onAdd}><span style={{fontSize:16}}>+</span> New Application</button>
      </div>

      {/* Stat cards */}
      <div className="stat-grid">
        {[
          { label:"Total Tracked",    val:stats.total,               color:"#38BDF8", glow:"#38BDF8" },
          { label:"Active Pipeline",  val:stats.active,              color:"#A78BFA", glow:"#A78BFA" },
          { label:"Bookmarked",       val:stats.byStage.bookmarked||0, color:"#94A3B8", glow:"#94A3B8", sub:"yet to apply" },
          { label:"Selected 🏆",      val:stats.byStage.selected||0,  color:"#34D399", glow:"#34D399" },
          { label:"Response Rate",    val:`${stats.responseRate}%`,  color:"#FCD34D", glow:"#FCD34D", sub:"got any response" },
          { label:"Rejected",         val:stats.byStage.rejected||0, color:"#FB7185", glow:"#FB7185" },
        ].map(c=>(
          <div key={c.label} className="stat-card" style={{ cursor:"default" }}>
            <div className="stat-val" style={{ color:c.color }}>{c.val}</div>
            <div className="stat-lbl">{c.label}</div>
            {c.sub && <div className="stat-sub">{c.sub}</div>}
            <div style={{ position:"absolute", top:0, right:0, width:80, height:80, borderRadius:"50%", background:c.glow, filter:"blur(28px)", opacity:0.2, pointerEvents:"none" }} />
          </div>
        ))}
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:16, marginBottom:16 }}>
        {/* Pipeline flow */}
        <div className="card" style={{ padding:22 }}>
          <div style={{ fontWeight:700, fontSize:15, marginBottom:18 }}>Pipeline Overview</div>
          {STAGES.slice(1,8).map(s=>{
            const count = stats.byStage[s.key]||0;
            const pct = stats.total?(count/stats.total)*100:0;
            return (
              <div key={s.key} style={{ display:"flex", alignItems:"center", gap:12, marginBottom:10 }}>
                <div style={{ width:20, textAlign:"center", fontSize:14 }}>{s.icon}</div>
                <div style={{ width:100, fontSize:11, color:s.color, fontWeight:600, whiteSpace:"nowrap" }}>{s.label}</div>
                <div style={{ flex:1 }}>
                  <div className="prog-bar">
                    <div className="prog-fill" style={{ width:`${pct}%`, background:s.color }} />
                  </div>
                </div>
                <div style={{ width:22, textAlign:"right", fontSize:12, fontWeight:700, color:"var(--text-primary)" }}>{count}</div>
              </div>
            );
          })}
        </div>

        {/* Pie chart */}
        <div className="card" style={{ padding:22 }}>
          <div style={{ fontWeight:700, fontSize:15, marginBottom:4 }}>Stage Distribution</div>
          {pieData.length>0 ? (
            <ResponsiveContainer width="100%" height={220}>
              <PieChart>
                <Pie data={pieData} cx="50%" cy="50%" innerRadius={55} outerRadius={85} paddingAngle={3} dataKey="value">
                  {pieData.map((entry,i)=><Cell key={i} fill={entry.color} />)}
                </Pie>
                <Tooltip content={<CustomTooltip />} />
              </PieChart>
            </ResponsiveContainer>
          ) : (
            <div style={{ textAlign:"center", padding:"40px 0", color:"var(--text-muted)", fontSize:13 }}>Add applications to see distribution</div>
          )}
        </div>
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:16 }}>
        {/* Recent activity */}
        <div className="card" style={{ padding:22 }}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16 }}>
            <div style={{ fontWeight:700, fontSize:15 }}>Recently Added</div>
          </div>
          {recent.length===0 ? (
            <div style={{ color:"var(--text-muted)", fontSize:13, textAlign:"center", padding:"20px 0" }}>No applications yet</div>
          ) : recent.map(a=>(
            <div key={a.id} onClick={()=>onCard(a)} style={{ display:"flex", alignItems:"center", gap:12, padding:"10px 0", borderBottom:"1px solid var(--border)", cursor:"pointer" }}
              onMouseEnter={e=>e.currentTarget.style.opacity="0.75"} onMouseLeave={e=>e.currentTarget.style.opacity="1"}>
              <Avatar name={a.company} size={36} />
              <div style={{ flex:1, minWidth:0 }}>
                <div style={{ fontWeight:600, fontSize:13, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{a.company}</div>
                <div style={{ color:"var(--text-secondary)", fontSize:11, marginTop:1 }}>{a.role}</div>
              </div>
              <StageBadge stageKey={a.stage} sm />
            </div>
          ))}
        </div>

        {/* Deadlines */}
        <div className="card" style={{ padding:22 }}>
          <div style={{ fontWeight:700, fontSize:15, marginBottom:16 }}>Upcoming Deadlines</div>
          {deadlineSoon.length===0 ? (
            <div style={{ color:"var(--text-muted)", fontSize:13, textAlign:"center", padding:"20px 0" }}>
              <div style={{ fontSize:28, marginBottom:8 }}>✅</div>No urgent deadlines
            </div>
          ) : deadlineSoon.map(a=>{
            const d = daysDiff(a.deadline);
            return (
              <div key={a.id} onClick={()=>onCard(a)} style={{ display:"flex", alignItems:"center", gap:12, padding:"10px 0", borderBottom:"1px solid var(--border)", cursor:"pointer" }}>
                <div style={{ width:42, height:42, borderRadius:10, background:d===0?"rgba(251,113,133,0.15)":d<=2?"rgba(252,211,77,0.12)":"rgba(56,189,248,0.08)", display:"flex", flexDirection:"column", alignItems:"center", justifyContent:"center" }}>
                  <div style={{ fontSize:15, fontWeight:800, color:d===0?"var(--red)":d<=2?"var(--amber)":"var(--cyan)", lineHeight:1 }}>{d}</div>
                  <div style={{ fontSize:9, color:"var(--text-muted)", letterSpacing:"0.05em" }}>DAYS</div>
                </div>
                <div style={{ flex:1 }}>
                  <div style={{ fontWeight:600, fontSize:13 }}>{a.company}</div>
                  <div style={{ fontSize:11, color:"var(--text-secondary)" }}>{a.role}</div>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// LIST PAGE
// ─────────────────────────────────────────────────────────────────────────────
function ListPage({ apps, onCard, onAdd }) {
  const [search,setSearch]   = useState("");
  const [fStage,setFS]       = useState("all");
  const [fPri,setFP]         = useState("all");
  const [fWork,setFW]        = useState("all");
  const [sort,setSort]       = useState("date_desc");
  const [selected,setSelected] = useState(new Set());
  const [bulkStageVal,setBSV]  = useState("");

  const filtered = useMemo(()=>{
    let r = apps;
    if(search){ const q=search.toLowerCase(); r=r.filter(a=>a.company.toLowerCase().includes(q)||a.role.toLowerCase().includes(q)||(a.location||"").toLowerCase().includes(q)||(a.source||"").toLowerCase().includes(q)); }
    if(fStage!=="all") r=r.filter(a=>a.stage===fStage);
    if(fPri!=="all")   r=r.filter(a=>a.priority===fPri);
    if(fWork!=="all")  r=r.filter(a=>a.workType===fWork);
    return r.slice().sort((a,b)=>{
      if(sort==="date_desc") return new Date(b.appliedDate||0)-new Date(a.appliedDate||0);
      if(sort==="date_asc")  return new Date(a.appliedDate||0)-new Date(b.appliedDate||0);
      if(sort==="company")   return a.company.localeCompare(b.company);
      if(sort==="priority")  return ["high","medium","low"].indexOf(a.priority)-["high","medium","low"].indexOf(b.priority);
      return 0;
    });
  },[apps,search,fStage,fPri,fWork,sort]);

  const toggle = id => setSelected(s=>{ const n=new Set(s); n.has(id)?n.delete(id):n.add(id); return n; });
  const toggleAll = () => setSelected(s=>s.size===filtered.length?new Set():new Set(filtered.map(a=>a.id)));

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <div className="page-title">Applications</div>
          <div className="page-subtitle">{apps.length} total · {filtered.length} shown</div>
        </div>
        <button className="btn btn-primary" onClick={onAdd}><span style={{fontSize:16}}>+</span> Add New</button>
      </div>

      <div className="filter-bar">
        <input placeholder="🔍  Search company, role, location, source…" value={search} onChange={e=>setSearch(e.target.value)} />
        <select value={fStage} onChange={e=>setFS(e.target.value)}>
          <option value="all">All Stages</option>
          {STAGES.map(s=><option key={s.key} value={s.key}>{s.icon} {s.label}</option>)}
        </select>
        <select value={fPri} onChange={e=>setFP(e.target.value)}>
          <option value="all">All Priority</option>
          <option value="high">🔴 High</option>
          <option value="medium">🟡 Medium</option>
          <option value="low">🟢 Low</option>
        </select>
        <select value={fWork} onChange={e=>setFW(e.target.value)}>
          <option value="all">All Types</option>
          {WORK_TYPES.map(t=><option key={t}>{t}</option>)}
        </select>
        <select value={sort} onChange={e=>setSort(e.target.value)}>
          <option value="date_desc">Newest First</option>
          <option value="date_asc">Oldest First</option>
          <option value="company">Company A–Z</option>
          <option value="priority">By Priority</option>
        </select>
      </div>

      {selected.size>0 && (
        <div className="bulk-bar">
          <span style={{ fontSize:13, fontWeight:700, color:"var(--cyan)" }}>{selected.size} selected</span>
          <select value={bulkStageVal} onChange={e=>setBSV(e.target.value)} style={{ width:"auto", minWidth:160, fontSize:12, padding:"6px 12px" }}>
            <option value="">Move to stage…</option>
            {STAGES.map(s=><option key={s.key} value={s.key}>{s.icon} {s.label}</option>)}
          </select>
          <button className="btn btn-sm" style={{ background:"rgba(56,189,248,0.15)", color:"var(--cyan)" }}
            onClick={()=>{ if(bulkStageVal) { onCard({ _bulkStage:true, ids:[...selected], stage:bulkStageVal }); setSelected(new Set()); setBSV(""); } }}>
            Apply
          </button>
          <button className="btn btn-danger btn-sm" onClick={()=>{ if(confirm(`Delete ${selected.size} application(s)?`)) { onCard({ _bulkDelete:true, ids:[...selected] }); setSelected(new Set()); } }}>
            🗑 Delete
          </button>
          <button className="btn btn-secondary btn-sm" onClick={()=>setSelected(new Set())}>Clear</button>
        </div>
      )}

      {filtered.length===0 ? (
        <div className="card empty">
          <div className="empty-icon">📭</div>
          <div className="empty-title">{apps.length===0?"No applications yet":"No results found"}</div>
          <div className="empty-sub">{apps.length===0?"Click '+ Add New' to track your first application":"Try adjusting your filters"}</div>
          {apps.length===0 && <button className="btn btn-primary" style={{ marginTop:20 }} onClick={onAdd}>+ Add First Application</button>}
        </div>
      ) : (
        <div className="card" style={{ overflow:"hidden" }}>
          <div style={{ overflowX:"auto" }}>
            <table className="data-table" style={{ minWidth:700 }}>
              <thead>
                <tr>
                  <th style={{ width:40 }}><input type="checkbox" checked={selected.size===filtered.length&&filtered.length>0} onChange={toggleAll} /></th>
                  <th>Company / Role</th>
                  <th className="hide-sm">Location</th>
                  <th className="hide-sm">Applied</th>
                  <th className="hide-sm">Age</th>
                  <th>Stage</th>
                  <th className="hide-sm">Priority</th>
                  <th className="hide-sm">Source</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map(a=>{
                  const days = daysDiff(a.appliedDate);
                  const dd   = a.deadline ? daysDiff(a.deadline) : null;
                  const overdue = dd!==null&&dd<0&&!["selected","rejected","ghosted","withdrawn"].includes(a.stage);
                  const soon    = dd!==null&&dd>=0&&dd<=3;
                  return (
                    <tr key={a.id} className={selected.has(a.id)?"selected-row":""} onClick={()=>onCard(a)}
                      style={{ outline:overdue?"1px solid rgba(251,113,133,0.15)":"none" }}>
                      <td onClick={e=>e.stopPropagation()} style={{ width:40 }}>
                        <input type="checkbox" checked={selected.has(a.id)} onChange={()=>toggle(a.id)} />
                      </td>
                      <td>
                        <div style={{ display:"flex", alignItems:"center", gap:10 }}>
                          <Avatar name={a.company} size={34} />
                          <div>
                            <div style={{ fontWeight:700, fontSize:13 }}>{a.company}</div>
                            <div style={{ color:"var(--text-secondary)", fontSize:11, marginTop:1 }}>{a.role} · <span style={{ color:"var(--text-muted)" }}>{a.workType}</span></div>
                            {(overdue||soon) && (
                              <span style={{ fontSize:10, color:overdue?"var(--red)":"var(--amber)", fontWeight:600, display:"inline-flex", alignItems:"center", gap:3, marginTop:3 }}>
                                {overdue?`⚠ Deadline passed`:`⏳ Due in ${dd}d`}
                              </span>
                            )}
                          </div>
                        </div>
                      </td>
                      <td className="hide-sm" style={{ fontSize:12, color:"var(--text-secondary)" }}>{a.location||"—"} <span style={{ color:"var(--text-muted)" }}>· {a.locationType}</span></td>
                      <td className="hide-sm" style={{ fontSize:12, color:"var(--text-muted)" }}>{fmtShort(a.appliedDate)}</td>
                      <td className="hide-sm" style={{ fontSize:12, fontWeight:600, color:days>30?"var(--red)":days>14?"var(--amber)":"var(--text-muted)" }}>{days!==null?`${days}d`:"—"}</td>
                      <td><StageBadge stageKey={a.stage} sm /></td>
                      <td className="hide-sm"><PriBadge p={a.priority} /></td>
                      <td className="hide-sm" style={{ fontSize:11, color:"var(--text-muted)" }}>{a.source||"—"}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
      <div style={{ fontSize:11, color:"var(--text-muted)", marginTop:10, textAlign:"right" }}>{filtered.length} of {apps.length} applications</div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// KANBAN PAGE
// ─────────────────────────────────────────────────────────────────────────────
function KanbanPage({ apps, onCard }) {
  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <div className="page-title">Pipeline Board</div>
          <div className="page-subtitle">Drag-style visual overview of all stages</div>
        </div>
      </div>
      <div className="scroll-x">
        <div className="kanban-wrap">
          {STAGES.map(s=>{
            const cols = apps.filter(a=>a.stage===s.key);
            return (
              <div key={s.key} className="kanban-col">
                <div className="kanban-col-header">
                  <div style={{ display:"flex", alignItems:"center", gap:7 }}>
                    <span style={{ fontSize:14 }}>{s.icon}</span>
                    <span style={{ fontSize:11, fontWeight:700, color:s.color, textTransform:"uppercase", letterSpacing:"0.06em" }}>{s.label}</span>
                  </div>
                  <span className="badge" style={{ background:s.bg, color:s.color, border:`1px solid ${s.glow}`, fontSize:11 }}>{cols.length}</span>
                </div>
                <div className="kanban-cards">
                  {cols.map(a=>{
                    const days = daysDiff(a.appliedDate);
                    const dd   = a.deadline ? daysDiff(a.deadline) : null;
                    return (
                      <div key={a.id} className="kanban-card" onClick={()=>onCard(a)}
                        onMouseEnter={e=>e.currentTarget.style.borderColor=s.color}
                        onMouseLeave={e=>e.currentTarget.style.borderColor="var(--border)"}>
                        <div style={{ display:"flex", alignItems:"flex-start", gap:8, marginBottom:8 }}>
                          <Avatar name={a.company} size={28} />
                          <div style={{ flex:1, minWidth:0 }}>
                            <div style={{ fontWeight:700, fontSize:12, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{a.company}</div>
                            <div style={{ fontSize:11, color:"var(--text-secondary)", marginTop:1, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{a.role}</div>
                          </div>
                        </div>
                        <div style={{ display:"flex", gap:5, flexWrap:"wrap", alignItems:"center" }}>
                          <PriBadge p={a.priority} />
                          {days!==null&&<span style={{ fontSize:10, color:"var(--text-muted)" }}>{days}d</span>}
                        </div>
                        {dd!==null&&dd>=0&&dd<=3&&(
                          <div style={{ marginTop:7, fontSize:10, color:dd===0?"var(--red)":"var(--amber)", fontWeight:600 }}>⏳ Due in {dd}d</div>
                        )}
                        {a.location&&<div style={{ fontSize:10, color:"var(--text-muted)", marginTop:4 }}>📍 {a.location}</div>}
                      </div>
                    );
                  })}
                  {cols.length===0&&<div style={{ fontSize:11, color:"var(--text-muted)", textAlign:"center", padding:"16px 0", opacity:0.5 }}>Empty</div>}
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// STATS PAGE
// ─────────────────────────────────────────────────────────────────────────────
function StatsPage({ apps, stats }) {
  const monthData = useMemo(()=>{
    const b={};
    apps.forEach(a=>{ if(!a.appliedDate) return; const k=a.appliedDate.slice(0,7); b[k]=(b[k]||0)+1; });
    return Object.entries(b).sort().slice(-8).map(([k,v])=>({ month:new Date(k+"-01").toLocaleDateString("en-IN",{month:"short",year:"2-digit"}), Applications:v }));
  },[apps]);

  const sourceData = useMemo(()=>{
    const b={};
    apps.forEach(a=>{ const k=a.source||"Unknown"; b[k]=(b[k]||0)+1; });
    return Object.entries(b).sort((a,b)=>b[1]-a[1]).slice(0,6).map(([name,value])=>({ name, value }));
  },[apps]);

  return (
    <div className="fade-in">
      <div className="page-header">
        <div className="page-title">Analytics</div>
      </div>

      {/* KPI row */}
      <div className="stat-grid" style={{ marginBottom:20 }}>
        {[
          { label:"Total Tracked",    val:stats.total,               c:"#38BDF8" },
          { label:"Active Pipeline",  val:stats.active,              c:"#A78BFA" },
          { label:"Response Rate",    val:`${stats.responseRate}%`,  c:"#FCD34D" },
          { label:"Selection Rate",   val:`${stats.selectRate}%`,    c:"#34D399" },
          { label:"High Priority",    val:apps.filter(a=>a.priority==="high").length, c:"#FB7185" },
          { label:"Deadlines Set",    val:apps.filter(a=>a.deadline).length, c:"#FB923C" },
        ].map(c=>(
          <div key={c.label} className="stat-card">
            <div className="stat-val" style={{ color:c.c, fontSize:26 }}>{c.val}</div>
            <div className="stat-lbl">{c.label}</div>
            <div style={{ position:"absolute", top:0, right:0, width:60, height:60, borderRadius:"50%", background:c.c, filter:"blur(24px)", opacity:0.15, pointerEvents:"none" }} />
          </div>
        ))}
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"3fr 2fr", gap:16, marginBottom:16 }}>
        {/* Monthly chart */}
        <div className="card" style={{ padding:24 }}>
          <div style={{ fontWeight:700, fontSize:15, marginBottom:20 }}>Monthly Application Volume</div>
          {monthData.length>0 ? (
            <ResponsiveContainer width="100%" height={220}>
              <BarChart data={monthData} margin={{ top:5,right:10,bottom:5,left:-20 }}>
                <XAxis dataKey="month" tick={{ fill:"#4A5A7A", fontSize:11 }} axisLine={false} tickLine={false} />
                <YAxis tick={{ fill:"#4A5A7A", fontSize:11 }} axisLine={false} tickLine={false} allowDecimals={false} />
                <Tooltip content={<CustomTooltip />} cursor={{ fill:"rgba(56,189,248,0.07)" }} />
                <Bar dataKey="Applications" radius={[6,6,0,0]}>
                  {monthData.map((_,i)=><Cell key={i} fill={i===monthData.length-1?"#38BDF8":"#1E3A5F"} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          ) : <div style={{ textAlign:"center", padding:"40px 0", color:"var(--text-muted)" }}>Apply to jobs to see trends</div>}
        </div>

        {/* Source breakdown */}
        <div className="card" style={{ padding:24 }}>
          <div style={{ fontWeight:700, fontSize:15, marginBottom:20 }}>By Source</div>
          {sourceData.map(({name,value},i)=>{
            const pct = stats.total?(value/stats.total)*100:0;
            const colors=["#38BDF8","#A78BFA","#34D399","#FCD34D","#FB923C","#FB7185"];
            return (
              <div key={name} style={{ marginBottom:12 }}>
                <div style={{ display:"flex", justifyContent:"space-between", marginBottom:5 }}>
                  <span style={{ fontSize:12, color:"var(--text-secondary)" }}>{name}</span>
                  <span style={{ fontSize:12, fontWeight:700 }}>{value}</span>
                </div>
                <div className="prog-bar" style={{ height:7 }}>
                  <div className="prog-fill" style={{ width:`${pct}%`, background:colors[i%colors.length] }} />
                </div>
              </div>
            );
          })}
          {!sourceData.length&&<div style={{ color:"var(--text-muted)", fontSize:13 }}>No data yet</div>}
        </div>
      </div>

      {/* Stage breakdown full */}
      <div className="card" style={{ padding:24 }}>
        <div style={{ fontWeight:700, fontSize:15, marginBottom:20 }}>Full Pipeline Breakdown</div>
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(280px,1fr))", gap:10 }}>
          {STAGES.map(s=>{
            const count = stats.byStage[s.key]||0;
            const pct = stats.total?(count/stats.total)*100:0;
            return (
              <div key={s.key} style={{ background:"rgba(255,255,255,0.03)", borderRadius:10, padding:"12px 14px", border:"1px solid var(--border)", display:"flex", alignItems:"center", gap:12 }}>
                <span style={{ fontSize:18 }}>{s.icon}</span>
                <div style={{ flex:1 }}>
                  <div style={{ display:"flex", justifyContent:"space-between", marginBottom:6 }}>
                    <span style={{ fontSize:12, fontWeight:600, color:s.color }}>{s.label}</span>
                    <span style={{ fontSize:13, fontWeight:800 }}>{count}</span>
                  </div>
                  <div className="prog-bar" style={{ height:5 }}>
                    <div className="prog-fill" style={{ width:`${pct}%`, background:s.color }} />
                  </div>
                  <div style={{ fontSize:10, color:"var(--text-muted)", marginTop:4 }}>{pct.toFixed(1)}% of total</div>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// ALERTS PAGE
// ─────────────────────────────────────────────────────────────────────────────
function AlertsPage({ apps, onCard, onUpdateStage }) {
  const now = new Date();
  const overdue    = apps.filter(a=>a.deadline&&new Date(a.deadline)<now&&!["selected","rejected","ghosted","withdrawn"].includes(a.stage));
  const deadSoon   = apps.filter(a=>{ const d=daysDiff(a.deadline); return d!==null&&d>=0&&d<=7&&!["selected","rejected","ghosted","withdrawn"].includes(a.stage); });
  const followSoon = apps.filter(a=>{ const d=daysDiff(a.followUpDate); return d!==null&&d>=0&&d<=7; });
  const noResp     = apps.filter(a=>a.stage==="applied"&&daysDiff(a.appliedDate)>14);
  const bookmarked = apps.filter(a=>a.stage==="bookmarked");

  const Section = ({ title, icon, color, items, renderItem }) => items.length===0 ? null : (
    <div className="card" style={{ padding:22, marginBottom:16 }}>
      <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:16 }}>
        <span style={{ fontSize:20 }}>{icon}</span>
        <div style={{ fontWeight:700, fontSize:15, color }}>{title}</div>
        <span className="badge" style={{ background:`${color}22`, color, border:`1px solid ${color}44`, marginLeft:"auto" }}>{items.length}</span>
      </div>
      {items.map(renderItem)}
    </div>
  );

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <div className="page-title">Alerts & Reminders</div>
          <div className="page-subtitle">Stay on top of deadlines, follow-ups, and bookmarks</div>
        </div>
      </div>

      {overdue.length===0&&deadSoon.length===0&&followSoon.length===0&&noResp.length===0 && (
        <div className="card" style={{ padding:32, textAlign:"center", marginBottom:16 }}>
          <div style={{ fontSize:48, marginBottom:12 }}>✅</div>
          <div style={{ fontWeight:700, fontSize:16, color:"var(--green)" }}>All clear!</div>
          <div style={{ color:"var(--text-muted)", fontSize:13, marginTop:6 }}>No urgent actions needed right now.</div>
        </div>
      )}

      <Section title="Overdue Deadlines" icon="🚨" color="var(--red)" items={overdue} renderItem={a=>(
        <div key={a.id} className="alert-item" style={{ borderColor:"rgba(251,113,133,0.2)", background:"rgba(251,113,133,0.06)", cursor:"pointer" }} onClick={()=>onCard(a)}>
          <Avatar name={a.company} size={36} />
          <div style={{ flex:1 }}>
            <div style={{ fontWeight:600, fontSize:13 }}>{a.company} — {a.role}</div>
            <div style={{ fontSize:11, color:"var(--red)", marginTop:2 }}>Deadline was {fmt(a.deadline)} ({Math.abs(daysDiff(a.deadline))} days ago)</div>
          </div>
          <StageBadge stageKey={a.stage} sm />
        </div>
      )} />

      <Section title="Deadlines This Week" icon="⏳" color="var(--amber)" items={deadSoon} renderItem={a=>(
        <div key={a.id} className="alert-item" style={{ borderColor:"rgba(252,211,77,0.2)", background:"rgba(252,211,77,0.05)", cursor:"pointer" }} onClick={()=>onCard(a)}>
          <div style={{ width:42, height:42, borderRadius:10, background:"rgba(252,211,77,0.1)", display:"flex", flexDirection:"column", alignItems:"center", justifyContent:"center", flexShrink:0 }}>
            <div style={{ fontSize:16, fontWeight:800, color:"var(--amber)", lineHeight:1 }}>{daysDiff(a.deadline)}</div>
            <div style={{ fontSize:9, color:"var(--text-muted)" }}>DAYS</div>
          </div>
          <div style={{ flex:1 }}>
            <div style={{ fontWeight:600, fontSize:13 }}>{a.company} — {a.role}</div>
            <div style={{ fontSize:11, color:"var(--text-secondary)", marginTop:2 }}>Deadline: {fmt(a.deadline)}</div>
          </div>
          <StageBadge stageKey={a.stage} sm />
        </div>
      )} />

      <Section title="Follow-up Reminders" icon="📬" color="var(--cyan)" items={followSoon} renderItem={a=>(
        <div key={a.id} className="alert-item" style={{ borderColor:"rgba(56,189,248,0.2)", background:"rgba(56,189,248,0.05)", cursor:"pointer" }} onClick={()=>onCard(a)}>
          <Avatar name={a.company} size={36} />
          <div style={{ flex:1 }}>
            <div style={{ fontWeight:600, fontSize:13 }}>{a.company} — {a.role}</div>
            <div style={{ fontSize:11, color:"var(--text-secondary)", marginTop:2 }}>Follow up by {fmt(a.followUpDate)}</div>
          </div>
          <StageBadge stageKey={a.stage} sm />
        </div>
      )} />

      <Section title="No Response (14+ days)" icon="👻" color="var(--text-muted)" items={noResp} renderItem={a=>(
        <div key={a.id} className="alert-item" style={{ borderColor:"rgba(100,116,139,0.2)", background:"rgba(100,116,139,0.05)", cursor:"pointer" }} onClick={()=>onCard(a)}>
          <Avatar name={a.company} size={36} />
          <div style={{ flex:1 }}>
            <div style={{ fontWeight:600, fontSize:13 }}>{a.company} — {a.role}</div>
            <div style={{ fontSize:11, color:"var(--text-muted)", marginTop:2 }}>Applied {daysDiff(a.appliedDate)} days ago · no response</div>
          </div>
          <button className="btn btn-sm" style={{ background:"rgba(100,116,139,0.15)", color:"var(--text-secondary)", fontSize:11 }} onClick={e=>{ e.stopPropagation(); onUpdateStage(a.id,"ghosted"); }}>
            Mark Ghosted
          </button>
        </div>
      )} />

      {bookmarked.length>0 && (
        <div className="card" style={{ padding:22 }}>
          <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:16 }}>
            <span style={{ fontSize:20 }}>🔖</span>
            <div style={{ fontWeight:700, fontSize:15 }}>Bookmarked — Not Yet Applied</div>
            <span className="badge" style={{ background:"rgba(148,163,184,0.15)", color:"var(--text-secondary)", border:"1px solid rgba(148,163,184,0.25)", marginLeft:"auto" }}>{bookmarked.length}</span>
          </div>
          {bookmarked.map(a=>(
            <div key={a.id} style={{ display:"flex", alignItems:"center", gap:12, padding:"10px 0", borderBottom:"1px solid var(--border)" }}>
              <Avatar name={a.company} size={34} />
              <div style={{ flex:1, cursor:"pointer" }} onClick={()=>onCard(a)}>
                <div style={{ fontWeight:600, fontSize:13 }}>{a.company}</div>
                <div style={{ fontSize:11, color:"var(--text-secondary)", marginTop:1 }}>{a.role} · {a.locationType}</div>
              </div>
              <button className="btn btn-sm" style={{ background:"rgba(56,189,248,0.12)", color:"var(--cyan)", border:"1px solid rgba(56,189,248,0.25)" }} onClick={()=>onUpdateStage(a.id,"applied")}>
                Mark Applied →
              </button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// ROOT APP
// ─────────────────────────────────────────────────────────────────────────────
export default function App() {
  const [apps,    setApps]    = useState([]);
  const [page,    setPage]    = useState("dashboard");
  const [modal,   setModal]   = useState(null);
  const [editApp, setEditApp] = useState(null);
  const [detail,  setDetail]  = useState(null);
  const [loaded,  setLoaded]  = useState(false);

  // Persistence
  useEffect(()=>{
    (async()=>{
      try { const r=await window.storage.get("ht_v3"); if(r?.value) setApps(JSON.parse(r.value)); } catch{}
      setLoaded(true);
    })();
  },[]);
  const persist = useCallback(async next=>{ setApps(next); try{await window.storage.set("ht_v3",JSON.stringify(next));}catch{} },[]);

  // CRUD
  const addApp = f => { const s=STAGES.find(x=>x.key===f.stage); persist([{...f,id:uid(),createdAt:new Date().toISOString(),timeline:[{date:new Date().toISOString(),note:`Added · Stage: ${s?.label}`}]},...apps]); setModal(null); };
  const updateApp = f => { const next=apps.map(a=>a.id===f.id?{...f,timeline:a.timeline||[]}:a); persist(next); setModal(null); setDetail(d=>d?.id===f.id?next.find(x=>x.id===f.id):d); };
  const deleteApp = id => { persist(apps.filter(a=>a.id!==id)); setDetail(null); };
  const updateStage = (id,stage) => { const s=STAGES.find(x=>x.key===stage); const next=apps.map(a=>a.id===id?{...a,stage,timeline:[...(a.timeline||[]),{date:new Date().toISOString(),note:`Stage → ${s?.label}`}]}:a); persist(next); setDetail(d=>d?.id===id?next.find(x=>x.id===id):d); };
  const addNote = (id,note) => { const next=apps.map(a=>a.id===id?{...a,timeline:[...(a.timeline||[]),{date:new Date().toISOString(),note}]}:a); persist(next); setDetail(d=>d?.id===id?next.find(x=>x.id===id):d); };
  const bulkDelete = ids => persist(apps.filter(a=>!ids.includes(a.id)));
  const bulkStage  = (ids,stage) => { const s=STAGES.find(x=>x.key===stage); persist(apps.map(a=>ids.includes(a.id)?{...a,stage,timeline:[...(a.timeline||[]),{date:new Date().toISOString(),note:`Stage → ${s?.label} (bulk)`}]}:a)); };

  // Stats
  const stats = useMemo(()=>{
    const total=apps.length;
    const byStage=Object.fromEntries(STAGES.map(s=>[s.key,apps.filter(a=>a.stage===s.key).length]));
    const active=ACTIVE_STAGES.reduce((s,k)=>s+(byStage[k]||0),0);
    const responseRate=total?Math.round(((total-(byStage.bookmarked||0)-(byStage.applied||0)-(byStage.ghosted||0))/total)*100):0;
    const selectRate=total?Math.round(((byStage.selected||0)/total)*100):0;
    return{total,byStage,active,responseRate,selectRate};
  },[apps]);

  // Alert count
  const alertCount = useMemo(()=>{
    const dd = apps.filter(a=>{ const d=daysDiff(a.deadline); return d!==null&&d>=0&&d<=7&&!["selected","rejected","ghosted","withdrawn"].includes(a.stage); }).length;
    const fu = apps.filter(a=>{ const d=daysDiff(a.followUpDate); return d!==null&&d>=0&&d<=7; }).length;
    return dd+fu;
  },[apps]);

  // Handle list page special actions (bulk)
  const handleCard = obj => {
    if(obj?._bulkDelete) { bulkDelete(obj.ids); return; }
    if(obj?._bulkStage)  { bulkStage(obj.ids,obj.stage); return; }
    setDetail(obj);
  };

  const openAdd  = ()=>{ setEditApp(null); setModal("add"); };
  const openEdit = a=>{ setEditApp(a); setDetail(null); setModal("edit"); };

  if(!loaded) return (
    <div style={{ display:"flex", alignItems:"center", justifyContent:"center", height:"100vh", background:"var(--bg-base)", flexDirection:"column", gap:14 }}>
      <div style={{ width:48, height:48, borderRadius:14, background:"linear-gradient(135deg,#38BDF8,#A78BFA)", display:"flex", alignItems:"center", justifyContent:"center", fontSize:24 }}>🚀</div>
      <div style={{ fontSize:14, fontWeight:600, color:"var(--text-secondary)" }}>Loading HireTrack…</div>
    </div>
  );

  const NAV = [
    { id:"dashboard", icon:"⊞", label:"Dashboard" },
    { id:"list",      icon:"☰", label:"Applications" },
    { id:"kanban",    icon:"⬛", label:"Pipeline Board" },
    { id:"stats",     icon:"↗", label:"Analytics" },
    { id:"alerts",    icon:"🔔", label:"Alerts", badge:alertCount||null },
  ];

  return (
    <>
      <style>{CSS}</style>
      <div className="app-shell">

        {/* ── TOP BAR ── */}
        <div className="topbar">
          <div className="topbar-logo">
            <div style={{ width:30, height:30, borderRadius:9, background:"linear-gradient(135deg,#38BDF8,#A78BFA)", display:"flex", alignItems:"center", justifyContent:"center", fontSize:15 }}>🚀</div>
            <div>
              <div style={{ fontSize:14, fontWeight:800, letterSpacing:"-0.2px" }} className="grad-text">HireTrack</div>
              <div style={{ fontSize:9, color:"var(--text-muted)", fontWeight:600, letterSpacing:"0.06em", textTransform:"uppercase" }}>Off-Campus</div>
            </div>
          </div>

          {/* Search */}
          <div style={{ flex:1, maxWidth:400, position:"relative" }}>
            <input placeholder="Quick search applications…" style={{ paddingLeft:36, height:36, fontSize:13 }}
              onChange={e=>{ if(e.target.value) setPage("list"); }} />
            <span style={{ position:"absolute", left:12, top:"50%", transform:"translateY(-50%)", color:"var(--text-muted)", fontSize:14 }}>🔍</span>
          </div>

          <div style={{ flex:1 }} />

          {/* Right actions */}
          <div style={{ display:"flex", gap:8, alignItems:"center" }}>
            <ExportMenu apps={apps} />
            <button className="btn btn-primary btn-sm" onClick={openAdd}>
              <span style={{ fontSize:15, lineHeight:1 }}>+</span> New Application
            </button>
          </div>
        </div>

        {/* ── SIDEBAR ── */}
        <div className="sidebar">
          <div className="nav-section">Menu</div>
          {NAV.map(n=>(
            <div key={n.id} className={`nav-item ${page===n.id?"active":""}`} onClick={()=>setPage(n.id)}>
              <span style={{ fontSize:15, width:20, textAlign:"center", flexShrink:0 }}>{n.icon}</span>
              <span>{n.label}</span>
              {n.badge>0 && <span className={`nav-badge ${n.id==="alerts"?"red":""}`}>{n.badge}</span>}
            </div>
          ))}

          <div className="nav-section" style={{ marginTop:8 }}>Stage Quick Filter</div>
          {STAGES.slice(0,7).map(s=>{
            const count=stats.byStage[s.key]||0;
            return count>0 ? (
              <div key={s.key} className="nav-item" onClick={()=>setPage("list")}
                style={{ fontSize:12, padding:"6px 12px" }}>
                <span style={{ width:8, height:8, borderRadius:"50%", background:s.color, flexShrink:0 }} />
                <span style={{ flex:1 }}>{s.label}</span>
                <span style={{ fontSize:11, color:"var(--text-muted)", fontWeight:600 }}>{count}</span>
              </div>
            ) : null;
          })}

          {/* Mini stats at bottom of sidebar */}
          <div style={{ marginTop:"auto", padding:"16px 4px 0" }}>
            <div style={{ background:"rgba(56,189,248,0.06)", border:"1px solid rgba(56,189,248,0.15)", borderRadius:12, padding:"14px" }}>
              <div style={{ fontSize:10, color:"var(--text-muted)", fontWeight:700, letterSpacing:"0.06em", textTransform:"uppercase", marginBottom:10 }}>Quick Stats</div>
              {[["Total",stats.total],["Active",stats.active],["Selected",stats.byStage.selected||0]].map(([k,v])=>(
                <div key={k} style={{ display:"flex", justifyContent:"space-between", fontSize:12, padding:"4px 0" }}>
                  <span style={{ color:"var(--text-secondary)" }}>{k}</span>
                  <span style={{ fontWeight:700, color:"var(--text-primary)" }}>{v}</span>
                </div>
              ))}
              <div style={{ marginTop:8, height:1, background:"var(--border)" }} />
              <div style={{ fontSize:11, color:"var(--cyan)", fontWeight:600, marginTop:8, textAlign:"center" }}>
                {stats.responseRate}% response rate
              </div>
            </div>
          </div>
        </div>

        {/* ── MAIN CONTENT ── */}
        <div className="main-content">
          {page==="dashboard" && <Dashboard apps={apps} stats={stats} onAdd={openAdd} onCard={setDetail} />}
          {page==="list"      && <ListPage  apps={apps} onCard={handleCard} onAdd={openAdd} />}
          {page==="kanban"    && <KanbanPage apps={apps} onCard={setDetail} />}
          {page==="stats"     && <StatsPage  apps={apps} stats={stats} />}
          {page==="alerts"    && <AlertsPage apps={apps} onCard={setDetail} onUpdateStage={updateStage} />}
        </div>
      </div>

      {/* ── ADD / EDIT MODAL ── */}
      {modal && (
        <div className="modal-overlay" onClick={()=>setModal(null)}>
          <div className="modal-box" style={{ maxWidth:740 }} onClick={e=>e.stopPropagation()}>
            <div style={{ padding:"22px 28px", borderBottom:"1px solid var(--border)", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
              <div>
                <div style={{ fontWeight:800, fontSize:18 }}>{modal==="add"?"Add New Application":"Edit Application"}</div>
                <div style={{ fontSize:12, color:"var(--text-muted)", marginTop:2 }}>{modal==="add"?"Track a new job you've applied to or bookmarked":"Update the details for this application"}</div>
              </div>
              <button className="btn-icon" onClick={()=>setModal(null)} style={{ fontSize:18 }}>✕</button>
            </div>
            <div style={{ padding:"24px 28px" }}>
              <AppForm initial={modal==="edit"?editApp:undefined} onSave={modal==="add"?addApp:updateApp} onCancel={()=>setModal(null)} />
            </div>
          </div>
        </div>
      )}

      {/* ── DETAIL DRAWER ── */}
      {detail && (
        <DetailDrawer
          app={detail}
          onClose={()=>setDetail(null)}
          onEdit={()=>openEdit(detail)}
          onDelete={()=>deleteApp(detail.id)}
          onUpdateStage={stage=>updateStage(detail.id,stage)}
          onAddNote={note=>addNote(detail.id,note)}
        />
      )}
    </>
  );
}
