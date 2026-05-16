import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

// ─── Constants ────────────────────────────────────────────────────────────────

const CATS = {
  food:      { label: "Food & Dining",     color: "#E8845A", icon: "🍜" },
  materials: { label: "Project Materials", color: "#5A9BE8", icon: "🔧" },
  other:     { label: "Other",             color: "#8E7CC3", icon: "📦" },
};

const fmt = (n) => `${(n || 0).toFixed(3)} JOD`;
const fmtS = (n) => (n || 0).toFixed(3);
const todayStr = () => new Date().toISOString().split("T")[0];
const thisMonthStr = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
};

// ─── Persistence ──────────────────────────────────────────────────────────────

const SKEY = "ann-tracker-v4";
const defaultState = () => ({
  dailyBudget: 5,
  monthlyBudget: 150,
  expenses: [],
});

async function loadData() {
  if (typeof window !== "undefined" && window.storage) {
    try {
      const r = await window.storage.get(SKEY);
      if (r && r.value) return JSON.parse(r.value);
    } catch (e) {}
  }
  try {
    const r = localStorage.getItem(SKEY);
    if (r) return JSON.parse(r);
  } catch {}
  return null;
}

async function saveData(d) {
  const s = JSON.stringify(d);
  if (typeof window !== "undefined" && window.storage) {
    try { await window.storage.set(SKEY, s); } catch {}
  }
  try { localStorage.setItem(SKEY, s); } catch {}
}

// ─── Excel Export / Import ────────────────────────────────────────────────────

function exportToExcel(data) {
  const { expenses, dailyBudget, monthlyBudget } = data;
  const wb = XLSX.utils.book_new();

  const txRows = expenses.map((e) => ({
    "Date": e.date,
    "Description": e.description,
    "Category": CATS[e.category]?.label || e.category,
    "Vendor / Location": e.vendor || e.project || "—",
    "Project": e.project || "—",
    "Amount (JOD)": parseFloat(e.amount.toFixed(3)),
  }));
  const txSheet = XLSX.utils.json_to_sheet(
    txRows.length ? txRows : [{ Date: "", Description: "No expenses yet", Category: "", "Vendor / Location": "", Project: "", "Amount (JOD)": 0 }]
  );
  txSheet["!cols"] = [{ wch: 12 }, { wch: 28 }, { wch: 20 }, { wch: 24 }, { wch: 18 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, txSheet, "All Transactions");

  const month = new Date().toISOString().slice(0, 7);
  const catRows = Object.entries(CATS).map(([k, cat]) => {
    const all = expenses.filter((e) => e.category === k);
    const mon = all.filter((e) => e.date.startsWith(month));
    return {
      "Category": cat.label,
      "All-Time Total (JOD)": parseFloat(all.reduce((s, e) => s + e.amount, 0).toFixed(3)),
      "This Month (JOD)": parseFloat(mon.reduce((s, e) => s + e.amount, 0).toFixed(3)),
      "Transactions": all.length,
    };
  });
  const catSheet = XLSX.utils.json_to_sheet(catRows);
  catSheet["!cols"] = [{ wch: 22 }, { wch: 20 }, { wch: 18 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, catSheet, "Category Summary");

  const vendorMap = {};
  expenses.forEach((e) => {
    const key = e.vendor || e.project || e.description || "Unknown";
    if (!vendorMap[key]) vendorMap[key] = { vendor: key, category: CATS[e.category]?.label || e.category, total: 0, count: 0, lastDate: "" };
    vendorMap[key].total += e.amount;
    vendorMap[key].count++;
    if (!vendorMap[key].lastDate || e.date > vendorMap[key].lastDate) vendorMap[key].lastDate = e.date;
  });
  const vendorRows = Object.values(vendorMap).sort((a, b) => b.total - a.total).map((v) => ({
    "Vendor / Location": v.vendor,
    "Category": v.category,
    "Total Spent (JOD)": parseFloat(v.total.toFixed(3)),
    "Purchases": v.count,
    "Last Purchase": v.lastDate,
  }));
  const vendorSheet = XLSX.utils.json_to_sheet(vendorRows.length ? vendorRows : [{}]);
  vendorSheet["!cols"] = [{ wch: 24 }, { wch: 20 }, { wch: 18 }, { wch: 10 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, vendorSheet, "By Vendor");

  const dailyRows = [];
  for (let i = 29; i >= 0; i--) {
    const d = new Date(); d.setDate(d.getDate() - i);
    const date = d.toISOString().split("T")[0];
    const dayExp = expenses.filter((e) => e.date === date);
    const total = dayExp.reduce((s, e) => s + e.amount, 0);
    dailyRows.push({
      "Date": date,
      "Total Spent (JOD)": parseFloat(total.toFixed(3)),
      "Daily Budget (JOD)": parseFloat(dailyBudget.toFixed(3)),
      "Over / Under (JOD)": parseFloat((dailyBudget - total).toFixed(3)),
      "Transactions": dayExp.length,
    });
  }
  const dailySheet = XLSX.utils.json_to_sheet(dailyRows);
  dailySheet["!cols"] = [{ wch: 12 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, dailySheet, "Daily Log");

  const monExp = expenses.filter((e) => e.date.startsWith(month));
  const monTotal = monExp.reduce((s, e) => s + e.amount, 0);
  const allTotal = expenses.reduce((s, e) => s + e.amount, 0);
  const budgetRows = [
    { "Metric": "Daily Budget",         "Value (JOD)": parseFloat(dailyBudget.toFixed(3)) },
    { "Metric": "Monthly Budget",       "Value (JOD)": parseFloat(monthlyBudget.toFixed(3)) },
    { "Metric": "Spent This Month",     "Value (JOD)": parseFloat(monTotal.toFixed(3)) },
    { "Metric": "Monthly Remaining",    "Value (JOD)": parseFloat((monthlyBudget - monTotal).toFixed(3)) },
    { "Metric": "All-Time Total Spent", "Value (JOD)": parseFloat(allTotal.toFixed(3)) },
    { "Metric": "Total Transactions",   "Value (JOD)": expenses.length },
    { "Metric": "Export Date",          "Value (JOD)": todayStr() },
  ];
  const budgetSheet = XLSX.utils.json_to_sheet(budgetRows);
  budgetSheet["!cols"] = [{ wch: 26 }, { wch: 16 }];
  XLSX.utils.book_append_sheet(wb, budgetSheet, "Budget Overview");

  const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  const blob = new Blob([wbout], { type: "application/octet-stream" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `expenses-${todayStr()}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function importFromExcel(file, onSuccess, onError) {
  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const wb = XLSX.read(e.target.result, { type: "binary" });
      const sheet = wb.Sheets["All Transactions"];
      if (!sheet) {
        onError("Could not find 'All Transactions' sheet. Only files exported from this tracker can be imported.");
        return;
      }
      const rows = XLSX.utils.sheet_to_json(sheet);
      const catMap = {};
      Object.entries(CATS).forEach(([k, cat]) => { catMap[cat.label.toLowerCase()] = k; });
      const imported = rows
        .filter((r) => r["Description"] && r["Amount (JOD)"])
        .map((r, i) => ({
          id: Date.now() + i,
          date: r["Date"] || todayStr(),
          description: r["Description"] || "",
          category: catMap[(r["Category"] || "").toLowerCase()] || "other",
          vendor: r["Vendor / Location"] === "—" ? "" : (r["Vendor / Location"] || ""),
          project: r["Project"] === "—" ? "" : (r["Project"] || ""),
          amount: parseFloat(r["Amount (JOD)"]) || 0,
        }));
      onSuccess(imported);
    } catch (err) {
      onError("Failed to read file. Make sure it's a valid .xlsx file.");
    }
  };
  reader.readAsBinaryString(file);
}

// ─── Helpers ──────────────────────────────────────────────────────────────────

function detectRepetitive(expenses) {
  const flags = new Set();
  const map = {};
  expenses.forEach((e) => {
    const key = (e.vendor || e.description || "").toLowerCase().trim();
    if (!key) return;
    if (!map[key]) map[key] = [];
    map[key].push(e.id);
  });
  Object.values(map).forEach((ids) => {
    if (ids.length >= 2) ids.forEach((id) => flags.add(id));
  });
  return flags;
}

function groupByVendor(expenses) {
  const map = {};
  expenses.forEach((e) => {
    const key = e.vendor || e.project || e.description || "Unknown";
    if (!map[key]) map[key] = { label: key, total: 0, count: 0 };
    map[key].total += e.amount;
    map[key].count++;
  });
  return Object.values(map).sort((a, b) => b.total - a.total);
}

function last7Days() {
  const days = [];
  for (let i = 6; i >= 0; i--) {
    const d = new Date();
    d.setDate(d.getDate() - i);
    days.push(d.toISOString().split("T")[0]);
  }
  return days;
}

function daysInMonth() {
  const d = new Date();
  return new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
}

function dayOfMonth() {
  return new Date().getDate();
}

// ─── Pie Chart ────────────────────────────────────────────────────────────────

function PieChart({ data, onSliceClick, selected }) {
  const size = 200, cx = size / 2, cy = size / 2;
  const outerR = 78, innerR = 46;
  const total = data.reduce((s, d) => s + d.value, 0);
  if (total === 0) return (
    <div style={{ textAlign: "center", color: "#3A3A4A", padding: "40px 0", fontSize: 12 }}>No expenses yet</div>
  );
  let angle = -Math.PI / 2;
  const slices = data.map((d) => {
    const sweep = (d.value / total) * 2 * Math.PI;
    const s = angle; angle += sweep;
    return { ...d, start: s, sweep, end: angle, pct: ((d.value / total) * 100).toFixed(1) };
  });
  const arcPath = (ocx, ocy, r, startA, endA) => {
    const x1 = ocx + r * Math.cos(startA), y1 = ocy + r * Math.sin(startA);
    const x2 = ocx + r * Math.cos(endA), y2 = ocy + r * Math.sin(endA);
    const large = endA - startA > Math.PI ? 1 : 0;
    return `M ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2}`;
  };
  return (
    <svg viewBox={`0 0 ${size} ${size}`} width="100%" style={{ maxWidth: 210, display: "block", margin: "0 auto" }}>
      {slices.map((s) => {
        const isSel = selected === s.key;
        const midA = s.start + s.sweep / 2;
        const ox = isSel ? Math.cos(midA) * 7 : 0, oy = isSel ? Math.sin(midA) * 7 : 0;
        const outer = arcPath(cx + ox, cy + oy, outerR, s.start, s.end);
        const inner = arcPath(cx + ox, cy + oy, innerR, s.end, s.start);
        const ix = cx + ox + innerR * Math.cos(s.end), iy = cy + oy + innerR * Math.sin(s.end);
        return (
          <g key={s.key} onClick={() => onSliceClick(s.key)} style={{ cursor: "pointer" }}>
            <path d={`${outer} L ${ix} ${iy} ${inner} Z`}
              fill={s.color} opacity={selected && !isSel ? 0.3 : 1} stroke="#0B0B0E" strokeWidth={2} />
          </g>
        );
      })}
      <text x={cx} y={cy - 9} textAnchor="middle" fill="#5A6A7A" fontSize="9" fontFamily="'DM Mono',monospace">MONTHLY</text>
      <text x={cx} y={cy + 9} textAnchor="middle" fill="#E8E4DC" fontSize="13" fontWeight="bold" fontFamily="'DM Mono',monospace">{fmtS(total)}</text>
      <text x={cx} y={cy + 22} textAnchor="middle" fill="#5A6A7A" fontSize="8" fontFamily="'DM Mono',monospace">JOD</text>
    </svg>
  );
}

// ─── Bar Chart ────────────────────────────────────────────────────────────────

function DailyBarChart({ expenses, dailyBudget }) {
  const days = last7Days();
  const byDay = {};
  days.forEach((d) => { byDay[d] = 0; });
  expenses.forEach((e) => { if (byDay[e.date] !== undefined) byDay[e.date] += e.amount; });
  const values = days.map((d) => byDay[d]);
  const maxVal = Math.max(...values, dailyBudget * 0.8, 0.001);
  const W = 260, H = 90, pad = 8, barW = 26;
  const spacing = (W - pad * 2) / days.length;
  return (
    <svg viewBox={`0 0 ${W} ${H + 28}`} width="100%" style={{ display: "block" }}>
      {dailyBudget > 0 && (() => {
        const y = pad + (1 - Math.min(dailyBudget / maxVal, 1)) * H;
        return <line x1={pad} y1={y} x2={W - pad} y2={y} stroke="#5AE8A0" strokeWidth={1} strokeDasharray="4 3" opacity={0.6} />;
      })()}
      {days.map((d, i) => {
        const val = byDay[d];
        const barH = val > 0 ? Math.max((val / maxVal) * H, 3) : 0;
        const x = pad + i * spacing + spacing / 2 - barW / 2;
        const y = pad + H - barH;
        const isToday = d === todayStr();
        const over = val > dailyBudget && dailyBudget > 0;
        const color = over ? "#E8845A" : isToday ? "#5AE8A0" : "#1E2A36";
        return (
          <g key={d}>
            <rect x={x} y={y} width={barW} height={barH || 0} fill={color} rx={2} opacity={0.9} />
            {val > 0 && (
              <text x={x + barW / 2} y={Math.max(y - 3, 10)} textAnchor="middle"
                fill={color} fontSize="6.5" fontFamily="'DM Mono',monospace">{fmtS(val)}</text>
            )}
            <text x={x + barW / 2} y={H + pad + 16} textAnchor="middle"
              fill={isToday ? "#E8E4DC" : "#5A6A7A"} fontSize="7.5" fontFamily="'DM Mono',monospace">
              {d.slice(5)}
            </text>
          </g>
        );
      })}
    </svg>
  );
}

// ─── Budget Ring ──────────────────────────────────────────────────────────────

function BudgetRing({ spent, budget, color, label, sublabel, size = 90 }) {
  const cx = size / 2, cy = size / 2, r = size / 2 - 8;
  const pct = budget > 0 ? Math.min(spent / budget, 1) : 0;
  const circumference = 2 * Math.PI * r;
  const dash = pct * circumference;
  const over = spent > budget && budget > 0;
  const ringColor = over ? "#E8845A" : color;
  return (
    <div style={{ textAlign: "center" }}>
      <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
        <circle cx={cx} cy={cy} r={r} fill="none" stroke="#1A1A24" strokeWidth={6} />
        <circle cx={cx} cy={cy} r={r} fill="none" stroke={ringColor} strokeWidth={6}
          strokeDasharray={`${dash} ${circumference}`}
          strokeLinecap="round"
          transform={`rotate(-90 ${cx} ${cy})`}
          opacity={0.9}
        />
        <text x={cx} y={cy - 5} textAnchor="middle" fill={ringColor} fontSize="11" fontWeight="bold" fontFamily="'DM Mono',monospace">
          {(pct * 100).toFixed(0)}%
        </text>
        <text x={cx} y={cy + 8} textAnchor="middle" fill="#5A6A7A" fontSize="7" fontFamily="'DM Mono',monospace">
          used
        </text>
      </svg>
      <div style={{ fontSize: 9, color: ringColor, fontWeight: 700, marginTop: 2 }}>{label}</div>
      <div style={{ fontSize: 8, color: "#5A6A7A" }}>{sublabel}</div>
    </div>
  );
}

// ─── Shared Components ────────────────────────────────────────────────────────

function ERow({ e, onDelete, repFlags }) {
  const cat = CATS[e.category];
  const rep = repFlags?.has(e.id);
  return (
    <div style={{
      background: "#111118", border: `1px solid ${rep ? "#E8845A2A" : "#1A1A24"}`,
      borderLeft: `3px solid ${cat.color}`, borderRadius: 6,
      padding: "10px 12px", marginBottom: 6,
      display: "flex", alignItems: "center", gap: 9,
    }}>
      <span style={{ fontSize: 15 }}>{cat.icon}</span>
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontSize: 12, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{e.description}</div>
        <div style={{ fontSize: 9, color: "#5A6A7A" }}>{e.vendor || e.project || cat.label} · {e.date}</div>
        {rep && <div style={{ fontSize: 8, color: "#E8845A" }}>⚠ repetitive</div>}
      </div>
      <div style={{ fontSize: 12, fontWeight: 700, color: cat.color, whiteSpace: "nowrap" }}>{fmt(e.amount)}</div>
      <button onClick={() => onDelete(e.id)} style={{
        background: "none", border: "none", color: "#3A3A4A", fontSize: 15, padding: "0 2px",
      }}>×</button>
    </div>
  );
}

function Field({ label, value, onChange, type = "text", placeholder }) {
  return (
    <div style={{ marginBottom: 12 }}>
      <label style={{ display: "block", fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A", marginBottom: 5 }}>{label}</label>
      <input type={type} value={value} onChange={(e) => onChange(e.target.value)} placeholder={placeholder}
        style={{
          width: "100%", padding: "9px 11px",
          background: "#111118", border: "1px solid #1A1A24",
          borderRadius: 4, color: "#E8E4DC", fontSize: 12,
          fontFamily: "'DM Mono',monospace", outline: "none",
        }}
        onFocus={(e) => e.target.style.borderColor = "#5A6A7A"}
        onBlur={(e) => e.target.style.borderColor = "#1A1A24"}
      />
    </div>
  );
}

// ─── Main ─────────────────────────────────────────────────────────────────────

export default function App() {
  const [data, setData] = useState(null);
  const [view, setView] = useState("dashboard");
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [pieSelected, setPieSelected] = useState(null);
  const [drilldown, setDrilldown] = useState(null);
  const [toast, setToast] = useState(null);
  const [filterCat, setFilterCat] = useState("all");
  const [budgetTab, setBudgetTab] = useState("daily");
  const [budgetInput, setBudgetInput] = useState("");
  const [form, setForm] = useState({
    category: "food", amount: "", description: "", vendor: "", project: "", date: todayStr(),
  });
  const [importMode, setImportMode] = useState("merge");
  const importRef = useRef(null);

  useEffect(() => { loadData().then((d) => setData(d || defaultState())); }, []);
  useEffect(() => { if (data) saveData(data); }, [data]);

  const showToast = (msg, type = "ok") => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 2500);
  };

  const handleExport = () => {
    if (!data || data.expenses.length === 0) { showToast("No expenses to export yet.", "err"); return; }
    exportToExcel(data);
    showToast("Exported! Check your downloads.");
  };

  const handleImportFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    importFromExcel(
      file,
      (imported) => {
        setData((d) => ({
          ...d,
          expenses: importMode === "replace"
            ? imported
            : [...imported, ...d.expenses].sort((a, b) => b.date.localeCompare(a.date)),
        }));
        showToast(`Imported ${imported.length} expenses (${importMode}).`);
        e.target.value = "";
      },
      (err) => { showToast(err, "err"); e.target.value = ""; }
    );
  };

  if (!data) return (
    <div style={{ background: "#0B0B0E", minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center", color: "#5A6A7A", fontFamily: "monospace" }}>
      Loading…
    </div>
  );

  const { dailyBudget, monthlyBudget, expenses } = data;

  const today = todayStr();
  const todayExpenses = expenses.filter((e) => e.date === today);
  const todayTotal = todayExpenses.reduce((s, e) => s + e.amount, 0);
  const dailyRemaining = dailyBudget - todayTotal;

  const thisMonth = thisMonthStr();
  const monthExpenses = expenses.filter((e) => e.date.startsWith(thisMonth));
  const monthTotal = monthExpenses.reduce((s, e) => s + e.amount, 0);
  const monthlyRemaining = monthlyBudget - monthTotal;

  const daysLeft = daysInMonth() - dayOfMonth();
  const dailyAllowanceLeft = daysLeft > 0 ? monthlyRemaining / daysLeft : 0;

  const repFlags = detectRepetitive(expenses);

  const pieData = Object.entries(CATS).map(([k, cat]) => ({
    key: k, label: cat.label, color: cat.color, icon: cat.icon,
    value: monthExpenses.filter((e) => e.category === k).reduce((s, e) => s + e.amount, 0),
  })).filter((d) => d.value > 0);

  const drillExpenses = drilldown ? monthExpenses.filter((e) => e.category === drilldown) : [];
  const drillTotal = drillExpenses.reduce((s, e) => s + e.amount, 0);

  const filtered = filterCat === "all" ? expenses : expenses.filter((e) => e.category === filterCat);

  const repSummary = (() => {
    const map = {};
    expenses.forEach((e) => {
      if (!repFlags.has(e.id)) return;
      const k = (e.vendor || e.description || "").toLowerCase().trim();
      if (!map[k]) map[k] = 0;
      map[k]++;
    });
    return Object.entries(map);
  })();

  const handleAdd = () => {
    if (!form.amount || isNaN(parseFloat(form.amount)) || !form.description) {
      showToast("Fill in amount & description.", "err"); return;
    }
    const expense = {
      id: Date.now(), category: form.category,
      amount: parseFloat(form.amount), description: form.description,
      vendor: form.vendor || form.project || "", project: form.project, date: form.date,
    };
    setData((d) => ({ ...d, expenses: [expense, ...d.expenses] }));
    setForm((f) => ({ ...f, amount: "", description: "", vendor: "", project: "" }));
    showToast("Added!"); setView("dashboard");
  };

  const handleDelete = (id) => {
    setData((d) => ({ ...d, expenses: d.expenses.filter((e) => e.id !== id) }));
    showToast("Removed.");
  };

  const handleSetBudget = () => {
    const b = parseFloat(budgetInput);
    if (isNaN(b) || b <= 0) { showToast("Invalid.", "err"); return; }
    if (budgetTab === "daily") setData((d) => ({ ...d, dailyBudget: b }));
    else setData((d) => ({ ...d, monthlyBudget: b }));
    setBudgetInput("");
    showToast(`${budgetTab === "daily" ? "Daily" : "Monthly"} budget updated!`);
  };

  const toggleSlice = (k) => {
    if (pieSelected === k) { setPieSelected(null); setDrilldown(null); }
    else { setPieSelected(k); setDrilldown(k); }
  };

  return (
    <div style={{ minHeight: "100vh", background: "#0B0B0E", color: "#E8E4DC", fontFamily: "'DM Mono','Courier New',monospace", fontSize: 13 }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=DM+Serif+Display&display=swap');
        *{box-sizing:border-box;margin:0;padding:0;}
        ::-webkit-scrollbar{width:3px;}
        ::-webkit-scrollbar-thumb{background:#222;border-radius:2px;}
        input[type=date]::-webkit-calendar-picker-indicator{filter:invert(0.4);}
        button{font-family:'DM Mono',monospace;cursor:pointer;}
      `}</style>

      {toast && (
        <div style={{
          position: "fixed", top: 18, left: "50%", transform: "translateX(-50%)",
          background: toast.type === "err" ? "#2A0F0F" : "#0F2A1A",
          border: `1px solid ${toast.type === "err" ? "#E8845A" : "#5AE8A0"}`,
          color: toast.type === "err" ? "#E8845A" : "#5AE8A0",
          padding: "8px 18px", borderRadius: 4, fontSize: 11, zIndex: 9999,
          letterSpacing: "0.05em", whiteSpace: "nowrap",
        }}>{toast.msg}</div>
      )}

      {sidebarOpen && (
        <div onClick={() => setSidebarOpen(false)} style={{
          position: "fixed", inset: 0, background: "rgba(0,0,0,0.65)", zIndex: 40,
        }} />
      )}

      {/* ── Daily Sidebar ─────────────────────────────── */}
      <div style={{
        position: "fixed", top: 0, right: sidebarOpen ? 0 : "-310px",
        width: 290, height: "100vh", background: "#0D0D12",
        borderLeft: "1px solid #1A1A24", zIndex: 50,
        transition: "right 0.28s cubic-bezier(.4,0,.2,1)",
        display: "flex", flexDirection: "column",
      }}>
        <div style={{ padding: "18px 16px 12px", borderBottom: "1px solid #1A1A24" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
            <div style={{ flex: 1 }}>
              <div style={{ fontSize: 8, letterSpacing: "0.2em", color: "#5A6A7A", marginBottom: 6 }}>TODAY</div>
              <div style={{ display: "flex", gap: 16, alignItems: "flex-end" }}>
                <div>
                  <div style={{ fontFamily: "'DM Serif Display',Georgia,serif", fontSize: 20, color: todayTotal > dailyBudget ? "#E8845A" : "#5AE8A0" }}>
                    {fmt(todayTotal)}
                  </div>
                  <div style={{ fontSize: 8, color: "#5A6A7A", marginTop: 1 }}>spent today</div>
                </div>
                <div>
                  <div style={{ fontSize: 14, color: dailyRemaining >= 0 ? "#5AE8A0" : "#E8845A", fontWeight: 700 }}>
                    {fmt(Math.abs(dailyRemaining))}
                  </div>
                  <div style={{ fontSize: 8, color: "#5A6A7A", marginTop: 1 }}>
                    {dailyRemaining >= 0 ? "left today" : "over daily"}
                  </div>
                </div>
              </div>
              <div style={{ marginTop: 8, background: "#1A1A24", borderRadius: 2, height: 3, overflow: "hidden" }}>
                <div style={{
                  height: "100%", borderRadius: 2,
                  width: `${dailyBudget > 0 ? Math.min((todayTotal / dailyBudget) * 100, 100) : 0}%`,
                  background: todayTotal > dailyBudget ? "#E8845A" : "#5AE8A0",
                }} />
              </div>
              <div style={{ fontSize: 8, color: "#5A6A7A", marginTop: 3 }}>Daily limit: {fmt(dailyBudget)}</div>
            </div>
            <button onClick={() => setSidebarOpen(false)} style={{
              background: "none", border: "1px solid #1A1A24", color: "#5A6A7A",
              borderRadius: 4, padding: "5px 9px", fontSize: 13, marginLeft: 10,
            }}>✕</button>
          </div>
        </div>

        <div style={{ padding: "12px 14px 8px", borderBottom: "1px solid #1A1A24" }}>
          <div style={{ fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A", marginBottom: 8 }}>7-DAY OVERVIEW</div>
          <DailyBarChart expenses={expenses} dailyBudget={dailyBudget} />
          <div style={{ display: "flex", gap: 10, marginTop: 4, fontSize: 8, color: "#5A6A7A" }}>
            <span><span style={{ color: "#5AE8A0" }}>■</span> Today</span>
            <span><span style={{ color: "#E8845A" }}>■</span> Over</span>
            <span>— Daily limit</span>
          </div>
        </div>

        <div style={{ flex: 1, overflowY: "auto", padding: "12px 14px" }}>
          <div style={{ fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A", marginBottom: 10 }}>TODAY'S EXPENSES</div>
          {todayExpenses.length === 0 ? (
            <div style={{ color: "#2A2A36", fontSize: 11, textAlign: "center", paddingTop: 20 }}>Nothing today yet</div>
          ) : (
            todayExpenses.map((e) => {
              const cat = CATS[e.category];
              const rep = repFlags.has(e.id);
              return (
                <div key={e.id} style={{
                  background: "#111118", border: `1px solid ${rep ? "#E8845A33" : "#1A1A24"}`,
                  borderLeft: `3px solid ${cat.color}`, borderRadius: 5,
                  padding: "9px 11px", marginBottom: 7,
                }}>
                  <div style={{ display: "flex", justifyContent: "space-between", gap: 8 }}>
                    <div style={{ minWidth: 0 }}>
                      <div style={{ fontSize: 11, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                        {cat.icon} {e.description}
                      </div>
                      {e.vendor && <div style={{ fontSize: 9, color: "#5A6A7A", marginTop: 2 }}>@ {e.vendor}</div>}
                      {rep && <div style={{ fontSize: 8, color: "#E8845A", marginTop: 2 }}>⚠ repetitive</div>}
                    </div>
                    <div style={{ fontWeight: 700, color: cat.color, fontSize: 11, whiteSpace: "nowrap" }}>{fmt(e.amount)}</div>
                  </div>
                </div>
              );
            })
          )}
        </div>

        <div style={{ padding: "12px 14px", borderTop: "1px solid #1A1A24" }}>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11 }}>
            <span style={{ color: "#5A6A7A" }}>TODAY TOTAL</span>
            <span style={{ fontWeight: 700, color: todayTotal > dailyBudget ? "#E8845A" : "#5AE8A0" }}>{fmt(todayTotal)}</span>
          </div>
        </div>
      </div>

      {/* ── Main ──────────────────────────────────────── */}
      <div style={{ maxWidth: 480, margin: "0 auto", padding: "18px 15px 96px" }}>

        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 18 }}>
          <div>
            <div style={{ fontSize: 8, letterSpacing: "0.2em", color: "#5A6A7A", marginBottom: 3 }}>ANN / EXPENSE TRACKER</div>
            <div style={{ fontFamily: "'DM Serif Display',Georgia,serif", fontSize: 22, lineHeight: 1.1 }}>
              <span style={{ color: monthlyRemaining >= 0 ? "#5AE8A0" : "#E8845A" }}>{fmt(monthlyRemaining)}</span>
            </div>
            <div style={{ fontSize: 9, color: "#5A6A7A", marginTop: 2 }}>
              {fmt(monthTotal)} of {fmt(monthlyBudget)} this month
            </div>
          </div>
          <button onClick={() => setSidebarOpen(true)} style={{
            background: "#111118", border: "1px solid #1A1A24",
            color: todayTotal > dailyBudget ? "#E8845A" : "#E8E4DC",
            borderRadius: 6, padding: "7px 11px", fontSize: 11, letterSpacing: "0.05em",
          }}>
            📅 Today {todayTotal > dailyBudget ? "⚠" : ""}
          </button>
        </div>

        <div style={{
          background: "#111118", border: "1px solid #1A1A24",
          borderRadius: 10, padding: "14px 16px", marginBottom: 18,
          display: "flex", justifyContent: "space-around", alignItems: "center",
        }}>
          <BudgetRing spent={todayTotal} budget={dailyBudget} color="#5AE8A0"
            label={`${fmt(dailyRemaining >= 0 ? dailyRemaining : 0)} left`} sublabel="today" />
          <div style={{ width: 1, height: 70, background: "#1A1A24" }} />
          <BudgetRing spent={monthTotal} budget={monthlyBudget} color="#5A9BE8"
            label={`${fmt(monthlyRemaining >= 0 ? monthlyRemaining : 0)} left`} sublabel="this month" />
        </div>

        {monthlyRemaining > 0 && daysLeft > 0 && (
          <div style={{
            background: "#0F1A14", border: "1px solid #1A3A24",
            borderRadius: 6, padding: "9px 13px", marginBottom: 18,
            display: "flex", justifyContent: "space-between", alignItems: "center",
          }}>
            <span style={{ fontSize: 10, color: "#5A6A7A" }}>💡 Daily allowance to stay on track</span>
            <span style={{ fontSize: 12, fontWeight: 700, color: "#5AE8A0" }}>{fmt(dailyAllowanceLeft)}/day</span>
          </div>
        )}

        {/* ── DASHBOARD ─────────────────────────────── */}
        {view === "dashboard" && (<>
          {repSummary.length > 0 && (
            <div style={{
              background: "#1E0F0C", border: "1px solid #E8845A33",
              borderLeft: "3px solid #E8845A", borderRadius: 6,
              padding: "10px 13px", marginBottom: 18,
            }}>
              <div style={{ fontSize: 9, color: "#E8845A", letterSpacing: "0.1em", marginBottom: 5 }}>⚠ REPETITIVE PAYMENTS</div>
              {repSummary.map(([k, c]) => (
                <div key={k} style={{ fontSize: 10, color: "#B06040" }}>· "{k}" × {c}</div>
              ))}
            </div>
          )}

          <div style={{
            background: "#111118", border: "1px solid #1A1A24",
            borderRadius: 10, padding: "16px 14px", marginBottom: 18,
          }}>
            <div style={{ fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A", marginBottom: 12 }}>
              THIS MONTH'S BREAKDOWN — tap to drill down
            </div>
            <PieChart data={pieData} selected={pieSelected} onSliceClick={toggleSlice} />
            <div style={{ display: "flex", flexDirection: "column", gap: 6, marginTop: 16 }}>
              {pieData.length === 0 && (
                <div style={{ fontSize: 11, color: "#3A3A4A", textAlign: "center" }}>Add expenses to see breakdown</div>
              )}
              {pieData.map((d) => {
                const p = ((d.value / (monthTotal || 1)) * 100).toFixed(1);
                const isSel = pieSelected === d.key;
                return (
                  <button key={d.key} onClick={() => toggleSlice(d.key)} style={{
                    background: isSel ? d.color + "15" : "none",
                    border: `1px solid ${isSel ? d.color + "55" : "#1A1A24"}`,
                    borderRadius: 6, padding: "7px 11px", textAlign: "left",
                    display: "flex", alignItems: "center", gap: 9, width: "100%",
                    color: "#E8E4DC", transition: "all 0.15s",
                  }}>
                    <div style={{ width: 8, height: 8, borderRadius: "50%", background: d.color, flexShrink: 0 }} />
                    <span style={{ flex: 1, fontSize: 11 }}>{d.icon} {d.label}</span>
                    <span style={{ fontSize: 12, color: d.color, fontWeight: 700 }}>{p}%</span>
                    <span style={{ fontSize: 10, color: "#5A6A7A" }}>{fmt(d.value)}</span>
                    <span style={{ fontSize: 9, color: d.color }}>{isSel ? "▲" : "▼"}</span>
                  </button>
                );
              })}
            </div>
          </div>

          {drilldown && drillExpenses.length > 0 && (() => {
            const cat = CATS[drilldown];
            const vendors = groupByVendor(drillExpenses);
            return (
              <div style={{
                background: "#0D0D14", border: `1px solid ${cat.color}33`,
                borderTop: `2px solid ${cat.color}`, borderRadius: 8, padding: 14, marginBottom: 18,
              }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                  <div style={{ fontSize: 9, letterSpacing: "0.1em", color: cat.color }}>
                    {cat.icon} {cat.label.toUpperCase()} — DETAIL
                  </div>
                  <button onClick={() => { setPieSelected(null); setDrilldown(null); }} style={{
                    background: "none", border: "none", color: "#5A6A7A", fontSize: 14,
                  }}>✕</button>
                </div>
                <div style={{ display: "flex", gap: 8, marginBottom: 14 }}>
                  {[
                    { label: "Total", val: fmt(drillTotal), color: cat.color },
                    { label: "Transactions", val: drillExpenses.length, color: "#E8E4DC" },
                    { label: "% of month", val: `${((drillTotal / (monthTotal || 1)) * 100).toFixed(1)}%`, color: cat.color },
                  ].map((s) => (
                    <div key={s.label} style={{
                      flex: 1, background: "#111118", border: "1px solid #1A1A24",
                      borderRadius: 5, padding: "8px 6px", textAlign: "center",
                    }}>
                      <div style={{ fontSize: 8, color: "#5A6A7A", marginBottom: 3 }}>{s.label}</div>
                      <div style={{ fontSize: 11, fontWeight: 700, color: s.color }}>{s.val}</div>
                    </div>
                  ))}
                </div>
                <div style={{ fontSize: 8, letterSpacing: "0.12em", color: "#5A6A7A", marginBottom: 8 }}>BY VENDOR</div>
                {vendors.map((v) => {
                  const vPct = ((v.total / drillTotal) * 100).toFixed(1);
                  return (
                    <div key={v.label} style={{ marginBottom: 9 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 3 }}>
                        <span style={{ fontSize: 11 }}>{v.label}</span>
                        <span style={{ fontSize: 11, color: cat.color }}>{vPct}% · {fmt(v.total)}</span>
                      </div>
                      <div style={{ background: "#1A1A24", borderRadius: 2, height: 3, overflow: "hidden" }}>
                        <div style={{ width: `${vPct}%`, height: "100%", background: cat.color, opacity: 0.8, borderRadius: 2 }} />
                      </div>
                      <div style={{ fontSize: 8, color: "#5A6A7A", marginTop: 2 }}>{v.count}× purchase{v.count > 1 ? "s" : ""}</div>
                    </div>
                  );
                })}
                <div style={{ fontSize: 8, letterSpacing: "0.12em", color: "#5A6A7A", margin: "12px 0 8px" }}>TRANSACTIONS</div>
                {drillExpenses.map((e) => (
                  <div key={e.id} style={{
                    display: "flex", justifyContent: "space-between", alignItems: "center",
                    padding: "7px 0", borderBottom: "1px solid #1A1A24",
                  }}>
                    <div>
                      <div style={{ fontSize: 11 }}>{e.description}</div>
                      <div style={{ fontSize: 9, color: "#5A6A7A" }}>{e.vendor || e.project || "—"} · {e.date}</div>
                      {repFlags.has(e.id) && <div style={{ fontSize: 8, color: "#E8845A" }}>⚠ repetitive</div>}
                    </div>
                    <span style={{ fontWeight: 700, color: cat.color }}>{fmt(e.amount)}</span>
                  </div>
                ))}
              </div>
            );
          })()}

          <div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
              <span style={{ fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A" }}>RECENT</span>
              <button onClick={() => setView("list")} style={{
                background: "none", border: "none", color: "#8E7CC3", fontSize: 10, letterSpacing: "0.08em",
              }}>ALL →</button>
            </div>
            {expenses.length === 0 ? (
              <div style={{ color: "#2A2A36", textAlign: "center", padding: "24px 0", fontSize: 11 }}>
                No expenses yet — tap + to add one
              </div>
            ) : (
              expenses.slice(0, 4).map((e) => <ERow key={e.id} e={e} onDelete={handleDelete} repFlags={repFlags} />)
            )}
          </div>
        </>)}

        {/* ── ADD ─────────────────────────────────────── */}
        {view === "add" && (
          <div>
            <div style={{ fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A", marginBottom: 16 }}>NEW EXPENSE</div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 7, marginBottom: 16 }}>
              {Object.entries(CATS).map(([k, cat]) => (
                <button key={k} onClick={() => setForm((f) => ({ ...f, category: k }))} style={{
                  background: form.category === k ? cat.color + "1A" : "#111118",
                  border: `1px solid ${form.category === k ? cat.color : "#1A1A24"}`,
                  borderRadius: 6, padding: "9px 5px", textAlign: "center",
                  color: form.category === k ? cat.color : "#5A6A7A", transition: "all 0.15s",
                }}>
                  <div style={{ fontSize: 17 }}>{cat.icon}</div>
                  <div style={{ fontSize: 8, letterSpacing: "0.05em", marginTop: 3 }}>{cat.label.split(" ")[0]}</div>
                </button>
              ))}
            </div>
            <Field label="AMOUNT (JOD)" type="number" value={form.amount} onChange={(v) => setForm((f) => ({ ...f, amount: v }))} placeholder="0.000" />
            <Field label="DESCRIPTION" value={form.description} onChange={(v) => setForm((f) => ({ ...f, description: v }))} placeholder="What did you buy?" />
            {form.category === "food" && <Field label="RESTAURANT / PLACE" value={form.vendor} onChange={(v) => setForm((f) => ({ ...f, vendor: v }))} placeholder="Where from?" />}
            {form.category === "materials" && <Field label="PROJECT" value={form.project} onChange={(v) => setForm((f) => ({ ...f, project: v }))} placeholder="Which project?" />}
            {form.category === "other" && <Field label="VENDOR / SOURCE" value={form.vendor} onChange={(v) => setForm((f) => ({ ...f, vendor: v }))} placeholder="Where from?" />}
            <Field label="DATE" type="date" value={form.date} onChange={(v) => setForm((f) => ({ ...f, date: v }))} />
            <button onClick={handleAdd} style={{
              width: "100%", padding: "12px", background: "#E8845A", border: "none",
              borderRadius: 6, color: "#0B0B0E", fontWeight: 700, fontSize: 12,
              letterSpacing: "0.1em", marginTop: 6,
            }}>ADD EXPENSE</button>
          </div>
        )}

        {/* ── LIST ─────────────────────────────────────── */}
        {view === "list" && (
          <div>
            <div style={{ fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A", marginBottom: 12 }}>ALL EXPENSES</div>
            <div style={{ display: "flex", gap: 6, marginBottom: 14, flexWrap: "wrap" }}>
              {["all", ...Object.keys(CATS)].map((k) => (
                <button key={k} onClick={() => setFilterCat(k)} style={{
                  background: filterCat === k ? "#1A1A24" : "none",
                  border: `1px solid ${filterCat === k ? "#5A6A7A" : "#1A1A24"}`,
                  color: filterCat === k ? "#E8E4DC" : "#5A6A7A",
                  borderRadius: 4, padding: "4px 10px", fontSize: 9, letterSpacing: "0.07em",
                }}>
                  {k === "all" ? "ALL" : CATS[k].label.split(" ")[0].toUpperCase()}
                </button>
              ))}
            </div>
            {filtered.length === 0
              ? <div style={{ color: "#2A2A36", textAlign: "center", padding: "24px 0", fontSize: 11 }}>Nothing here.</div>
              : filtered.map((e) => <ERow key={e.id} e={e} onDelete={handleDelete} repFlags={repFlags} />)
            }
            {filtered.length > 0 && (
              <div style={{ textAlign: "right", marginTop: 10, fontSize: 11, color: "#8E7CC3" }}>
                Total: <strong>{fmt(filtered.reduce((s, e) => s + e.amount, 0))}</strong>
              </div>
            )}
          </div>
        )}

        {/* ── BUDGET ───────────────────────────────────── */}
        {view === "budget" && (
          <div>
            <div style={{ fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A", marginBottom: 16 }}>BUDGETS</div>
            <div style={{ display: "flex", gap: 0, marginBottom: 18, background: "#111118", borderRadius: 6, padding: 3 }}>
              {[
                { id: "daily", label: "Daily", color: "#5AE8A0" },
                { id: "monthly", label: "Monthly", color: "#5A9BE8" },
              ].map((t) => (
                <button key={t.id} onClick={() => setBudgetTab(t.id)} style={{
                  flex: 1, padding: "8px", borderRadius: 4,
                  background: budgetTab === t.id ? "#1A1A24" : "none",
                  border: "none", color: budgetTab === t.id ? t.color : "#5A6A7A",
                  fontSize: 11, fontWeight: budgetTab === t.id ? 700 : 400, transition: "all 0.15s",
                }}>{t.label}</button>
              ))}
            </div>

            {budgetTab === "daily" ? (
              <div>
                <div style={{ background: "#111118", border: "1px solid #1A1A24", borderRadius: 8, padding: 16, marginBottom: 18 }}>
                  <div style={{ fontSize: 8, color: "#5A6A7A", marginBottom: 4 }}>DAILY LIMIT (resets every midnight)</div>
                  <div style={{ fontFamily: "'DM Serif Display',Georgia,serif", fontSize: 28, color: "#5AE8A0" }}>{fmt(dailyBudget)}</div>
                  <div style={{ marginTop: 12 }}>
                    {[
                      { label: "Spent today", val: todayTotal, color: "#E8845A" },
                      { label: "Remaining", val: dailyRemaining, color: dailyRemaining >= 0 ? "#5AE8A0" : "#E85A5A" },
                    ].map((r) => (
                      <div key={r.label} style={{ display: "flex", justifyContent: "space-between", padding: "6px 0", borderBottom: "1px solid #1A1A24" }}>
                        <span style={{ fontSize: 10, color: "#5A6A7A" }}>{r.label}</span>
                        <span style={{ fontSize: 12, fontWeight: 700, color: r.color }}>{fmt(r.val)}</span>
                      </div>
                    ))}
                  </div>
                </div>
                <Field label="NEW DAILY BUDGET (JOD)" type="number" value={budgetInput} onChange={setBudgetInput} placeholder="e.g. 5.000" />
                <button onClick={handleSetBudget} style={{
                  width: "100%", padding: "12px", background: "#5AE8A0", border: "none",
                  borderRadius: 6, color: "#0B0B0E", fontWeight: 700, fontSize: 12, letterSpacing: "0.1em", marginTop: 6,
                }}>UPDATE DAILY BUDGET</button>
              </div>
            ) : (
              <div>
                <div style={{ background: "#111118", border: "1px solid #1A1A24", borderRadius: 8, padding: 16, marginBottom: 18 }}>
                  <div style={{ fontSize: 8, color: "#5A6A7A", marginBottom: 4 }}>MONTHLY BUDGET — {thisMonthStr()}</div>
                  <div style={{ fontFamily: "'DM Serif Display',Georgia,serif", fontSize: 28, color: "#5A9BE8" }}>{fmt(monthlyBudget)}</div>
                  <div style={{ marginTop: 12 }}>
                    {[
                      { label: "Spent this month", val: monthTotal, color: "#E8845A" },
                      { label: "Remaining", val: monthlyRemaining, color: monthlyRemaining >= 0 ? "#5AE8A0" : "#E85A5A" },
                      { label: "Days left", val: `${daysLeft} days`, color: "#E8E4DC" },
                      { label: "Suggested daily", val: fmt(dailyAllowanceLeft), color: "#5AE8A0" },
                    ].map((r) => (
                      <div key={r.label} style={{ display: "flex", justifyContent: "space-between", padding: "6px 0", borderBottom: "1px solid #1A1A24" }}>
                        <span style={{ fontSize: 10, color: "#5A6A7A" }}>{r.label}</span>
                        <span style={{ fontSize: 12, fontWeight: 700, color: r.color }}>{typeof r.val === "number" ? fmt(r.val) : r.val}</span>
                      </div>
                    ))}
                  </div>
                </div>
                <Field label="NEW MONTHLY BUDGET (JOD)" type="number" value={budgetInput} onChange={setBudgetInput} placeholder="e.g. 150.000" />
                <button onClick={handleSetBudget} style={{
                  width: "100%", padding: "12px", background: "#5A9BE8", border: "none",
                  borderRadius: 6, color: "#0B0B0E", fontWeight: 700, fontSize: 12, letterSpacing: "0.1em", marginTop: 6,
                }}>UPDATE MONTHLY BUDGET</button>
              </div>
            )}
          </div>
        )}

        {/* ── EXCEL ───────────────────────────────────── */}
        {view === "excel" && (
          <div>
            <div style={{ fontSize: 8, letterSpacing: "0.15em", color: "#5A6A7A", marginBottom: 16 }}>EXCEL — EXPORT & IMPORT</div>
            <div style={{
              background: "#111118", border: "1px solid #1A1A24",
              borderTop: "2px solid #5AE8A0", borderRadius: 8, padding: 16, marginBottom: 16,
            }}>
              <div style={{ fontSize: 9, color: "#5AE8A0", letterSpacing: "0.12em", marginBottom: 10 }}>📤 EXPORT</div>
              <div style={{ fontSize: 11, color: "#8A9AB0", marginBottom: 14, lineHeight: 1.6 }}>
                Downloads a full .xlsx breakdown with 5 sheets: All Transactions, Category Summary, By Vendor, Daily Log (30 days), and Budget Overview.
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 14 }}>
                {[
                  { icon: "📋", label: "All Transactions", sub: `${expenses.length} entries` },
                  { icon: "🥧", label: "Category Summary", sub: "3 categories" },
                  { icon: "📍", label: "By Vendor", sub: "Location breakdown" },
                  { icon: "📅", label: "Daily Log", sub: "Last 30 days" },
                ].map((s) => (
                  <div key={s.label} style={{ background: "#0D0D14", border: "1px solid #1A1A24", borderRadius: 5, padding: "8px 10px" }}>
                    <div style={{ fontSize: 13, marginBottom: 2 }}>{s.icon}</div>
                    <div style={{ fontSize: 10, color: "#E8E4DC" }}>{s.label}</div>
                    <div style={{ fontSize: 8, color: "#5A6A7A" }}>{s.sub}</div>
                  </div>
                ))}
              </div>
              <button onClick={handleExport} style={{
                width: "100%", padding: "12px", background: "#5AE8A0", border: "none",
                borderRadius: 6, color: "#0B0B0E", fontWeight: 700, fontSize: 12, letterSpacing: "0.1em",
              }}>↓ EXPORT TO EXCEL</button>
            </div>

            <div style={{
              background: "#111118", border: "1px solid #1A1A24",
              borderTop: "2px solid #5A9BE8", borderRadius: 8, padding: 16,
            }}>
              <div style={{ fontSize: 9, color: "#5A9BE8", letterSpacing: "0.12em", marginBottom: 10 }}>📥 IMPORT</div>
              <div style={{ fontSize: 11, color: "#8A9AB0", marginBottom: 14, lineHeight: 1.6 }}>
                Import expenses from a previously exported file. Only files exported from this tracker are supported.
              </div>
              <div style={{ fontSize: 8, color: "#5A6A7A", letterSpacing: "0.1em", marginBottom: 8 }}>IMPORT MODE</div>
              <div style={{ display: "flex", gap: 0, marginBottom: 14, background: "#0D0D14", borderRadius: 6, padding: 3 }}>
                {[
                  { id: "merge", label: "Merge", desc: "Add to existing" },
                  { id: "replace", label: "Replace", desc: "Overwrite all" },
                ].map((m) => (
                  <button key={m.id} onClick={() => setImportMode(m.id)} style={{
                    flex: 1, padding: "7px", borderRadius: 4,
                    background: importMode === m.id ? "#1A1A24" : "none",
                    border: "none",
                    color: importMode === m.id ? (m.id === "replace" ? "#E8845A" : "#5A9BE8") : "#5A6A7A",
                    fontSize: 10, fontWeight: importMode === m.id ? 700 : 400, transition: "all 0.15s",
                  }}>
                    {m.label}
                    <div style={{ fontSize: 8, fontWeight: 400, color: "#5A6A7A", marginTop: 1 }}>{m.desc}</div>
                  </button>
                ))}
              </div>
              {importMode === "replace" && (
                <div style={{
                  background: "#2A1410", border: "1px solid #E8845A44",
                  borderRadius: 5, padding: "8px 11px", marginBottom: 12, fontSize: 10, color: "#E8845A",
                }}>
                  ⚠ Replace will delete all current expenses and load the file's data instead.
                </div>
              )}
              <input ref={importRef} type="file" accept=".xlsx" onChange={handleImportFile} style={{ display: "none" }} />
              <button onClick={() => importRef.current?.click()} style={{
                width: "100%", padding: "12px", background: "#5A9BE8", border: "none",
                borderRadius: 6, color: "#0B0B0E", fontWeight: 700, fontSize: 12, letterSpacing: "0.1em",
              }}>↑ CHOOSE .XLSX FILE</button>
            </div>
          </div>
        )}
      </div>

      {/* Bottom nav */}
      <div style={{
        position: "fixed", bottom: 0, left: 0, right: 0,
        background: "#0B0B0E", borderTop: "1px solid #1A1A24",
        display: "flex", justifyContent: "space-around", alignItems: "center",
        padding: "9px 0 20px", zIndex: 20,
      }}>
        {[
          { id: "dashboard", icon: "◈", label: "Home" },
          { id: "add", icon: "+", label: "Add", accent: true },
          { id: "list", icon: "≡", label: "List" },
          { id: "budget", icon: "◎", label: "Budget" },
          { id: "excel", icon: "⬡", label: "Excel" },
        ].map((t) => (
          <button key={t.id} onClick={() => setView(t.id)} style={{
            background: t.accent ? "#E8845A" : "none", border: "none",
            color: t.accent ? "#0B0B0E" : view === t.id ? "#E8E4DC" : "#3A3A4A",
            padding: t.accent ? "8px 12px" : "6px 10px",
            borderRadius: t.accent ? 6 : 4,
            display: "flex", flexDirection: "column", alignItems: "center", gap: 2,
            transition: "all 0.15s",
          }}>
            <span style={{ fontSize: t.accent ? 17 : 14 }}>{t.icon}</span>
            <span style={{ fontSize: 7, letterSpacing: "0.08em" }}>{t.label.toUpperCase()}</span>
          </button>
        ))}
      </div>
    </div>
  );
}