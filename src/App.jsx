import React, { useState, useMemo, useRef, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import Papa from "papaparse";
import _ from "lodash";
import {
  Send, Database, Table2, Upload, Sparkles, Terminal, ChevronDown, ChevronRight,
  AlertTriangle, Loader2, FileSpreadsheet, KeyRound, User, X,
  RotateCcw, ArrowRight, CheckCircle2, Plus
} from "lucide-react";

const GLOBAL_CSS = `@import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700&family=Inter:wght@400;450;500;600&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
*{box-sizing:border-box}
::-webkit-scrollbar{width:8px;height:8px}::-webkit-scrollbar-thumb{background:#C9CDD6;border-radius:99px}
@keyframes spin{to{transform:rotate(360deg)}}
@keyframes fade{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
@keyframes pulse{0%,100%{opacity:1}50%{opacity:.45}}
.fade{animation:fade .3s ease both}`;
const GlobalStyle = () => <style>{GLOBAL_CSS}</style>;
const delay = (ms) => new Promise((r) => setTimeout(r, ms));
function parseFile(file) {
  return new Promise((resolve, reject) => {
    const ext = file.name.split(".").pop().toLowerCase();
    if (["csv", "tsv"].includes(ext)) {
      Papa.parse(file, { header: true, skipEmptyLines: true, complete: (res) => {
        const rows = res.data.filter((r) => Object.values(r).some((v) => v !== "" && v != null));
        rows.forEach((r) => Object.keys(r).forEach((c) => { if (r[c] !== "" && !isNaN(Number(r[c]))) r[c] = Number(r[c]); }));
        resolve(rows);
      }, error: () => reject(new Error("couldn't parse file")) });
    } else if (["xlsx", "xls", "xlsm"].includes(ext)) {
      const rd = new FileReader();
      rd.onload = (e) => { try { const wb = XLSX.read(e.target.result, { type: "array" }); resolve(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" })); } catch { reject(new Error("couldn't read workbook")); } };
      rd.onerror = () => reject(new Error("couldn't read file"));
      rd.readAsArrayBuffer(file);
    } else reject(new Error("unsupported file type"));
  });
}
function uniqueName(base, taken) { let n = base || "table", k = 2; while (taken.has(n)) n = `${base}_${k++}`; taken.add(n); return n; }

/* ============================== THEME ============================== */
const T = {
  canvas: "#EEF0F4", ink: "#10141C", slate: "#1A2030", panel: "#FFFFFF",
  line: "#E2E5EC", lineSoft: "#EDEFF4", muted: "#6B7384", faint: "#9AA1AF",
  accent: "#3D5AFE", accentInk: "#1E2EA8", accentSoft: "#E9ECFF",
  ok: "#0FA968", warn: "#DD6B1F", bad: "#D23B3B",
};
const FD = "'Space Grotesk','Segoe UI',system-ui,sans-serif";
const FB = "'Inter','Segoe UI',system-ui,-apple-system,sans-serif";
const FM = "'IBM Plex Mono',ui-monospace,'SF Mono',Menlo,monospace";
const round = (v, d = 2) => { const p = 10 ** d; return Math.round(v * p) / p; };

/* ============================== SEED DATA ============================== */
const PENDING = [
  ["0000319899", "YASH LAL INDNAE GAS SERVICE", 198, 5.01], ["0000154472", "GOLDEN GAS SERVICE", 1759, 3.91],
  ["0000156172", "VIJAY LAXMI INDANE GAS SERVICE", 1150, 3.24], ["0000283843", "TARAKHURD INDANE GRAMIN VITRAK", 431, 3.20],
  ["0000298472", "SANTOSH INDANE SERVICE", 395, 3.01], ["0000154597", "JALALPUR GAS SERVICE", 832, 2.99],
  ["0000307254", "AKASH INDANE SERVICE", 306, 2.97], ["0000318580", "HANUMANT INDANE GAS SERVICE", 111, 2.82],
  ["0000259503", "DWIVEDI INDANE GRAMIN VITRAK", 538, 2.80], ["0000156020", "BABA GAS SERVICE", 1242, 2.77],
  ["0000314814", "ABI MAURYA INDANE SERVICE", 206, 2.39], ["0000310761", "SHAHEED JITENDRA INDANE SERVICE", 120, 2.37],
  ["0000318492", "BRIJNATH INDANE SERVICE", 64, 2.18], ["0000154437", "MAA SARYU INDANE GAS SERVICE", 1717, 2.16],
  ["0000295713", "KRISHNA BHAGWAN INDANE SERVICE", 463, 2.00], ["0000270097", "MAA LAXMI INDANE GRAMIN VITRAK", 1035, 1.96],
  ["0000310887", "VINDU INDANE SERVICE", 288, 1.96], ["0000257304", "KRISHNA KANT INDANE GRAMIN VIT", 524, 1.93],
  ["0000288686", "PD.RAM ADHAR MISHRA INDANE GRAMIN V", 232, 1.87], ["0000288809", "PANCHWATI INDANE GRAMIN VITRAK", 169, 1.85],
  ["0000154506", "SHUKLA INDANE GAS SERVICE", 930, 1.78], ["0000305214", "AZAD INDANE GRAMIN VITRAK", 135, 1.65],
  ["0000255182", "SAINIK INDANE GAS SERVICE", 595, 1.57], ["0000294900", "PRAMILA INDANE SERVICE", 298, 1.55],
  ["0000308870", "ATUL INDANE SERVICE", 161, 1.53], ["0000324839", "NAVEEN INDANE SERVICE", 21, 1.49],
  ["0000289095", "MALIPUR INDANE GRAMIN VITRAK", 129, 1.48], ["0000253815", "NANDANI INDANE GRAMIN VITRAK", 485, 1.44],
  ["0000311240", "VASUPRADA INDANE SERVICE", 138, 1.31], ["0000317239", "CHANAKYA INDANE SERVICE", 58, 0.75],
];
const REGIONS = ["North", "South", "East", "West"];
function seedTables() {
  const pendingRows = PENDING.map(([code, name, pending, days]) => ({
    distributor_code: code, distributor_name: name, pending_bookings: pending, days_to_clear: days,
  }));
  // second file: DIFFERENT parameters, joinable on distributor_code, lightly correlated
  const profileRows = PENDING.map(([code], i) => {
    const days = PENDING[i][3], pending = PENDING[i][2];
    const n = (Number(code.slice(-2)) % 7) - 3; // stable pseudo-noise
    return {
      distributor_code: code,
      region: REGIONS[i % 4],
      complaint_rate: round(Math.max(0.4, 0.8 + (days - 0.75) * 1.25 + n * 0.18), 1),
      delivery_success: round(Math.min(99.5, Math.max(70, 99 - days * 2.6 - Math.abs(n) * 0.7)), 1),
      cylinder_stock: Math.max(40, Math.round(1450 - pending * 0.55 + n * 30)),
      vehicle_utilization: round(Math.min(95, Math.max(50, 93 - days * 5.4 - Math.abs(n) * 0.9)), 1),
    };
  });
  return [
    makeTable("pending_bookings", "pending_bookings.xlsx", pendingRows),
    makeTable("distributor_profile", "distributor_profile.xlsx", profileRows),
  ];
}

/* ============================== TABLE / CATALOG ============================== */
function inferType(rows, col) {
  let num = 0, ne = 0;
  for (const r of rows) { const v = r[col]; if (v === "" || v == null) continue; ne++; if (!isNaN(Number(v)) && typeof v !== "boolean") num++; }
  return ne && num / ne >= 0.85 ? "number" : "text";
}
function makeTable(name, file, rows) {
  const columns = rows.length ? Object.keys(rows[0]) : [];
  const types = {}; columns.forEach((c) => (types[c] = inferType(rows, c)));
  return { name, file, rows, columns, types, rowCount: rows.length };
}
const sanitize = (s) => s.replace(/\.[^.]+$/, "").replace(/[^a-zA-Z0-9]+/g, "_").replace(/^_+|_+$/g, "").toLowerCase() || "table";

function buildCatalog(tables) {
  const colMap = {};
  tables.forEach((t) => t.columns.forEach((c) => { (colMap[c] = colMap[c] || []).push(t.name); }));
  const joinKeys = Object.entries(colMap).filter(([, ts]) => ts.length > 1).map(([c, ts]) => ({ col: c, tables: ts }));
  return { joinKeys };
}

/* ============================== QUERY ENGINE ============================== */
function applyCond(v, op, target) {
  const bothNum = !isNaN(Number(v)) && !isNaN(Number(target));
  const a = bothNum ? Number(v) : String(v ?? "").toLowerCase();
  const b = bothNum ? Number(target) : String(target ?? "").toLowerCase();
  switch (op) {
    case "=": case "==": return a === b;
    case "!=": return a !== b;
    case ">": return a > b; case ">=": return a >= b;
    case "<": return a < b; case "<=": return a <= b;
    case "contains": return String(v ?? "").toLowerCase().includes(String(target).toLowerCase());
    case "startswith": return String(v ?? "").toLowerCase().startsWith(String(target).toLowerCase());
    default: return false;
  }
}
function computeAgg(grp, a) {
  if (a.fn === "count") return grp.length;
  const vals = grp.map((r) => Number(r[a.col])).filter((v) => !isNaN(v));
  if (!vals.length) return null;
  if (a.fn === "sum") return round(_.sum(vals));
  if (a.fn === "avg") return round(_.mean(vals));
  if (a.fn === "min") return Math.min(...vals);
  if (a.fn === "max") return Math.max(...vals);
  return null;
}
const aggName = (a) => a.as || `${a.fn}_${a.col || "rows"}`;

function runPlan(plan, map) {
  const t = map[plan.from];
  if (!t) throw new Error(`Unknown table "${plan.from}". Available: ${Object.keys(map).join(", ")}`);
  let rows = t.rows.map((r) => ({ ...r }));

  if (plan.join) {
    const jt = map[plan.join.table];
    if (!jt) throw new Error(`Unknown join table "${plan.join.table}".`);
    let lk, rk; const on = plan.join.on;
    if (Array.isArray(on)) { lk = on[0]; rk = on[1] || on[0]; } else { lk = on; rk = on; }
    const idx = _.groupBy(jt.rows, (r) => r[rk]);
    const type = plan.join.type || "inner"; const out = [];
    for (const lr of rows) {
      const m = idx[lr[lk]] || [];
      if (m.length) m.forEach((mr) => out.push({ ...mr, ...lr }));
      else if (type === "left") out.push({ ...lr });
    }
    rows = out;
  }
  if (plan.where && plan.where.length) rows = rows.filter((r) => plan.where.every((c) => applyCond(r[c.col], c.op, c.value)));

  let columns;
  const hasAgg = plan.aggregate && plan.aggregate.length;
  const hasGroup = plan.groupBy && plan.groupBy.length;
  if (hasAgg || hasGroup) {
    const aggs = plan.aggregate || [{ fn: "count", as: "count" }];
    if (hasGroup) {
      const groups = _.groupBy(rows, (r) => plan.groupBy.map((g) => r[g]).join("||"));
      rows = Object.values(groups).map((grp) => {
        const o = {}; plan.groupBy.forEach((g) => (o[g] = grp[0][g]));
        aggs.forEach((a) => (o[aggName(a)] = computeAgg(grp, a))); return o;
      });
      columns = [...plan.groupBy, ...aggs.map(aggName)];
    } else {
      const o = {}; aggs.forEach((a) => (o[aggName(a)] = computeAgg(rows, a))); rows = [o]; columns = aggs.map(aggName);
    }
  } else if (plan.select && plan.select !== "*") {
    rows = rows.map((r) => { const o = {}; plan.select.forEach((c) => (o[c] = r[c])); return o; });
    columns = plan.select.slice();
  } else {
    columns = rows.length ? Object.keys(rows[0]) : [];
  }

  if (plan.orderBy && plan.orderBy.col) rows = _.orderBy(rows, [plan.orderBy.col], [plan.orderBy.dir || "asc"]);
  if (plan.limit) rows = rows.slice(0, plan.limit);
  return { columns, rows };
}

function planToSQL(p) {
  const sel = p.aggregate && p.aggregate.length
    ? [...(p.groupBy || []), ...p.aggregate.map((a) => `${a.fn.toUpperCase()}(${a.col || "*"})${a.as ? ` AS ${a.as}` : ""}`)].join(", ")
    : (p.select && p.select !== "*" ? p.select.join(", ") : "*");
  let sql = `SELECT ${sel}\nFROM ${p.from}`;
  if (p.join) { let on = p.join.on; const [lk, rk] = Array.isArray(on) ? [on[0], on[1] || on[0]] : [on, on]; sql += `\n${(p.join.type || "inner").toUpperCase()} JOIN ${p.join.table} ON ${p.from}.${lk} = ${p.join.table}.${rk}`; }
  if (p.where && p.where.length) sql += `\nWHERE ${p.where.map((c) => `${c.col} ${c.op} ${typeof c.value === "string" ? `'${c.value}'` : c.value}`).join(" AND ")}`;
  if (p.groupBy && p.groupBy.length) sql += `\nGROUP BY ${p.groupBy.join(", ")}`;
  if (p.orderBy && p.orderBy.col) sql += `\nORDER BY ${p.orderBy.col} ${(p.orderBy.dir || "asc").toUpperCase()}`;
  if (p.limit) sql += `\nLIMIT ${p.limit}`;
  return sql + ";";
}

/* ============================== SYSTEM PROMPT ============================== */
const DIRECTION_HINTS = {
  pending_bookings: "lower is better", days_to_clear: "lower is better", complaint_rate: "lower is better",
  delivery_success: "higher is better", vehicle_utilization: "higher is better", cylinder_stock: "higher is better",
};
function buildSystem(tables, catalog) {
  const cat = tables.map((t) => {
    const cols = t.columns.map((c) => {
      const hint = DIRECTION_HINTS[c] ? `, ${DIRECTION_HINTS[c]}` : "";
      return `${c} (${t.types[c]}${hint})`;
    }).join(", ");
    const sample = JSON.stringify(t.rows.slice(0, 2));
    return `- ${t.name} (${t.rowCount} rows)\n    columns: ${cols}\n    sample: ${sample}`;
  }).join("\n");
  const joins = catalog.joinKeys.length
    ? catalog.joinKeys.map((j) => `"${j.col}" links: ${j.tables.join(" & ")}`).join("; ")
    : "none detected";

  return `You are a data assistant answering questions over a small set of spreadsheet tables loaded in memory.

TABLES:
${cat}

JOIN KEYS: ${joins}

You answer by issuing read-only query plans against these tables. The data is small, so when you need to reason over rows (e.g. correlations, summaries), select the relevant columns and you will receive the actual rows back.

Respond with EXACTLY ONE JSON object and nothing else (no prose, no markdown fences). One of:

1) To run a query:
{"action":"query","thought":"<why>","plan":{
  "from":"<table>",
  "join":{"table":"<other>","on":["<leftCol>","<rightCol>"],"type":"inner|left"},   // optional
  "where":[{"col":"<col>","op":"= | != | > | >= | < | <= | contains | startswith","value":<val>}],  // optional
  "select":["<col>",...] or "*",            // optional (ignored if aggregate present)
  "groupBy":["<col>",...],                   // optional
  "aggregate":[{"fn":"sum|avg|min|max|count","col":"<col>","as":"<alias>"}],  // optional
  "orderBy":{"col":"<col or alias>","dir":"asc|desc"},   // optional
  "limit":<n>                                // optional
}}

2) To answer (after gathering what you need):
{"action":"final","answer":"<concise natural-language answer for the user>"}

Rules:
- Use ONLY the table and column names listed above.
- Prefer letting the engine aggregate/sort/limit rather than eyeballing rows.
- For "where should I focus / summarize problems" questions, run a few queries across the relevant metrics, then give a prioritized answer that cites the actual numbers you retrieved.
- Keep final answers tight and specific. Mention real names and numbers. No fluff.
- You may issue multiple queries in sequence before answering.`;
}

/* ============================== MODEL CALL + AGENT ============================== */
async function callModel(system, messages) {
  const res = await fetch("/api/ask", {
    method: "POST", headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ system, messages }),
  });
  if (!res.ok) {
    let msg = `the model request failed (${res.status})`;
    try { const e = await res.json(); if (e.error) msg = e.error; } catch {}
    throw new Error(msg);
  }
  const data = await res.json();
  return (data.text || "").trim();
}
function parseAction(text) {
  let s = text.replace(/```json|```/g, "").trim();
  try { return JSON.parse(s); } catch {}
  const i = s.indexOf("{"), j = s.lastIndexOf("}");
  if (i >= 0 && j > i) { try { return JSON.parse(s.slice(i, j + 1)); } catch {} }
  return null;
}
async function runAgent(question, history, map, system, onStatus) {
  const messages = [...history, { role: "user", content: question }];
  const steps = [];
  for (let i = 0; i < 6; i++) {
    const text = await callModel(system, messages);
    const action = parseAction(text);
    if (!action) return { answer: text || "I couldn't form a response. Please rephrase.", steps };
    if (action.action === "final" || (action.answer && action.action !== "query")) return { answer: action.answer || text, steps };
    if (action.action === "query" && action.plan) {
      const sql = planToSQL(action.plan);
      onStatus && onStatus(sql.split("\n")[0]);
      try {
        const r = runPlan(action.plan, map);
        steps.push({ thought: action.thought, sql, columns: r.columns, rows: r.rows });
        const shown = r.rows.slice(0, 50);
        messages.push({ role: "assistant", content: text });
        messages.push({ role: "user", content: `QUERY RESULT (${r.rows.length} rows${r.rows.length > 50 ? ", showing first 50" : ""}):\n${JSON.stringify(shown)}` });
      } catch (e) {
        steps.push({ thought: action.thought, sql, error: e.message });
        messages.push({ role: "assistant", content: text });
        messages.push({ role: "user", content: `QUERY ERROR: ${e.message}\nFix the plan and try again, or give a final answer.` });
      }
    } else return { answer: text, steps };
  }
  const text = await callModel(system, [...messages, { role: "user", content: `Give your final answer now as {"action":"final","answer":"..."}.` }]);
  const a = parseAction(text);
  return { answer: (a && a.answer) || text, steps };
}

/* ============================== APP ============================== */
const SUGGESTIONS = [
  "Which distributor has the most pending bookings?",
  "Top 5 distributors by days to clear",
  "Average delivery success by region",
  "Which distributors have high pending bookings but low delivery success?",
  "Where should I focus first? Summarize the biggest problems.",
];

function ChatScreen({ tables, setTables, onReset }) {
  const [messages, setMessages] = useState([]); // {role, text, steps?}
  const [history, setHistory] = useState([]); // model history (clean turns)
  const [input, setInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState("");
  const [err, setErr] = useState(null);
  const scrollRef = useRef(); const fileRef = useRef();

  const catalog = useMemo(() => buildCatalog(tables), [tables]);
  const system = useMemo(() => buildSystem(tables, catalog), [tables, catalog]);
  const map = useMemo(() => Object.fromEntries(tables.map((t) => [t.name, t])), [tables]);

  useEffect(() => { scrollRef.current?.scrollTo({ top: scrollRef.current.scrollHeight, behavior: "smooth" }); }, [messages, busy]);

  const ask = useCallback(async (q) => {
    const question = (q ?? input).trim();
    if (!question || busy) return;
    setErr(null); setInput("");
    setMessages((m) => [...m, { role: "user", text: question }]);
    setBusy(true); setStatus("Thinking…");
    try {
      const { answer, steps } = await runAgent(question, history, map, system, (s) => setStatus(`Running: ${s}`));
      setMessages((m) => [...m, { role: "assistant", text: answer, steps }]);
      setHistory((h) => [...h, { role: "user", content: question }, { role: "assistant", content: answer }].slice(-12));
    } catch (e) {
      setErr(e.message); setMessages((m) => [...m, { role: "assistant", text: `⚠️ ${e.message}`, steps: [] }]);
    } finally { setBusy(false); setStatus(""); }
  }, [input, busy, history, map, system]);

  const onFiles = (fileList) => {
    const files = Array.from(fileList || []); if (!files.length) return; setErr(null);
    files.forEach((file) => {
      const ext = file.name.split(".").pop().toLowerCase();
      const add = (rows) => {
        if (!rows.length) return setErr(`No rows found in ${file.name}.`);
        let base = sanitize(file.name), name = base, k = 2;
        setTables((prev) => {
          const taken = new Set(prev.map((t) => t.name));
          while (taken.has(name)) name = `${base}_${k++}`;
          return [...prev, makeTable(name, file.name, rows)];
        });
      };
      if (["csv", "tsv"].includes(ext)) {
        Papa.parse(file, { header: true, skipEmptyLines: true, complete: (res) => {
          const rows = res.data.filter((r) => Object.values(r).some((v) => v !== "" && v != null));
          rows.forEach((r) => Object.keys(r).forEach((c) => { if (r[c] !== "" && !isNaN(Number(r[c]))) r[c] = Number(r[c]); }));
          add(rows);
        }});
      } else if (["xlsx", "xls", "xlsm"].includes(ext)) {
        const rd = new FileReader();
        rd.onload = (e) => {
          try {
            const wb = XLSX.read(e.target.result, { type: "array" });
            const json = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
            add(json);
          } catch { setErr(`Couldn't read ${file.name}.`); }
        };
        rd.readAsArrayBuffer(file);
      } else setErr(`Unsupported file: ${file.name}`);
    });
  };

  return (
    <div style={{ fontFamily: FB, color: T.ink, background: T.canvas, height: "100vh", display: "flex", flexDirection: "column", overflow: "hidden" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700&family=Inter:wght@400;450;500;600&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
        *{box-sizing:border-box}
        ::-webkit-scrollbar{width:8px;height:8px}::-webkit-scrollbar-thumb{background:#C9CDD6;border-radius:99px}
        @keyframes spin{to{transform:rotate(360deg)}}
        @keyframes fade{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:none}}
        .msg{animation:fade .25s ease both}
        .chip:hover{background:${T.accentSoft};border-color:${T.accent};color:${T.accentInk}}
        .send:hover{background:${T.accentInk}}
        textarea:focus{outline:none;border-color:${T.accent}}
        @media(max-width:760px){.side{display:none!important}}
      `}</style>

      {/* header */}
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "11px 18px", borderBottom: `1px solid ${T.line}`, background: "rgba(238,240,244,.9)", backdropFilter: "blur(8px)" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <div style={{ width: 28, height: 28, borderRadius: 8, background: T.ink, display: "grid", placeItems: "center" }}>
            <div style={{ width: 12, height: 12, borderRadius: 3, background: T.accent, transform: "rotate(45deg)" }} />
          </div>
          <div>
            <div style={{ fontFamily: FD, fontWeight: 700, fontSize: 15.5, lineHeight: 1 }}>InsightOS · Ask your data</div>
            <div style={{ fontFamily: FM, fontSize: 9, color: T.faint, letterSpacing: ".1em", marginTop: 2 }}>NATURAL LANGUAGE → READ-ONLY QUERY → ANSWER</div>
          </div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <span style={{ fontFamily: FM, fontSize: 10.5, color: T.muted }}>{tables.length} tables · {tables.reduce((s, t) => s + t.rowCount, 0)} rows</span>
          <button onClick={onReset} style={{ display: "inline-flex", alignItems: "center", gap: 6, fontFamily: FB, fontSize: 12.5, fontWeight: 500, padding: "6px 11px", borderRadius: 8, border: `1px solid ${T.line}`, background: "#fff", color: T.ink, cursor: "pointer" }}><RotateCcw size={13} /> New session</button>
        </div>
      </div>

      <div style={{ flex: 1, display: "flex", minHeight: 0 }}>
        {/* sidebar */}
        <div className="side" style={{ width: 270, borderRight: `1px solid ${T.line}`, background: "#F6F7F9", padding: 16, overflowY: "auto", flexShrink: 0 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 7, marginBottom: 12 }}>
            <Database size={14} color={T.accent} />
            <span style={{ fontFamily: FM, fontSize: 11, letterSpacing: ".1em", color: T.muted }}>LOADED FILES</span>
          </div>
          {tables.map((t) => (
            <div key={t.name} style={{ background: "#fff", border: `1px solid ${T.line}`, borderRadius: 11, padding: 12, marginBottom: 10 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                <FileSpreadsheet size={14} color={T.warn} />
                <span style={{ fontWeight: 600, fontSize: 13, wordBreak: "break-all" }}>{t.file}</span>
              </div>
              <div style={{ fontFamily: FM, fontSize: 10, color: T.faint, margin: "4px 0 8px" }}>table {t.name} · {t.rowCount} rows</div>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                {t.columns.map((c) => (
                  <span key={c} style={{ fontFamily: FM, fontSize: 9.5, padding: "2px 6px", borderRadius: 5, background: t.types[c] === "number" ? T.accentSoft : T.lineSoft, color: t.types[c] === "number" ? T.accentInk : T.muted }}>{c}</span>
                ))}
              </div>
            </div>
          ))}
          {catalog.joinKeys.length > 0 && (
            <div style={{ background: "#fff", border: `1px dashed ${T.accent}`, borderRadius: 11, padding: 11, marginBottom: 10 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 6, color: T.accentInk }}><KeyRound size={13} /><span style={{ fontFamily: FM, fontSize: 10, letterSpacing: ".06em" }}>JOIN KEYS</span></div>
              {catalog.joinKeys.map((j) => <div key={j.col} style={{ fontSize: 11.5, color: T.muted, marginTop: 6 }}><b style={{ color: T.ink, fontFamily: FM, fontSize: 11 }}>{j.col}</b> links {j.tables.join(" + ")}</div>)}
            </div>
          )}
          <button onClick={() => fileRef.current?.click()} style={{ width: "100%", display: "flex", alignItems: "center", justifyContent: "center", gap: 7, padding: "9px", borderRadius: 9, border: `1px solid ${T.line}`, background: "#fff", cursor: "pointer", fontSize: 13, fontWeight: 500, color: T.ink }}>
            <Upload size={14} /> Add a file
          </button>
          <input ref={fileRef} type="file" multiple accept=".csv,.xlsx,.xls,.tsv" hidden onChange={(e) => onFiles(e.target.files)} />
          {err && <div style={{ marginTop: 10, fontSize: 12, color: T.bad, display: "flex", gap: 6, alignItems: "flex-start" }}><AlertTriangle size={13} style={{ marginTop: 1, flexShrink: 0 }} /> {err}</div>}
        </div>

        {/* chat */}
        <div style={{ flex: 1, display: "flex", flexDirection: "column", minWidth: 0 }}>
          <div ref={scrollRef} style={{ flex: 1, overflowY: "auto", padding: "22px 18px" }}>
            <div style={{ maxWidth: 760, margin: "0 auto" }}>
              {messages.length === 0 && <Welcome onPick={ask} tables={tables} />}
              {messages.map((m, i) => <Message key={i} m={m} />)}
              {busy && (
                <div className="msg" style={{ display: "flex", alignItems: "center", gap: 9, color: T.muted, fontSize: 13.5, padding: "4px 2px" }}>
                  <Loader2 size={15} style={{ animation: "spin 1s linear infinite", color: T.accent }} />
                  <span style={{ fontFamily: FM, fontSize: 12.5 }}>{status}</span>
                </div>
              )}
            </div>
          </div>

          {/* composer */}
          <div style={{ borderTop: `1px solid ${T.line}`, background: "#fff", padding: "12px 18px" }}>
            <div style={{ maxWidth: 760, margin: "0 auto", display: "flex", gap: 9, alignItems: "flex-end" }}>
              <textarea
                value={input} onChange={(e) => setInput(e.target.value)} rows={1}
                onKeyDown={(e) => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); ask(); } }}
                placeholder="Ask about your spreadsheets…"
                style={{ flex: 1, resize: "none", border: `1px solid ${T.line}`, borderRadius: 11, padding: "11px 13px", fontSize: 14, fontFamily: FB, lineHeight: 1.4, maxHeight: 120, color: T.ink }}
              />
              <button className="send" onClick={() => ask()} disabled={busy || !input.trim()}
                style={{ width: 42, height: 42, borderRadius: 11, border: "none", background: busy || !input.trim() ? "#C5CAD4" : T.accent, color: "#fff", cursor: busy || !input.trim() ? "default" : "pointer", display: "grid", placeItems: "center", flexShrink: 0 }}>
                <Send size={17} />
              </button>
            </div>
            <div style={{ maxWidth: 760, margin: "6px auto 0", fontSize: 10.5, color: T.faint, textAlign: "center", fontFamily: FM }}>
              Answers are grounded in queries run against your data — expand “ran queries” to see the SQL.
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

/* ============================== APP (phase machine) ============================== */
export default function App() {
  const [phase, setPhase] = useState("upload"); // upload | loading | chat
  const [selected, setSelected] = useState([]); // File[]
  const [mode, setMode] = useState("files");     // files | sample
  const [tables, setTables] = useState([]);

  const start = (m) => { setMode(m); setPhase("loading"); };
  const reset = () => { setTables([]); setSelected([]); setMode("files"); setPhase("upload"); };

  if (phase === "upload") return <UploadScreen selected={selected} setSelected={setSelected} onStart={start} />;
  if (phase === "loading") return <LoadingScreen mode={mode} files={selected} onDone={(built) => { setTables(built); setPhase("chat"); }} />;
  return <ChatScreen tables={tables} setTables={setTables} onReset={reset} />;
}

/* ============================== SCREEN 1: UPLOAD ============================== */
function UploadScreen({ selected, setSelected, onStart }) {
  const [drag, setDrag] = useState(false);
  const [err, setErr] = useState(null);
  const inputRef = useRef();
  const accept = (list) => {
    const files = Array.from(list || []).filter((f) => /\.(csv|tsv|xlsx|xls|xlsm)$/i.test(f.name));
    const rejected = Array.from(list || []).length - files.length;
    setErr(rejected ? "Skipped files that aren't .csv or .xlsx." : null);
    if (!files.length) return;
    setSelected((prev) => { const names = new Set(prev.map((f) => f.name)); return [...prev, ...files.filter((f) => !names.has(f.name))]; });
  };
  const remove = (name) => setSelected((p) => p.filter((f) => f.name !== name));

  return (
    <div style={{ fontFamily: FB, color: T.ink, background: T.canvas, minHeight: "100vh", display: "flex", flexDirection: "column" }}>
      <GlobalStyle />
      <div style={{ flex: 1, display: "grid", placeItems: "center", padding: "40px 20px" }}>
        <div className="fade" style={{ width: "100%", maxWidth: 600 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 11, justifyContent: "center", marginBottom: 22 }}>
            <div style={{ width: 32, height: 32, borderRadius: 9, background: T.ink, display: "grid", placeItems: "center" }}>
              <div style={{ width: 13, height: 13, borderRadius: 3, background: T.accent, transform: "rotate(45deg)" }} />
            </div>
            <div style={{ fontFamily: FD, fontWeight: 700, fontSize: 19, letterSpacing: "-.01em" }}>InsightOS · Ask your data</div>
          </div>

          <div style={{ textAlign: "center", marginBottom: 22 }}>
            <h1 style={{ fontFamily: FD, fontWeight: 700, fontSize: 30, letterSpacing: "-.025em", margin: "0 0 8px" }}>Upload your spreadsheets</h1>
            <p style={{ color: T.muted, fontSize: 15, lineHeight: 1.5, margin: 0 }}>Add one or more Excel/CSV files. They can hold different parameters — InsightOS reads them all and links them where they share a key.</p>
          </div>

          <div
            onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
            onDragLeave={() => setDrag(false)}
            onDrop={(e) => { e.preventDefault(); setDrag(false); accept(e.dataTransfer.files); }}
            onClick={() => inputRef.current?.click()}
            style={{ border: `1.5px dashed ${drag ? T.accent : "#C5CAD4"}`, background: drag ? T.accentSoft : "#fff", borderRadius: 16, padding: "34px 22px", textAlign: "center", cursor: "pointer", transition: "all .15s" }}
          >
            <input ref={inputRef} type="file" accept=".csv,.xlsx,.xls,.tsv" multiple hidden onChange={(e) => accept(e.target.files)} />
            <div style={{ width: 48, height: 48, borderRadius: 12, background: T.accentSoft, display: "grid", placeItems: "center", margin: "0 auto 12px", color: T.accent }}><Upload size={21} /></div>
            <div style={{ fontFamily: FD, fontWeight: 600, fontSize: 16 }}>Drop files here or click to browse</div>
            <div style={{ color: T.muted, fontSize: 13, marginTop: 4 }}>.csv · .xlsx — select multiple at once</div>
          </div>

          {err && <div style={{ marginTop: 12, color: T.warn, fontSize: 13, display: "flex", gap: 7, alignItems: "center", justifyContent: "center" }}><AlertTriangle size={14} /> {err}</div>}

          {selected.length > 0 && (
            <div style={{ marginTop: 16, display: "flex", flexDirection: "column", gap: 8 }}>
              {selected.map((f) => (
                <div key={f.name} style={{ display: "flex", alignItems: "center", gap: 11, background: "#fff", border: `1px solid ${T.line}`, borderRadius: 11, padding: "11px 14px" }}>
                  <div style={{ width: 32, height: 32, borderRadius: 8, background: "#FFF2E5", color: T.warn, display: "grid", placeItems: "center", flexShrink: 0 }}><FileSpreadsheet size={16} /></div>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontWeight: 600, fontSize: 13.5, wordBreak: "break-all" }}>{f.name}</div>
                    <div style={{ fontFamily: FM, fontSize: 10.5, color: T.faint }}>{(f.size / 1024).toFixed(1)} KB</div>
                  </div>
                  <button onClick={() => remove(f.name)} style={{ border: "none", background: "transparent", color: T.faint, cursor: "pointer", padding: 4 }}><X size={16} /></button>
                </div>
              ))}
            </div>
          )}

          <button
            onClick={() => onStart("files")} disabled={!selected.length}
            style={{ marginTop: 18, width: "100%", display: "flex", alignItems: "center", justifyContent: "center", gap: 8, padding: "13px", borderRadius: 12, border: "none", background: selected.length ? T.accent : "#C5CAD4", color: "#fff", fontWeight: 600, fontSize: 15, cursor: selected.length ? "pointer" : "default", fontFamily: FB }}
          >
            Read {selected.length || ""} {selected.length === 1 ? "file" : "files"} <ArrowRight size={16} />
          </button>

          <div style={{ display: "flex", alignItems: "center", gap: 12, margin: "20px 0" }}>
            <div style={{ flex: 1, height: 1, background: T.line }} />
            <span style={{ fontFamily: FM, fontSize: 10.5, color: T.faint, letterSpacing: ".1em" }}>OR</span>
            <div style={{ flex: 1, height: 1, background: T.line }} />
          </div>

          <button onClick={() => onStart("sample")} style={{ width: "100%", display: "flex", alignItems: "center", justifyContent: "center", gap: 8, padding: "12px", borderRadius: 12, border: `1px solid ${T.line}`, background: "#fff", color: T.ink, fontWeight: 500, fontSize: 14, cursor: "pointer", fontFamily: FB }}>
            <Sparkles size={15} color={T.accent} /> Try the sample gas-distributor files (2 files)
          </button>
        </div>
      </div>
    </div>
  );
}

/* ============================== SCREEN 2: LOADING ============================== */
function LoadingScreen({ mode, files, onDone }) {
  const [steps, setSteps] = useState([]);
  const [stage, setStage] = useState("");
  useEffect(() => {
    let cancelled = false;
    (async () => {
      const descriptors = mode === "sample"
        ? seedTables().map((t) => ({ name: t.file, table: t }))
        : files.map((f) => ({ name: f.name, file: f }));
      setSteps(descriptors.map((d) => ({ name: d.name, status: "pending", detail: "" })));
      await delay(300);
      const taken = new Set(); const built = [];
      for (let i = 0; i < descriptors.length; i++) {
        if (cancelled) return;
        setSteps((s) => s.map((x, idx) => (idx === i ? { ...x, status: "reading" } : x)));
        await delay(mode === "sample" ? 430 : 280);
        let tbl, error = null;
        try {
          if (mode === "sample") { const t = descriptors[i].table; tbl = { ...t, name: uniqueName(t.name, taken) }; }
          else { const rows = await parseFile(descriptors[i].file); if (!rows.length) throw new Error("no rows found"); tbl = makeTable(uniqueName(sanitize(descriptors[i].name), taken), descriptors[i].name, rows); }
        } catch (e) { error = e.message || "could not read"; }
        if (cancelled) return;
        if (error) { setSteps((s) => s.map((x, idx) => (idx === i ? { ...x, status: "error", detail: error } : x))); continue; }
        built.push(tbl);
        setSteps((s) => s.map((x, idx) => (idx === i ? { ...x, status: "done", detail: `${tbl.rowCount} rows · ${tbl.columns.length} columns` } : x)));
        await delay(180);
      }
      for (const label of ["Detecting column types", "Building schema catalog", "Detecting join keys across files"]) {
        if (cancelled) return; setStage(label); await delay(400);
      }
      if (cancelled) return;
      setStage("Ready"); await delay(380);
      if (!cancelled) onDone(built);
    })();
    return () => { cancelled = true; };
  }, []);

  const StatusIcon = ({ s }) => {
    if (s === "done") return <CheckCircle2 size={18} color={T.ok} />;
    if (s === "error") return <AlertTriangle size={17} color={T.bad} />;
    if (s === "reading") return <Loader2 size={17} style={{ animation: "spin 1s linear infinite", color: T.accent }} />;
    return <div style={{ width: 15, height: 15, borderRadius: 99, border: `2px solid ${T.line}` }} />;
  };
  return (
    <div style={{ fontFamily: FB, color: T.ink, background: T.canvas, minHeight: "100vh", display: "grid", placeItems: "center", padding: "40px 20px" }}>
      <GlobalStyle />
      <div className="fade" style={{ width: "100%", maxWidth: 480 }}>
        <div style={{ textAlign: "center", marginBottom: 24 }}>
          <div style={{ width: 46, height: 46, borderRadius: 13, background: T.ink, display: "grid", placeItems: "center", margin: "0 auto 16px", position: "relative" }}>
            <Loader2 size={22} color={T.accent} style={{ animation: "spin 1.1s linear infinite" }} />
          </div>
          <h2 style={{ fontFamily: FD, fontWeight: 700, fontSize: 22, letterSpacing: "-.02em", margin: "0 0 5px" }}>Reading your data</h2>
          <p style={{ color: T.muted, fontSize: 13.5, margin: 0, fontFamily: FM, animation: stage && stage !== "Ready" ? "pulse 1.4s ease infinite" : "none" }}>
            {stage || "Loading files…"}
          </p>
        </div>
        <div style={{ background: "#fff", border: `1px solid ${T.line}`, borderRadius: 14, padding: 8 }}>
          {steps.map((s, i) => (
            <div key={i} style={{ display: "flex", alignItems: "center", gap: 12, padding: "11px 12px", borderBottom: i < steps.length - 1 ? `1px solid ${T.lineSoft}` : "none" }}>
              <StatusIcon s={s.status} />
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontWeight: 600, fontSize: 13.5, wordBreak: "break-all", color: s.status === "pending" ? T.faint : T.ink }}>{s.name}</div>
                {s.detail && <div style={{ fontFamily: FM, fontSize: 10.5, color: s.status === "error" ? T.bad : T.faint, marginTop: 2 }}>{s.detail}</div>}
              </div>
              <span style={{ fontFamily: FM, fontSize: 10.5, color: T.faint }}>
                {s.status === "reading" ? "reading…" : s.status === "done" ? "done" : s.status === "error" ? "skipped" : "queued"}
              </span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

/* ============================== CHAT PIECES ============================== */
function Welcome({ onPick, tables }) {
  const joinKeys = buildCatalog(tables).joinKeys;
  const fileList = tables.map((t) => t.file).join(", ");
  const n = tables.length;
  return (
    <div className="msg" style={{ padding: "20px 0 8px" }}>
      <div style={{ display: "inline-flex", alignItems: "center", gap: 7, color: T.accent, fontFamily: FM, fontSize: 11, letterSpacing: ".12em" }}><Sparkles size={14} /> ASK IN PLAIN ENGLISH</div>
      <h2 style={{ fontFamily: FD, fontWeight: 700, fontSize: 24, letterSpacing: "-.02em", margin: "10px 0 6px" }}>
        {n === 0 ? "No files loaded yet." : `${n} ${n === 1 ? "file" : "files"} loaded. Ask anything.`}
      </h2>
      <p style={{ color: T.muted, fontSize: 14.5, lineHeight: 1.55, margin: "0 0 18px", maxWidth: 620 }}>
        {n > 0 && <>Reading <b style={{ color: T.ink }}>{fileList}</b>. </>}
        {joinKeys.length > 0 && <>Linked on <b style={{ fontFamily: FM, fontSize: 13 }}>{joinKeys.map((j) => j.col).join(", ")}</b>. </>}
        The assistant writes read-only queries, runs them on the data, and answers from the result — so the numbers are real, not guessed.
      </p>
      <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
        {SUGGESTIONS.map((s) => (
          <button key={s} className="chip" onClick={() => onPick(s)}
            style={{ textAlign: "left", padding: "11px 14px", borderRadius: 10, border: `1px solid ${T.line}`, background: "#fff", cursor: "pointer", fontSize: 13.5, color: T.ink, display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8, transition: "all .12s" }}>
            {s} <ChevronRight size={15} color={T.faint} />
          </button>
        ))}
      </div>
    </div>
  );
}

function Message({ m }) {
  if (m.role === "user") {
    return (
      <div className="msg" style={{ display: "flex", justifyContent: "flex-end", margin: "14px 0" }}>
        <div style={{ background: T.ink, color: "#fff", padding: "10px 14px", borderRadius: "14px 14px 4px 14px", fontSize: 14, maxWidth: "80%", lineHeight: 1.45 }}>{m.text}</div>
      </div>
    );
  }
  return (
    <div className="msg" style={{ display: "flex", gap: 10, margin: "14px 0" }}>
      <div style={{ width: 28, height: 28, borderRadius: 8, background: T.accent, display: "grid", placeItems: "center", flexShrink: 0 }}>
        <Sparkles size={15} color="#fff" />
      </div>
      <div style={{ flex: 1, minWidth: 0 }}>
        {m.steps && m.steps.length > 0 && <Steps steps={m.steps} />}
        <div style={{ background: "#fff", border: `1px solid ${T.line}`, borderRadius: "4px 14px 14px 14px", padding: "12px 15px", fontSize: 14, lineHeight: 1.6 }}>
          <RichText text={m.text} />
        </div>
      </div>
    </div>
  );
}

function Steps({ steps }) {
  const [open, setOpen] = useState(false);
  const errCount = steps.filter((s) => s.error).length;
  return (
    <div style={{ marginBottom: 8 }}>
      <button onClick={() => setOpen((o) => !o)} style={{ display: "inline-flex", alignItems: "center", gap: 6, fontFamily: FM, fontSize: 11.5, color: T.muted, background: T.lineSoft, border: "none", borderRadius: 999, padding: "4px 11px", cursor: "pointer" }}>
        {open ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
        <Terminal size={12} /> ran {steps.length} {steps.length === 1 ? "query" : "queries"}{errCount ? ` · ${errCount} retried` : ""}
      </button>
      {open && (
        <div style={{ marginTop: 8, display: "flex", flexDirection: "column", gap: 10 }}>
          {steps.map((s, i) => <QueryStep key={i} s={s} n={i + 1} />)}
        </div>
      )}
    </div>
  );
}
function QueryStep({ s, n }) {
  return (
    <div style={{ border: `1px solid ${T.line}`, borderRadius: 10, overflow: "hidden", background: "#fff" }}>
      {s.thought && <div style={{ padding: "8px 12px", fontSize: 12, color: T.muted, borderBottom: `1px solid ${T.lineSoft}` }}><span style={{ fontFamily: FM, fontSize: 10, color: T.faint }}>#{n} </span>{s.thought}</div>}
      <pre style={{ margin: 0, padding: "10px 12px", background: T.slate, color: "#D8E0F0", fontFamily: FM, fontSize: 11.5, lineHeight: 1.5, overflowX: "auto", whiteSpace: "pre-wrap" }}>{s.sql}</pre>
      {s.error
        ? <div style={{ padding: "8px 12px", fontSize: 12, color: T.bad, display: "flex", gap: 6, alignItems: "center" }}><AlertTriangle size={12} /> {s.error}</div>
        : <ResultTable columns={s.columns} rows={s.rows} />}
    </div>
  );
}
function ResultTable({ columns, rows }) {
  if (!rows || !rows.length) return <div style={{ padding: "8px 12px", fontSize: 12, color: T.faint }}>0 rows</div>;
  const show = rows.slice(0, 8);
  return (
    <div style={{ overflowX: "auto" }}>
      <table style={{ borderCollapse: "collapse", width: "100%", fontSize: 12 }}>
        <thead><tr>{columns.map((c) => <th key={c} style={{ textAlign: "left", padding: "6px 10px", borderBottom: `1px solid ${T.line}`, fontFamily: FM, fontSize: 10, color: T.muted, whiteSpace: "nowrap", background: "#FAFBFC" }}>{c}</th>)}</tr></thead>
        <tbody>{show.map((r, i) => (
          <tr key={i}>{columns.map((c) => <td key={c} style={{ padding: "6px 10px", borderBottom: `1px solid ${T.lineSoft}`, fontFamily: typeof r[c] === "number" ? FM : FB, whiteSpace: "nowrap", color: T.ink }}>{r[c] == null ? "—" : String(r[c])}</td>)}</tr>
        ))}</tbody>
      </table>
      {rows.length > 8 && <div style={{ padding: "5px 10px", fontFamily: FM, fontSize: 10.5, color: T.faint }}>+ {rows.length - 8} more rows</div>}
    </div>
  );
}

function RichText({ text }) {
  // minimal: **bold**, line breaks, and simple "- " bullets
  const lines = String(text).split("\n");
  return (
    <div>
      {lines.map((ln, i) => {
        const bullet = /^\s*[-•]\s+/.test(ln);
        const content = ln.replace(/^\s*[-•]\s+/, "");
        const parts = content.split(/(\*\*[^*]+\*\*)/g).map((p, j) =>
          p.startsWith("**") && p.endsWith("**") ? <strong key={j}>{p.slice(2, -2)}</strong> : <span key={j}>{p}</span>
        );
        if (ln.trim() === "") return <div key={i} style={{ height: 8 }} />;
        return <div key={i} style={{ display: "flex", gap: 7, marginBottom: 2 }}>{bullet && <span style={{ color: T.accent }}>•</span>}<span>{parts}</span></div>;
      })}
    </div>
  );
}
