import React, { useState, useMemo, useEffect } from "react";
import { Search, ArrowUpFromLine, Clock, User, MapPin, X, CheckCircle2, Inbox, ShieldCheck, Download, Upload, FileSpreadsheet, Plus, Archive, CalendarClock, ScanLine, LogOut, Lock, Building2, Trash2, AlertTriangle, ChevronRight, ArrowRight, Calendar, Filter } from "lucide-react";
import * as XLSX from "xlsx";

// ── Reference data ────────────────────────────────────────────────
const PROCESSES = ["Printing", "Die Cut", "Gluing", "Packing", "KIP", "Rigidbox", "QA"];
const ADMIN_PASSWORD = "admin123"; // demo only — replace with real auth in production
const RETURN_SPOT = "Return Tray (QA Office)";
const HOME_RACK = "QA Office Rack A";

const today = new Date("2026-06-20");
const daysFrom = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const fmt = (d) => d ? new Date(d).toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" }) : "—";
const fmtTime = (d) => new Date(d).toLocaleString("en-GB", { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" });
const clockOf = (d) => new Date(d).toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit" });
const daysBetween = (a, b) => Math.max(0, Math.round((new Date(b) - new Date(a)) / 86400000));
// bucket a return date relative to "now" for timeline grouping
const timeGroup = (d) => {
  const now = new Date();
  const diff = Math.floor((new Date(now.toDateString()) - new Date(new Date(d).toDateString())) / 86400000);
  if (diff <= 0) return "Today";
  if (diff === 1) return "Yesterday";
  if (diff <= 7) return "This week";
  if (diff <= 31) return "This month";
  return "Earlier";
};
const GROUP_ORDER = ["Today", "Yesterday", "This week", "This month", "Earlier"];

// status: Available | On-Loan | Obsolete
// type    = "artwork" | "mockup"  (mock-ups behave like artwork but can never be obsoleted)
// created  = date the reference was first established (added/imported)
// since    = current/last check-out date
// obsoleted = date admin marked it obsolete (artwork only)
const seed = [
  { id: "A-1001", type: "artwork", code: "SC-CRL-500", product: "BX-Cereal-500g", status: "On-Loan", borrower: "Lim", process: "Printing", location: "Printing area", created: daysFrom(today, -40), since: daysFrom(today, 0), obsoleted: null, history: [{ ts: daysFrom(today, 0), action: "Check-out", actor: "Lim (Printing)" }] },
  { id: "A-1002", type: "artwork", code: "SC-DET-1KG", product: "BX-Detergent-1kg", status: "Available", borrower: null, process: null, location: HOME_RACK, created: daysFrom(today, -55), since: null, obsoleted: null, history: [] },
  { id: "A-1003", type: "artwork", code: "SC-SNK-200", product: "CT-Snack-200g", status: "On-Loan", borrower: "Raj", process: "Gluing", location: "Gluing area", created: daysFrom(today, -30), since: daysFrom(today, -1), obsoleted: null, history: [{ ts: daysFrom(today, -1), action: "Check-out", actor: "Raj (Gluing)" }] },
  { id: "A-1004", type: "artwork", code: "SC-TEA-100", product: "BX-Tea-100s", status: "Available", borrower: null, process: null, location: HOME_RACK, created: daysFrom(today, -120), since: daysFrom(today, -15), obsoleted: null, history: [] },
  { id: "A-1006", type: "artwork", code: "SC-BIS-250", product: "BX-Biscuit-250g", status: "On-Loan", borrower: "Chen", process: "Packing", location: "Packing area", created: daysFrom(today, -20), since: daysFrom(today, -3), obsoleted: null, history: [{ ts: daysFrom(today, -3), action: "Check-out", actor: "Chen (Packing)" }] },
  { id: "A-1007", type: "artwork", code: "SC-JUI-1L", product: "CT-Juice-1L", status: "On-Loan", borrower: "Aisha", process: "Die Cut", location: "Die Cut area", created: daysFrom(today, -48), since: daysFrom(today, -2), obsoleted: null, history: [{ ts: daysFrom(today, -2), action: "Check-out", actor: "Aisha (Die Cut)" }] },
  // Mock-up samples — never obsoleted, always kept
  { id: "M-2001", type: "mockup", code: "MU-CRL-500", product: "BX-Cereal-500g mock-up", status: "Available", borrower: null, process: null, location: "Mock-up Shelf M-1", created: daysFrom(today, -60), since: null, obsoleted: null, history: [] },
  { id: "M-2002", type: "mockup", code: "MU-DET-1KG", product: "BX-Detergent-1kg mock-up", status: "On-Loan", borrower: "Farid", process: "KIP", location: "KIP area", created: daysFrom(today, -75), since: daysFrom(today, -4), obsoleted: null, history: [{ ts: daysFrom(today, -4), action: "Check-out", actor: "Farid (KIP)" }] },
  { id: "M-2003", type: "mockup", code: "MU-JUI-1L", product: "CT-Juice-1L mock-up", status: "Available", borrower: null, process: null, location: "Mock-up Shelf M-1", created: daysFrom(today, -33), since: daysFrom(today, -10), obsoleted: null, history: [] },
];

const C = {
  bg: "#0d1420", panel: "#141d2b", panel2: "#1c2637", line: "#28344a",
  ink: "#eef2f8", sub: "#8695ab", faint: "#5c6b82",
  accent: "#4ec7b4", accentDim: "#2f8577",
  green: "#5bc98f", amber: "#e6a94b", violet: "#a99bf5", grey: "#7c8aa0",
  red: "#ee6b6b", blue: "#5aa9f0",
};
// soft translucent tint for status chips
const tint = (hex, a = 0.14) => {
  const n = parseInt(hex.slice(1), 16);
  return `rgba(${(n >> 16) & 255}, ${(n >> 8) & 255}, ${n & 255}, ${a})`;
};

const statusStyle = (s) => {
  if (s === "Available") return { c: C.green, label: "Available" };
  if (s === "On-Loan") return { c: C.amber, label: "On loan" };
  if (s === "Obsolete") return { c: C.grey, label: "Obsolete" };
  return { c: C.sub, label: s };
};

export default function ArtworkLoanDashboard() {
  // Frontend-only build: data is saved in THIS browser (localStorage) so it
  // survives refreshes. It is not shared between devices/people — add the
  // backend later for that.
  const load = (key, fallback) => {
    try { const v = localStorage.getItem(key); return v ? JSON.parse(v) : fallback; }
    catch { return fallback; }
  };
  const [currentUser, setCurrentUser] = useState(null); // not persisted — log in each session
  const [items, setItems] = useState(() => load("aw_items", seed));
  const [obsoleteRecords, setObsoleteRecords] = useState(() => load("aw_obsolete", []));
  const [returnLog, setReturnLog] = useState(() => load("aw_returns", []));
  const [q, setQ] = useState("");

  // Save to this browser whenever data changes
  useEffect(() => { try { localStorage.setItem("aw_items", JSON.stringify(items)); } catch {} }, [items]);
  useEffect(() => { try { localStorage.setItem("aw_obsolete", JSON.stringify(obsoleteRecords)); } catch {} }, [obsoleteRecords]);
  useEffect(() => { try { localStorage.setItem("aw_returns", JSON.stringify(returnLog)); } catch {} }, [returnLog]);
  const [tab, setTab] = useState("Available");
  const [boardType, setBoardType] = useState("artwork"); // artwork | mockup
  const [view, setView] = useState("board"); // board | history | obsolete
  const [active, setActive] = useState(null);
  const isAdmin = !!currentUser?.isAdmin;

  // Check-out modal
  const [checkoutItem, setCheckoutItem] = useState(null);
  const [coProcess, setCoProcess] = useState(PROCESSES[0]);

  // Obsolete confirmation
  const [confirmObsolete, setConfirmObsolete] = useState(null);

  // Responsive: track narrow viewport for card layout
  const [isNarrow, setIsNarrow] = useState(typeof window !== "undefined" && window.innerWidth < 760);
  React.useEffect(() => {
    const onResize = () => setIsNarrow(window.innerWidth < 760);
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, []);

  // Add-item modal
  const [addOpen, setAddOpen] = useState(false);
  const [naCode, setNaCode] = useState("");
  const [naProduct, setNaProduct] = useState("");
  const [naType, setNaType] = useState("artwork");
  const [naError, setNaError] = useState("");

  // Import modal
  const [importOpen, setImportOpen] = useState(false);
  const [importPreview, setImportPreview] = useState(null);
  const [importError, setImportError] = useState("");

  const filtered = useMemo(() => items.filter((a) => {
    const text = `${a.code} ${a.product} ${a.id} ${a.borrower || ""} ${a.process || ""}`.toLowerCase();
    const matchQ = q.trim() === "" || text.includes(q.toLowerCase());
    const matchTab = tab === "All" ? (a.status === "Available" || a.status === "On-Loan") : a.status === tab;
    return matchQ && matchTab && a.type === boardType;
  }), [items, q, tab, boardType]);

  const counts = {
    Available: items.filter((a) => a.status === "Available" && a.type === boardType).length,
    "On-Loan": items.filter((a) => a.status === "On-Loan" && a.type === boardType).length,
  };
  const obsoleteCount = obsoleteRecords.filter((a) => a.type === boardType).length;
  const historyCount = returnLog.filter((r) => r.type === boardType).length;

  const push = (id, patch, entry) => setItems((prev) => prev.map((x) => x.id === id ? {
    ...x, ...patch, history: entry ? [entry, ...x.history] : x.history,
  } : x));

  // ── Check-out: borrower + department come from the logged-in user ──
  const openCheckout = (a) => { setCoProcess(currentUser?.dept || PROCESSES[0]); setCheckoutItem(a); setActive(null); };
  const confirmCheckout = () => {
    const now = new Date();
    const name = currentUser.name;
    push(checkoutItem.id, {
      status: "On-Loan", borrower: name, process: coProcess, location: `${coProcess} area`, since: now,
    }, { ts: now, action: "Check-out", actor: `${name} (${coProcess})` });
    setCheckoutItem(null);
  };

  // ── Return: goes straight back to Available, no approval. Logged in history. ──
  const returnItem = (a) => {
    const now = new Date();
    setReturnLog((prev) => [{
      id: `${a.id}-${now.getTime()}`, code: a.code, product: a.product, type: a.type,
      borrower: a.borrower, process: a.process, checkedOut: a.since, returnedAt: now,
      returnedBy: currentUser ? `${currentUser.name} (${currentUser.dept})` : (a.borrower || "—"),
    }, ...prev]);
    push(a.id, { status: "Available", borrower: null, process: null, location: a.type === "mockup" ? "Mock-up Shelf M-1" : HOME_RACK, since: null },
      { ts: now, action: "Returned & re-shelved", actor: currentUser ? `${currentUser.name} (${currentUser.dept})` : "—" });
    setActive(null);
  };

  // ── Obsolete (admin) → item disappears, record kept. Mock-ups can never be obsoleted. ──
  const obsolete = (a) => {
    if (a.type === "mockup" || a.status !== "Available") return;
    const now = new Date();
    const who = currentUser ? `${currentUser.name} (Admin)` : "Admin";
    const record = { ...a, status: "Obsolete", borrower: null, process: null, location: "—", obsoleted: now,
      history: [{ ts: now, action: "Marked obsolete", actor: who }, ...a.history] };
    setObsoleteRecords((prev) => [record, ...prev]);
    setItems((prev) => prev.filter((x) => x.id !== a.id));
    setActive(null);
  };

  // ── Exports ──
  const exportExcel = (rows, sheetName, mapper) => {
    if (!rows.length) return;
    const data = rows.map(mapper);
    const ws = XLSX.utils.json_to_sheet(data);
    const keys = Object.keys(data[0]);
    ws["!cols"] = keys.map((k) => ({ wch: Math.min(40, Math.max(k.length, ...data.map((r) => String(r[k] ?? "").length)) + 2) }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, `artwork_${sheetName.toLowerCase().replace(/\s+/g, "_")}_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };
  const exportBoard = () => exportExcel(filtered, boardType === "mockup" ? "Mock-up Samples" : "Artwork References", (a) => ({
    "Stock Code": a.code, Product: a.product, Type: a.type === "mockup" ? "Mock-up" : "Artwork", Status: statusStyle(a.status).label,
    Location: a.location, Borrower: a.borrower || "", Process: a.process || "",
    ...(isAdmin ? { "Registration Date": fmt(a.created) } : {}), "Check-out Date": a.since ? fmtTime(a.since) : "",
  }));
  const exportHistory = () => exportExcel(returnLog, "Returns History", (r) => ({
    "Stock Code": r.code, Product: r.product, Type: r.type === "mockup" ? "Mock-up" : "Artwork",
    "Borrowed By": r.borrower || "", Process: r.process || "",
    "Check-out Date": r.checkedOut ? fmtTime(r.checkedOut) : "", "Returned Date": fmtTime(r.returnedAt), "Returned By": r.returnedBy,
  }));
  const exportObsolete = () => exportExcel(obsoleteRecords, "Obsolete", (a) => ({
    "Stock Code": a.code, Product: a.product, Type: a.type === "mockup" ? "Mock-up" : "Artwork",
    "Registration Date": fmt(a.created), "Last Check-out Date": a.since ? fmt(a.since) : "",
    "Obsolete Date": fmt(a.obsoleted),
  }));

  // ── Add single item (admin) ──
  const submitAdd = () => {
    const code = naCode.trim();
    if (!code) { setNaError("Stock code is required."); return; }
    if (items.some((i) => i.code.toLowerCase() === code.toLowerCase()) ||
        obsoleteRecords.some((i) => i.code.toLowerCase() === code.toLowerCase())) {
      setNaError("That stock code already exists."); return;
    }
    const now = new Date();
    setItems((prev) => [{
      id: `${naType === "mockup" ? "M" : "A"}-${Date.now()}`, type: naType, code, product: naProduct.trim() || "—",
      status: "Available", borrower: null, process: null, location: naType === "mockup" ? "Mock-up Shelf M-1" : HOME_RACK,
      created: now, since: null, obsoleted: null,
      history: [{ ts: now, action: "Added by admin", actor: "Admin" }],
    }, ...prev]);
    setAddOpen(false); setNaCode(""); setNaProduct(""); setNaError("");
    setView("board"); setTab("Available"); setBoardType(naType);
  };

  // ── Import (admin) ──
  const handleImportFile = (file) => {
    setImportError(""); setImportPreview(null);
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array" });
        const raw = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
        if (!raw.length) { setImportError("That sheet has no rows."); return; }
        const key = (row, names) => {
          const k = Object.keys(row).find((h) => names.includes(h.trim().toLowerCase()));
          return k ? String(row[k]).trim() : "";
        };
        const existing = new Set([...items, ...obsoleteRecords].map((i) => i.code.toLowerCase()));
        const seen = new Set();
        const rows = [], skipped = [];
        raw.forEach((r, i) => {
          const code = key(r, ["stock code", "stockcode", "code"]);
          const product = key(r, ["product", "product code", "description"]);
          if (!code) { skipped.push({ line: i + 2, reason: "missing Stock Code" }); return; }
          const lc = code.toLowerCase();
          if (existing.has(lc)) { skipped.push({ line: i + 2, code, reason: "already in system" }); return; }
          if (seen.has(lc)) { skipped.push({ line: i + 2, code, reason: "duplicate in file" }); return; }
          seen.add(lc); rows.push({ code, product: product || "—" });
        });
        if (!rows.length) setImportError(`No new references to add. ${skipped.length} row(s) skipped.`);
        setImportPreview({ rows, skipped, fileName: file.name });
      } catch { setImportError("Couldn't read that file. Make sure it's a valid .xlsx or .csv."); }
    };
    reader.onerror = () => setImportError("Failed to read the file.");
    reader.readAsArrayBuffer(file);
  };
  const commitImport = () => {
    if (!importPreview?.rows.length) return;
    const base = Date.now();
    const now = new Date();
    const t = boardType;
    const newItems = importPreview.rows.map((r, i) => ({
      id: `${t === "mockup" ? "M" : "A"}-${base + i}`, type: t, code: r.code, product: r.product,
      status: "Available", borrower: null, process: null, location: t === "mockup" ? "Mock-up Shelf M-1" : HOME_RACK,
      created: now, since: null, obsoleted: null,
      history: [{ ts: now, action: "Imported from Excel", actor: "Admin" }],
    }));
    setItems((prev) => [...newItems, ...prev]);
    setImportOpen(false); setImportPreview(null); setImportError("");
    setView("board"); setTab("Available");
  };
  const downloadTemplate = () => {
    const ws = XLSX.utils.json_to_sheet([{ "Stock Code": "SC-EXAMPLE-01", "Product": "Example product name" }]);
    ws["!cols"] = [{ wch: 18 }, { wch: 28 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "New References");
    XLSX.writeFile(wb, "artwork_import_template.xlsx");
  };

  // ── Login gate ──
  if (!currentUser) {
    return <LoginScreen onLogin={setCurrentUser} />;
  }

  return (
    <div style={{ minHeight: "100vh", background: C.bg, color: C.ink, fontFamily: "'IBM Plex Sans', system-ui, sans-serif",
      backgroundImage: `radial-gradient(1200px 600px at 80% -10%, ${tint(C.accent, 0.06)}, transparent 60%)`, padding: "clamp(20px, 4vw, 40px) 16px 64px" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');
        * { box-sizing: border-box; }
        ::selection { background: ${tint(C.accent, 0.3)}; }
        .mono { font-family: 'IBM Plex Mono', monospace; font-variant-numeric: tabular-nums; letter-spacing: 0; white-space: nowrap; }
        .tnum { font-variant-numeric: tabular-nums; white-space: nowrap; }
        .nowrap { white-space: nowrap; }
        .row { transition: background .12s ease; }
        .row:hover { background: ${C.panel2}; }
        .arch:hover { background: ${C.panel2}; }
        .btn { cursor:pointer; border:none; font-weight:600; border-radius:9px; transition: filter .15s ease, background .15s ease, border-color .15s ease; font-family:inherit; }
        .btn:hover { filter:brightness(1.08); }
        .btn:disabled { cursor: not-allowed; }
        .btn:disabled:hover { filter:none; }
        .btn:focus-visible, input:focus-visible, select:focus-visible { outline: 2px solid ${C.accent}; outline-offset: 2px; }
        input, select { transition: border-color .15s ease; }
        input:focus, select:focus { border-color: ${C.accentDim} !important; outline: none; }
        .chip { cursor:pointer; border:1px solid ${C.line}; background:transparent; }
        details summary::-webkit-details-marker { display:none; }
        @media (max-width:720px){ .hidecol{ display:none; } }
      `}</style>

      <div style={{ maxWidth: 1060, margin: "0 auto" }}>
        {/* Brand bar */}
        <header style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 16, marginBottom: 26 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            <div style={{ width: 38, height: 38, borderRadius: 10, background: tint(C.accent, 0.16), border: `1px solid ${tint(C.accent, 0.35)}`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
              <ScanLine size={20} color={C.accent} />
            </div>
            <div>
              <h1 style={{ fontSize: 17, fontWeight: 700, margin: 0, letterSpacing: "-.01em", lineHeight: 1.2 }}>
                Artwork &amp; Mock-up Sample
              </h1>
              <div className="mono" style={{ fontSize: 12, color: C.accent, letterSpacing: ".08em", textTransform: "uppercase", marginTop: 1 }}>
                Tracking System
              </div>
            </div>
          </div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
            {isAdmin && <>
              <button className="btn" onClick={() => { setAddOpen(true); setNaError(""); setNaType(boardType); }}
                style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 13, padding: "8px 14px", background: C.accent, color: C.bg }}>
                <Plus size={15} /> Add item
              </button>
              <button className="btn" onClick={() => { setImportOpen(true); setImportPreview(null); setImportError(""); }}
                style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 13, padding: "8px 14px", background: C.panel2, color: C.ink, border: `1px solid ${C.line}` }}>
                <Upload size={15} /> Import
              </button>
            </>}
            <div style={{ display: "flex", alignItems: "center", gap: 9, padding: "6px 8px 6px 12px", borderRadius: 10, background: C.panel2, border: `1px solid ${C.line}` }}>
              <div style={{ width: 26, height: 26, borderRadius: 99, background: tint(isAdmin ? C.violet : C.accent, 0.18), color: isAdmin ? C.violet : C.accent, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700 }}>
                {currentUser.name.slice(0, 1).toUpperCase()}
              </div>
              <div style={{ lineHeight: 1.25 }}>
                <div style={{ fontSize: 12.5, fontWeight: 600 }}>{currentUser.name}</div>
                <div style={{ fontSize: 10.5, color: isAdmin ? C.violet : C.sub, fontWeight: 600, textTransform: "uppercase", letterSpacing: ".04em" }}>
                  {isAdmin ? "Administrator" : currentUser.dept}
                </div>
              </div>
              <button className="btn" onClick={() => { setCurrentUser(null); setView("board"); setQ(""); }} title="Log out"
                style={{ background: "transparent", color: C.sub, padding: "6px", display: "flex" }}>
                <LogOut size={15} />
              </button>
            </div>
          </div>
        </header>

        {/* Top-level type switch — applies across all pages */}
        <div style={{ display: "inline-flex", background: C.panel, border: `1px solid ${C.line}`, borderRadius: 11, padding: 4, marginBottom: 18 }}>
          {[
            { k: "artwork", label: "Artwork reference" },
            { k: "mockup", label: "Mock-up sample" },
          ].map((t) => {
            const on = boardType === t.k;
            return (
              <button key={t.k} className="btn" onClick={() => { setBoardType(t.k); setTab("Available"); }}
                style={{ padding: "8px 18px", fontSize: 13.5, borderRadius: 8, background: on ? C.accent : "transparent", color: on ? C.bg : C.sub, fontWeight: on ? 600 : 500 }}>
                {t.label}
              </button>
            );
          })}
        </div>

        {/* Page tabs */}
        <nav style={{ display: "flex", gap: 2, borderBottom: `1px solid ${C.line}`, marginBottom: 24, flexWrap: "wrap" }}>
          {[
            { k: "board", label: "Loan board" },
            ...(isAdmin ? [
              { k: "history", label: "Returns history", badge: historyCount },
              { k: "obsolete", label: "Obsolete", badge: obsoleteCount },
            ] : []),
          ].map((v) => {
            const on = view === v.k;
            return (
              <button key={v.k} className="btn" onClick={() => { setView(v.k); setQ(""); }}
                style={{ padding: "11px 16px", fontSize: 14, fontWeight: on ? 600 : 500, borderRadius: 0, display: "flex", alignItems: "center", gap: 8,
                  background: "transparent", color: on ? C.ink : C.sub,
                  borderBottom: on ? `2px solid ${C.accent}` : "2px solid transparent", marginBottom: -1 }}>
                {v.label}
                {v.badge > 0 && <span style={{ fontSize: 11, fontWeight: 600, padding: "1px 7px", borderRadius: 99, background: on ? tint(C.accent, 0.16) : C.panel2, color: on ? C.accent : C.sub }}>{v.badge}</span>}
              </button>
            );
          })}
        </nav>

        {/* ── LOAN BOARD ── */}
        {view === "board" && <>
          <div style={{ display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap", marginBottom: 18 }}>
            <div style={{ display: "inline-flex", gap: 6 }}>
              {["All", "Available", "On-Loan"].map((t) => {
                const on = tab === t;
                const dotColor = t === "Available" ? C.green : t === "On-Loan" ? C.amber : C.sub;
                const count = t === "All" ? counts.Available + counts["On-Loan"] : counts[t];
                return (
                  <button key={t} className="btn" onClick={() => setTab(t)}
                    style={{ display: "flex", alignItems: "center", gap: 7, padding: "8px 14px", fontSize: 13, fontWeight: on ? 600 : 500,
                      color: on ? C.ink : C.sub, background: on ? C.panel2 : "transparent", border: `1px solid ${on ? C.line : "transparent"}` }}>
                    <span style={{ width: 7, height: 7, borderRadius: 99, background: dotColor }} />
                    {t === "On-Loan" ? "On loan" : t}
                    <span style={{ color: on ? C.sub : C.faint }}>{count}</span>
                  </button>
                );
              })}
            </div>
            <div style={{ flex: 1, minWidth: 220 }}>
              <SearchBar q={q} setQ={setQ} placeholder="Search stock code, product, borrower…" onExport={exportBoard} exportCount={filtered.length} embedded />
            </div>
          </div>
          {isNarrow ? (
            <CardList rows={filtered}
              empty={q ? `No ${boardType === "mockup" ? "mock-up" : "reference"} matches “${q}”.` : `No ${boardType === "mockup" ? "mock-up samples" : "artwork references"} here.`}
              onOpen={setActive} onCheckout={openCheckout} onReturn={returnItem} />
          ) : (
            <Table cols="minmax(150px,1.5fr) minmax(96px,0.9fr) minmax(140px,1.4fr) minmax(150px,1.3fr)"
              head={["Reference", "Status", "Borrower", ""]}
              empty={q ? `No ${boardType === "mockup" ? "mock-up" : "reference"} matches “${q}”. Check the stock code or ask an admin to add it.` : `No ${boardType === "mockup" ? "mock-up samples" : "artwork references"} here right now.`}
              rows={filtered}
              render={(a) => {
                const s = statusStyle(a.status);
                return <>
                  <div style={{ minWidth: 0 }}>
                    <div className="mono" style={{ fontWeight: 600, fontSize: 14 }}>{a.code}</div>
                    <div style={{ color: C.faint, fontSize: 12.5, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{a.product}</div>
                  </div>
                  <StatusCell st={s} />
                  <Cell className="nowrap" style={{ minWidth: 0, overflow: "hidden", textOverflow: "ellipsis" }}>
                    {a.borrower
                      ? <><span style={{ color: C.ink }}>{a.borrower}</span> <span style={{ color: C.faint }}>· {a.process}</span></>
                      : <span style={{ color: C.faint }}>On the rack</span>}
                  </Cell>
                  <Cell right>
                    <div style={{ display: "inline-flex", gap: 8, alignItems: "center", justifyContent: "flex-end" }}>
                      {a.status === "Available" && <SmBtn bg={C.accent} onClick={(e) => { e.stopPropagation(); openCheckout(a); }}>Check out</SmBtn>}
                      {a.status === "On-Loan" && <SmBtn ghost onClick={(e) => { e.stopPropagation(); returnItem(a); }}>Return</SmBtn>}
                      {isAdmin && a.type !== "mockup" && a.status === "Available" && (
                        <button className="btn" title="Mark obsolete" aria-label="Mark obsolete" onClick={(e) => { e.stopPropagation(); setConfirmObsolete(a); }}
                          style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", background: "transparent", color: C.faint, border: `1px solid ${C.line}`, padding: "7px", borderRadius: 8 }}>
                          <Trash2 size={15} />
                        </button>
                      )}
                      <ChevronRight size={16} color={C.faint} style={{ flexShrink: 0 }} />
                    </div>
                  </Cell>
                </>;
              }} setActive={setActive} />
          )}
          <Note>Tap any row for full details — dates, location and history. Returns go straight back to Available.</Note>
        </>}

        {/* ── RETURNS HISTORY (timeline) ── */}
        {view === "history" && isAdmin && <>
          <SearchBar q={q} setQ={setQ} placeholder="Search returns by stock code, product, or borrower…" onExport={exportHistory} exportCount={returnLog.length} />
          <ReturnsTimeline
            rows={returnLog.filter((r) => r.type === boardType && `${r.code} ${r.product} ${r.borrower || ""}`.toLowerCase().includes(q.toLowerCase()))} />
          <Note>A record of every returned item, newest first. Returns go straight back to Available — no approval needed.</Note>
        </>}

        {/* ── OBSOLETE (archive) ── */}
        {view === "obsolete" && isAdmin && <>
          <SearchBar q={q} setQ={setQ} placeholder="Search archive by stock code or product…" onExport={exportObsolete} exportCount={obsoleteRecords.length} />
          <ObsoleteArchive
            rows={obsoleteRecords.filter((a) => a.type === boardType && `${a.code} ${a.product}`.toLowerCase().includes(q.toLowerCase()))}
            onOpen={setActive} />
          <Note>Retired references, kept as a record for the audit trail. Exportable to Excel, but can't be checked out.</Note>
        </>}
      </div>

      {/* ── CHECK-OUT MODAL ── */}
      {checkoutItem && (
        <Modal onClose={() => setCheckoutItem(null)}>
          <div style={{ fontSize: 11, color: C.faint, textTransform: "uppercase", letterSpacing: ".07em", fontWeight: 600 }}>Check out reference</div>
          <div className="mono" style={{ fontSize: 20, fontWeight: 700, marginTop: 5 }}>{checkoutItem.code}</div>
          <div style={{ color: C.sub, fontSize: 13, marginBottom: 20 }}>{checkoutItem.product}</div>

          <Label>Borrower</Label>
          <div style={{ ...inp, display: "flex", alignItems: "center", gap: 9, cursor: "default" }}>
            <div style={{ width: 24, height: 24, borderRadius: 99, background: tint(C.accent, 0.18), color: C.accent, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 700 }}>
              {currentUser.name.slice(0, 1).toUpperCase()}
            </div>
            {currentUser.name}
          </div>
          <Label>Process / location</Label>
          <select value={coProcess} onChange={(e) => setCoProcess(e.target.value)} style={{ ...inp, marginBottom: 8 }}>
            {PROCESSES.map((p) => <option key={p}>{p}</option>)}
          </select>
          <div style={{ display: "flex", alignItems: "center", gap: 7, color: C.faint, fontSize: 12.5, marginBottom: 20 }}>
            <CalendarClock size={14} /> Check-out date {fmt(new Date())} — recorded automatically
          </div>

          <div style={{ display: "flex", gap: 10 }}>
            <button className="btn" onClick={() => setCheckoutItem(null)} style={{ flex: 1, padding: 11, background: C.panel2, color: C.ink }}>Cancel</button>
            <button className="btn" onClick={confirmCheckout}
              style={{ flex: 2, padding: 11, background: C.accent, color: C.bg }}>
              Confirm check-out
            </button>
          </div>
        </Modal>
      )}

      {/* ── OBSOLETE CONFIRMATION (admin) ── */}
      {confirmObsolete && (
        <Modal onClose={() => setConfirmObsolete(null)}>
          <div style={{ width: 44, height: 44, borderRadius: 12, background: tint(C.red, 0.14), border: `1px solid ${tint(C.red, 0.4)}`, display: "flex", alignItems: "center", justifyContent: "center", marginBottom: 16 }}>
            <AlertTriangle size={22} color={C.red} />
          </div>
          <div style={{ fontSize: 17, fontWeight: 700 }}>Retire this reference?</div>
          <p style={{ color: C.sub, fontSize: 13.5, lineHeight: 1.55, marginTop: 8 }}>
            <span className="mono" style={{ color: C.ink, fontWeight: 600 }}>{confirmObsolete.code}</span> ({confirmObsolete.product}) will be removed from the loan board and moved to the Obsolete record. Borrowers won't see it anymore.
          </p>
          <div style={{ display: "flex", gap: 10, marginTop: 22 }}>
            <button className="btn" onClick={() => setConfirmObsolete(null)} style={{ flex: 1, padding: 11, background: C.panel2, color: C.ink }}>Cancel</button>
            <button className="btn" onClick={() => { obsolete(confirmObsolete); setConfirmObsolete(null); }} style={{ flex: 1.4, padding: 11, background: C.red, color: "#fff" }}>Retire reference</button>
          </div>
        </Modal>
      )}

      {/* ── ADD ITEM MODAL (admin) ── */}
      {addOpen && (
        <Modal onClose={() => setAddOpen(false)}>
          <div style={{ display: "flex", alignItems: "center", gap: 9, marginBottom: 4 }}>
            <Plus size={18} color={C.accent} /><span style={{ fontSize: 17, fontWeight: 700 }}>Add new reference</span>
          </div>
          <p style={{ color: C.sub, fontSize: 13, marginTop: 6, marginBottom: 18 }}>Added as Available on the rack, with today as the establishment date.</p>
          <Label>Type</Label>
          <div style={{ display: "flex", gap: 8, marginTop: 6, marginBottom: 14 }}>
            {[{ k: "artwork", label: "Artwork Reference" }, { k: "mockup", label: "Mock-up Sample" }].map((t) => {
              const on = naType === t.k;
              return (
                <button key={t.k} className="btn" onClick={() => setNaType(t.k)}
                  style={{ flex: 1, padding: "10px", fontSize: 13, background: on ? C.accent : C.panel2, color: on ? C.bg : C.ink, border: `1px solid ${on ? "transparent" : C.line}` }}>
                  {t.label}
                </button>
              );
            })}
          </div>
          <Label>Stock code *</Label>
          <input autoFocus value={naCode} onChange={(e) => { setNaCode(e.target.value); setNaError(""); }} placeholder={naType === "mockup" ? "e.g. MU-NEW-001" : "e.g. SC-NEW-001"}
            onKeyDown={(e) => e.key === "Enter" && submitAdd()} style={inp} />
          <Label>Product</Label>
          <input value={naProduct} onChange={(e) => setNaProduct(e.target.value)} placeholder="e.g. BX-NewProduct-500g"
            onKeyDown={(e) => e.key === "Enter" && submitAdd()} style={inp} />
          {naError && <div style={errBox}>{naError}</div>}
          <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
            <button className="btn" onClick={() => setAddOpen(false)} style={{ flex: 1, padding: 11, background: C.panel2, color: C.ink }}>Cancel</button>
            <button className="btn" onClick={submitAdd} style={{ flex: 2, padding: 11, background: C.accent, color: C.bg }}>Add reference</button>
          </div>
        </Modal>
      )}

      {/* ── IMPORT MODAL (admin) ── */}
      {importOpen && (
        <Modal onClose={() => setImportOpen(false)} wide>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 9 }}>
              <FileSpreadsheet size={18} color={C.accent} /><span style={{ fontSize: 17, fontWeight: 700 }}>Import references</span>
            </div>
            <button className="btn" onClick={() => setImportOpen(false)} style={{ background: C.panel2, color: C.ink, padding: 8 }}><X size={16} /></button>
          </div>
          <p style={{ color: C.sub, fontSize: 13, lineHeight: 1.5, marginTop: 12 }}>
            Upload an Excel (.xlsx) or CSV with a <b style={{ color: C.ink }}>Stock Code</b> column and a <b style={{ color: C.ink }}>Product</b> column. Items are imported into the <b style={{ color: boardType === "mockup" ? C.blue : C.accent }}>{boardType === "mockup" ? "Mock-up Sample" : "Artwork Reference"}</b> list (the board you’re currently on) as Available. Duplicates and existing codes are skipped.
          </p>
          <button className="btn" onClick={downloadTemplate} style={{ display: "inline-flex", alignItems: "center", gap: 7, fontSize: 12.5, padding: "7px 12px", background: "transparent", border: `1px solid ${C.line}`, color: C.sub, marginBottom: 16 }}>
            <Download size={14} /> Download blank template
          </button>
          <label className="btn" style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 8, padding: "26px 16px", background: C.panel2, border: `1.5px dashed ${C.line}`, color: C.sub, textAlign: "center" }}>
            <Upload size={22} />
            <span style={{ fontSize: 14, color: C.ink, fontWeight: 600 }}>Choose Excel / CSV file</span>
            <span style={{ fontSize: 12 }}>.xlsx, .xls or .csv</span>
            <input type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }}
              onChange={(e) => { const f = e.target.files?.[0]; if (f) handleImportFile(f); e.target.value = ""; }} />
          </label>
          {importError && <div style={errBox}>{importError}</div>}
          {importPreview && (
            <div style={{ marginTop: 16 }}>
              <div style={{ fontSize: 13, color: C.ink, marginBottom: 8 }}>
                <b style={{ color: C.accent }}>{importPreview.rows.length}</b> new reference{importPreview.rows.length !== 1 ? "s" : ""} ready from <span style={{ color: C.sub }}>{importPreview.fileName}</span>
                {importPreview.skipped.length > 0 && <span style={{ color: C.amber }}> · {importPreview.skipped.length} skipped</span>}
              </div>
              {importPreview.rows.length > 0 && (
                <div style={{ border: `1px solid ${C.line}`, borderRadius: 9, overflow: "hidden", maxHeight: 200, overflowY: "auto" }}>
                  {importPreview.rows.map((r, i) => (
                    <div key={i} style={{ display: "grid", gridTemplateColumns: "1fr 1.4fr", padding: "8px 12px", borderBottom: `1px solid ${C.line}`, fontSize: 13 }}>
                      <span className="mono" style={{ fontWeight: 600 }}>{r.code}</span><span style={{ color: C.sub }}>{r.product}</span>
                    </div>
                  ))}
                </div>
              )}
              {importPreview.skipped.length > 0 && (
                <details style={{ marginTop: 10 }}>
                  <summary style={{ fontSize: 12.5, color: C.amber, cursor: "pointer" }}>View skipped rows</summary>
                  <div style={{ marginTop: 6, fontSize: 12, color: C.sub, lineHeight: 1.6 }}>
                    {importPreview.skipped.map((s, i) => <div key={i}>Row {s.line}{s.code ? ` (${s.code})` : ""} — {s.reason}</div>)}
                  </div>
                </details>
              )}
              <div style={{ display: "flex", gap: 10, marginTop: 18 }}>
                <button className="btn" onClick={() => { setImportPreview(null); setImportError(""); }} style={{ flex: 1, padding: 11, background: C.panel2, color: C.ink }}>Choose another</button>
                <button className="btn" onClick={commitImport} disabled={!importPreview.rows.length}
                  style={{ flex: 2, padding: 11, background: importPreview.rows.length ? C.accent : C.line, color: importPreview.rows.length ? C.bg : C.sub, cursor: importPreview.rows.length ? "pointer" : "not-allowed" }}>
                  Add {importPreview.rows.length} reference{importPreview.rows.length !== 1 ? "s" : ""}
                </button>
              </div>
            </div>
          )}
        </Modal>
      )}

      {/* ── DETAIL DRAWER ── */}
      {active && (() => {
        const a = items.find((x) => x.id === active.id) || active;
        const st = statusStyle(a.status);
        return (
          <div onClick={() => setActive(null)} style={{ position: "fixed", inset: 0, background: "rgba(6,10,16,.6)", backdropFilter: "blur(3px)", display: "flex", justifyContent: "flex-end", zIndex: 50 }}>
            <div onClick={(e) => e.stopPropagation()} style={{ width: "min(430px,100%)", background: C.panel, height: "100%", padding: "26px 26px 40px", overflowY: "auto", borderLeft: `1px solid ${C.line}`, boxShadow: "-24px 0 60px rgba(0,0,0,.4)" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                <div>
                  <div className="mono" style={{ fontSize: 20, fontWeight: 700 }}>{a.code}</div>
                  <div style={{ color: C.sub, fontSize: 13 }}>{a.product} · {a.id}</div>
                </div>
                <button className="btn" onClick={() => setActive(null)} style={{ background: C.panel2, color: C.ink, padding: 8 }}><X size={16} /></button>
              </div>

              <div style={{ display: "flex", alignItems: "center", gap: 8, marginTop: 16, flexWrap: "wrap" }}>
                <span style={{ display: "inline-flex", alignItems: "center", gap: 7, padding: "5px 12px", borderRadius: 99, background: tint(st.c, 0.12), fontSize: 12.5, fontWeight: 600, color: st.c }}>
                  <span style={{ width: 6, height: 6, borderRadius: 99, background: st.c }} />{st.label}
                </span>
                <span style={{ padding: "5px 12px", borderRadius: 99, background: tint(a.type === "mockup" ? C.blue : C.accent, 0.12), fontSize: 12.5, fontWeight: 600, color: a.type === "mockup" ? C.blue : C.accent }}>
                  {a.type === "mockup" ? "Mock-up sample" : "Artwork reference"}
                </span>
              </div>

              <div style={{ marginTop: 22, display: "grid", gap: 14 }}>
                <Field icon={<User size={15} />} label="Borrower" value={a.borrower || "Nobody — on the rack"} />
                <Field icon={<MapPin size={15} />} label="Location" value={a.process ? `${a.process} (${a.location})` : a.location} />
                {isAdmin && <Field icon={<FileSpreadsheet size={15} />} label="Registration date" value={fmt(a.created)} adminOnly />}
                {a.since && <Field icon={<CalendarClock size={15} />} label="Check-out date" value={fmtTime(a.since)} />}
                {a.obsoleted && <Field icon={<Archive size={15} />} label="Obsolete date" value={fmt(a.obsoleted)} />}
              </div>

              <div style={{ display: "flex", gap: 10, marginTop: 24, flexWrap: "wrap" }}>
                {a.status === "Available" && <Action onClick={() => openCheckout(a)} bg={C.accent} icon={<ArrowUpFromLine size={16} />} text="Check out" />}
                {a.status === "On-Loan" && <Action onClick={() => returnItem(a)} bg={C.accent} icon={<Inbox size={16} />} text="Return &amp; re-shelve" />}
                {isAdmin && a.type !== "mockup" && a.status === "Available" && <Action onClick={() => { setActive(null); setConfirmObsolete(a); }} ghost icon={<Trash2 size={16} />} text="Mark obsolete" />}
                {isAdmin && a.type === "mockup" && <div style={{ flex: 1, minWidth: 130, textAlign: "center", color: C.faint, fontSize: 12.5, padding: 11, border: `1px dashed ${C.line}`, borderRadius: 9 }}>Mock-ups are always kept</div>}
              </div>

              <div style={{ marginTop: 28, paddingTop: 22, borderTop: `1px solid ${C.line}` }}>
                <div style={{ fontSize: 10.5, textTransform: "uppercase", letterSpacing: ".07em", color: C.faint, marginBottom: 14, fontWeight: 600 }}>Activity log</div>
                {a.history.length === 0 && <div style={{ color: C.sub, fontSize: 13 }}>No movements recorded yet.</div>}
                {a.history.map((h, i) => (
                  <div key={i} style={{ display: "flex", gap: 12, paddingBottom: 14, position: "relative" }}>
                    <span style={{ width: 7, height: 7, borderRadius: 99, background: i === 0 ? C.accent : C.faint, marginTop: 5, flexShrink: 0 }} />
                    <div>
                      <div style={{ fontSize: 13.5, fontWeight: 500 }}>{h.action}</div>
                      <div style={{ fontSize: 12, color: C.faint }}>{h.actor} · {fmtTime(h.ts)}</div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
}

// ── Presentational helpers ────────────────────────────────────────
const inp = { width: "100%", marginTop: 6, marginBottom: 14, padding: "11px 13px", background: C.panel2, border: `1px solid ${C.line}`, borderRadius: 9, color: C.ink, fontSize: 15, fontFamily: "inherit" };
const errBox = { marginTop: 14, padding: "10px 13px", background: "rgba(255,94,94,.12)", border: `1px solid ${C.red}`, borderRadius: 9, color: C.red, fontSize: 13 };
const Label = ({ children }) => <label style={{ fontSize: 12.5, color: C.sub }}>{children}</label>;

function Modal({ children, onClose, wide }) {
  return (
    <div onClick={onClose} style={{ position: "fixed", inset: 0, background: "rgba(6,10,16,.72)", backdropFilter: "blur(3px)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 60, padding: 16 }}>
      <div onClick={(e) => e.stopPropagation()} style={{ width: wide ? "min(520px,100%)" : "min(410px,100%)", maxHeight: "85vh", overflowY: "auto", background: C.panel, borderRadius: 16, padding: 26, border: `1px solid ${C.line}`, boxShadow: "0 24px 60px rgba(0,0,0,.5)" }}>
        {children}
      </div>
    </div>
  );
}
function SearchBar({ q, setQ, placeholder, onExport, exportCount, embedded }) {
  return (
    <div style={{ display: "flex", gap: 10, marginBottom: embedded ? 0 : 18, alignItems: "stretch" }}>
      <div style={{ position: "relative", flex: 1 }}>
        <Search size={17} style={{ position: "absolute", left: 14, top: "50%", transform: "translateY(-50%)", color: C.faint }} />
        <input value={q} onChange={(e) => setQ(e.target.value)} placeholder={placeholder}
          style={{ width: "100%", padding: "11px 14px 11px 40px", background: C.panel, border: `1px solid ${C.line}`, borderRadius: 10, color: C.ink, fontSize: 14.5, fontFamily: "inherit" }} />
      </div>
      {onExport && (
        <button className="btn" onClick={onExport} disabled={!exportCount} title={exportCount ? "Download as Excel" : "Nothing to export"}
          style={{ display: "flex", alignItems: "center", gap: 7, padding: "0 15px", fontSize: 13.5, background: C.panel, border: `1px solid ${C.line}`,
            color: exportCount ? C.ink : C.faint, whiteSpace: "nowrap" }}>
          <Download size={16} /> <span className="hidecol">Export</span>
        </button>
      )}
    </div>
  );
}
function Table({ cols, head, rows, render, empty, setActive }) {
  return (
    <div style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 14, overflowX: "auto", overflowY: "hidden" }}>
      <div style={{ minWidth: "max-content" }}>
        <div style={{ display: "grid", gridTemplateColumns: cols, columnGap: 16, padding: "13px 18px", fontSize: 11, letterSpacing: ".02em", color: C.faint, borderBottom: `1px solid ${C.line}`, fontWeight: 600 }}>
          {head.map((h, i) => <div key={i} className={i === 1 ? "hidecol" : ""} style={{ textAlign: i === head.length - 1 ? "right" : "left" }}>{h}</div>)}
        </div>
        {rows.length === 0 && (
          <div style={{ padding: "56px 40px", textAlign: "center", color: C.sub, fontSize: 14, lineHeight: 1.6 }}>{empty}</div>
        )}
        {rows.map((a, idx) => (
          <div key={a.id} className="row" onClick={() => setActive(a)}
              style={{ display: "grid", gridTemplateColumns: cols, columnGap: 16, padding: "14px 18px", alignItems: "center",
                borderBottom: idx === rows.length - 1 ? "none" : `1px solid ${tint("#ffffff", 0.04)}`, cursor: "pointer", fontSize: 14 }}>
              {render(a)}
            </div>
          ))}
      </div>
    </div>
  );
}
function CardList({ rows, empty, onOpen, onCheckout, onReturn }) {
  if (rows.length === 0) {
    return (
      <div style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 14, padding: "48px 32px", textAlign: "center", color: C.sub, fontSize: 14, lineHeight: 1.6 }}>{empty}</div>
    );
  }
  return (
    <div style={{ display: "grid", gap: 10 }}>
      {rows.map((a) => {
        const s = statusStyle(a.status);
        return (
          <div key={a.id} onClick={() => onOpen(a)}
            style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 14, padding: 15, cursor: "pointer" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 10 }}>
              <div style={{ minWidth: 0 }}>
                <div className="mono" style={{ fontSize: 15, fontWeight: 600 }}>{a.code}</div>
                <div style={{ color: C.faint, fontSize: 12.5, marginTop: 2, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{a.product}</div>
              </div>
              <StatusCell st={s} />
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 8, margin: "12px 0", color: C.sub, fontSize: 13 }}>
              {a.borrower
                ? <><User size={14} color={C.faint} /> {a.borrower} <span style={{ color: C.faint }}>· {a.process}</span></>
                : <><MapPin size={14} color={C.faint} /> On the rack</>}
            </div>
            {a.status === "Available"
              ? <button className="btn" onClick={(e) => { e.stopPropagation(); onCheckout(a); }} style={{ width: "100%", background: C.accent, color: C.bg, padding: "11px", fontSize: 14 }}>Check out</button>
              : <button className="btn" onClick={(e) => { e.stopPropagation(); onReturn(a); }} style={{ width: "100%", background: "transparent", color: C.ink, border: `1px solid ${C.line}`, padding: "11px", fontSize: 14 }}>Return</button>}
          </div>
        );
      })}
    </div>
  );
}
function ReturnsTimeline({ rows }) {
  if (rows.length === 0) {
    return <div style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 14, padding: "48px 32px", textAlign: "center", color: C.sub, fontSize: 14, lineHeight: 1.6 }}>No returns logged yet. Every time an item is returned, it's recorded here.</div>;
  }
  const sorted = [...rows].sort((a, b) => new Date(b.returnedAt) - new Date(a.returnedAt));
  const groups = GROUP_ORDER.map((g) => ({ g, items: sorted.filter((r) => timeGroup(r.returnedAt) === g) })).filter((x) => x.items.length);
  return (
    <div>
      {groups.map(({ g, items }) => (
        <div key={g} style={{ marginBottom: 20 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 12 }}>
            <span style={{ fontSize: 11.5, fontWeight: 700, letterSpacing: ".06em", textTransform: "uppercase", color: C.faint }}>{g}</span>
            <span style={{ flex: 1, height: 1, background: C.line }} />
            <span style={{ fontSize: 12, color: C.faint }}>{items.length}</span>
          </div>
          <div style={{ display: "grid", gap: 8 }}>
            {items.map((r) => {
              const held = r.checkedOut ? daysBetween(r.checkedOut, r.returnedAt) : null;
              return (
                <div key={r.id} style={{ display: "flex", gap: 14, alignItems: "center", background: C.panel, border: `1px solid ${C.line}`, borderRadius: 12, padding: "13px 16px" }}>
                  <div style={{ width: 30, height: 30, borderRadius: 99, background: tint(C.green, 0.14), display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                    <ArrowRight size={15} color={C.green} style={{ transform: "rotate(180deg)" }} />
                  </div>
                  <div style={{ minWidth: 0, flex: 1 }}>
                    <div style={{ display: "flex", alignItems: "baseline", gap: 8, flexWrap: "wrap" }}>
                      <span className="mono" style={{ fontWeight: 600, fontSize: 14 }}>{r.code}</span>
                      <span style={{ color: C.faint, fontSize: 12.5 }}>{r.product}</span>
                    </div>
                    <div style={{ color: C.sub, fontSize: 12.5, marginTop: 3 }}>
                      Returned by {r.borrower || "—"} <span style={{ color: C.faint }}>· {r.process || "—"}</span>
                    </div>
                  </div>
                  <div style={{ textAlign: "right", flexShrink: 0 }}>
                    <div className="tnum" style={{ fontSize: 13.5, fontWeight: 600 }}>{clockOf(r.returnedAt)}</div>
                    <div style={{ fontSize: 11.5, color: C.faint, marginTop: 2, display: "inline-flex", alignItems: "center", gap: 4 }}>
                      <Clock size={11} /> {held !== null ? `held ${held} ${held === 1 ? "day" : "days"}` : fmt(r.returnedAt)}
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      ))}
    </div>
  );
}
function ObsoleteArchive({ rows, onOpen }) {
  if (rows.length === 0) {
    return <div style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 14, padding: "48px 32px", textAlign: "center", color: C.sub, fontSize: 14, lineHeight: 1.6 }}>No obsolete references yet. When an artwork is retired, it leaves the board and its record is kept here.</div>;
  }
  const sorted = [...rows].sort((a, b) => new Date(b.obsoleted) - new Date(a.obsoleted));
  return (
    <div style={{ display: "grid", gap: 8, opacity: 0.85 }}>
      {sorted.map((a) => (
        <div key={a.id} className="arch" onClick={() => onOpen(a)}
          style={{ display: "flex", gap: 14, alignItems: "center", background: tint("#ffffff", 0.02), border: `1px solid ${C.line}`, borderRadius: 12, padding: "14px 16px", cursor: "pointer" }}>
          <div style={{ width: 30, height: 30, borderRadius: 8, background: C.panel2, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
            <Archive size={15} color={C.grey} />
          </div>
          <div style={{ minWidth: 0, flex: 1 }}>
            <div style={{ display: "flex", alignItems: "baseline", gap: 8, flexWrap: "wrap" }}>
              <span className="mono" style={{ fontWeight: 600, fontSize: 14, color: C.sub }}>{a.code}</span>
              <span style={{ color: C.faint, fontSize: 12.5 }}>{a.product}</span>
            </div>
            <div className="nowrap" style={{ display: "flex", alignItems: "center", gap: 7, marginTop: 5, fontSize: 11.5, color: C.faint, overflow: "hidden" }}>
              <span className="tnum">{fmt(a.created)}</span>
              <span style={{ flex: "0 0 12px", height: 1, background: C.line }} />
              <span className="tnum">used {a.since ? fmt(a.since) : "never"}</span>
              <span style={{ flex: "0 0 12px", height: 1, background: C.line }} />
              <span style={{ display: "inline-flex", alignItems: "center", gap: 4, color: C.grey }}><Archive size={10} /> retired</span>
            </div>
          </div>
          <div style={{ textAlign: "right", flexShrink: 0 }}>
            <div style={{ fontSize: 10, textTransform: "uppercase", letterSpacing: ".05em", color: C.faint }}>Retired</div>
            <div className="tnum" style={{ fontSize: 13.5, fontWeight: 600, color: C.ink, marginTop: 1 }}>{fmt(a.obsoleted)}</div>
          </div>
          <ChevronRight size={16} color={C.faint} style={{ flexShrink: 0 }} />
        </div>
      ))}
    </div>
  );
}
const Cell = ({ children, mono, bold, sub, hide, right, className = "", style }) => (
  <div className={`${mono ? "mono" : ""} ${hide ? "hidecol" : ""} ${className}`}
    style={{ fontWeight: bold ? 600 : 400, color: sub ? C.sub : C.ink, textAlign: right ? "right" : "left", minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", ...style }}>{children}</div>
);
const StatusCell = ({ st }) => (
  <div>
    <span className="nowrap" style={{ display: "inline-flex", alignItems: "center", gap: 7, fontSize: 12, fontWeight: 600, color: st.c,
      background: tint(st.c, 0.12), padding: "4px 11px", borderRadius: 99 }}>
      <span style={{ width: 6, height: 6, borderRadius: 99, background: st.c, flexShrink: 0 }} />{st.label}
    </span>
  </div>
);
const Tag = ({ children }) => (
  <span className="nowrap" style={{ display: "inline-block", padding: "3px 10px", borderRadius: 7, background: C.panel2, color: C.ink, fontSize: 12, fontWeight: 500, border: `1px solid ${C.line}` }}>{children}</span>
);
const SmBtn = ({ children, bg, fg, ghost, onClick }) => (
  <button className="btn nowrap" onClick={onClick}
    style={ghost
      ? { background: "transparent", color: C.sub, border: `1px solid ${C.line}`, padding: "6px 14px", fontSize: 12.5 }
      : { background: bg, color: fg || C.bg, padding: "6px 14px", fontSize: 12.5 }}>{children}</button>
);
const Note = ({ children }) => <p style={{ color: C.faint, fontSize: 12.5, marginTop: 16, lineHeight: 1.5 }}>{children}</p>;
function Field({ icon, label, value, valColor, adminOnly }) {
  return (
    <div style={{ display: "flex", gap: 12, alignItems: "flex-start" }}>
      <span style={{ color: C.faint, marginTop: 2 }}>{icon}</span>
      <div>
        <div style={{ fontSize: 10.5, textTransform: "uppercase", letterSpacing: ".06em", color: C.faint, display: "flex", alignItems: "center", gap: 6 }}>
          {label}{adminOnly && <span style={{ color: C.violet, fontSize: 9.5, border: `1px solid ${tint(C.violet, 0.4)}`, background: tint(C.violet, 0.12), borderRadius: 4, padding: "0 4px", letterSpacing: ".04em" }}>ADMIN</span>}
        </div>
        <div style={{ fontSize: 14, fontWeight: 500, color: valColor || C.ink, marginTop: 2 }}>{value}</div>
      </div>
    </div>
  );
}
function Action({ onClick, bg, fg, ghost, icon, text }) {
  return (
    <button className="btn" onClick={onClick}
      style={{ flex: 1, minWidth: 130, padding: "11px", display: "flex", alignItems: "center", justifyContent: "center", gap: 7, fontSize: 13.5,
        ...(ghost ? { background: "transparent", color: C.sub, border: `1px solid ${C.line}` } : { background: bg, color: fg || C.bg }) }}>
      {icon}{text}
    </button>
  );
}

// ── Login cover page ──────────────────────────────────────────────
function LoginScreen({ onLogin }) {
  const [mode, setMode] = useState("staff"); // staff | admin
  const [name, setName] = useState("");
  const [dept, setDept] = useState("");
  const [adminName, setAdminName] = useState("");
  const [pw, setPw] = useState("");
  const [err, setErr] = useState("");

  const staffOk = name.trim() && dept;
  const submitStaff = () => { if (staffOk) onLogin({ name: name.trim(), dept, isAdmin: false }); };
  const submitAdmin = () => {
    if (pw !== ADMIN_PASSWORD) { setErr("Incorrect password. Try again."); return; }
    onLogin({ name: adminName.trim() || "Administrator", dept: "QA", isAdmin: true });
  };

  return (
    <div style={{ minHeight: "100vh", background: C.bg, color: C.ink, fontFamily: "'IBM Plex Sans', system-ui, sans-serif",
      backgroundImage: `radial-gradient(900px 500px at 50% -20%, ${tint(C.accent, 0.10)}, transparent 60%)`,
      display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');
        * { box-sizing: border-box; }
        .mono { font-family: 'IBM Plex Mono', monospace; }
        .btn { cursor:pointer; border:none; font-weight:600; border-radius:9px; transition: filter .15s ease, background .15s; font-family:inherit; }
        .btn:hover { filter: brightness(1.08); }
        .lbtn:disabled { opacity: .5; cursor: not-allowed; }
        input, select { transition: border-color .15s; }
        input:focus, select:focus { border-color: ${C.accentDim} !important; outline: none; }
      `}</style>
      <div style={{ width: "min(400px, 100%)" }}>
        <div style={{ display: "flex", flexDirection: "column", alignItems: "center", textAlign: "center", marginBottom: 26 }}>
          <div style={{ width: 52, height: 52, borderRadius: 14, background: tint(C.accent, 0.16), border: `1px solid ${tint(C.accent, 0.35)}`, display: "flex", alignItems: "center", justifyContent: "center", marginBottom: 16 }}>
            <ScanLine size={26} color={C.accent} />
          </div>
          <h1 style={{ fontSize: 20, fontWeight: 700, margin: 0, letterSpacing: "-.01em" }}>Artwork &amp; Mock-up Sample</h1>
          <div className="mono" style={{ fontSize: 12, color: C.accent, letterSpacing: ".1em", textTransform: "uppercase", marginTop: 3 }}>Tracking System</div>
        </div>

        <div style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 16, padding: 24, boxShadow: "0 24px 60px rgba(0,0,0,.4)" }}>
          {/* mode switch */}
          <div style={{ display: "flex", background: C.panel2, borderRadius: 10, padding: 4, marginBottom: 22 }}>
            {[{ k: "staff", label: "Staff" }, { k: "admin", label: "Administrator" }].map((m) => {
              const on = mode === m.k;
              return (
                <button key={m.k} className="btn" onClick={() => { setMode(m.k); setErr(""); }}
                  style={{ flex: 1, padding: "9px", fontSize: 13.5, background: on ? C.accent : "transparent", color: on ? C.bg : C.sub }}>
                  {m.label}
                </button>
              );
            })}
          </div>

          {mode === "staff" ? (
            <>
              <label style={{ fontSize: 12.5, color: C.sub }}>Your name</label>
              <div style={{ position: "relative", marginTop: 6, marginBottom: 16 }}>
                <User size={16} style={{ position: "absolute", left: 13, top: "50%", transform: "translateY(-50%)", color: C.faint }} />
                <input value={name} onChange={(e) => setName(e.target.value)} placeholder="Type your name"
                  onKeyDown={(e) => e.key === "Enter" && submitStaff()} style={{ ...lInp, paddingLeft: 38 }} />
              </div>
              <label style={{ fontSize: 12.5, color: C.sub }}>Department</label>
              <div style={{ position: "relative", marginTop: 6, marginBottom: 22 }}>
                <Building2 size={16} style={{ position: "absolute", left: 13, top: "50%", transform: "translateY(-50%)", color: C.faint }} />
                <select value={dept} onChange={(e) => setDept(e.target.value)} style={{ ...lInp, paddingLeft: 38 }}>
                  <option value="">Select department…</option>
                  {PROCESSES.map((p) => <option key={p} value={p}>{p}</option>)}
                </select>
              </div>
              <button className="btn lbtn" onClick={submitStaff} disabled={!staffOk}
                style={{ width: "100%", padding: 12, fontSize: 14, background: C.accent, color: C.bg }}>
                Enter
              </button>
              <p style={{ color: C.faint, fontSize: 12, textAlign: "center", marginTop: 14, marginBottom: 0 }}>No password needed for staff.</p>
            </>
          ) : (
            <>
              <label style={{ fontSize: 12.5, color: C.sub }}>Name <span style={{ color: C.faint }}>(optional)</span></label>
              <input value={adminName} onChange={(e) => setAdminName(e.target.value)} placeholder="Administrator"
                style={{ ...lInp, marginTop: 6, marginBottom: 16 }} />
              <label style={{ fontSize: 12.5, color: C.sub }}>Password</label>
              <div style={{ position: "relative", marginTop: 6, marginBottom: err ? 10 : 22 }}>
                <Lock size={16} style={{ position: "absolute", left: 13, top: "50%", transform: "translateY(-50%)", color: C.faint }} />
                <input type="password" value={pw} onChange={(e) => { setPw(e.target.value); setErr(""); }} placeholder="Enter admin password"
                  onKeyDown={(e) => e.key === "Enter" && submitAdmin()} style={{ ...lInp, paddingLeft: 38 }} />
              </div>
              {err && <div style={{ background: tint(C.red, 0.12), border: `1px solid ${C.red}`, color: C.red, borderRadius: 9, padding: "9px 12px", fontSize: 12.5, marginBottom: 16 }}>{err}</div>}
              <button className="btn" onClick={submitAdmin}
                style={{ width: "100%", padding: 12, fontSize: 14, background: C.violet, color: C.bg }}>
                Log in as administrator
              </button>
              <p style={{ color: C.faint, fontSize: 11.5, textAlign: "center", marginTop: 14, marginBottom: 0 }}>Demo password: admin123</p>
            </>
          )}
        </div>
      </div>
    </div>
  );
}
const lInp = { width: "100%", padding: "11px 13px", background: C.panel2, border: `1px solid ${C.line}`, borderRadius: 9, color: C.ink, fontSize: 14.5, fontFamily: "inherit" };
