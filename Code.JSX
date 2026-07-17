import React, { useState, useEffect, useCallback, useRef } from "react";
import {
  Beer, UtensilsCrossed, Beef, Check, Clock, Plus, Minus, User, ClipboardList,
  BookOpen, Lock, Unlock, Settings, ChevronLeft, ChevronRight, Trash2, Save, X,
  ShieldCheck, LogOut, UserPlus, ListChecks, Ban, RefreshCw, PlugZap, BarChart3, TrendingUp, FileDown,
  Activity, PackageX, AlertTriangle, Boxes,
} from "lucide-react";
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, Cell } from "recharts";
import * as XLSX from "xlsx";

const DEFAULT_MENU = [
  { category: "Beer", name: "Heineken", price: 1500 },
  { category: "Beer", name: "Corona", price: 1500 },
  { category: "Beer", name: "Guinness", price: 1800 },
  { category: "Beer", name: "Budweiser", price: 1200 },
  { category: "Beer", name: "Stella Artois", price: 1600 },
  { category: "Food", name: "Loaded Fries", price: 2500 },
  { category: "Food", name: "Chicken Wings", price: 3000 },
  { category: "Food", name: "Nachos", price: 3500 },
  { category: "Meat", name: "Beef Suya Skewer", price: 1500 },
  { category: "Meat", name: "Grilled Chicken", price: 4000 },
  { category: "Meat", name: "Ribeye Steak", price: 12000 },
];

const TABLES = Array.from({ length: 12 }, (_, i) => i + 1);
const CATEGORY_ICON = { Beer, Food: UtensilsCrossed, Meat: Beef };
const POLL_MS = 4000;
const ARCHIVE_DAYS = 14;
const INK = "#1B2432", PAPER = "#EDE7DA", BRASS = "#A97C46", SAGE = "#6E8B6C", SIGNAL = "#B2402F", CHARCOAL = "#2A2521";

function dateStr(d) { const y = d.getFullYear(), m = String(d.getMonth() + 1).padStart(2, "0"), day = String(d.getDate()).padStart(2, "0"); return `${y}-${m}-${day}`; }
function todayStr() { return dateStr(new Date()); }
function daysBefore(dateString, n) { const d = new Date(dateString + "T00:00:00"); d.setDate(d.getDate() - n); return dateStr(d); }
function friendlyDate(dateString) {
  const [y, m, d] = dateString.split("-").map(Number);
  const dt = new Date(y, m - 1, d);
  const today = todayStr();
  if (dateString === today) return "Today";
  if (dateString === daysBefore(today, 1)) return "Yesterday";
  return dt.toLocaleDateString(undefined, { weekday: "short", month: "short", day: "numeric" });
}
function timeAgo(ts) {
  const s = Math.max(0, Math.floor((Date.now() - new Date(ts).getTime()) / 1000));
  if (s < 60) return `${s}s ago`;
  const m = Math.floor(s / 60); if (m < 60) return `${m}m ago`;
  const h = Math.floor(m / 60); return `${h}h ${m % 60}m ago`;
}
function timeOfDay(ts) { return new Date(ts).toLocaleTimeString(undefined, { hour: "numeric", minute: "2-digit" }); }

// ---------- personal (per-device) storage: connection config + session only ----------
async function safeGet(key, shared) { try { const r = await window.storage.get(key, shared); return r ? r.value : null; } catch { return null; } }
async function safeSet(key, value, shared) { try { await window.storage.set(key, value, shared); return true; } catch { return false; } }
async function safeDelete(key, shared) { try { await window.storage.delete(key, shared); return true; } catch { return false; } }

// ---------- Supabase REST + RPC helpers ----------
async function sbFetch(cfg, path, options = {}) {
  const res = await fetch(`${cfg.url.replace(/\/$/, "")}/rest/v1/${path}`, {
    method: options.method || "GET",
    headers: {
      apikey: cfg.anonKey,
      Authorization: `Bearer ${cfg.anonKey}`,
      "Content-Type": "application/json",
      Prefer: options.prefer || "return=representation",
    },
    body: options.body,
  });
  if (!res.ok) {
    let msg = `Request failed (${res.status})`;
    try { const j = await res.json(); if (j.message) msg = j.message; } catch {}
    throw new Error(msg);
  }
  if (res.status === 204) return null;
  const text = await res.text();
  return text ? JSON.parse(text) : null;
}
const rpc = (cfg, fn, args) => sbFetch(cfg, `rpc/${fn}`, { method: "POST", body: JSON.stringify(args) });

function groupOpenByTable(tickets) {
  const map = {};
  tickets.filter((t) => t.status === "open").forEach((t) => {
    if (!map[t.table]) map[t.table] = [];
    map[t.table].push(t);
  });
  return Object.entries(map)
    .map(([table, rounds]) => ({
      table: Number(table),
      rounds: rounds.slice().sort((a, b) => new Date(a.createdAt) - new Date(b.createdAt)),
      total: rounds.reduce((s, r) => s + r.total, 0),
    }))
    .sort((a, b) => a.table - b.table);
}

async function fetchTicketsForDate(cfg, businessDate) {
  const rows = await sbFetch(cfg, `tickets?business_date=eq.${businessDate}&order=created_at.asc`);
  return (rows || []).map((r, i) => ({
    id: r.id, table: r.table_number, staff: r.staff_name, staffId: r.staff_id,
    items: r.items, total: Number(r.total), status: r.status,
    createdAt: r.created_at, settledBy: r.settled_by, settledAt: r.settled_at,
    voidReason: r.void_reason, voidedBy: r.voided_by, seq: i + 1,
  })).reverse();
}
async function fetchAvailableDates(cfg) {
  const rows = await sbFetch(cfg, `tickets?select=business_date&order=business_date.desc&limit=1000`);
  const dates = new Set([todayStr()]);
  (rows || []).forEach((r) => dates.add(r.business_date));
  return Array.from(dates).sort((a, b) => (a < b ? 1 : -1)).slice(0, ARCHIVE_DAYS);
}
async function purgeOldTickets(cfg) {
  const cutoff = daysBefore(todayStr(), ARCHIVE_DAYS);
  const exportedRows = await sbFetch(cfg, `export_log?business_date=lt.${cutoff}&select=business_date`).catch(() => []);
  const exportedDates = (exportedRows || []).map((r) => r.business_date);
  for (const d of exportedDates) {
    await sbFetch(cfg, `tickets?business_date=eq.${d}`, { method: "DELETE", prefer: "return=minimal" }).catch(() => {});
    await sbFetch(cfg, `day_closures?business_date=eq.${d}`, { method: "DELETE", prefer: "return=minimal" }).catch(() => {});
    await sbFetch(cfg, `export_log?business_date=eq.${d}`, { method: "DELETE", prefer: "return=minimal" }).catch(() => {});
  }
}
async function fetchTicketsForRange(cfg, fromDate, toDate) {
  const rows = await sbFetch(cfg, `tickets?business_date=gte.${fromDate}&business_date=lte.${toDate}&select=items,status`);
  return rows || [];
}
async function fetchFullTicketsForDates(cfg, dates) {
  if (dates.length === 0) return [];
  const min = dates.reduce((a, b) => (a < b ? a : b));
  const max = dates.reduce((a, b) => (a > b ? a : b));
  const rows = await sbFetch(cfg, `tickets?business_date=gte.${min}&business_date=lte.${max}&order=business_date.asc,created_at.asc`);
  const set = new Set(dates);
  return (rows || []).filter((r) => set.has(r.business_date));
}
async function fetchClosuresForDates(cfg, dates) {
  if (dates.length === 0) return [];
  const min = dates.reduce((a, b) => (a < b ? a : b));
  const max = dates.reduce((a, b) => (a > b ? a : b));
  const rows = await sbFetch(cfg, `day_closures?business_date=gte.${min}&business_date=lte.${max}`);
  const set = new Set(dates);
  return (rows || []).filter((r) => set.has(r.business_date));
}
async function fetchExportStatus(cfg) {
  const [ticketDateRows, exportedRows] = await Promise.all([
    sbFetch(cfg, "tickets?select=business_date"),
    sbFetch(cfg, "export_log?select=business_date"),
  ]);
  const exportedSet = new Set((exportedRows || []).map((r) => r.business_date));
  const uniqueDates = Array.from(new Set((ticketDateRows || []).map((r) => r.business_date))).sort((a, b) => (a < b ? 1 : -1));
  const cutoff = daysBefore(todayStr(), ARCHIVE_DAYS);
  return uniqueDates.map((d) => ({ date: d, exported: exportedSet.has(d), pastCutoff: d < cutoff }));
}
async function fetchStaffActivity(cfg, limit = 60) {
  const rows = await sbFetch(cfg, `staff_activity_log?order=created_at.desc&limit=${limit}`);
  return rows || [];
}
function buildWorkbook(ticketRows, closureRows, menu) {
  const wb = XLSX.utils.book_new();
  const ticketSheet = ticketRows.map((t) => ({
    Date: t.business_date, Table: t.table_number, Staff: t.staff_name,
    Items: (t.items || []).map((i) => `${i.qty}x ${i.name} @ $${i.price}`).join("; "),
    Total: Number(t.total), Status: t.status,
    "Settled By": t.settled_by || "", "Settled At": t.settled_at || "",
    "Void Reason": t.void_reason || "", "Voided By": t.voided_by || "",
    "Created At": t.created_at,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ticketSheet), "Tickets");

  const sales = aggregateSales(ticketRows, menu).sort((a, b) => b.revenue - a.revenue)
    .map((r) => ({ Item: r.name, Category: r.category, "Qty Sold": r.qty, Revenue: Number(r.revenue.toFixed(2)) }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sales), "Sales by Item");

  const closures = closureRows.map((c) => ({ Date: c.business_date, "Closed By": c.closed_by, "Closed At": c.closed_at, "Open Tabs At Close": c.open_at_close }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(closures.length ? closures : [{ Date: "", "Closed By": "", "Closed At": "", "Open Tabs At Close": "" }]), "Day Closures");
  return wb;
}
function aggregateSales(ticketRows, menu) {
  const map = {};
  ticketRows.filter((t) => t.status !== "void").forEach((t) => {
    (t.items || []).forEach((i) => {
      if (!map[i.name]) {
        const menuItem = menu.find((m) => m.name === i.name);
        map[i.name] = { name: i.name, category: menuItem ? menuItem.category : "Other", qty: 0, revenue: 0 };
      }
      map[i.name].qty += i.qty;
      map[i.name].revenue += i.qty * i.price;
    });
  });
  return Object.values(map);
}

class ErrorBoundary extends React.Component {
  constructor(props) { super(props); this.state = { error: null }; }
  static getDerivedStateFromError(error) { return { error }; }
  componentDidCatch(error, info) { console.error("Floor & Ledger crashed:", error, info); }
  render() {
    if (this.state.error) {
      return (
        <div style={{ background: INK, minHeight: "100vh", fontFamily: "Inter, sans-serif" }} className="flex items-center justify-center p-6">
          <div className="w-full max-w-sm rounded-lg p-8" style={{ background: PAPER }}>
            <div className="flex items-center gap-2 mb-2" style={{ color: SIGNAL }}><AlertTriangle size={20} /><span className="text-xs tracking-widest uppercase font-semibold">Something went wrong</span></div>
            <p className="text-sm mb-4" style={{ color: CHARCOAL }}>{this.state.error.message || "The app hit an unexpected error and stopped rendering."}</p>
            <button onClick={() => this.setState({ error: null })} className="w-full py-2.5 rounded-md text-sm font-semibold text-white" style={{ background: BRASS }}>Try again</button>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}

export default function Root() {
  return (
    <ErrorBoundary>
      <App />
    </ErrorBoundary>
  );
}

function App() {
  const [booting, setBooting] = useState(true);
  const [cfg, setCfg] = useState(null);
  const [cfgError, setCfgError] = useState("");
  const [staffDirectory, setStaffDirectory] = useState(null); // null = not loaded yet
  const [menu, setMenu] = useState([]);
  const [currentStaff, setCurrentStaff] = useState(null);

  const [mode, setMode] = useState("floor");
  const [selectedTable, setSelectedTable] = useState(null);
  const [activeCat, setActiveCat] = useState("Beer");
  const [cart, setCart] = useState({});
  const [sending, setSending] = useState(false);
  const [sendError, setSendError] = useState("");

  const [selectedDate, setSelectedDate] = useState(todayStr());
  const [availableDates, setAvailableDates] = useState([todayStr()]);
  const [ticketsForDate, setTicketsForDate] = useState([]);
  const [todayTickets, setTodayTickets] = useState([]);
  const [closeRecord, setCloseRecord] = useState(null);

  const [managerUnlocked, setManagerUnlocked] = useState(false);
  const [ownerPinMemory, setOwnerPinMemory] = useState(null);
  const [pinModal, setPinModal] = useState(false);
  const [pinDraft, setPinDraft] = useState("");
  const [pinError, setPinError] = useState("");
  const [showManage, setShowManage] = useState(false);
  const [showReport, setShowReport] = useState(false);
  const [showExport, setShowExport] = useState(false);
  const [showDashboard, setShowDashboard] = useState(false);
  const [exportBacklog, setExportBacklog] = useState(0);
  const [voidTarget, setVoidTarget] = useState(null);
  const pendingAction = useRef(null);
  const purged = useRef(false);

  useEffect(() => {
    (async () => {
      const stored = await safeGet("supabase-config", true);
      if (stored) { try { setCfg(JSON.parse(stored)); } catch {} }
      setBooting(false);
    })();
  }, []);

  const loadDirectoryAndMenu = useCallback(async (config) => {
    try {
      const [dir, menuRows] = await Promise.all([
        sbFetch(config, "staff_directory?select=id,name"),
        sbFetch(config, "menu_items?order=category,name"),
      ]);
      setStaffDirectory(dir || []);
      setMenu((menuRows || []).map((m) => ({
        id: m.id, category: m.category, name: m.name, price: Number(m.price),
        stockQty: m.stock_qty === null || m.stock_qty === undefined ? null : Number(m.stock_qty),
        lowStockThreshold: m.low_stock_threshold === null || m.low_stock_threshold === undefined ? null : Number(m.low_stock_threshold),
      })));
      setCfgError("");
      const sessionId = await safeGet("staff-session", false);
      if (sessionId && dir) {
        const found = dir.find((s) => s.id === sessionId);
        if (found) setCurrentStaff({ id: found.id, name: found.name });
      }
    } catch (e) {
      setCfgError(e.message || "Could not reach Supabase. Check the URL and anon key.");
    }
  }, []);

  useEffect(() => { if (cfg) loadDirectoryAndMenu(cfg); }, [cfg, loadDirectoryAndMenu]);

  const refreshLedger = useCallback(async (date) => {
    if (!cfg) return;
    try {
      const [tix, dates, closeRows] = await Promise.all([
        fetchTicketsForDate(cfg, date),
        fetchAvailableDates(cfg),
        sbFetch(cfg, `day_closures?business_date=eq.${date}`),
      ]);
      setTicketsForDate(tix); setAvailableDates(dates);
      setCloseRecord(closeRows && closeRows[0] ? closeRows[0] : null);
      if (!purged.current) { purged.current = true; purgeOldTickets(cfg); }
    } catch (e) { /* keep last known state on transient network errors */ }
  }, [cfg]);

  useEffect(() => {
    if (!currentStaff || !cfg) return;
    refreshLedger(selectedDate);
    const id = setInterval(() => refreshLedger(selectedDate), POLL_MS);
    return () => clearInterval(id);
  }, [selectedDate, refreshLedger, currentStaff, cfg]);

  const refreshToday = useCallback(async () => {
    if (!cfg) return;
    try { setTodayTickets(await fetchTicketsForDate(cfg, todayStr())); } catch { /* keep last known state */ }
  }, [cfg]);

  useEffect(() => {
    if (!currentStaff || !cfg) return;
    refreshToday();
    const id = setInterval(refreshToday, POLL_MS);
    return () => clearInterval(id);
  }, [currentStaff, cfg, refreshToday]);

  const saveCfg = async (url, anonKey) => {
    const value = JSON.stringify({ url, anonKey });
    await safeSet("supabase-config", value, true);
    setCfg({ url, anonKey });
  };

  const loginAs = async (staffMember) => {
    await safeSet("staff-session", staffMember.id, false);
    setCurrentStaff({ id: staffMember.id, name: staffMember.name });
  };
  const logout = async () => {
    await safeDelete("staff-session", false);
    setCurrentStaff(null); setMode("floor"); setManagerUnlocked(false); setOwnerPinMemory(null);
  };

  const addToCart = (id) => setCart((c) => ({ ...c, [id]: (c[id] || 0) + 1 }));
  const removeFromCart = (id) => setCart((c) => { const n = { ...c }; if (!n[id]) return n; n[id] -= 1; if (n[id] <= 0) delete n[id]; return n; });
  const cartItems = Object.entries(cart).map(([id, qty]) => { const item = menu.find((m) => m.id === id); return item ? { ...item, qty } : null; }).filter(Boolean);
  const cartTotal = cartItems.reduce((s, i) => s + i.qty * i.price, 0);

  const sendTicket = async () => {
    if (!selectedTable || cartItems.length === 0 || sending) return;
    setSending(true); setSendError("");
    try {
      const businessDate = todayStr();
      await rpc(cfg, "create_ticket", {
        p_business_date: businessDate, p_table_number: selectedTable,
        p_staff_id: currentStaff.id, p_staff_name: currentStaff.name,
        p_items: cartItems.map(({ id, name, qty, price }) => ({ menu_item_id: id, name, qty, price })),
        p_total: cartTotal,
      });
      setCart({}); setSelectedTable(null);
      if (selectedDate === businessDate) refreshLedger(selectedDate);
      refreshToday();
      setMenu((m) => m.map((item) => {
        const inCart = cartItems.find((c) => c.id === item.id);
        return inCart && item.stockQty !== null ? { ...item, stockQty: Math.max(0, item.stockQty - inCart.qty) } : item;
      }));
    } catch (e) { setSendError(e.message || "Couldn't send the ticket — check your connection."); }
    setSending(false);
  };

  const settleTicket = async (ticket) => {
    await rpc(cfg, "settle_ticket", { p_ticket_id: ticket.id, p_settled_by: currentStaff.name });
    refreshLedger(selectedDate); refreshToday();
  };

  const settleTableGroup = async (group) => {
    await rpc(cfg, "settle_tickets_bulk", { p_ticket_ids: group.rounds.map((r) => r.id), p_settled_by: currentStaff.name });
    refreshLedger(selectedDate); refreshToday();
  };

  // ---------- owner gate: verified inside Postgres, never compared client-side against a fetched PIN ----------
  const requireOwner = (action) => {
    if (managerUnlocked && ownerPinMemory) { action(ownerPinMemory); return; }
    pendingAction.current = action; setPinDraft(""); setPinError(""); setPinModal(true);
  };
  const submitPin = async () => {
    try {
      const ok = await rpc(cfg, "owner_login", { pin: pinDraft });
      if (ok) {
        setManagerUnlocked(true); setOwnerPinMemory(pinDraft); setPinModal(false);
        const action = pendingAction.current; pendingAction.current = null;
        if (action) action(pinDraft); else setShowManage(true);
      } else setPinError("Incorrect PIN.");
    } catch (e) { setPinError("Couldn't verify — check your connection."); }
  };
  const refreshBacklog = useCallback(async () => {
    if (!cfg) return;
    try {
      const status = await fetchExportStatus(cfg);
      setExportBacklog(status.filter((s) => s.pastCutoff && !s.exported).length);
    } catch { /* non-critical, leave last known count */ }
  }, [cfg]);

  useEffect(() => { if (cfg && currentStaff) refreshBacklog(); }, [cfg, currentStaff, refreshBacklog]);

  const openManage = () => requireOwner(() => setShowManage(true));
  const openReport = () => requireOwner(() => setShowReport(true));
  const openExport = () => requireOwner(() => setShowExport(true));
  const openDashboard = () => requireOwner(() => setShowDashboard(true));

  const closeDay = () => requireOwner(async (pin) => {
    await rpc(cfg, "admin_close_day", { p_business_date: selectedDate, p_closed_by: currentStaff.name, p_owner_pin: pin });
    refreshLedger(selectedDate);
  });
  const reopenDay = () => requireOwner(async (pin) => {
    await rpc(cfg, "admin_reopen_day", { p_business_date: selectedDate, p_owner_pin: pin });
    refreshLedger(selectedDate);
  });
  const requestVoid = (ticket) => setVoidTarget(ticket);
  const confirmVoid = (reason) => {
    const ticket = voidTarget; setVoidTarget(null);
    requireOwner(async (pin) => {
      await rpc(cfg, "void_ticket", { p_ticket_id: ticket.id, p_reason: reason, p_voided_by: currentStaff.name, p_owner_pin: pin });
      refreshLedger(selectedDate); refreshToday();
    });
  };

  const openCount = ticketsForDate.filter((t) => t.status === "open").length;
  const totalForDate = ticketsForDate.filter((t) => t.status !== "void").reduce((s, t) => s + t.total, 0);
  const myTickets = currentStaff ? ticketsForDate.filter((t) => t.staffId === currentStaff.id) : [];
  const dateIdx = availableDates.indexOf(selectedDate);

  const tableTotals = {};
  todayTickets.filter((t) => t.status === "open").forEach((t) => { tableTotals[t.table] = (tableTotals[t.table] || 0) + t.total; });
  const selectedTableRounds = selectedTable ? todayTickets.filter((t) => t.table === selectedTable && t.status === "open") : [];
  const selectedTableExisting = selectedTableRounds.reduce((s, t) => s + t.total, 0);

  if (booting) return <BootScreen label="Waking up the floor…" />;

  if (!cfg) return <ConfigSetup onSave={saveCfg} />;
  if (cfgError) return <ConfigError message={cfgError} onEdit={() => setCfg(null)} onRetry={() => loadDirectoryAndMenu(cfg)} />;
  if (staffDirectory === null) return <BootScreen label="Loading staff and menu…" />;

  if (staffDirectory.length === 0) {
    return (
      <FirstRunSetup
        onComplete={async (name, pin) => {
          await rpc(cfg, "set_owner_pin", { new_pin: pin, current_pin: null });
          setOwnerPinMemory(pin); setManagerUnlocked(true);
          const newId = await rpc(cfg, "admin_add_staff", { p_name: name, p_pin: pin, p_owner_pin: pin });
          for (const item of DEFAULT_MENU) {
            await rpc(cfg, "admin_upsert_menu_item", { p_id: null, p_category: item.category, p_name: item.name, p_price: item.price, p_owner_pin: pin });
          }
          await loadDirectoryAndMenu(cfg);
          await loginAs({ id: newId, name });
        }}
      />
    );
  }

  if (!currentStaff) return <StaffLogin roster={staffDirectory} cfg={cfg} onLogin={loginAs} />;

  return (
    <div style={{ fontFamily: "Inter, sans-serif", minHeight: "100vh", background: mode === "floor" ? INK : PAPER }}>
      <div className="flex items-center justify-between px-4 py-3 sticky top-0 z-10 gap-2"
        style={{ background: mode === "floor" ? "#141B26" : "#E3DCC9", borderBottom: `1px solid ${mode === "floor" ? "#2A3444" : "#D2C7AC"}` }}>
        <div className="flex rounded-full p-1 overflow-x-auto" style={{ background: mode === "floor" ? "#0F1420" : "#D8CFB8" }}>
          {[["floor", ClipboardList, "Floor"], ["mine", ListChecks, "My Tickets"], ["ledger", BookOpen, "Ledger"]].map(([key, Icon, label]) => (
            <button key={key} onClick={() => setMode(key)} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded-full text-xs font-semibold transition whitespace-nowrap"
              style={{ background: mode === key ? BRASS : "transparent", color: mode === key ? "#fff" : (mode === "floor" ? "#8b95a8" : "#8b8478") }}>
              <Icon size={13} /> {label}
            </button>
          ))}
        </div>
        <div className="flex items-center gap-2 shrink-0">
          {mode === "ledger" && (
            <>
              <button onClick={openExport} className="relative flex items-center gap-1 text-xs font-semibold px-2.5 py-1.5 rounded-md" style={{ background: "#D8CFB8", color: "#6b6455" }}>
                <FileDown size={13} />
                {exportBacklog > 0 && (
                  <span className="absolute -top-1 -right-1 flex items-center justify-center rounded-full text-[9px] font-bold text-white" style={{ background: SIGNAL, width: 14, height: 14 }}>
                    {exportBacklog > 9 ? "9+" : exportBacklog}
                  </span>
                )}
              </button>
              <button onClick={openReport} className="flex items-center gap-1 text-xs font-semibold px-2.5 py-1.5 rounded-md" style={{ background: "#D8CFB8", color: "#6b6455" }}>
                <BarChart3 size={13} />
              </button>
              <button onClick={openDashboard} className="relative flex items-center gap-1 text-xs font-semibold px-2.5 py-1.5 rounded-md" style={{ background: "#D8CFB8", color: "#6b6455" }}>
                <Activity size={13} />
                {menu.some((m) => m.stockQty !== null && m.lowStockThreshold !== null && m.stockQty <= m.lowStockThreshold) && (
                  <span className="absolute -top-1 -right-1 rounded-full" style={{ background: SIGNAL, width: 8, height: 8 }} />
                )}
              </button>
              <button onClick={openManage} className="flex items-center gap-1 text-xs font-semibold px-2.5 py-1.5 rounded-md" style={{ background: "#D8CFB8", color: "#6b6455" }}>
                <Settings size={13} />
              </button>
            </>
          )}
          <div className="flex items-center gap-1.5 text-xs font-medium" style={{ color: mode === "floor" ? "#8b95a8" : "#6b6455" }}>
            <User size={14} /> {currentStaff.name}
          </div>
          <button onClick={logout} title="Log out"><LogOut size={15} color={mode === "floor" ? "#8b95a8" : "#6b6455"} /></button>
        </div>
      </div>

      {mode === "floor" && (
        <FloorView menu={menu} activeCat={activeCat} setActiveCat={setActiveCat} selectedTable={selectedTable} setSelectedTable={setSelectedTable}
          cartItems={cartItems} cartTotal={cartTotal} addToCart={addToCart} removeFromCart={removeFromCart} sendTicket={sendTicket} sending={sending} sendError={sendError}
          tableTotals={tableTotals} selectedTableExisting={selectedTableExisting} selectedTableRounds={selectedTableRounds.length} brass={BRASS} />
      )}
      {mode === "mine" && (
        <MyTicketsView tickets={myTickets} selectedDate={selectedDate} setSelectedDate={setSelectedDate}
          availableDates={availableDates} dateIdx={dateIdx} settleTicket={settleTicket} settleTableGroup={settleTableGroup} brass={BRASS} sage={SAGE} signal={SIGNAL} charcoal={CHARCOAL} />
      )}
      {mode === "ledger" && (
        <LedgerView tickets={ticketsForDate} openCount={openCount} totalForDate={totalForDate}
          settleTicket={settleTicket} settleTableGroup={settleTableGroup} requestVoid={requestVoid} selectedDate={selectedDate} setSelectedDate={setSelectedDate} availableDates={availableDates} dateIdx={dateIdx}
          closeRecord={closeRecord} closeDay={closeDay} reopenDay={reopenDay} isToday={selectedDate === todayStr()}
          brass={BRASS} sage={SAGE} signal={SIGNAL} charcoal={CHARCOAL} />
      )}

      {pinModal && <PinModal pinDraft={pinDraft} setPinDraft={setPinDraft} error={pinError} onSubmit={submitPin} onClose={() => { setPinModal(false); pendingAction.current = null; }} charcoal={CHARCOAL} brass={BRASS} />}
      {showManage && (
        <ManageMenu menu={menu} setMenu={setMenu} cfg={cfg} ownerPin={ownerPinMemory}
          roster={staffDirectory} setRoster={setStaffDirectory} onClose={() => setShowManage(false)} brass={BRASS} charcoal={CHARCOAL} signal={SIGNAL} />
      )}
      {voidTarget && <VoidModal ticket={voidTarget} onCancel={() => setVoidTarget(null)} onConfirm={confirmVoid} charcoal={CHARCOAL} signal={SIGNAL} />}
      {showReport && <SalesReport cfg={cfg} menu={menu} onClose={() => setShowReport(false)} brass={BRASS} charcoal={CHARCOAL} sage={SAGE} signal={SIGNAL} />}
      {showExport && (
        <ExportArchive cfg={cfg} menu={menu} ownerPin={ownerPinMemory} staffName={currentStaff.name}
          onClose={() => setShowExport(false)} onArchived={refreshBacklog} brass={BRASS} charcoal={CHARCOAL} sage={SAGE} signal={SIGNAL} />
      )}
      {showDashboard && (
        <OwnerDashboard cfg={cfg} menu={menu} setMenu={setMenu} roster={staffDirectory} ownerPin={ownerPinMemory} staffName={currentStaff.name}
          onClose={() => setShowDashboard(false)} brass={BRASS} charcoal={CHARCOAL} sage={SAGE} signal={SIGNAL} />
      )}
    </div>
  );
}

// ================= connection setup =================
function ConfigSetup({ onSave }) {
  const [url, setUrl] = useState("");
  const [anonKey, setAnonKey] = useState("");
  const [saving, setSaving] = useState(false);
  return (
    <div style={{ background: INK, minHeight: "100vh", fontFamily: "Inter, sans-serif" }} className="flex items-center justify-center p-6">
      <div className="w-full max-w-sm rounded-lg p-8" style={{ background: PAPER }}>
        <div className="flex items-center gap-2 mb-1" style={{ color: BRASS }}><PlugZap size={20} /><span className="text-xs tracking-widest uppercase font-semibold">Connect your backend</span></div>
        <h1 className="text-2xl font-bold mb-2" style={{ color: CHARCOAL, fontFamily: "'Barlow Condensed', sans-serif" }}>Connect to Supabase</h1>
        <p className="text-xs mb-4 opacity-70" style={{ color: CHARCOAL }}>
          Run the provided SQL schema in your Supabase project once, then paste your Project URL and <strong>anon public</strong> key below (Project Settings → API). Never paste the service_role key here.
        </p>
        <input value={url} onChange={(e) => setUrl(e.target.value)} placeholder="https://xxxxx.supabase.co"
          className="w-full px-4 py-3 rounded-md border-2 mb-2 outline-none text-sm" style={{ borderColor: "#d8cfbb", color: CHARCOAL }} />
        <input value={anonKey} onChange={(e) => setAnonKey(e.target.value)} placeholder="anon public key"
          className="w-full px-4 py-3 rounded-md border-2 mb-3 outline-none text-sm" style={{ borderColor: "#d8cfbb", color: CHARCOAL }} />
        <button disabled={!url || !anonKey || saving} onClick={async () => { setSaving(true); await onSave(url.trim(), anonKey.trim()); }}
          className="w-full py-3 rounded-md font-semibold text-white disabled:opacity-40" style={{ background: BRASS }}>
          {saving ? "Connecting…" : "Connect"}
        </button>
      </div>
    </div>
  );
}
function ConfigError({ message, onEdit, onRetry }) {
  return (
    <div style={{ background: INK, minHeight: "100vh", fontFamily: "Inter, sans-serif" }} className="flex items-center justify-center p-6">
      <div className="w-full max-w-sm rounded-lg p-8" style={{ background: PAPER }}>
        <div className="flex items-center gap-2 mb-2" style={{ color: SIGNAL }}><Ban size={20} /><span className="text-xs tracking-widest uppercase font-semibold">Connection problem</span></div>
        <p className="text-sm mb-4" style={{ color: CHARCOAL }}>{message}</p>
        <div className="flex gap-2">
          <button onClick={onEdit} className="flex-1 py-2.5 rounded-md text-sm font-semibold" style={{ background: "#F1ECE0", color: CHARCOAL }}>Edit connection</button>
          <button onClick={onRetry} className="flex-1 flex items-center justify-center gap-1 py-2.5 rounded-md text-sm font-semibold text-white" style={{ background: BRASS }}><RefreshCw size={14} /> Retry</button>
        </div>
      </div>
    </div>
  );
}

function BootScreen({ label }) {
  return (
    <div style={{ background: INK, minHeight: "100vh", fontFamily: "Inter, sans-serif" }} className="flex flex-col items-center justify-center gap-3">
      <div className="rounded-full animate-spin" style={{ width: 28, height: 28, border: `3px solid #2A3444`, borderTopColor: BRASS }} />
      <div className="text-xs tracking-widest uppercase font-semibold" style={{ color: "#8b95a8" }}>{label}</div>
    </div>
  );
}

// ================= first run =================
function FirstRunSetup({ onComplete }) {
  const [step, setStep] = useState(1);
  const [pinDraft, setPinDraft] = useState("");
  const [error, setError] = useState("");
  const [name, setName] = useState("");
  const [busy, setBusy] = useState(false);

  const next = () => { if (pinDraft.length < 4) { setError("Use at least 4 digits."); return; } setError(""); setStep(2); };
  const finish = async () => {
    if (!name.trim()) { setError("Enter your name."); return; }
    setBusy(true);
    try { await onComplete(name.trim(), pinDraft); } catch (e) { setError(e.message || "Setup failed."); setBusy(false); }
  };

  return (
    <div style={{ background: INK, minHeight: "100vh", fontFamily: "Inter, sans-serif" }} className="flex items-center justify-center p-6">
      <div className="w-full max-w-sm rounded-lg p-8" style={{ background: PAPER }}>
        <div className="flex items-center gap-2 mb-1" style={{ color: BRASS }}><ShieldCheck size={20} /><span className="text-xs tracking-widest uppercase font-semibold">First-time setup</span></div>
        {step === 1 ? (
          <>
            <h1 className="text-2xl font-bold mb-2" style={{ color: CHARCOAL, fontFamily: "'Barlow Condensed', sans-serif" }}>Set the owner PIN</h1>
            <p className="text-xs mb-4 opacity-70" style={{ color: CHARCOAL }}>Stored as a one-way hash in your database — never in plain text, never sent to any device. Gates prices, menu edits, staff, and closing the day.</p>
            <input type="password" inputMode="numeric" value={pinDraft} onChange={(e) => setPinDraft(e.target.value.replace(/\D/g, ""))}
              placeholder="••••" className="w-full px-4 py-3 rounded-md border-2 mb-2 outline-none text-center tracking-[0.5em]" style={{ borderColor: "#d8cfbb", color: CHARCOAL }} />
            {error && <div className="text-xs mb-2" style={{ color: SIGNAL }}>{error}</div>}
            <button onClick={next} className="w-full py-3 rounded-md font-semibold text-white" style={{ background: BRASS }}>Continue</button>
          </>
        ) : (
          <>
            <h1 className="text-2xl font-bold mb-2" style={{ color: CHARCOAL, fontFamily: "'Barlow Condensed', sans-serif" }}>Add yourself as staff</h1>
            <p className="text-xs mb-4 opacity-70" style={{ color: CHARCOAL }}>You'll log in with this PIN too. Add other staff later from Manage.</p>
            <input value={name} onChange={(e) => setName(e.target.value)} placeholder="Your name" className="w-full px-4 py-3 rounded-md border-2 mb-2 outline-none" style={{ borderColor: "#d8cfbb", color: CHARCOAL }} />
            {error && <div className="text-xs mb-2" style={{ color: SIGNAL }}>{error}</div>}
            <button disabled={busy} onClick={finish} className="w-full py-3 rounded-md font-semibold text-white disabled:opacity-50" style={{ background: BRASS }}>{busy ? "Setting up…" : "Finish setup"}</button>
          </>
        )}
      </div>
    </div>
  );
}

// ================= login =================
function StaffLogin({ roster, cfg, onLogin }) {
  const [selected, setSelected] = useState(null);
  const [pinDraft, setPinDraft] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);

  const submit = async () => {
    if (!selected || busy) return;
    setBusy(true);
    try {
      const rows = await rpc(cfg, "staff_login", { p_staff_id: selected.id, pin: pinDraft });
      if (rows && rows[0]) onLogin(rows[0]);
      else setError("Incorrect PIN.");
    } catch (e) { setError("Couldn't verify — check your connection."); }
    setBusy(false);
  };

  return (
    <div style={{ background: INK, minHeight: "100vh", fontFamily: "Inter, sans-serif" }} className="flex items-center justify-center p-6">
      <div className="w-full max-w-sm rounded-lg p-8" style={{ background: PAPER }}>
        <div className="flex items-center gap-2 mb-1" style={{ color: BRASS }}><ClipboardList size={20} /><span className="text-xs tracking-widest uppercase font-semibold">Floor &amp; Ledger</span></div>
        <h1 className="text-2xl font-bold mb-4" style={{ color: CHARCOAL, fontFamily: "'Barlow Condensed', sans-serif" }}>Who's clocking in?</h1>
        {!selected ? (
          <div className="grid grid-cols-2 gap-2">
            {roster.map((s) => (
              <button key={s.id} onClick={() => { setSelected(s); setPinDraft(""); setError(""); }}
                className="py-3 rounded-md font-semibold text-sm" style={{ background: "#fff", color: CHARCOAL, border: "1px solid #e5ded0" }}>
                {s.name}
              </button>
            ))}
          </div>
        ) : (
          <>
            <div className="text-sm font-semibold mb-2" style={{ color: CHARCOAL }}>{selected.name} — enter your PIN</div>
            <input type="password" inputMode="numeric" autoFocus value={pinDraft} onChange={(e) => setPinDraft(e.target.value.replace(/\D/g, ""))}
              onKeyDown={(e) => e.key === "Enter" && submit()} placeholder="••••"
              className="w-full px-4 py-3 rounded-md border-2 mb-2 outline-none text-center tracking-[0.5em]" style={{ borderColor: "#d8cfbb", color: CHARCOAL }} />
            {error && <div className="text-xs mb-2" style={{ color: SIGNAL }}>{error}</div>}
            <div className="flex gap-2">
              <button onClick={() => setSelected(null)} className="flex-1 py-2.5 rounded-md text-sm font-semibold" style={{ background: "#F1ECE0", color: CHARCOAL }}>Back</button>
              <button disabled={busy} onClick={submit} className="flex-1 py-2.5 rounded-md text-sm font-semibold text-white disabled:opacity-50" style={{ background: BRASS }}>{busy ? "Checking…" : "Log in"}</button>
            </div>
          </>
        )}
        <p className="text-xs mt-4 opacity-60" style={{ color: CHARCOAL }}>Not on the list? Ask the owner to add you in Manage.</p>
      </div>
    </div>
  );
}

// ================= owner PIN modal =================
function PinModal({ pinDraft, setPinDraft, error, onSubmit, onClose, charcoal, brass }) {
  return (
    <div className="fixed inset-0 z-30 flex items-center justify-center p-6" style={{ background: "rgba(0,0,0,0.5)" }}>
      <div className="w-full max-w-xs rounded-lg p-6" style={{ background: "#fff" }}>
        <div className="flex items-center gap-2 mb-3" style={{ color: brass }}><ShieldCheck size={18} /><span className="text-xs uppercase tracking-widest font-semibold">Owner only</span></div>
        <h2 className="text-lg font-bold mb-3" style={{ color: charcoal }}>Enter owner PIN</h2>
        <input type="password" inputMode="numeric" value={pinDraft} onChange={(e) => setPinDraft(e.target.value.replace(/\D/g, ""))}
          onKeyDown={(e) => e.key === "Enter" && onSubmit()} autoFocus placeholder="••••"
          className="w-full px-4 py-3 rounded-md border-2 mb-2 outline-none text-center tracking-[0.5em]" style={{ borderColor: "#e5ded0", color: charcoal }} />
        {error && <div className="text-xs mb-2" style={{ color: "#B2402F" }}>{error}</div>}
        <div className="flex gap-2 mt-2">
          <button onClick={onClose} className="flex-1 py-2.5 rounded-md text-sm font-semibold" style={{ background: "#F1ECE0", color: charcoal }}>Cancel</button>
          <button onClick={onSubmit} className="flex-1 py-2.5 rounded-md text-sm font-semibold text-white" style={{ background: brass }}>Unlock</button>
        </div>
      </div>
    </div>
  );
}

// ================= void modal =================
function VoidModal({ ticket, onCancel, onConfirm, charcoal, signal }) {
  const [reason, setReason] = useState("");
  return (
    <div className="fixed inset-0 z-30 flex items-center justify-center p-6" style={{ background: "rgba(0,0,0,0.5)" }}>
      <div className="w-full max-w-xs rounded-lg p-6" style={{ background: "#fff" }}>
        <div className="flex items-center gap-2 mb-3" style={{ color: signal }}><Ban size={18} /><span className="text-xs uppercase tracking-widest font-semibold">Void ticket #{String(ticket.seq).padStart(4, "0")}</span></div>
        <p className="text-xs mb-3 opacity-70" style={{ color: charcoal }}>Voids are logged with a reason and who approved them — this keeps the record separate from a legitimately settled table.</p>
        <textarea value={reason} onChange={(e) => setReason(e.target.value)} placeholder="Reason (e.g. order entered twice, customer walked out)"
          rows={3} className="w-full px-3 py-2 rounded-md border-2 mb-3 outline-none text-sm" style={{ borderColor: "#e5ded0", color: charcoal }} />
        <div className="flex gap-2">
          <button onClick={onCancel} className="flex-1 py-2.5 rounded-md text-sm font-semibold" style={{ background: "#F1ECE0", color: charcoal }}>Cancel</button>
          <button disabled={!reason.trim()} onClick={() => onConfirm(reason.trim())} className="flex-1 py-2.5 rounded-md text-sm font-semibold text-white disabled:opacity-40" style={{ background: signal }}>Void it</button>
        </div>
      </div>
    </div>
  );
}

// ================= manage (menu + staff) =================
function ManageMenu({ menu, setMenu, cfg, ownerPin, roster, setRoster, onClose, brass, charcoal, signal }) {
  const [tab, setTab] = useState("menu");
  const [draft, setDraft] = useState(menu);
  const [newItem, setNewItem] = useState({ name: "", category: "Beer", price: "", stockQty: "", lowStockThreshold: "" });
  const [saving, setSaving] = useState(false);
  const [err, setErr] = useState("");
  const [newStaffName, setNewStaffName] = useState("");
  const [newStaffPin, setNewStaffPin] = useState("");

  const updateField = (id, field, value) => setDraft((d) => d.map((i) => (i.id === id ? { ...i, [field]: value } : i)));
  const removeItemLocal = (id) => setDraft((d) => d.filter((i) => i.id !== id));
  const addItemLocal = () => {
    if (!newItem.name.trim() || !newItem.price) return;
    setDraft((d) => [...d, {
      id: `new-${Date.now()}`, name: newItem.name.trim(), category: newItem.category, price: parseFloat(newItem.price) || 0,
      stockQty: newItem.stockQty === "" ? null : parseFloat(newItem.stockQty) || 0,
      lowStockThreshold: newItem.lowStockThreshold === "" ? null : parseFloat(newItem.lowStockThreshold) || 0,
    }]);
    setNewItem({ name: "", category: "Beer", price: "", stockQty: "", lowStockThreshold: "" });
  };
  const save = async () => {
    setSaving(true); setErr("");
    try {
      const originalIds = new Set(menu.map((m) => m.id));
      const draftIds = new Set(draft.map((m) => m.id));
      for (const item of draft) {
        const p_id = item.id.startsWith("new-") ? null : item.id;
        await rpc(cfg, "admin_upsert_menu_item", {
          p_id, p_category: item.category, p_name: item.name, p_price: parseFloat(item.price) || 0, p_owner_pin: ownerPin,
          p_stock_qty: item.stockQty === null || item.stockQty === "" ? null : parseFloat(item.stockQty),
          p_low_stock_threshold: item.lowStockThreshold === null || item.lowStockThreshold === "" ? null : parseFloat(item.lowStockThreshold),
        });
      }
      for (const id of originalIds) {
        if (!draftIds.has(id)) await rpc(cfg, "admin_delete_menu_item", { p_id: id, p_owner_pin: ownerPin });
      }
      const rows = await sbFetch(cfg, "menu_items?order=category,name");
      const fresh = rows.map((m) => ({
        id: m.id, category: m.category, name: m.name, price: Number(m.price),
        stockQty: m.stock_qty === null || m.stock_qty === undefined ? null : Number(m.stock_qty),
        lowStockThreshold: m.low_stock_threshold === null || m.low_stock_threshold === undefined ? null : Number(m.low_stock_threshold),
      }));
      setMenu(fresh); setDraft(fresh);
    } catch (e) { setErr(e.message || "Save failed."); }
    setSaving(false);
  };
  const submitNewStaff = async () => {
    if (!newStaffName.trim() || newStaffPin.length < 4) return;
    try {
      const id = await rpc(cfg, "admin_add_staff", { p_name: newStaffName.trim(), p_pin: newStaffPin, p_owner_pin: ownerPin });
      setRoster([...roster, { id, name: newStaffName.trim() }]);
      setNewStaffName(""); setNewStaffPin("");
    } catch (e) { setErr(e.message || "Could not add staff."); }
  };
  const removeStaffMember = async (id) => {
    try { await rpc(cfg, "admin_remove_staff", { p_staff_id: id, p_owner_pin: ownerPin }); setRoster(roster.filter((s) => s.id !== id)); }
    catch (e) { setErr(e.message || "Could not remove staff."); }
  };

  const cats = ["Beer", "Food", "Meat"];

  return (
    <div className="fixed inset-0 z-20 overflow-y-auto" style={{ background: PAPER }}>
      <div className="sticky top-0 flex items-center justify-between px-4 py-3" style={{ background: "#E3DCC9", borderBottom: "1px solid #D2C7AC" }}>
        <div className="flex items-center gap-2 font-bold" style={{ color: charcoal }}><Settings size={16} /> Manage</div>
        <button onClick={onClose}><X size={20} color={charcoal} /></button>
      </div>
      <div className="flex gap-2 px-4 pt-4">
        <button onClick={() => setTab("menu")} className="px-3 py-1.5 rounded-full text-xs font-semibold" style={{ background: tab === "menu" ? brass : "#D8CFB8", color: tab === "menu" ? "#fff" : "#6b6455" }}>Menu &amp; prices</button>
        <button onClick={() => setTab("staff")} className="px-3 py-1.5 rounded-full text-xs font-semibold" style={{ background: tab === "staff" ? brass : "#D8CFB8", color: tab === "staff" ? "#fff" : "#6b6455" }}>Staff accounts</button>
      </div>
      {err && <div className="mx-4 mt-3 text-xs rounded-md px-3 py-2" style={{ background: "#F3E3DF", color: signal }}>{err}</div>}

      {tab === "menu" ? (
        <div className="p-4 max-w-lg mx-auto pb-28">
          {cats.map((cat) => (
            <div key={cat} className="mb-5">
              <div className="text-xs uppercase tracking-widest font-semibold mb-2" style={{ color: "#8b8478" }}>{cat}</div>
              <div className="space-y-2">
                {draft.filter((i) => i.category === cat).map((item) => (
                  <div key={item.id} className="rounded-md px-3 py-2" style={{ background: "#fff" }}>
                    <div className="flex items-center gap-2 mb-1.5">
                      <input value={item.name} onChange={(e) => updateField(item.id, "name", e.target.value)} className="flex-1 text-sm outline-none bg-transparent" style={{ color: charcoal }} />
                      <span className="text-sm opacity-50">₦</span>
                      <input value={item.price} onChange={(e) => updateField(item.id, "price", e.target.value)} inputMode="decimal"
                        className="w-16 text-sm outline-none bg-transparent text-right" style={{ color: charcoal, fontFamily: "'IBM Plex Mono', monospace" }} />
                      <button onClick={() => removeItemLocal(item.id)}><Trash2 size={15} color="#B2402F" /></button>
                    </div>
                    <div className="flex items-center gap-2 text-[11px]" style={{ color: "#8b8478" }}>
                      <Boxes size={12} />
                      <span>Stock</span>
                      <input value={item.stockQty ?? ""} placeholder="untracked" onChange={(e) => updateField(item.id, "stockQty", e.target.value === "" ? null : e.target.value)}
                        inputMode="decimal" className="w-16 px-1.5 py-1 rounded border text-xs outline-none" style={{ borderColor: "#e5ded0", color: charcoal }} />
                      <span>Low at</span>
                      <input value={item.lowStockThreshold ?? ""} placeholder="—" onChange={(e) => updateField(item.id, "lowStockThreshold", e.target.value === "" ? null : e.target.value)}
                        inputMode="decimal" className="w-14 px-1.5 py-1 rounded border text-xs outline-none" style={{ borderColor: "#e5ded0", color: charcoal }} />
                    </div>
                  </div>
                ))}
              </div>
            </div>
          ))}
          <div className="rounded-md p-3 mb-4" style={{ background: "#fff", border: "1px dashed #D2C7AC" }}>
            <div className="text-xs uppercase tracking-widest font-semibold mb-2" style={{ color: "#8b8478" }}>Add new item</div>
            <div className="flex gap-2 mb-2">
              <input placeholder="Item name" value={newItem.name} onChange={(e) => setNewItem((n) => ({ ...n, name: e.target.value }))}
                className="flex-1 px-2 py-2 rounded border text-sm outline-none" style={{ borderColor: "#e5ded0", color: charcoal }} />
              <select value={newItem.category} onChange={(e) => setNewItem((n) => ({ ...n, category: e.target.value }))}
                className="px-2 py-2 rounded border text-sm outline-none" style={{ borderColor: "#e5ded0", color: charcoal }}>
                {cats.map((c) => <option key={c}>{c}</option>)}
              </select>
            </div>
            <div className="flex gap-2 mb-2">
              <input placeholder="Price (₦)" value={newItem.price} onChange={(e) => setNewItem((n) => ({ ...n, price: e.target.value }))} inputMode="decimal"
                className="flex-1 px-2 py-2 rounded border text-sm outline-none" style={{ borderColor: "#e5ded0", color: charcoal }} />
              <input placeholder="Stock (blank = untracked)" value={newItem.stockQty} onChange={(e) => setNewItem((n) => ({ ...n, stockQty: e.target.value }))} inputMode="decimal"
                className="flex-1 px-2 py-2 rounded border text-sm outline-none" style={{ borderColor: "#e5ded0", color: charcoal }} />
              <input placeholder="Low at" value={newItem.lowStockThreshold} onChange={(e) => setNewItem((n) => ({ ...n, lowStockThreshold: e.target.value }))} inputMode="decimal"
                className="w-20 px-2 py-2 rounded border text-sm outline-none" style={{ borderColor: "#e5ded0", color: charcoal }} />
            </div>
            <div className="flex justify-end">
              <button onClick={addItemLocal} className="px-4 py-2 rounded text-sm font-semibold text-white" style={{ background: brass }}>Add</button>
            </div>
          </div>
        </div>
      ) : (
        <div className="p-4 max-w-lg mx-auto pb-28">
          <div className="space-y-2 mb-4">
            {roster.map((s) => (
              <div key={s.id} className="flex items-center justify-between rounded-md px-3 py-2.5" style={{ background: "#fff" }}>
                <span className="text-sm font-medium" style={{ color: charcoal }}>{s.name}</span>
                <button onClick={() => removeStaffMember(s.id)}><Trash2 size={15} color="#B2402F" /></button>
              </div>
            ))}
          </div>
          <div className="rounded-md p-3" style={{ background: "#fff", border: "1px dashed #D2C7AC" }}>
            <div className="text-xs uppercase tracking-widest font-semibold mb-2" style={{ color: "#8b8478" }}>Add staff member</div>
            <input placeholder="Name" value={newStaffName} onChange={(e) => setNewStaffName(e.target.value)}
              className="w-full px-2 py-2 rounded border text-sm outline-none mb-2" style={{ borderColor: "#e5ded0", color: charcoal }} />
            <div className="flex gap-2">
              <input placeholder="PIN (4+ digits)" inputMode="numeric" value={newStaffPin} onChange={(e) => setNewStaffPin(e.target.value.replace(/\D/g, ""))}
                className="flex-1 px-2 py-2 rounded border text-sm outline-none" style={{ borderColor: "#e5ded0", color: charcoal }} />
              <button onClick={submitNewStaff} className="flex items-center gap-1 px-4 py-2 rounded text-sm font-semibold text-white" style={{ background: brass }}><UserPlus size={14} /> Add</button>
            </div>
          </div>
        </div>
      )}

      {tab === "menu" && (
        <div className="fixed bottom-0 left-0 right-0 p-4" style={{ background: "linear-gradient(to top, #EDE7DA 70%, transparent)" }}>
          <button disabled={saving} onClick={save} className="max-w-lg mx-auto flex items-center justify-center gap-2 w-full py-3 rounded-md font-semibold text-white disabled:opacity-50" style={{ background: brass }}>
            <Save size={16} /> {saving ? "Saving…" : "Save menu changes"}
          </button>
        </div>
      )}
    </div>
  );
}

// ================= floor =================
function SalesReport({ cfg, menu, onClose, brass, charcoal, sage, signal }) {
  const [range, setRange] = useState("7d");
  const [catFilter, setCatFilter] = useState("All");
  const [sortBy, setSortBy] = useState("revenue");
  const [rows, setRows] = useState([]);
  const [loading, setLoading] = useState(true);
  const [err, setErr] = useState("");

  useEffect(() => {
    (async () => {
      setLoading(true); setErr("");
      try {
        const to = todayStr();
        const from = range === "today" ? to : range === "7d" ? daysBefore(to, 6) : daysBefore(to, ARCHIVE_DAYS - 1);
        const ticketRows = await fetchTicketsForRange(cfg, from, to);
        setRows(aggregateSales(ticketRows, menu));
      } catch (e) { setErr(e.message || "Could not load the report."); }
      setLoading(false);
    })();
  }, [cfg, menu, range]);

  const filtered = (catFilter === "All" ? rows : rows.filter((r) => r.category === catFilter)).slice().sort((a, b) => b[sortBy] - a[sortBy]);
  const totalRevenue = filtered.reduce((s, r) => s + r.revenue, 0);
  const totalQty = filtered.reduce((s, r) => s + r.qty, 0);
  const bestSeller = filtered.slice().sort((a, b) => b.qty - a.qty)[0];
  const chartData = filtered.slice(0, 8).map((r) => ({ name: r.name.length > 14 ? r.name.slice(0, 13) + "…" : r.name, value: sortBy === "revenue" ? r.revenue : r.qty }));
  const cats = ["All", "Beer", "Food", "Meat"];
  const rangeLabel = { today: "Today", "7d": "Last 7 days", "14d": "Last 14 days" }[range];

  return (
    <div className="fixed inset-0 z-20 overflow-y-auto" style={{ background: PAPER }}>
      <div className="sticky top-0 flex items-center justify-between px-4 py-3" style={{ background: "#E3DCC9", borderBottom: "1px solid #D2C7AC" }}>
        <div className="flex items-center gap-2 font-bold" style={{ color: charcoal }}><BarChart3 size={16} /> Sales by item</div>
        <button onClick={onClose}><X size={20} color={charcoal} /></button>
      </div>

      <div className="p-4 max-w-lg mx-auto pb-10">
        <div className="flex rounded-full p-1 mb-3" style={{ background: "#D8CFB8", width: "fit-content" }}>
          {["today", "7d", "14d"].map((r) => (
            <button key={r} onClick={() => setRange(r)} className="px-3 py-1.5 rounded-full text-xs font-semibold"
              style={{ background: range === r ? brass : "transparent", color: range === r ? "#fff" : "#6b6455" }}>
              {{ today: "Today", "7d": "7 days", "14d": "14 days" }[r]}
            </button>
          ))}
        </div>

        <div className="flex gap-2 mb-4 overflow-x-auto">
          {cats.map((c) => (
            <button key={c} onClick={() => setCatFilter(c)} className="px-3 py-1.5 rounded-full text-xs font-semibold whitespace-nowrap"
              style={{ background: catFilter === c ? charcoal : "#fff", color: catFilter === c ? "#fff" : "#6b6455", border: "1px solid #e5ded0" }}>
              {c}
            </button>
          ))}
        </div>

        {err && <div className="mb-4 text-xs rounded-md px-3 py-2" style={{ background: "#F3E3DF", color: signal }}>{err}</div>}
        {loading ? (
          <div className="text-center py-16 opacity-50" style={{ color: charcoal }}>Loading…</div>
        ) : filtered.length === 0 ? (
          <div className="text-center py-16 opacity-50" style={{ color: charcoal }}><BarChart3 size={32} className="mx-auto mb-2" /><div className="text-sm">No sales in this period yet.</div></div>
        ) : (
          <>
            <div className="grid grid-cols-2 gap-2 mb-4">
              <div className="rounded-md p-3" style={{ background: "#fff" }}>
                <div className="text-[10px] uppercase tracking-widest font-semibold opacity-60" style={{ color: charcoal }}>Revenue · {rangeLabel}</div>
                <div className="text-xl font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>₦{totalRevenue.toFixed(2)}</div>
              </div>
              <div className="rounded-md p-3" style={{ background: "#fff" }}>
                <div className="text-[10px] uppercase tracking-widest font-semibold opacity-60" style={{ color: charcoal }}>Items sold</div>
                <div className="text-xl font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>{totalQty}</div>
              </div>
            </div>

            {bestSeller && (
              <div className="flex items-center gap-2 rounded-md px-3 py-2 mb-4 text-xs" style={{ background: "#E3E9DE", color: "#4A5D45" }}>
                <TrendingUp size={14} /> Top mover: <span className="font-semibold">{bestSeller.name}</span> — {bestSeller.qty} sold
              </div>
            )}

            <div className="flex items-center justify-between mb-2">
              <div className="text-xs uppercase tracking-widest font-semibold" style={{ color: "#8b8478" }}>Top items</div>
              <div className="flex rounded-full p-1" style={{ background: "#D8CFB8" }}>
                <button onClick={() => setSortBy("revenue")} className="px-2.5 py-1 rounded-full text-[11px] font-semibold" style={{ background: sortBy === "revenue" ? brass : "transparent", color: sortBy === "revenue" ? "#fff" : "#6b6455" }}>₦</button>
                <button onClick={() => setSortBy("qty")} className="px-2.5 py-1 rounded-full text-[11px] font-semibold" style={{ background: sortBy === "qty" ? brass : "transparent", color: sortBy === "qty" ? "#fff" : "#6b6455" }}>Qty</button>
              </div>
            </div>

            <div className="rounded-md p-2 mb-4" style={{ background: "#fff", height: Math.max(160, chartData.length * 34) }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={chartData} layout="vertical" margin={{ left: 8, right: 16, top: 4, bottom: 4 }}>
                  <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#F1ECE0" />
                  <XAxis type="number" hide />
                  <YAxis type="category" dataKey="name" width={100} tick={{ fontSize: 11, fill: charcoal }} axisLine={false} tickLine={false} />
                  <Tooltip formatter={(v) => (sortBy === "revenue" ? `₦${v.toFixed(2)}` : v)} contentStyle={{ fontSize: 12, borderRadius: 6, border: "1px solid #E3DCC9" }} />
                  <Bar dataKey="value" radius={[0, 4, 4, 0]}>
                    {chartData.map((_, i) => <Cell key={i} fill={brass} fillOpacity={1 - i * 0.08} />)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>

            <div className="rounded-md overflow-hidden" style={{ background: "#fff", border: "1px solid #E3DCC9" }}>
              <table className="w-full text-sm">
                <thead>
                  <tr style={{ background: "#F1ECE0" }}>
                    <th className="text-left px-3 py-2 font-semibold" style={{ color: "#8b8478" }}>Item</th>
                    <th className="text-left px-3 py-2 font-semibold" style={{ color: "#8b8478" }}>Category</th>
                    <th className="text-right px-3 py-2 font-semibold" style={{ color: "#8b8478" }}>Qty</th>
                    <th className="text-right px-3 py-2 font-semibold" style={{ color: "#8b8478" }}>Revenue</th>
                  </tr>
                </thead>
                <tbody>
                  {filtered.map((r) => (
                    <tr key={r.name} className="border-t" style={{ borderColor: "#F1ECE0" }}>
                      <td className="px-3 py-2 font-medium" style={{ color: charcoal }}>{r.name}</td>
                      <td className="px-3 py-2 text-xs opacity-60" style={{ color: charcoal }}>{r.category}</td>
                      <td className="px-3 py-2 text-right" style={{ color: charcoal, fontFamily: "'IBM Plex Mono', monospace" }}>{r.qty}</td>
                      <td className="px-3 py-2 text-right font-semibold" style={{ color: charcoal, fontFamily: "'IBM Plex Mono', monospace" }}>₦{r.revenue.toFixed(2)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="text-center text-[10px] opacity-40 mt-4" style={{ color: charcoal }}>Voided tickets are excluded. Limited to the {ARCHIVE_DAYS}-day ticket archive.</div>
          </>
        )}
      </div>
    </div>
  );
}

function ExportArchive({ cfg, menu, ownerPin, staffName, onClose, onArchived, brass, charcoal, sage, signal }) {
  const [status, setStatus] = useState(null);
  const [selected, setSelected] = useState(new Set());
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState("");
  const [done, setDone] = useState(false);

  const load = useCallback(async () => {
    setErr("");
    try {
      const rows = await fetchExportStatus(cfg);
      setStatus(rows);
      setSelected(new Set(rows.filter((r) => !r.exported).map((r) => r.date)));
    } catch (e) { setErr(e.message || "Could not load export status."); }
  }, [cfg]);

  useEffect(() => { load(); }, [load]);

  const toggle = (date) => setSelected((s) => { const n = new Set(s); n.has(date) ? n.delete(date) : n.add(date); return n; });

  const runExport = async () => {
    const dates = Array.from(selected);
    if (dates.length === 0) return;
    setBusy(true); setErr(""); setDone(false);
    try {
      const [tickets, closures] = await Promise.all([fetchFullTicketsForDates(cfg, dates), fetchClosuresForDates(cfg, dates)]);
      const wb = buildWorkbook(tickets, closures, menu);
      const label = dates.length === 1 ? dates[0] : `${dates[dates.length - 1]}_to_${dates[0]}`;
      XLSX.writeFile(wb, `floor-and-ledger_${label}.xlsx`);
      for (const d of dates) {
        await rpc(cfg, "log_export", { p_business_date: d, p_exported_by: staffName, p_owner_pin: ownerPin });
      }
      await purgeOldTickets(cfg);
      await load();
      onArchived();
      setDone(true);
    } catch (e) { setErr(e.message || "Export failed — nothing was deleted."); }
    setBusy(false);
  };

  const cutoff = daysBefore(todayStr(), ARCHIVE_DAYS);

  return (
    <div className="fixed inset-0 z-20 overflow-y-auto" style={{ background: PAPER }}>
      <div className="sticky top-0 flex items-center justify-between px-4 py-3" style={{ background: "#E3DCC9", borderBottom: "1px solid #D2C7AC" }}>
        <div className="flex items-center gap-2 font-bold" style={{ color: charcoal }}><FileDown size={16} /> Export &amp; archive</div>
        <button onClick={onClose}><X size={20} color={charcoal} /></button>
      </div>

      <div className="p-4 max-w-lg mx-auto pb-10">
        <p className="text-xs mb-4 opacity-70" style={{ color: charcoal }}>
          Records older than {ARCHIVE_DAYS} days are only ever deleted <strong>after</strong> being exported here — nothing is silently discarded. Download covers every ticket, itemized sales, and day-closure record for the dates you pick.
        </p>

        {err && <div className="mb-4 text-xs rounded-md px-3 py-2" style={{ background: "#F3E3DF", color: signal }}>{err}</div>}
        {done && <div className="mb-4 text-xs rounded-md px-3 py-2" style={{ background: "#E3E9DE", color: "#4A5D45" }}>Exported and archived. Older, now-exported records were cleared from the backend.</div>}

        {!status ? (
          <div className="text-center py-16 opacity-50" style={{ color: charcoal }}>Loading…</div>
        ) : status.length === 0 ? (
          <div className="text-center py-16 opacity-50" style={{ color: charcoal }}><FileDown size={32} className="mx-auto mb-2" /><div className="text-sm">No ticket history yet.</div></div>
        ) : (
          <>
            <div className="rounded-md overflow-hidden mb-4" style={{ background: "#fff", border: "1px solid #E3DCC9" }}>
              {status.map((row) => {
                const overdue = row.pastCutoff && !row.exported;
                return (
                  <label key={row.date} className="flex items-center gap-3 px-3 py-2.5 border-t first:border-t-0 cursor-pointer" style={{ borderColor: "#F1ECE0" }}>
                    <input type="checkbox" checked={selected.has(row.date)} onChange={() => toggle(row.date)} className="shrink-0" />
                    <div className="flex-1">
                      <div className="text-sm font-medium" style={{ color: charcoal }}>{friendlyDate(row.date)} <span className="opacity-50 text-xs">({row.date})</span></div>
                    </div>
                    {row.exported ? (
                      <span className="text-[10px] font-semibold uppercase px-2 py-0.5 rounded" style={{ background: "#E3E9DE", color: "#4A5D45" }}>Exported</span>
                    ) : overdue ? (
                      <span className="text-[10px] font-semibold uppercase px-2 py-0.5 rounded" style={{ background: "#F3E3DF", color: signal }}>Overdue</span>
                    ) : (
                      <span className="text-[10px] font-semibold uppercase px-2 py-0.5 rounded" style={{ background: "#F1ECE0", color: "#8b8478" }}>Pending</span>
                    )}
                  </label>
                );
              })}
            </div>
            <p className="text-[11px] opacity-60 mb-4" style={{ color: charcoal }}>Dates older than {cutoff} are past the {ARCHIVE_DAYS}-day window — "Overdue" means they're being kept only because they haven't been exported yet.</p>
          </>
        )}

        <button disabled={busy || selected.size === 0} onClick={runExport}
          className="w-full flex items-center justify-center gap-2 py-3 rounded-md font-semibold text-white disabled:opacity-40" style={{ background: brass }}>
          <FileDown size={16} /> {busy ? "Exporting…" : `Download Excel & archive (${selected.size})`}
        </button>
      </div>
    </div>
  );
}

function RestockModal({ item, onCancel, onConfirm, charcoal, brass, signal }) {
  const [delta, setDelta] = useState("");
  const [reason, setReason] = useState("Restock delivery");
  const [busy, setBusy] = useState(false);
  const n = parseFloat(delta);
  const valid = !isNaN(n) && n !== 0;
  return (
    <div className="fixed inset-0 z-40 flex items-center justify-center p-6" style={{ background: "rgba(0,0,0,0.5)" }}>
      <div className="w-full max-w-xs rounded-lg p-6" style={{ background: "#fff" }}>
        <div className="flex items-center gap-2 mb-3" style={{ color: brass }}><Boxes size={18} /><span className="text-xs uppercase tracking-widest font-semibold">Adjust stock</span></div>
        <h2 className="text-lg font-bold mb-1" style={{ color: charcoal }}>{item.name}</h2>
        <p className="text-xs mb-3 opacity-60" style={{ color: charcoal }}>Currently {item.stockQty} on hand. Use a positive number for deliveries, negative for breakage or waste.</p>
        <input value={delta} onChange={(e) => setDelta(e.target.value)} inputMode="decimal" placeholder="e.g. 24 or -2" autoFocus
          className="w-full px-4 py-3 rounded-md border-2 mb-2 outline-none text-center text-lg" style={{ borderColor: "#e5ded0", color: charcoal, fontFamily: "'IBM Plex Mono', monospace" }} />
        <input value={reason} onChange={(e) => setReason(e.target.value)} placeholder="Reason"
          className="w-full px-3 py-2 rounded-md border-2 mb-3 outline-none text-sm" style={{ borderColor: "#e5ded0", color: charcoal }} />
        <div className="flex gap-2">
          <button onClick={onCancel} className="flex-1 py-2.5 rounded-md text-sm font-semibold" style={{ background: "#F1ECE0", color: charcoal }}>Cancel</button>
          <button disabled={!valid || busy} onClick={async () => { setBusy(true); await onConfirm(n, reason.trim() || "Manual adjustment"); setBusy(false); }}
            className="flex-1 py-2.5 rounded-md text-sm font-semibold text-white disabled:opacity-40" style={{ background: brass }}>{busy ? "Saving…" : "Save"}</button>
        </div>
      </div>
    </div>
  );
}

function OwnerDashboard({ cfg, menu, setMenu, roster, ownerPin, staffName, onClose, brass, charcoal, sage, signal }) {
  const [tab, setTab] = useState("stock");
  const [range, setRange] = useState("7d");
  const [sellerRows, setSellerRows] = useState([]);
  const [loadingSellers, setLoadingSellers] = useState(true);
  const [activity, setActivity] = useState([]);
  const [loadingActivity, setLoadingActivity] = useState(true);
  const [staffFilter, setStaffFilter] = useState("All");
  const [restockItem, setRestockItem] = useState(null);
  const [err, setErr] = useState("");

  useEffect(() => {
    (async () => {
      setLoadingSellers(true);
      try {
        const to = todayStr();
        const from = range === "today" ? to : range === "7d" ? daysBefore(to, 6) : daysBefore(to, ARCHIVE_DAYS - 1);
        const ticketRows = await fetchTicketsForRange(cfg, from, to);
        setSellerRows(aggregateSales(ticketRows, menu).sort((a, b) => b.qty - a.qty).slice(0, 10));
      } catch (e) { setErr(e.message || "Could not load sales."); }
      setLoadingSellers(false);
    })();
  }, [cfg, menu, range]);

  const loadActivity = useCallback(async () => {
    setLoadingActivity(true);
    try { setActivity(await fetchStaffActivity(cfg, 80)); } catch (e) { setErr(e.message || "Could not load staff activity."); }
    setLoadingActivity(false);
  }, [cfg]);
  useEffect(() => { loadActivity(); }, [loadActivity]);

  const lowStock = menu.filter((m) => m.stockQty !== null && m.lowStockThreshold !== null && m.stockQty <= m.lowStockThreshold)
    .sort((a, b) => a.stockQty - b.stockQty);
  const tracked = menu.filter((m) => m.stockQty !== null).sort((a, b) => (a.stockQty ?? 0) - (b.stockQty ?? 0));
  const filteredActivity = staffFilter === "All" ? activity : activity.filter((a) => a.staff_name === staffFilter);
  const staffNames = Array.from(new Set(roster.map((s) => s.name)));

  const doRestock = async (item, delta, reason) => {
    try {
      await rpc(cfg, "admin_adjust_stock", { p_id: item.id, p_change: delta, p_reason: reason, p_owner_pin: ownerPin, p_adjusted_by: staffName });
      setMenu((m) => m.map((i) => (i.id === item.id ? { ...i, stockQty: Math.max(0, (i.stockQty ?? 0) + delta) } : i)));
      setRestockItem(null);
      loadActivity();
    } catch (e) { setErr(e.message || "Could not adjust stock."); }
  };

  const actionLabel = (a) => ({
    login: "Logged in", ticket_created: "Sent a ticket", ticket_settled: "Settled a ticket", ticket_void: "Voided a ticket",
    day_closed: "Closed the day", day_reopened: "Reopened the day", stock_adjusted: "Adjusted stock",
    menu_updated: "Updated a menu item", menu_deleted: "Removed a menu item", staff_added: "Added a staff member",
    staff_removed: "Removed a staff member", exported: "Exported & archived",
  }[a.action] || a.action);

  return (
    <div className="fixed inset-0 z-20 overflow-y-auto" style={{ background: PAPER }}>
      <div className="sticky top-0 flex items-center justify-between px-4 py-3" style={{ background: "#E3DCC9", borderBottom: "1px solid #D2C7AC" }}>
        <div className="flex items-center gap-2 font-bold" style={{ color: charcoal }}><Activity size={16} /> Owner dashboard</div>
        <button onClick={onClose}><X size={20} color={charcoal} /></button>
      </div>

      <div className="flex gap-2 px-4 pt-4 overflow-x-auto">
        {[["stock", "Stock levels"], ["sellers", "Top sellers"], ["activity", "Staff activity"]].map(([key, label]) => (
          <button key={key} onClick={() => setTab(key)} className="px-3 py-1.5 rounded-full text-xs font-semibold whitespace-nowrap"
            style={{ background: tab === key ? brass : "#D8CFB8", color: tab === key ? "#fff" : "#6b6455" }}>{label}</button>
        ))}
      </div>
      {err && <div className="mx-4 mt-3 text-xs rounded-md px-3 py-2" style={{ background: "#F3E3DF", color: signal }}>{err}</div>}

      <div className="p-4 max-w-lg mx-auto pb-16">
        {tab === "stock" && (
          <>
            {lowStock.length > 0 && (
              <div className="rounded-md px-3 py-2.5 mb-4 flex items-center gap-2 text-xs font-semibold" style={{ background: "#F3E3DF", color: signal }}>
                <AlertTriangle size={14} /> {lowStock.length} item{lowStock.length === 1 ? "" : "s"} at or below reorder level
              </div>
            )}
            {tracked.length === 0 ? (
              <div className="text-center py-16 opacity-50" style={{ color: charcoal }}>
                <PackageX size={32} className="mx-auto mb-2" /><div className="text-sm">No items have stock tracking yet.</div>
                <div className="text-xs mt-1">Set a stock quantity for menu items in Manage to see them here.</div>
              </div>
            ) : (
              <div className="space-y-2">
                {tracked.map((item) => {
                  const isLow = item.lowStockThreshold !== null && item.stockQty <= item.lowStockThreshold;
                  const isOut = item.stockQty <= 0;
                  return (
                    <div key={item.id} className="flex items-center justify-between rounded-md px-3 py-2.5" style={{ background: "#fff", border: `1px solid ${isOut ? "#E7A79A" : isLow ? "#E8CE9E" : "#E3DCC9"}` }}>
                      <div>
                        <div className="text-sm font-medium" style={{ color: charcoal }}>{item.name}</div>
                        <div className="text-xs opacity-60" style={{ color: charcoal }}>{item.category}{item.lowStockThreshold !== null ? ` · reorder at ${item.lowStockThreshold}` : ""}</div>
                      </div>
                      <div className="flex items-center gap-3">
                        <span className="text-lg font-bold" style={{ color: isOut ? signal : isLow ? "#B5822E" : charcoal, fontFamily: "'IBM Plex Mono', monospace" }}>{item.stockQty}</span>
                        <button onClick={() => setRestockItem(item)} className="text-xs font-semibold px-2.5 py-1.5 rounded text-white" style={{ background: brass }}>Adjust</button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </>
        )}

        {tab === "sellers" && (
          <>
            <div className="flex rounded-full p-1 mb-4" style={{ background: "#D8CFB8", width: "fit-content" }}>
              {["today", "7d", "14d"].map((r) => (
                <button key={r} onClick={() => setRange(r)} className="px-3 py-1.5 rounded-full text-xs font-semibold"
                  style={{ background: range === r ? brass : "transparent", color: range === r ? "#fff" : "#6b6455" }}>
                  {{ today: "Today", "7d": "7 days", "14d": "14 days" }[r]}
                </button>
              ))}
            </div>
            {loadingSellers ? (
              <div className="text-center py-16 opacity-50" style={{ color: charcoal }}>Loading…</div>
            ) : sellerRows.length === 0 ? (
              <div className="text-center py-16 opacity-50" style={{ color: charcoal }}><TrendingUp size={32} className="mx-auto mb-2" /><div className="text-sm">No sales in this period yet.</div></div>
            ) : (
              <div className="rounded-md p-2" style={{ background: "#fff", height: Math.max(160, sellerRows.length * 34) }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={sellerRows.map((r) => ({ name: r.name.length > 14 ? r.name.slice(0, 13) + "…" : r.name, qty: r.qty }))} layout="vertical" margin={{ left: 8, right: 16, top: 4, bottom: 4 }}>
                    <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#F1ECE0" />
                    <XAxis type="number" hide />
                    <YAxis type="category" dataKey="name" width={100} tick={{ fontSize: 11, fill: charcoal }} axisLine={false} tickLine={false} />
                    <Tooltip contentStyle={{ fontSize: 12, borderRadius: 6, border: "1px solid #E3DCC9" }} />
                    <Bar dataKey="qty" radius={[0, 4, 4, 0]}>
                      {sellerRows.map((_, i) => <Cell key={i} fill={brass} fillOpacity={1 - i * 0.07} />)}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            )}
          </>
        )}

        {tab === "activity" && (
          <>
            <div className="flex gap-2 mb-4 overflow-x-auto">
              <button onClick={() => setStaffFilter("All")} className="px-3 py-1.5 rounded-full text-xs font-semibold whitespace-nowrap"
                style={{ background: staffFilter === "All" ? charcoal : "#fff", color: staffFilter === "All" ? "#fff" : "#6b6455", border: "1px solid #e5ded0" }}>All staff</button>
              {staffNames.map((n) => (
                <button key={n} onClick={() => setStaffFilter(n)} className="px-3 py-1.5 rounded-full text-xs font-semibold whitespace-nowrap"
                  style={{ background: staffFilter === n ? charcoal : "#fff", color: staffFilter === n ? "#fff" : "#6b6455", border: "1px solid #e5ded0" }}>{n}</button>
              ))}
            </div>
            {loadingActivity ? (
              <div className="text-center py-16 opacity-50" style={{ color: charcoal }}>Loading…</div>
            ) : filteredActivity.length === 0 ? (
              <div className="text-center py-16 opacity-50" style={{ color: charcoal }}><Activity size={32} className="mx-auto mb-2" /><div className="text-sm">No activity recorded yet.</div></div>
            ) : (
              <div className="rounded-md overflow-hidden" style={{ background: "#fff", border: "1px solid #E3DCC9" }}>
                {filteredActivity.map((a) => (
                  <div key={a.id} className="flex items-start justify-between gap-3 px-3 py-2.5 border-t first:border-t-0" style={{ borderColor: "#F1ECE0" }}>
                    <div className="min-w-0">
                      <div className="text-sm font-medium" style={{ color: charcoal }}>{a.staff_name || "Unknown"} <span className="font-normal opacity-70">— {actionLabel(a)}</span></div>
                      {a.details && Object.keys(a.details).length > 0 && (
                        <div className="text-xs opacity-50 truncate" style={{ color: charcoal }}>
                          {Object.entries(a.details).map(([k, v]) => `${k}: ${v}`).join(" · ")}
                        </div>
                      )}
                    </div>
                    <span className="text-xs shrink-0 opacity-50" style={{ color: charcoal }}>{timeAgo(a.created_at)}</span>
                  </div>
                ))}
              </div>
            )}
          </>
        )}
      </div>

      {restockItem && (
        <RestockModal item={restockItem} onCancel={() => setRestockItem(null)}
          onConfirm={(delta, reason) => doRestock(restockItem, delta, reason)} charcoal={charcoal} brass={brass} signal={signal} />
      )}
    </div>
  );
}

function FloorView({ menu, activeCat, setActiveCat, selectedTable, setSelectedTable, cartItems, cartTotal, addToCart, removeFromCart, sendTicket, sending, sendError, tableTotals, selectedTableExisting, selectedTableRounds, brass }) {
  const cats = ["Beer", "Food", "Meat"];
  return (
    <div className="p-4 pb-32 max-w-md mx-auto">
      <div className="mb-4">
        <div className="text-xs uppercase tracking-widest font-semibold mb-2" style={{ color: "#8b95a8" }}>Table</div>
        <div className="grid grid-cols-6 gap-2">
          {TABLES.map((t) => {
            const owed = tableTotals[t];
            return (
              <button key={t} onClick={() => setSelectedTable(t)} className="aspect-square rounded-md font-bold text-sm flex flex-col items-center justify-center transition leading-none"
                style={{ background: selectedTable === t ? brass : "#232D3D", color: selectedTable === t ? "#fff" : "#8b95a8", fontFamily: "'Barlow Condensed', sans-serif" }}>
                <span>{t}</span>
                {owed > 0 && (
                  <span className="text-[9px] mt-0.5 font-normal" style={{ fontFamily: "'IBM Plex Mono', monospace", color: selectedTable === t ? "#fff" : "#C9935E" }}>
                    ₦{owed.toFixed(0)}
                  </span>
                )}
              </button>
            );
          })}
        </div>
        {selectedTable && selectedTableRounds > 0 && (
          <div className="mt-2 flex items-center justify-between rounded-md px-3 py-2 text-xs" style={{ background: "#2E2418", color: "#D8A968" }}>
            <span>Table {selectedTable} already has {selectedTableRounds} round{selectedTableRounds === 1 ? "" : "s"} open</span>
            <span className="font-bold" style={{ fontFamily: "'IBM Plex Mono', monospace" }}>₦{selectedTableExisting.toFixed(2)}</span>
          </div>
        )}
      </div>
      <div className="flex gap-2 mb-3">
        {cats.map((c) => {
          const Icon = CATEGORY_ICON[c];
          return (
            <button key={c} onClick={() => setActiveCat(c)} className="flex-1 flex items-center justify-center gap-1.5 py-2 rounded-md text-xs font-semibold"
              style={{ background: activeCat === c ? brass : "#232D3D", color: activeCat === c ? "#fff" : "#8b95a8" }}>
              <Icon size={14} /> {c}
            </button>
          );
        })}
      </div>
      <div className="space-y-2 mb-4">
        {menu.filter((m) => m.category === activeCat).map((item) => {
          const tracked = item.stockQty !== null && item.stockQty !== undefined;
          const outOfStock = tracked && item.stockQty <= 0;
          const low = tracked && !outOfStock && item.lowStockThreshold !== null && item.stockQty <= item.lowStockThreshold;
          return (
            <div key={item.id} className="flex items-center justify-between px-3 py-2.5 rounded-md" style={{ background: "#232D3D", opacity: outOfStock ? 0.55 : 1 }}>
              <div>
                <div className="text-sm font-medium text-white">{item.name}</div>
                <div className="flex items-center gap-2">
                  <span className="text-xs" style={{ color: "#8b95a8", fontFamily: "'IBM Plex Mono', monospace" }}>₦{Number(item.price).toFixed(2)}</span>
                  {outOfStock && <span className="text-[10px] font-semibold uppercase px-1.5 py-0.5 rounded" style={{ background: "#3A1E1B", color: "#E7A79A" }}>Out of stock</span>}
                  {low && <span className="text-[10px] font-semibold uppercase px-1.5 py-0.5 rounded" style={{ background: "#2E2418", color: "#D8A968" }}>Low · {item.stockQty} left</span>}
                </div>
              </div>
              <button onClick={() => addToCart(item.id)} disabled={outOfStock} className="p-2 rounded-full disabled:opacity-30" style={{ background: brass }}><Plus size={16} color="#fff" /></button>
            </div>
          );
        })}
        {menu.filter((m) => m.category === activeCat).length === 0 && (
          <div className="text-xs text-center py-6 opacity-50 text-white">No items yet — the owner can add some in Manage.</div>
        )}
      </div>
      {sendError && <div className="mb-3 text-xs rounded-md px-3 py-2" style={{ background: "#3A1E1B", color: "#E7A79A" }}>{sendError}</div>}
      {(cartItems.length > 0 || selectedTable) && (
        <div className="fixed bottom-0 left-0 right-0 px-4 pb-4 pt-3" style={{ background: "linear-gradient(to top, #141B26 70%, transparent)" }}>
          <div className="max-w-md mx-auto rounded-lg p-3" style={{ background: "#232D3D", border: "1px dashed #3A4658" }}>
            <div className="flex items-center justify-between mb-2">
              <span className="text-xs font-semibold" style={{ color: "#8b95a8" }}>{selectedTable ? `Table ${selectedTable}` : "Pick a table"}</span>
              <span className="text-sm font-bold text-white" style={{ fontFamily: "'IBM Plex Mono', monospace" }}>₦{cartTotal.toFixed(2)}</span>
            </div>
            {cartItems.length > 0 && (
              <div className="space-y-1 mb-3 max-h-28 overflow-y-auto">
                {cartItems.map((i) => (
                  <div key={i.id} className="flex items-center justify-between text-xs text-white">
                    <span>{i.name}</span>
                    <div className="flex items-center gap-2">
                      <button onClick={() => removeFromCart(i.id)} className="p-1 rounded" style={{ background: "#1B2432" }}><Minus size={10} color="#8b95a8" /></button>
                      <span style={{ fontFamily: "'IBM Plex Mono', monospace" }}>{i.qty}</span>
                      <button onClick={() => addToCart(i.id)} className="p-1 rounded" style={{ background: "#1B2432" }}><Plus size={10} color="#8b95a8" /></button>
                    </div>
                  </div>
                ))}
              </div>
            )}
            {selectedTableRounds > 0 && cartItems.length > 0 && (
              <div className="flex items-center justify-between text-[11px] mb-2 opacity-70 text-white">
                <span>New table total</span>
                <span style={{ fontFamily: "'IBM Plex Mono', monospace" }}>₦{(selectedTableExisting + cartTotal).toFixed(2)}</span>
              </div>
            )}
            <button onClick={sendTicket} disabled={!selectedTable || cartItems.length === 0 || sending}
              className="w-full py-2.5 rounded-md font-semibold text-sm text-white disabled:opacity-40" style={{ background: brass }}>
              {sending ? "Sending…" : "Send ticket"}
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

// ================= my tickets: open / closed tables =================
function TicketTable({ rows, empty, showSettle, onSettle, charcoal, sage, signal }) {
  if (rows.length === 0) return <div className="text-xs text-center py-6 opacity-50" style={{ color: charcoal }}>{empty}</div>;
  return (
    <div className="rounded-md overflow-hidden" style={{ background: "#fff", border: "1px solid #E3DCC9" }}>
      <table className="w-full text-sm">
        <thead>
          <tr style={{ background: "#F1ECE0" }}>
            <th className="text-left px-3 py-2 font-semibold" style={{ color: "#8b8478" }}>Table</th>
            <th className="text-left px-3 py-2 font-semibold" style={{ color: "#8b8478" }}>Items</th>
            <th className="text-right px-3 py-2 font-semibold" style={{ color: "#8b8478" }}>Total</th>
            <th className="text-right px-3 py-2 font-semibold" style={{ color: "#8b8478" }}>Time</th>
            {showSettle && <th className="px-3 py-2"></th>}
          </tr>
        </thead>
        <tbody>
          {rows.map((t) => (
            <tr key={t.id} className="border-t" style={{ borderColor: "#F1ECE0" }}>
              <td className="px-3 py-2 font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>#{t.table}</td>
              <td className="px-3 py-2 text-xs" style={{ color: charcoal }}>{t.items.map((i) => `${i.qty}×${i.name}`).join(", ")}</td>
              <td className="px-3 py-2 text-right font-semibold" style={{ color: charcoal, fontFamily: "'IBM Plex Mono', monospace" }}>₦{t.total.toFixed(2)}</td>
              <td className="px-3 py-2 text-right text-xs" style={{ color: "#8b8478" }}>{timeAgo(t.createdAt)}</td>
              {showSettle && (
                <td className="px-3 py-2 text-right">
                  {t.status === "open" ? (
                    <button onClick={() => onSettle(t)} className="text-xs font-semibold px-2 py-1 rounded text-white" style={{ background: "#A97C46" }}>Settle</button>
                  ) : t.status === "void" ? (
                    <span className="text-xs font-semibold" style={{ color: signal }}>Void</span>
                  ) : (
                    <span className="text-xs font-semibold" style={{ color: sage }}>✓</span>
                  )}
                </td>
              )}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function TableTab({ group, onSettleRound, onSettleAll, onVoidRound, showStaff, brass, sage, signal, charcoal }) {
  const [busy, setBusy] = useState(false);
  return (
    <div className="rounded-md overflow-hidden mb-3" style={{ background: "#fff", border: "1px solid #E3DCC9" }}>
      <div className="flex items-center justify-between px-4 py-3" style={{ background: "#F8F4EA" }}>
        <div>
          <div className="text-lg font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>Table {group.table}</div>
          <div className="text-xs opacity-60" style={{ color: charcoal }}>{group.rounds.length} round{group.rounds.length === 1 ? "" : "s"} open</div>
        </div>
        <div className="text-right">
          <div className="text-lg font-bold mb-1" style={{ color: charcoal, fontFamily: "'IBM Plex Mono', monospace" }}>₦{group.total.toFixed(2)}</div>
          <button disabled={busy} onClick={async () => { setBusy(true); await onSettleAll(group); setBusy(false); }}
            className="text-xs font-semibold px-2.5 py-1 rounded text-white disabled:opacity-50" style={{ background: brass }}>
            {busy ? "Settling…" : "Settle table"}
          </button>
        </div>
      </div>
      <div className="divide-y" style={{ borderColor: "#F1ECE0" }}>
        {group.rounds.map((r) => (
          <div key={r.id} className="flex items-center justify-between px-4 py-2.5 text-sm gap-2">
            <div className="min-w-0">
              <div className="truncate" style={{ color: charcoal }}>{r.items.map((i) => `${i.qty}×${i.name}`).join(", ")}</div>
              <div className="text-xs opacity-50 flex gap-2" style={{ color: charcoal }}>
                {showStaff && <span>{r.staff}</span>}
                <span>{timeAgo(r.createdAt)}</span>
              </div>
            </div>
            <div className="flex items-center gap-2 shrink-0">
              <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: charcoal }}>₦{r.total.toFixed(2)}</span>
              {onVoidRound && <button onClick={() => onVoidRound(r)}><Ban size={13} color={signal} /></button>}
              <button onClick={() => onSettleRound(r)} className="text-xs font-semibold px-2 py-1 rounded" style={{ background: "#F1ECE0", color: charcoal }}>Settle</button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function MyTicketsView({ tickets, selectedDate, setSelectedDate, availableDates, dateIdx, settleTicket, settleTableGroup, brass, sage, signal, charcoal }) {
  const goPrev = () => { if (dateIdx < availableDates.length - 1) setSelectedDate(availableDates[dateIdx + 1]); };
  const goNext = () => { if (dateIdx > 0) setSelectedDate(availableDates[dateIdx - 1]); };
  const open = tickets.filter((t) => t.status === "open");
  const closed = tickets.filter((t) => t.status !== "open");
  const openTotal = open.reduce((s, t) => s + t.total, 0);

  return (
    <div className="p-4 max-w-lg mx-auto">
      <div className="flex items-center justify-between mb-3 px-1">
        <button onClick={goPrev} disabled={dateIdx >= availableDates.length - 1} className="p-1.5 rounded disabled:opacity-30" style={{ background: "#D8CFB8" }}><ChevronLeft size={16} color={charcoal} /></button>
        <div className="text-sm font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>{friendlyDate(selectedDate)}</div>
        <button onClick={goNext} disabled={dateIdx <= 0} className="p-1.5 rounded disabled:opacity-30" style={{ background: "#D8CFB8" }}><ChevronRight size={16} color={charcoal} /></button>
      </div>

      <div className="rounded-md p-4 mb-5" style={{ background: open.length > 0 ? "#F3E3DF" : "#E3E9DE" }}>
        <div className="text-xs uppercase tracking-widest font-semibold mb-1" style={{ color: open.length > 0 ? signal : "#4A5D45" }}>{open.length > 0 ? "Still owed to you" : "All settled"}</div>
        <div className="text-2xl font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>
          ₦{openTotal.toFixed(2)} <span className="text-sm font-normal opacity-60">across {open.length} open table{open.length === 1 ? "" : "s"}</span>
        </div>
        {open.length > 0 && <div className="text-xs mt-1 opacity-70" style={{ color: charcoal }}>Follow up on: {open.map((t) => `Table ${t.table}`).join(", ")}</div>}
      </div>

      <div className="text-xs uppercase tracking-widest font-semibold mb-2" style={{ color: signal }}>Open</div>
      <div className="mb-5">
        {open.length === 0 ? (
          <div className="text-xs text-center py-6 opacity-50" style={{ color: charcoal }}>Nothing open right now.</div>
        ) : (
          groupOpenByTable(open).map((g) => (
            <TableTab key={g.table} group={g} onSettleRound={settleTicket} onSettleAll={settleTableGroup} showStaff={false} brass={brass} sage={sage} signal={signal} charcoal={charcoal} />
          ))
        )}
      </div>

      <div className="text-xs uppercase tracking-widest font-semibold mb-2" style={{ color: sage }}>Closed</div>
      <TicketTable rows={closed} empty="No settled or voided tickets yet today." showSettle={false} charcoal={charcoal} sage={sage} signal={signal} />
    </div>
  );
}

// ================= ledger (owner audit view) =================
function LedgerView({ tickets, openCount, totalForDate, settleTicket, settleTableGroup, requestVoid, selectedDate, setSelectedDate, availableDates, dateIdx, closeRecord, closeDay, reopenDay, isToday, brass, sage, signal, charcoal }) {
  const openTickets = tickets.filter((t) => t.status === "open");
  const closedTickets = tickets.filter((t) => t.status !== "open");
  const goPrev = () => { if (dateIdx < availableDates.length - 1) setSelectedDate(availableDates[dateIdx + 1]); };
  const goNext = () => { if (dateIdx > 0) setSelectedDate(availableDates[dateIdx - 1]); };

  return (
    <div className="p-4 max-w-lg mx-auto">
      <div className="flex items-center justify-between mb-3 px-1">
        <button onClick={goPrev} disabled={dateIdx >= availableDates.length - 1} className="p-1.5 rounded disabled:opacity-30" style={{ background: "#D8CFB8" }}><ChevronLeft size={16} color={charcoal} /></button>
        <div className="text-sm font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>{friendlyDate(selectedDate)} <span className="font-normal opacity-50 text-xs">({selectedDate})</span></div>
        <button onClick={goNext} disabled={dateIdx <= 0} className="p-1.5 rounded disabled:opacity-30" style={{ background: "#D8CFB8" }}><ChevronRight size={16} color={charcoal} /></button>
      </div>

      <div className="flex items-center justify-between mb-4 px-1">
        <div>
          <div className="text-2xl font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>₦{totalForDate.toFixed(2)} <span className="text-sm font-normal opacity-60">· {tickets.length} tickets</span></div>
          <div className="text-xs font-semibold" style={{ color: openCount > 0 ? signal : sage }}>{openCount} open</div>
        </div>
      </div>

      {closeRecord ? (
        <div className="rounded-md px-4 py-3 mb-4 text-xs" style={{ background: "#E3E9DE", color: "#4A5D45" }}>
          <div className="flex items-center justify-between">
            <div className="font-semibold flex items-center gap-1.5"><Lock size={12} /> Closed by {closeRecord.closed_by} at {timeOfDay(closeRecord.closed_at)}</div>
            <button onClick={reopenDay} className="flex items-center gap-1 font-semibold px-2 py-1 rounded" style={{ background: "#D8E0D3" }}><Unlock size={12} /> Reopen</button>
          </div>
          {closeRecord.open_at_close > 0 && <div className="mt-1" style={{ color: signal }}>{closeRecord.open_at_close} tab(s) were still unsettled at close — worth following up.</div>}
        </div>
      ) : isToday ? (
        <button onClick={closeDay} className="w-full flex items-center justify-center gap-2 py-2.5 rounded-md text-sm font-semibold text-white mb-4" style={{ background: charcoal }}>
          <Lock size={14} /> Close day
        </button>
      ) : null}

      {tickets.length === 0 && (
        <div className="text-center py-16 opacity-50" style={{ color: charcoal }}><BookOpen size={32} className="mx-auto mb-2" /><div className="text-sm">No tickets for this day.</div></div>
      )}

      {openTickets.length > 0 && (
        <div className="mb-4">
          <div className="text-xs uppercase tracking-widest font-semibold mb-2" style={{ color: signal }}>Open tabs</div>
          {groupOpenByTable(openTickets).map((g) => (
            <TableTab key={g.table} group={g} onSettleRound={settleTicket} onSettleAll={settleTableGroup} onVoidRound={requestVoid} showStaff brass={brass} sage={sage} signal={signal} charcoal={charcoal} />
          ))}
        </div>
      )}

      {closedTickets.length > 0 && (
        <div>
          <div className="text-xs uppercase tracking-widest font-semibold mb-2" style={{ color: sage }}>Settled &amp; voided</div>
          <div className="space-y-3">
            {closedTickets.map((t) => <TicketStub key={t.id} ticket={t} onSettle={() => settleTicket(t)} onVoid={() => requestVoid(t)} brass={brass} sage={sage} signal={signal} charcoal={charcoal} />)}
          </div>
        </div>
      )}
      <div className="text-center text-[10px] opacity-40 mt-6" style={{ color: charcoal }}>Tickets are kept for {ARCHIVE_DAYS} days, then automatically cleared.</div>
    </div>
  );
}

function TicketStub({ ticket, onSettle, onVoid, brass, sage, signal, charcoal }) {
  const isOpen = ticket.status === "open";
  const isVoid = ticket.status === "void";
  const badge = isOpen ? "Open" : isVoid ? "Void" : "Settled";
  const badgeColor = isOpen ? signal : isVoid ? "#6b6455" : sage;
  return (
    <div className="relative rounded-md overflow-hidden" style={{ background: "#fff", border: "1px solid #E3DCC9" }}>
      <div className="flex items-center justify-between px-4 pt-3">
        <div className="flex items-center gap-3">
          <span className="text-lg font-bold" style={{ color: charcoal, fontFamily: "'Barlow Condensed', sans-serif" }}>Table {ticket.table}</span>
          <span className="text-xs px-2 py-0.5 rounded" style={{ background: "#F1ECE0", color: "#8b8478", fontFamily: "'IBM Plex Mono', monospace" }}>#{String(ticket.seq).padStart(4, "0")}</span>
        </div>
        <span className="text-[10px] font-bold uppercase px-2 py-1 rounded" style={{ color: "#fff", background: badgeColor, transform: "rotate(2deg)", letterSpacing: "0.05em" }}>{badge}</span>
      </div>
      <div className="px-4 py-2 flex items-center gap-3 text-xs" style={{ color: "#8b8478" }}>
        <span className="flex items-center gap-1"><User size={11} /> {ticket.staff}</span>
        <span className="flex items-center gap-1"><Clock size={11} /> {timeAgo(ticket.createdAt)}</span>
      </div>
      <div className="border-t px-4 py-2 space-y-0.5" style={{ borderColor: "#F1ECE0" }}>
        {ticket.items.map((i, idx) => (
          <div key={idx} className="flex justify-between text-sm" style={{ color: charcoal }}>
            <span>{i.qty}× {i.name}</span><span style={{ fontFamily: "'IBM Plex Mono', monospace" }}>₦{(i.qty * i.price).toFixed(2)}</span>
          </div>
        ))}
      </div>
      {isVoid && ticket.voidReason && (
        <div className="px-4 pb-2 text-xs" style={{ color: signal }}