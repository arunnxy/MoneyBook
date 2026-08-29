import React, { useState, useEffect, useMemo, useRef } from "react";
import { PieChart, Pie, Cell, ResponsiveContainer, Tooltip, BarChart, Bar, XAxis, YAxis, CartesianGrid, Legend } from "recharts";
import {
  Plus, Wallet, ArrowDownLeft, ArrowUpRight, Users, X, Trash2, Check, Smartphone, Banknote,
  CreditCard, Landmark, MoreHorizontal, ArrowLeftRight, Pencil, PiggyBank, Repeat, RotateCcw,
  Search, Download, Upload, Filter as FilterIcon, AlertTriangle
} from "lucide-react";
// Note: xlsx is intentionally NOT imported here. It's a large library (500KB+) only
// needed for Backup/Import, so it's loaded on-demand via dynamic import() when those
// buttons are actually used. This keeps the initial app load fast.

const MODES = ["UPI", "Cash", "Card", "Credit Card", "Bank Transfer", "Other"];
const MODE_ICON = { UPI: Smartphone, Cash: Banknote, Card: CreditCard, "Credit Card": CreditCard, "Bank Transfer": Landmark, Other: MoreHorizontal };
const CATEGORIES = ["Food", "Groceries", "Transport", "Rent", "Bills", "Supplies", "Shopping", "Health", "Entertainment", "Business", "Other"];
const ACCOUNT_TYPES = [
  { key: "cash", label: "Cash", icon: Banknote },
  { key: "bank", label: "Bank", icon: Landmark },
  { key: "credit_card", label: "Credit Card", icon: CreditCard },
];
const CASH_MODES = ["Cash"];
const BANK_MODES = ["UPI", "Card", "Bank Transfer"];
const CREDIT_MODES = ["Credit Card"];
const TAGS = ["personal", "business"];

const COLORS = {
  bg: "#0F1219", surface: "#181D28", border: "#2A3242", text: "#EDEEF2", muted: "#8A93A6",
  gold: "#E4A73B", teal: "#3FA98E", credit: "#4FAE7C", debit: "#D96A54", transfer: "#6C8CD5",
  business: "#E4A73B", personal: "#6C8CD5",
  pieColors: ["#E4A73B", "#3FA98E", "#6C8CD5", "#D96A54", "#B18AE0"],
};

const fmtINR = (n) => (n < 0 ? "-₹" : "₹") + Math.abs(n).toLocaleString("en-IN", { minimumFractionDigits: 0, maximumFractionDigits: 2 });
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const monthKey = (d) => d.slice(0, 7);
const monthLabel = (mk) => {
  const [y, m] = mk.split("-");
  return new Date(Number(y), Number(m) - 1, 1).toLocaleDateString("en-IN", { month: "short", year: "2-digit" });
};

function advanceMonth(dateStr) {
  const d = new Date(dateStr + "T00:00:00");
  const day = d.getDate();
  d.setDate(1);
  d.setMonth(d.getMonth() + 1);
  const lastDay = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
  d.setDate(Math.min(day, lastDay));
  return d.toISOString().slice(0, 10);
}
function computeInitialNextDue(dayOfMonth) {
  const now = new Date();
  const day = Math.min(Math.max(Number(dayOfMonth) || 1, 1), 28);
  let year = now.getFullYear(), month = now.getMonth();
  if (now.getDate() > day) month += 1;
  return new Date(year, month, day).toISOString().slice(0, 10);
}

function normalizeDate(val, XLSXmod) {
  if (!val && val !== 0) return new Date().toISOString().slice(0, 10);
  if (val instanceof Date) return val.toISOString().slice(0, 10);
  if (typeof val === "number" && XLSXmod) {
    try {
      const d = XLSXmod.SSF.parse_date_code(val);
      if (d) return `${d.y}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
    } catch (e) {}
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const parsed = new Date(s);
  if (!isNaN(parsed.getTime())) return parsed.toISOString().slice(0, 10);
  return new Date().toISOString().slice(0, 10);
}

function parseWorkbookData(wb, XLSXmod) {
  const getSheet = (name) => {
    const ws = wb.Sheets[name];
    return ws ? XLSXmod.utils.sheet_to_json(ws, { defval: "" }) : [];
  };
  return {
    accRows: getSheet("Accounts"),
    txnRows: getSheet("Transactions"),
    borrowRows: getSheet("Borrow-Lend"),
    recRows: getSheet("Recurring"),
  };
}

function buildImportedState(parsed, existingAccounts, mode, XLSXmod) {
  const baseAccounts = mode === "replace" ? [] : [...existingAccounts];
  const nameToId = {};
  baseAccounts.forEach((a) => (nameToId[a.name.trim().toLowerCase()] = a.id));

  const getAmount = (row) => Number(row["Amount (₹)"] ?? row.Amount) || 0;
  const normType = (v) => String(v || "").trim().toLowerCase();
  const normTag = (row) => (normType(row.Tag) === "business" ? "business" : "personal");
  const normStatus = (row) => (normType(row.Status) === "settled" ? "settled" : "pending");

  const newAccounts = [...baseAccounts];
  (parsed.accRows || []).forEach((row) => {
    const name = String(row.Name || "").trim();
    if (!name) return;
    const key = name.toLowerCase();
    if (nameToId[key]) return;
    const id = uid();
    nameToId[key] = id;
    const accType = normType(row.Type).replace(/\s+/g, "_") || "bank";
    newAccounts.push({
      id, name, type: accType, opening: Number(row["Opening Balance (₹)"] ?? row.Opening) || 0,
      statementDay: row["Statement Day"] || undefined,
      dueDay: row["Due Day"] || undefined,
      creditLimit: (row["Credit Limit (₹)"] ?? row["Credit Limit"]) || undefined,
    });
  });

  const resolveAccount = (name) => {
    const n = String(name || "").trim();
    if (!n || n.toLowerCase() === "unassigned") return "";
    const key = n.toLowerCase();
    if (nameToId[key]) return nameToId[key];
    const id = uid();
    nameToId[key] = id;
    newAccounts.push({ id, name: n, type: "bank", opening: 0 });
    return id;
  };

  const newTxns = (parsed.txnRows || [])
    .filter((row) => row.Type)
    .map((row) => ({
      id: uid(),
      type: normType(row.Type),
      amount: getAmount(row),
      mode: row.Mode || undefined,
      category: row.Category || undefined,
      accountId: resolveAccount(row.Account),
      toAccountId: row["To Account"] ? resolveAccount(row["To Account"]) : undefined,
      tag: normTag(row),
      note: row.Note || "",
      date: normalizeDate(row.Date, XLSXmod),
    }));

  const newBorrows = (parsed.borrowRows || [])
    .filter((row) => row.Person)
    .map((row) => ({
      id: uid(),
      type: normType(row.Type) === "you lent" ? "lent" : "borrowed",
      person: row.Person || "",
      amount: getAmount(row),
      mode: row.Mode || undefined,
      accountId: resolveAccount(row.Account),
      tag: normTag(row),
      status: normStatus(row),
      note: row.Note || "",
      date: normalizeDate(row.Date, XLSXmod),
    }));

  const newRecurring = (parsed.recRows || [])
    .filter((row) => row.Type)
    .map((row) => ({
      id: uid(),
      type: normType(row.Type),
      amount: getAmount(row),
      mode: row.Mode,
      category: row.Category,
      accountId: resolveAccount(row.Account),
      dayOfMonth: Number(row["Day of Month"]) || 1,
      nextDue: row["Next Due"] ? normalizeDate(row["Next Due"], XLSXmod) : computeInitialNextDue(row["Day of Month"]),
      active: row.Active === "Yes" || row.Active === true,
      tag: normTag(row),
      note: row.Note || "",
    }));

  return { accounts: newAccounts, txns: newTxns, borrows: newBorrows, recurring: newRecurring };
}

const DEFAULT_ACCOUNTS = [{ id: "cash-default", name: "Cash in Hand", type: "cash", opening: 0 }];

function accountsForMode(accounts, mode) {
  if (CASH_MODES.includes(mode)) return accounts.filter((a) => a.type === "cash");
  if (BANK_MODES.includes(mode)) return accounts.filter((a) => a.type === "bank");
  if (CREDIT_MODES.includes(mode)) return accounts.filter((a) => a.type === "credit_card");
  return accounts;
}

export default function MoneyBook() {
  const optionStyleTag = (
    <style>{`
      @import url('https://fonts.googleapis.com/css2?family=Fraunces:ital,wght@0,500;0,600;1,500;1,600&display=swap');
      select { color-scheme: dark; }
      select option { background-color: ${COLORS.surface}; color: ${COLORS.text}; }
      .recharts-wrapper, .recharts-surface, .recharts-wrapper * {
        outline: none !important;
        -webkit-tap-highlight-color: transparent;
      }
      .recharts-surface:focus, .recharts-sector:focus, .recharts-rectangle:focus,
      .recharts-wrapper:focus, .recharts-wrapper *:focus {
        outline: none !important;
        box-shadow: none !important;
      }
      .mb-perforation {
        height: 11px;
        background-color: ${COLORS.border};
        background-image: radial-gradient(circle, ${COLORS.bg} 3.2px, transparent 3.4px);
        background-size: 15px 11px;
        background-position: center;
        background-repeat: repeat-x;
        opacity: 0.55;
        border-radius: 999px;
      }
    `}</style>
  );
  const [txns, setTxns] = useState([]);
  const [borrows, setBorrows] = useState([]);
  const [accounts, setAccounts] = useState(DEFAULT_ACCOUNTS);
  const [recurring, setRecurring] = useState([]);
  const [loaded, setLoaded] = useState(false);
  const [tab, setTab] = useState("transactions");

  const [showTxnForm, setShowTxnForm] = useState(false);
  const [editingTxn, setEditingTxn] = useState(null);
  const [showBorrowForm, setShowBorrowForm] = useState(false);
  const [editingBorrow, setEditingBorrow] = useState(null);
  const [showAccountForm, setShowAccountForm] = useState(false);
  const [editAccount, setEditAccount] = useState(null);
  const [showRecurringForm, setShowRecurringForm] = useState(false);

  const [toast, setToast] = useState(null);
  const toastTimer = useRef(null);
  const recurringProcessed = useRef(false);
  const [showExportModal, setShowExportModal] = useState(false);
  const [pendingImport, setPendingImport] = useState(null);
  const fileInputRef = useRef(null);
  const xlsxRef = useRef(null);
  const [exporting, setExporting] = useState(false);
  const [importLoading, setImportLoading] = useState(false);

  useEffect(() => {
    (async () => {
      try { const t = await window.storage.get("txns"); if (t) setTxns(JSON.parse(t.value)); } catch (e) {}
      try { const b = await window.storage.get("borrows"); if (b) setBorrows(JSON.parse(b.value)); } catch (e) {}
      try { const a = await window.storage.get("accounts"); if (a) setAccounts(JSON.parse(a.value)); } catch (e) {}
      try { const r = await window.storage.get("recurring"); if (r) setRecurring(JSON.parse(r.value)); } catch (e) {}
      setLoaded(true);
    })();
  }, []);

  useEffect(() => { if (loaded) window.storage.set("txns", JSON.stringify(txns)).catch(() => {}); }, [txns, loaded]);
  useEffect(() => { if (loaded) window.storage.set("borrows", JSON.stringify(borrows)).catch(() => {}); }, [borrows, loaded]);
  useEffect(() => { if (loaded) window.storage.set("accounts", JSON.stringify(accounts)).catch(() => {}); }, [accounts, loaded]);
  useEffect(() => { if (loaded) window.storage.set("recurring", JSON.stringify(recurring)).catch(() => {}); }, [recurring, loaded]);

  // process recurring entries once on load - catch up any due entries
  useEffect(() => {
    if (!loaded || recurringProcessed.current || recurring.length === 0) return;
    recurringProcessed.current = true;
    const today = new Date().toISOString().slice(0, 10);
    const newTxns = [];
    const updated = recurring.map((r) => {
      if (!r.active) return r;
      let next = r.nextDue;
      let safety = 0;
      while (next <= today && safety < 24) {
        newTxns.push({
          id: uid(), type: r.type, amount: r.amount, mode: r.mode, category: r.category,
          note: (r.note ? r.note + " " : "") + "(Recurring)", date: next, accountId: r.accountId, tag: r.tag, recurringId: r.id,
        });
        next = advanceMonth(next);
        safety++;
      }
      return { ...r, nextDue: next };
    });
    if (newTxns.length) {
      setTxns((prev) => [...newTxns, ...prev]);
      setRecurring(updated);
    }
  }, [loaded, recurring]);

  const accountBalances = useMemo(() => {
    const map = {};
    accounts.forEach((a) => (map[a.id] = Number(a.opening) || 0));
    txns.forEach((t) => {
      const amt = Number(t.amount) || 0;
      if (t.type === "credit" && map[t.accountId] !== undefined) map[t.accountId] += amt;
      else if (t.type === "debit" && map[t.accountId] !== undefined) map[t.accountId] -= amt;
      else if (t.type === "transfer") {
        if (map[t.accountId] !== undefined) map[t.accountId] -= amt;
        if (map[t.toAccountId] !== undefined) map[t.toAccountId] += amt;
      }
    });
    borrows.forEach((b) => {
      if (b.status !== "pending") return;
      if (map[b.accountId] === undefined) return;
      const amt = Number(b.amount) || 0;
      if (b.type === "lent") map[b.accountId] -= amt;
      else if (b.type === "borrowed") map[b.accountId] += amt;
    });
    return map;
  }, [accounts, txns, borrows]);

  const totals = useMemo(() => {
    let credit = 0, debit = 0;
    const byMode = {}, byCategory = {};
    const byTag = { business: { credit: 0, debit: 0 }, personal: { credit: 0, debit: 0 } };
    const byMonth = {};
    txns.forEach((t) => {
      if (t.type === "transfer") return;
      const amt = Number(t.amount) || 0;
      const tag = t.tag === "business" ? "business" : "personal";
      if (t.type === "credit") { credit += amt; byTag[tag].credit += amt; }
      else { debit += amt; byTag[tag].debit += amt; if (t.category) byCategory[t.category] = (byCategory[t.category] || 0) + amt; }
      byMode[t.mode] = (byMode[t.mode] || 0) + amt;
      const mk = monthKey(t.date);
      if (!byMonth[mk]) byMonth[mk] = { credit: 0, debit: 0 };
      if (t.type === "credit") byMonth[mk].credit += amt; else byMonth[mk].debit += amt;
    });
    const lentPending = borrows.filter((b) => b.type === "lent" && b.status === "pending").reduce((s, b) => s + Number(b.amount), 0);
    const borrowedPending = borrows.filter((b) => b.type === "borrowed" && b.status === "pending").reduce((s, b) => s + Number(b.amount), 0);
    const totalInAccounts = Object.values(accountBalances).reduce((s, v) => s + v, 0);
    const netWorth = totalInAccounts + lentPending - borrowedPending;
    const monthly = Object.entries(byMonth).sort((a, b) => a[0].localeCompare(b[0])).map(([mk, v]) => ({ month: monthLabel(mk), credit: v.credit, debit: v.debit }));
    return { credit, debit, byMode, byCategory, byTag, lentPending, borrowedPending, totalInAccounts, netWorth, monthly };
  }, [txns, borrows, accountBalances]);

  const modeData = MODES.filter((m) => totals.byMode[m]).map((m) => ({ name: m, value: totals.byMode[m] }));
  const catData = Object.entries(totals.byCategory).sort((a, b) => b[1] - a[1]).map(([name, value]) => ({ name, value }));
  const availableMonths = useMemo(() => {
    const set = new Set(txns.map((t) => monthKey(t.date)));
    return Array.from(set).sort().reverse();
  }, [txns]);

  const showToast = (message, undoFn) => {
    if (toastTimer.current) clearTimeout(toastTimer.current);
    setToast({ message, undo: undoFn });
    toastTimer.current = setTimeout(() => setToast(null), 5000);
  };

  const addOrUpdateTxn = (t) => {
    if (t.id) setTxns((prev) => prev.map((x) => (x.id === t.id ? t : x)));
    else setTxns((prev) => [{ ...t, id: uid() }, ...prev]);
  };
  const deleteTxn = (id) => {
    const item = txns.find((t) => t.id === id);
    setTxns((prev) => prev.filter((t) => t.id !== id));
    showToast("Transaction deleted", () => setTxns((prev) => [item, ...prev]));
  };

  const addOrUpdateBorrow = (b) => {
    if (b.id) setBorrows((prev) => prev.map((x) => (x.id === b.id ? b : x)));
    else setBorrows((prev) => [{ ...b, id: uid() }, ...prev]);
  };
  const toggleBorrowStatus = (id) => setBorrows((prev) => prev.map((b) => (b.id === id ? { ...b, status: b.status === "pending" ? "settled" : "pending" } : b)));
  const deleteBorrow = (id) => {
    const item = borrows.find((b) => b.id === id);
    setBorrows((prev) => prev.filter((b) => b.id !== id));
    showToast("Entry deleted", () => setBorrows((prev) => [item, ...prev]));
  };

  const saveAccount = (acc) => {
    if (acc.id) setAccounts((prev) => prev.map((a) => (a.id === acc.id ? acc : a)));
    else setAccounts((prev) => [...prev, { ...acc, id: uid() }]);
    setShowAccountForm(false); setEditAccount(null);
  };
  const deleteAccount = (id) => setAccounts((prev) => prev.filter((a) => a.id !== id));

  const addRecurring = (r) => setRecurring((prev) => [...prev, { ...r, id: uid(), nextDue: computeInitialNextDue(r.dayOfMonth), active: true }]);
  const toggleRecurring = (id) => setRecurring((prev) => prev.map((r) => (r.id === id ? { ...r, active: !r.active } : r)));
  const deleteRecurring = (id) => setRecurring((prev) => prev.filter((r) => r.id !== id));

  const accountName = (id) => accounts.find((a) => a.id === id)?.name || "Unassigned";

  const handleImportFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        setImportLoading(true);
        const XLSXmod = xlsxRef.current || (await import("xlsx"));
        xlsxRef.current = XLSXmod;
        const data = new Uint8Array(evt.target.result);
        const wb = XLSXmod.read(data, { type: "array" });
        const parsed = parseWorkbookData(wb, XLSXmod);
        if (!parsed.txnRows.length && !parsed.accRows.length && !parsed.borrowRows.length) {
          showToast("Couldn't find Money Book data in this file.");
          return;
        }
        setPendingImport(parsed);
      } catch (err) {
        showToast("Couldn't read this file. Please choose a valid Money Book backup.");
      } finally {
        setImportLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };

  const doImport = (mode) => {
    if (!pendingImport) return;
    const built = buildImportedState(pendingImport, accounts, mode, xlsxRef.current);
    setAccounts(built.accounts);
    if (mode === "replace") {
      setTxns(built.txns);
      setBorrows(built.borrows);
      setRecurring(built.recurring);
    } else {
      setTxns((prev) => [...built.txns, ...prev]);
      setBorrows((prev) => [...built.borrows, ...prev]);
      setRecurring((prev) => [...prev, ...built.recurring]);
    }
    setPendingImport(null);
    showToast(`Imported ${built.txns.length} transactions, ${built.borrows.length} entries`);
  };

  const exportToExcel = async (from, to) => {
    setExporting(true);
    const XLSXmod = xlsxRef.current || (await import("xlsx"));
    xlsxRef.current = XLSXmod;
    const XLSX = XLSXmod;
    const wb = XLSX.utils.book_new();
    const inRange = (d) => (!from || d >= from) && (!to || d <= to);
    const rangeTxns = [...txns].filter((t) => inRange(t.date)).sort((a, b) => a.date.localeCompare(b.date));
    const rangeBorrows = [...borrows].filter((b) => inRange(b.date)).sort((a, b) => a.date.localeCompare(b.date));
    const cap = (s) => (s ? s.charAt(0).toUpperCase() + s.slice(1) : s);
    const setColWidths = (ws, widths) => { ws["!cols"] = widths.map((w) => ({ wch: w })); };

    const txnRows = rangeTxns.map((t) => ({
      Date: t.date, Type: cap(t.type), "Amount (₹)": t.amount,
      Mode: t.mode || (t.type === "transfer" ? "Transfer" : ""),
      Category: t.category || "", Account: accountName(t.accountId),
      "To Account": t.toAccountId ? accountName(t.toAccountId) : "",
      Tag: cap(t.tag || "personal"), Note: t.note || "",
    }));
    const wsTxn = XLSX.utils.json_to_sheet(txnRows);
    setColWidths(wsTxn, [12, 10, 12, 14, 14, 18, 18, 10, 28]);
    XLSX.utils.book_append_sheet(wb, wsTxn, "Transactions");

    const accRows = accounts.map((a) => ({
      Name: a.name, Type: cap(a.type.replace("_", " ")), "Opening Balance (₹)": a.opening || 0,
      "Current Balance (₹)": accountBalances[a.id] || 0,
      "Statement Day": a.statementDay || "", "Due Day": a.dueDay || "", "Credit Limit (₹)": a.creditLimit || "",
    }));
    const wsAcc = XLSX.utils.json_to_sheet(accRows);
    setColWidths(wsAcc, [20, 14, 18, 18, 14, 10, 16]);
    XLSX.utils.book_append_sheet(wb, wsAcc, "Accounts");

    const borrowRows = rangeBorrows.map((b) => ({
      Date: b.date, Type: b.type === "lent" ? "You Lent" : "You Borrowed", Person: b.person, "Amount (₹)": b.amount,
      Mode: b.mode || "", Account: accountName(b.accountId), Tag: cap(b.tag || "personal"), Status: cap(b.status), Note: b.note || "",
    }));
    const wsBorrow = XLSX.utils.json_to_sheet(borrowRows);
    setColWidths(wsBorrow, [12, 14, 18, 12, 12, 18, 10, 10, 28]);
    XLSX.utils.book_append_sheet(wb, wsBorrow, "Borrow-Lend");

    const recRows = recurring.map((r) => ({
      Type: cap(r.type), "Amount (₹)": r.amount, Mode: r.mode, Category: r.category, Account: accountName(r.accountId),
      "Day of Month": r.dayOfMonth, "Next Due": r.nextDue, Active: r.active ? "Yes" : "No", Tag: cap(r.tag || "personal"), Note: r.note || "",
    }));
    const wsRec = XLSX.utils.json_to_sheet(recRows);
    setColWidths(wsRec, [10, 12, 14, 14, 18, 12, 12, 8, 10, 24]);
    XLSX.utils.book_append_sheet(wb, wsRec, "Recurring");

    let rangeCredit = 0, rangeDebit = 0;
    rangeTxns.forEach((t) => {
      if (t.type === "credit") rangeCredit += Number(t.amount) || 0;
      else if (t.type === "debit") rangeDebit += Number(t.amount) || 0;
    });

    const summaryRows = [
      { Metric: "Period", Value: from || to ? `${from || "start"} to ${to || "today"}` : "All time" },
      { Metric: "Credit (in period)", Value: rangeCredit },
      { Metric: "Debit (in period)", Value: rangeDebit },
      { Metric: "Net (in period)", Value: rangeCredit - rangeDebit },
      { Metric: "--- Current snapshot (as of today) ---", Value: "" },
      { Metric: "Total In Accounts", Value: totals.totalInAccounts },
      { Metric: "Receivable (You'll Get)", Value: totals.lentPending },
      { Metric: "Payable (You Owe)", Value: totals.borrowedPending },
      { Metric: "Net Worth", Value: totals.netWorth },
    ];
    const wsSummary = XLSX.utils.json_to_sheet(summaryRows);
    setColWidths(wsSummary, [32, 18]);
    XLSX.utils.book_append_sheet(wb, wsSummary, "Summary");

    const label = from || to ? `${from || "start"}_to_${to || "today"}` : `AllTime_${new Date().toISOString().slice(0, 10)}`;
    XLSX.writeFile(wb, `MoneyBook_Backup_${label}.xlsx`);
    setExporting(false);
  };

  return (
    <div style={{ background: COLORS.bg, color: COLORS.text, minHeight: "100%", fontFamily: "'Inter', ui-sans-serif, system-ui, sans-serif", overscrollBehaviorY: "contain" }} className="w-full min-h-screen">
      {optionStyleTag}      <div className="max-w-3xl mx-auto px-4 pt-6 pb-24">
        <div className="flex items-center justify-between mb-4">
          <div>
            <div style={{ color: COLORS.gold, letterSpacing: "0.16em" }} className="text-[10px] uppercase font-semibold mb-0.5">Your Daily Ledger</div>
            <h1 style={{ fontFamily: "'Fraunces', Georgia, serif", fontStyle: "italic", fontWeight: 600, letterSpacing: "-0.01em" }} className="text-[28px] leading-none">Money Book</h1>
          </div>
          <div className="flex items-center gap-2">
            <input ref={fileInputRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleImportFile} />
            <button onClick={() => fileInputRef.current?.click()} disabled={importLoading} className="rounded-lg p-2 flex items-center gap-1.5 text-xs font-medium" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, color: COLORS.muted, opacity: importLoading ? 0.6 : 1 }} title="Restore from Excel backup">
              <Upload size={14} /> <span className="hidden sm:inline">{importLoading ? "Loading..." : "Import"}</span>
            </button>
            <button onClick={() => setShowExportModal(true)} className="rounded-lg p-2 flex items-center gap-1.5 text-xs font-medium" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, color: COLORS.muted }} title="Backup to Excel">
              <Download size={14} /> <span className="hidden sm:inline">Backup</span>
            </button>
            <Wallet size={24} color={COLORS.gold} />
          </div>
        </div>

        <div className="mb-perforation mb-5" />

        {/* Total Money card */}
        <div className="rounded-2xl p-5 mb-4" style={{ background: `linear-gradient(135deg, ${COLORS.surface}, #161B26)`, border: `1px solid ${COLORS.border}`, boxShadow: "0 12px 28px -16px rgba(0,0,0,0.6)" }}>
          <div className="flex items-center gap-1.5 mb-1" style={{ color: COLORS.muted }}>
            <PiggyBank size={13} /><span className="text-xs uppercase tracking-wider">Total Money (Net Worth)</span>
          </div>
          <div style={{ fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace", color: totals.netWorth >= 0 ? COLORS.credit : COLORS.debit }} className="text-3xl font-bold mb-4">
            {fmtINR(totals.netWorth)}
          </div>
          <div className="grid grid-cols-3 gap-2">
            <div className="rounded-xl p-2.5" style={{ background: "#00000030" }}>
              <div style={{ color: COLORS.muted }} className="text-[10px] uppercase tracking-wide mb-0.5">In Hand</div>
              <div className="text-sm font-semibold" style={{ fontFamily: "ui-monospace, monospace" }}>{fmtINR(totals.totalInAccounts)}</div>
            </div>
            <div className="rounded-xl p-2.5" style={{ background: "#00000030" }}>
              <div style={{ color: COLORS.teal }} className="text-[10px] uppercase tracking-wide mb-0.5">Receivable</div>
              <div className="text-sm font-semibold" style={{ fontFamily: "ui-monospace, monospace", color: COLORS.teal }}>{fmtINR(totals.lentPending)}</div>
            </div>
            <div className="rounded-xl p-2.5" style={{ background: "#00000030" }}>
              <div style={{ color: COLORS.debit }} className="text-[10px] uppercase tracking-wide mb-0.5">Payable</div>
              <div className="text-sm font-semibold" style={{ fontFamily: "ui-monospace, monospace", color: COLORS.debit }}>{fmtINR(totals.borrowedPending)}</div>
            </div>
          </div>
        </div>

        <div className="grid grid-cols-2 gap-3 mb-4">
          <div className="rounded-xl p-3" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
            <div className="flex items-center gap-1.5 mb-1" style={{ color: COLORS.credit }}><ArrowDownLeft size={14} /><span className="text-[11px] uppercase tracking-wide">Total Credit</span></div>
            <div className="text-lg font-semibold" style={{ fontFamily: "ui-monospace, monospace" }}>{fmtINR(totals.credit)}</div>
          </div>
          <div className="rounded-xl p-3" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
            <div className="flex items-center gap-1.5 mb-1" style={{ color: COLORS.debit }}><ArrowUpRight size={14} /><span className="text-[11px] uppercase tracking-wide">Total Debit</span></div>
            <div className="text-lg font-semibold" style={{ fontFamily: "ui-monospace, monospace" }}>{fmtINR(totals.debit)}</div>
          </div>
        </div>

        <div className="flex gap-2 mb-4 overflow-x-auto pb-1" style={{ scrollbarWidth: "none" }}>
          {accounts.map((a) => {
            const Icon = ACCOUNT_TYPES.find((t) => t.key === a.type)?.icon || Wallet;
            const bal = accountBalances[a.id] || 0;
            const today = new Date().getDate();
            const dueSoon = a.type === "credit_card" && a.dueDay && (Number(a.dueDay) - today >= 0) && (Number(a.dueDay) - today <= 5);
            return (
              <div key={a.id} className="rounded-xl p-3 flex-shrink-0 relative" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, minWidth: 150 }}>
                <div className="flex items-center gap-1.5 mb-1" style={{ color: COLORS.muted }}>
                  <Icon size={13} /><span className="text-[11px] truncate max-w-[100px]">{a.name}</span>
                </div>
                <div className="text-sm font-semibold" style={{ fontFamily: "ui-monospace, monospace", color: bal >= 0 ? COLORS.text : COLORS.debit }}>{fmtINR(bal)}</div>
                {a.type === "credit_card" && dueSoon && (
                  <div className="text-[10px] mt-0.5 font-medium" style={{ color: COLORS.debit }}>Due in {Number(a.dueDay) - today}d</div>
                )}
              </div>
            );
          })}
          <button onClick={() => { setEditAccount(null); setShowAccountForm(true); }} className="rounded-xl p-3 flex-shrink-0 flex items-center justify-center" style={{ background: "transparent", border: `1px dashed ${COLORS.border}`, minWidth: 60, color: COLORS.muted }}>
            <Plus size={18} />
          </button>
        </div>

        <div className="flex gap-1 mb-4 rounded-xl p-1 overflow-x-auto" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
          {[["overview", "Overview"], ["transactions", "Transactions"], ["accounts", "Accounts"], ["borrow", "Borrow/Lend"], ["recurring", "Recurring"]].map(([key, label]) => (
            <button key={key} onClick={() => setTab(key)} className="flex-1 text-xs sm:text-sm py-2 px-1 rounded-lg font-medium transition-colors whitespace-nowrap" style={{ background: tab === key ? COLORS.gold : "transparent", color: tab === key ? "#1A1206" : COLORS.muted }}>
              {label}
            </button>
          ))}
        </div>

        {tab === "overview" && <OverviewTab modeData={modeData} catData={catData} monthly={totals.monthly} byTag={totals.byTag} />}
        {tab === "transactions" && (
          <TransactionsTab txns={txns} accounts={accounts} accountName={accountName} availableMonths={availableMonths}
            onDelete={deleteTxn} onEdit={(t) => { setEditingTxn(t); setShowTxnForm(true); }} />
        )}
        {tab === "accounts" && (
          <AccountsTab accounts={accounts} balances={accountBalances} onEdit={(a) => { setEditAccount(a); setShowAccountForm(true); }} onDelete={deleteAccount} />
        )}
        {tab === "borrow" && (
          <BorrowTab borrows={borrows} accountName={accountName} onToggle={toggleBorrowStatus} onDelete={deleteBorrow}
            onEdit={(b) => { setEditingBorrow(b); setShowBorrowForm(true); }} />
        )}
        {tab === "recurring" && (
          <RecurringTab recurring={recurring} accountName={accountName} onToggle={toggleRecurring} onDelete={deleteRecurring} />
        )}
      </div>

      <button
        onClick={() => {
          if (tab === "borrow") { setEditingBorrow(null); setShowBorrowForm(true); }
          else if (tab === "accounts") { setEditAccount(null); setShowAccountForm(true); }
          else if (tab === "recurring") setShowRecurringForm(true);
          else { setEditingTxn(null); setShowTxnForm(true); }
        }}
        className="fixed bottom-6 right-6 rounded-full p-4 shadow-lg"
        style={{ background: COLORS.gold, color: "#1A1206" }}
      >
        <Plus size={22} />
      </button>

      {showTxnForm && (
        <TxnFormModal accounts={accounts} editing={editingTxn} onClose={() => { setShowTxnForm(false); setEditingTxn(null); }}
          onSubmit={(t) => { addOrUpdateTxn(t); setShowTxnForm(false); setEditingTxn(null); }} />
      )}
      {showBorrowForm && (
        <BorrowFormModal accounts={accounts} editing={editingBorrow} onClose={() => { setShowBorrowForm(false); setEditingBorrow(null); }}
          onSubmit={(b) => { addOrUpdateBorrow(b); setShowBorrowForm(false); setEditingBorrow(null); }} />
      )}
      {showAccountForm && (
        <AccountFormModal account={editAccount} onClose={() => { setShowAccountForm(false); setEditAccount(null); }} onSubmit={saveAccount} />
      )}
      {showRecurringForm && (
        <RecurringFormModal accounts={accounts} onClose={() => setShowRecurringForm(false)} onSubmit={(r) => { addRecurring(r); setShowRecurringForm(false); }} />
      )}
      {showExportModal && (
        <ExportModal exporting={exporting} onClose={() => setShowExportModal(false)} onExport={(from, to) => { exportToExcel(from, to); setShowExportModal(false); }} />
      )}
      {pendingImport && (
        <ImportConfirmModal parsed={pendingImport} onClose={() => setPendingImport(null)} onConfirm={doImport} />
      )}

      {toast && (
        <div className="fixed bottom-24 left-1/2 -translate-x-1/2 rounded-xl px-4 py-2.5 flex items-center gap-3 shadow-lg z-40" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
          <span className="text-sm">{toast.message}</span>
          {toast.undo && (
            <button onClick={() => { toast.undo(); setToast(null); }} className="text-sm font-semibold flex items-center gap-1" style={{ color: COLORS.gold }}>
              <RotateCcw size={13} /> Undo
            </button>
          )}
        </div>
      )}
    </div>
  );
}

function OverviewTab({ modeData, catData, monthly, byTag }) {
  const bizNet = byTag.business.credit - byTag.business.debit;
  const persNet = byTag.personal.credit - byTag.personal.debit;
  if (modeData.length === 0) return <EmptyState text="No transactions yet. Tap + to log your first entry." />;
  return (
    <div className="space-y-4">
      {monthly.length > 1 && (
        <div className="rounded-xl p-4" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
          <div style={{ color: COLORS.muted }} className="text-xs uppercase tracking-wide mb-2">Month by Month</div>
          <div style={{ height: 200 }}>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={monthly}>
                <CartesianGrid vertical={false} stroke={COLORS.border} />
                <XAxis dataKey="month" tick={{ fill: COLORS.muted, fontSize: 11 }} axisLine={false} tickLine={false} />
                <YAxis hide />
                <Tooltip formatter={(v) => fmtINR(v)} contentStyle={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 8, color: COLORS.text }} itemStyle={{ color: COLORS.text }} labelStyle={{ color: COLORS.text }} cursor={{ fill: "#ffffff08" }} />
                <Legend wrapperStyle={{ fontSize: 11, color: COLORS.muted }} />
                <Bar dataKey="credit" name="Credit" fill={COLORS.credit} radius={[4, 4, 0, 0]} />
                <Bar dataKey="debit" name="Debit" fill={COLORS.debit} radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      )}

      <div className="grid grid-cols-2 gap-3">
        <div className="rounded-xl p-3" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
          <div className="text-[11px] uppercase tracking-wide mb-0.5" style={{ color: COLORS.personal }}>Personal Net</div>
          <div className="text-sm font-semibold" style={{ fontFamily: "ui-monospace, monospace", color: persNet >= 0 ? COLORS.credit : COLORS.debit }}>{fmtINR(persNet)}</div>
        </div>
        <div className="rounded-xl p-3" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
          <div className="text-[11px] uppercase tracking-wide mb-0.5" style={{ color: COLORS.business }}>Business Net</div>
          <div className="text-sm font-semibold" style={{ fontFamily: "ui-monospace, monospace", color: bizNet >= 0 ? COLORS.credit : COLORS.debit }}>{fmtINR(bizNet)}</div>
        </div>
      </div>

      <div className="rounded-xl p-4" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
        <div style={{ color: COLORS.muted }} className="text-xs uppercase tracking-wide mb-2">By Payment Mode</div>
        <div style={{ height: 200 }}>
          <ResponsiveContainer width="100%" height="100%">
            <PieChart>
              <Pie data={modeData} dataKey="value" nameKey="name" innerRadius={45} outerRadius={75} paddingAngle={3}>
                {modeData.map((_, i) => <Cell key={i} fill={COLORS.pieColors[i % COLORS.pieColors.length]} />)}
              </Pie>
              <Tooltip formatter={(v) => fmtINR(v)} contentStyle={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 8, color: COLORS.text }} itemStyle={{ color: COLORS.text }} labelStyle={{ color: COLORS.text }} />
            </PieChart>
          </ResponsiveContainer>
        </div>
        <div className="flex flex-wrap gap-3 mt-2 justify-center">
          {modeData.map((m, i) => (
            <div key={m.name} className="flex items-center gap-1.5 text-xs" style={{ color: COLORS.muted }}>
              <span style={{ width: 8, height: 8, borderRadius: 999, background: COLORS.pieColors[i % COLORS.pieColors.length], display: "inline-block" }} />
              {m.name}
            </div>
          ))}
        </div>
      </div>

      {catData.length > 0 && (
        <div className="rounded-xl p-4" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
          <div style={{ color: COLORS.muted }} className="text-xs uppercase tracking-wide mb-2">Spending by Category</div>
          <div style={{ height: Math.max(140, catData.length * 34) }}>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={catData} layout="vertical" margin={{ left: 10, right: 20 }}>
                <CartesianGrid horizontal={false} stroke={COLORS.border} />
                <XAxis type="number" hide />
                <YAxis dataKey="name" type="category" width={90} tick={{ fill: COLORS.muted, fontSize: 12 }} axisLine={false} tickLine={false} />
                <Tooltip formatter={(v) => fmtINR(v)} contentStyle={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 8, color: COLORS.text }} itemStyle={{ color: COLORS.text }} labelStyle={{ color: COLORS.text }} cursor={{ fill: "#ffffff08" }} />
                <Bar dataKey="value" fill={COLORS.gold} radius={[0, 6, 6, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      )}
    </div>
  );
}

function FilterBar({ search, setSearch, month, setMonth, months, type, setType, account, setAccount, accounts, tag, setTag, onReset }) {
  const inputStyle = { background: "#00000030", border: `1px solid ${COLORS.border}`, color: COLORS.text };
  return (
    <div className="rounded-xl p-3 mb-3 flex flex-wrap gap-2 items-center" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
      <div className="relative flex-1 min-w-[140px]">
        <Search size={13} style={{ position: "absolute", left: 10, top: "50%", transform: "translateY(-50%)", color: COLORS.muted }} />
        <input placeholder="Search notes, category..." value={search} onChange={(e) => setSearch(e.target.value)} className="w-full rounded-lg pl-7 pr-2 py-1.5 text-xs outline-none" style={inputStyle} />
      </div>
      <select value={month} onChange={(e) => setMonth(e.target.value)} className="rounded-lg px-2 py-1.5 text-xs outline-none" style={inputStyle}>
        <option value="">All months</option>
        {months.map((mk) => <option key={mk} value={mk}>{monthLabel(mk)}</option>)}
      </select>
      <select value={type} onChange={(e) => setType(e.target.value)} className="rounded-lg px-2 py-1.5 text-xs outline-none" style={inputStyle}>
        <option value="">All types</option>
        <option value="credit">Credit</option>
        <option value="debit">Debit</option>
        <option value="transfer">Transfer</option>
      </select>
      <select value={account} onChange={(e) => setAccount(e.target.value)} className="rounded-lg px-2 py-1.5 text-xs outline-none" style={inputStyle}>
        <option value="">All accounts</option>
        {accounts.map((a) => <option key={a.id} value={a.id}>{a.name}</option>)}
      </select>
      <select value={tag} onChange={(e) => setTag(e.target.value)} className="rounded-lg px-2 py-1.5 text-xs outline-none" style={inputStyle}>
        <option value="">Personal & Business</option>
        <option value="personal">Personal</option>
        <option value="business">Business</option>
      </select>
      {(search || month || type || account || tag) && (
        <button onClick={onReset} className="text-xs px-2 py-1.5" style={{ color: COLORS.muted }}>Clear</button>
      )}
    </div>
  );
}

function TransactionsTab({ txns, accounts, onDelete, onEdit, accountName, availableMonths }) {
  const [search, setSearch] = useState("");
  const [month, setMonth] = useState("");
  const [type, setType] = useState("");
  const [account, setAccount] = useState("");
  const [tag, setTag] = useState("");

  const filtered = txns
    .filter((t) => {
      if (month && monthKey(t.date) !== month) return false;
      if (type && t.type !== type) return false;
      if (account && t.accountId !== account && t.toAccountId !== account) return false;
      if (tag && (t.tag || "personal") !== tag) return false;
      if (search) {
        const s = search.toLowerCase();
        const hay = `${t.category || ""} ${t.note || ""} ${t.mode || ""}`.toLowerCase();
        if (!hay.includes(s)) return false;
      }
      return true;
    })
    .sort((a, b) => b.date.localeCompare(a.date));

  if (txns.length === 0) return <EmptyState text="No transactions yet. Tap + to log your first entry." />;

  return (
    <div>
      <FilterBar search={search} setSearch={setSearch} month={month} setMonth={setMonth} months={availableMonths}
        type={type} setType={setType} account={account} setAccount={setAccount} accounts={accounts}
        tag={tag} setTag={setTag} onReset={() => { setSearch(""); setMonth(""); setType(""); setAccount(""); setTag(""); }} />
      {filtered.length === 0 ? (
        <EmptyState text="No transactions match these filters." />
      ) : (
        <div className="rounded-xl overflow-hidden" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
          {filtered.map((t, idx) => {
            const isTransfer = t.type === "transfer";
            const Icon = isTransfer ? ArrowLeftRight : (MODE_ICON[t.mode] || MoreHorizontal);
            const tagVal = t.tag || "personal";
            return (
              <div key={t.id} className="flex items-center gap-3 px-4 py-3 group cursor-pointer" onClick={() => onEdit(t)}
                style={{ borderBottom: idx === filtered.length - 1 ? "none" : `1px solid ${COLORS.border}` }}>
                <div className="rounded-lg p-2" style={{ background: "#ffffff08" }}>
                  <Icon size={16} color={isTransfer ? COLORS.transfer : COLORS.muted} />
                </div>
                <div className="flex-1 min-w-0">
                  <div className="text-sm font-medium truncate flex items-center gap-1.5">
                    {isTransfer ? `Transfer${t.note ? ` · ${t.note}` : ""}` : `${t.category}${t.note ? ` · ${t.note}` : ""}`}
                    <span className="text-[9px] px-1.5 py-0.5 rounded-full uppercase" style={{ color: tagVal === "business" ? COLORS.business : COLORS.personal, border: `1px solid ${tagVal === "business" ? COLORS.business : COLORS.personal}` }}>{tagVal}</span>
                  </div>
                  <div style={{ color: COLORS.muted }} className="text-xs truncate">
                    {isTransfer ? `${accountName(t.accountId)} → ${accountName(t.toAccountId)} · ${t.date}` : `${accountName(t.accountId)} · ${t.mode} · ${t.date}`}
                  </div>
                </div>
                <div className="text-sm font-semibold whitespace-nowrap" style={{ fontFamily: "ui-monospace, monospace", color: isTransfer ? COLORS.transfer : t.type === "credit" ? COLORS.credit : COLORS.debit }}>
                  {isTransfer ? "" : t.type === "credit" ? "+" : "-"}{fmtINR(t.amount)}
                </div>
                <button onClick={(e) => { e.stopPropagation(); onDelete(t.id); }} className="opacity-0 group-hover:opacity-100 transition-opacity" style={{ color: COLORS.muted }}>
                  <Trash2 size={14} />
                </button>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

function AccountsTab({ accounts, balances, onEdit, onDelete }) {
  if (accounts.length === 0) return <EmptyState text="No accounts yet. Tap + to add your first account." />;
  return (
    <div className="rounded-xl overflow-hidden" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
      {accounts.map((a, idx) => {
        const Icon = ACCOUNT_TYPES.find((t) => t.key === a.type)?.icon || Wallet;
        const bal = balances[a.id] || 0;
        return (
          <div key={a.id} className="flex items-center gap-3 px-4 py-3 group" style={{ borderBottom: idx === accounts.length - 1 ? "none" : `1px solid ${COLORS.border}` }}>
            <div className="rounded-lg p-2" style={{ background: "#ffffff08" }}><Icon size={16} color={COLORS.muted} /></div>
            <div className="flex-1 min-w-0">
              <div className="text-sm font-medium truncate">{a.name}</div>
              <div style={{ color: COLORS.muted }} className="text-xs capitalize">
                {a.type.replace("_", " ")} · opening {fmtINR(a.opening || 0)}
                {a.type === "credit_card" && a.dueDay ? ` · bill due day ${a.dueDay}` : ""}
              </div>
            </div>
            <div className="text-sm font-semibold whitespace-nowrap" style={{ fontFamily: "ui-monospace, monospace", color: bal >= 0 ? COLORS.text : COLORS.debit }}>{fmtINR(bal)}</div>
            <button onClick={() => onEdit(a)} style={{ color: COLORS.muted }}><Pencil size={14} /></button>
            <button onClick={() => onDelete(a.id)} className="opacity-0 group-hover:opacity-100 transition-opacity" style={{ color: COLORS.muted }}><Trash2 size={14} /></button>
          </div>
        );
      })}
    </div>
  );
}

function BorrowTab({ borrows, onToggle, onDelete, onEdit, accountName }) {
  const [status, setStatus] = useState("");
  const filtered = borrows.filter((b) => !status || b.status === status).sort((a, b) => b.date.localeCompare(a.date));
  if (borrows.length === 0) return <EmptyState text="No borrow or lend entries yet. Tap + to add one." />;
  return (
    <div>
      <div className="flex gap-2 mb-3">
        {[["", "All"], ["pending", "Pending"], ["settled", "Settled"]].map(([k, label]) => (
          <button key={k} onClick={() => setStatus(k)} className="px-3 py-1.5 rounded-lg text-xs font-medium" style={{ background: status === k ? COLORS.gold : COLORS.surface, color: status === k ? "#1A1206" : COLORS.muted, border: `1px solid ${COLORS.border}` }}>{label}</button>
        ))}
      </div>
      <div className="rounded-xl overflow-hidden" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
        {filtered.map((b, idx) => (
          <div key={b.id} className="flex items-center gap-3 px-4 py-3 group" style={{ borderBottom: idx === filtered.length - 1 ? "none" : `1px solid ${COLORS.border}`, opacity: b.status === "settled" ? 0.5 : 1 }}>
            <button onClick={() => onToggle(b.id)} className="rounded-full p-1.5 flex-shrink-0" style={{ background: b.status === "settled" ? COLORS.teal : "#ffffff10", border: `1px solid ${COLORS.border}` }} title={b.status === "settled" ? "Mark pending" : "Mark settled"}>
              <Check size={12} color={b.status === "settled" ? "#0F1219" : COLORS.muted} />
            </button>
            <div className="flex-1 min-w-0 cursor-pointer" onClick={() => onEdit(b)}>
              <div className="text-sm font-medium truncate">{b.person}{b.note ? ` · ${b.note}` : ""}</div>
              <div style={{ color: COLORS.muted }} className="text-xs truncate">
                {b.type === "lent" ? "You lent" : "You borrowed"} · {accountName(b.accountId)}{b.mode ? ` · ${b.mode}` : ""} · {b.date} · {b.status === "settled" ? "Settled" : "Pending"}
              </div>
            </div>
            <div className="text-sm font-semibold whitespace-nowrap" style={{ fontFamily: "ui-monospace, monospace", color: b.type === "lent" ? COLORS.teal : COLORS.debit }}>{fmtINR(b.amount)}</div>
            <button onClick={() => onDelete(b.id)} className="opacity-0 group-hover:opacity-100 transition-opacity" style={{ color: COLORS.muted }}><Trash2 size={14} /></button>
          </div>
        ))}
      </div>
    </div>
  );
}

function RecurringTab({ recurring, accountName, onToggle, onDelete }) {
  if (recurring.length === 0) return <EmptyState text="No recurring entries yet. Tap + to add rent, salary, subscriptions, etc." />;
  return (
    <div className="rounded-xl overflow-hidden" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }}>
      {recurring.map((r, idx) => (
        <div key={r.id} className="flex items-center gap-3 px-4 py-3 group" style={{ borderBottom: idx === recurring.length - 1 ? "none" : `1px solid ${COLORS.border}`, opacity: r.active ? 1 : 0.5 }}>
          <div className="rounded-lg p-2" style={{ background: "#ffffff08" }}><Repeat size={16} color={COLORS.muted} /></div>
          <div className="flex-1 min-w-0">
            <div className="text-sm font-medium truncate">{r.category}{r.note ? ` · ${r.note}` : ""}</div>
            <div style={{ color: COLORS.muted }} className="text-xs truncate">{accountName(r.accountId)} · Day {r.dayOfMonth} · Next: {r.nextDue} · {r.active ? "Active" : "Paused"}</div>
          </div>
          <div className="text-sm font-semibold whitespace-nowrap" style={{ fontFamily: "ui-monospace, monospace", color: r.type === "credit" ? COLORS.credit : COLORS.debit }}>{r.type === "credit" ? "+" : "-"}{fmtINR(r.amount)}</div>
          <button onClick={() => onToggle(r.id)} className="text-xs px-2 py-1 rounded" style={{ color: COLORS.muted, border: `1px solid ${COLORS.border}` }}>{r.active ? "Pause" : "Resume"}</button>
          <button onClick={() => onDelete(r.id)} className="opacity-0 group-hover:opacity-100 transition-opacity" style={{ color: COLORS.muted }}><Trash2 size={14} /></button>
        </div>
      ))}
    </div>
  );
}

function EmptyState({ text }) {
  return <div className="rounded-xl p-8 text-center" style={{ background: COLORS.surface, border: `1px dashed ${COLORS.border}`, color: COLORS.muted }}>{text}</div>;
}

function ModalShell({ title, onClose, children }) {
  return (
    <div className="fixed inset-0 z-50 flex items-end sm:items-center justify-center" style={{ background: "#00000090" }} onClick={onClose}>
      <div className="w-full sm:max-w-md rounded-t-2xl sm:rounded-2xl p-5 max-h-[90vh] overflow-y-auto" style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}` }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <h2 style={{ fontFamily: "'Fraunces', Georgia, serif", fontWeight: 600 }} className="text-xl">{title}</h2>
          <button onClick={onClose} style={{ color: COLORS.muted }}><X size={20} /></button>
        </div>
        {children}
      </div>
    </div>
  );
}

function TagToggle({ tag, setTag }) {
  return (
    <div>
      <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>Tag</div>
      <div className="flex gap-2">
        {TAGS.map((tg) => (
          <button key={tg} onClick={() => setTag(tg)} className="flex-1 py-1.5 rounded-lg text-xs font-medium capitalize" style={{ background: tag === tg ? (tg === "business" ? COLORS.business : COLORS.personal) : "#ffffff08", color: tag === tg ? "#0F1219" : COLORS.muted }}>{tg}</button>
        ))}
      </div>
    </div>
  );
}

function TxnFormModal({ accounts, editing, onClose, onSubmit }) {
  const [type, setType] = useState(editing?.type || "debit");
  const [amount, setAmount] = useState(editing ? String(editing.amount) : "");
  const [mode, setMode] = useState(editing?.mode || "Cash");
  const [category, setCategory] = useState(editing?.category || CATEGORIES[0]);
  const [note, setNote] = useState(editing?.note || "");
  const [date, setDate] = useState(editing?.date || new Date().toISOString().slice(0, 10));
  const [accountId, setAccountId] = useState(() => {
    if (editing?.accountId) return editing.accountId;
    const va = (editing?.type || "debit") === "transfer" ? accounts : accountsForMode(accounts, editing?.mode || "Cash");
    return va[0]?.id || "";
  });
  const [toAccountId, setToAccountId] = useState(editing?.toAccountId || "");
  const [tag, setTag] = useState(editing?.tag || "personal");
  const [error, setError] = useState("");

  const validAccounts = type === "transfer" ? accounts : accountsForMode(accounts, mode);

  useEffect(() => {
    if (!validAccounts.find((a) => a.id === accountId)) setAccountId(validAccounts[0]?.id || "");
  }, [mode, type]);

  const inputStyle = { background: "#00000030", border: `1px solid ${COLORS.border}`, color: COLORS.text };

  const submit = () => {
    setError("");
    if (!amount || Number(amount) <= 0) { setError("Please enter a valid amount."); return; }
    if (type === "transfer") {
      if (!accountId || !toAccountId) { setError("Select both From and To accounts."); return; }
      if (accountId === toAccountId) { setError("From and To accounts must be different."); return; }
      onSubmit({ id: editing?.id, type, amount: Number(amount), accountId, toAccountId, note, date });
    } else {
      if (!accountId) { setError(`No ${CASH_MODES.includes(mode) ? "cash" : CREDIT_MODES.includes(mode) ? "credit card" : "bank"} account found for "${mode}" mode. Add one from the Accounts tab, or pick a different mode above.`); return; }
      onSubmit({ id: editing?.id, type, amount: Number(amount), mode, category, note, date, accountId, tag });
    }
  };

  return (
    <ModalShell title={editing ? "Edit Transaction" : "Add Transaction"} onClose={onClose}>
      <div className="space-y-3">
        <div className="flex gap-2">
          {["debit", "credit", "transfer"].map((tp) => (
            <button key={tp} onClick={() => { setType(tp); setError(""); }} className="flex-1 py-2 rounded-lg text-sm font-medium capitalize" style={{ background: type === tp ? (tp === "credit" ? COLORS.credit : tp === "debit" ? COLORS.debit : COLORS.transfer) : "#ffffff08", color: type === tp ? "#0F1219" : COLORS.muted }}>{tp}</button>
          ))}
        </div>
        <input type="number" step="0.01" inputMode="decimal" placeholder="Amount (₹)" value={amount} onChange={(e) => setAmount(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />

        {type === "transfer" ? (
          <>
            <div>
              <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>From account</div>
              <select value={accountId} onChange={(e) => setAccountId(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle}>
                {accounts.map((a) => <option key={a.id} value={a.id}>{a.name}</option>)}
              </select>
            </div>
            <div>
              <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>To account</div>
              <select value={toAccountId} onChange={(e) => setToAccountId(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle}>
                {accounts.map((a) => <option key={a.id} value={a.id}>{a.name}</option>)}
              </select>
            </div>
          </>
        ) : (
          <>
            <div>
              <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>Mode of payment</div>
              <div className="flex flex-wrap gap-2">
                {MODES.map((m) => (
                  <button key={m} onClick={() => { setMode(m); setError(""); }} className="px-3 py-1.5 rounded-lg text-xs font-medium" style={{ background: mode === m ? COLORS.gold : "#ffffff08", color: mode === m ? "#1A1206" : COLORS.muted }}>{m}</button>
                ))}
              </div>
            </div>
            <div>
              <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>{CASH_MODES.includes(mode) ? "Cash account" : CREDIT_MODES.includes(mode) ? "Which credit card" : "Which bank account"}</div>
              {validAccounts.length === 0 ? (
                <div className="text-xs rounded-lg px-3 py-2" style={{ background: "#3a1f1f", border: `1px solid ${COLORS.debit}`, color: COLORS.debit }}>
                  ⚠ No {CASH_MODES.includes(mode) ? "cash" : CREDIT_MODES.includes(mode) ? "credit card" : "bank"} account yet. Go to the Accounts tab and add one first, or pick a different mode above.
                </div>
              ) : (
                <select value={accountId} onChange={(e) => { setAccountId(e.target.value); setError(""); }} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle}>
                  {validAccounts.map((a) => <option key={a.id} value={a.id}>{a.name}</option>)}
                </select>
              )}
            </div>
            <select value={category} onChange={(e) => setCategory(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle}>
              {CATEGORIES.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
            <TagToggle tag={tag} setTag={setTag} />
          </>
        )}

        <input type="text" placeholder="Note (optional)" value={note} onChange={(e) => setNote(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        {error && <div className="text-xs rounded-lg px-3 py-2" style={{ background: "#3a1f1f", border: `1px solid ${COLORS.debit}`, color: COLORS.debit }}>{error}</div>}
        <button onClick={submit} className="w-full py-2.5 rounded-lg font-semibold text-sm mt-1" style={{ background: COLORS.gold, color: "#1A1206" }}>{editing ? "Save Changes" : "Save Transaction"}</button>
      </div>
    </ModalShell>
  );
}

function BorrowFormModal({ accounts, editing, onClose, onSubmit }) {
  const [type, setType] = useState(editing?.type || "lent");
  const [person, setPerson] = useState(editing?.person || "");
  const [amount, setAmount] = useState(editing ? String(editing.amount) : "");
  const [note, setNote] = useState(editing?.note || "");
  const [date, setDate] = useState(editing?.date || new Date().toISOString().slice(0, 10));
  const [mode, setMode] = useState(editing?.mode || "Cash");
  const [accountId, setAccountId] = useState(() => {
    if (editing?.accountId) return editing.accountId;
    const va = accountsForMode(accounts, editing?.mode || "Cash");
    return va[0]?.id || "";
  });
  const [tag, setTag] = useState(editing?.tag || "personal");
  const [error, setError] = useState("");

  const validAccounts = accountsForMode(accounts, mode);
  useEffect(() => {
    if (!validAccounts.find((a) => a.id === accountId)) setAccountId(validAccounts[0]?.id || "");
  }, [mode]);

  const inputStyle = { background: "#00000030", border: `1px solid ${COLORS.border}`, color: COLORS.text };

  const submit = () => {
    setError("");
    if (!amount || Number(amount) <= 0) { setError("Please enter a valid amount."); return; }
    if (!person.trim()) { setError("Please enter the person's name."); return; }
    if (!accountId) { setError(`No ${CASH_MODES.includes(mode) ? "cash" : CREDIT_MODES.includes(mode) ? "credit card" : "bank"} account found for "${mode}". Add one from the Accounts tab, or pick a different mode above.`); return; }
    onSubmit({ id: editing?.id, type, person: person.trim(), amount: Number(amount), note, date, status: editing?.status || "pending", mode, accountId, tag });
  };

  return (
    <ModalShell title={editing ? "Edit Entry" : "Add Borrow / Lend"} onClose={onClose}>
      <div className="space-y-3">
        <div className="flex gap-2">
          {[["lent", "You Lent"], ["borrowed", "You Borrowed"]].map(([tp, label]) => (
            <button key={tp} onClick={() => setType(tp)} className="flex-1 py-2 rounded-lg text-sm font-medium" style={{ background: type === tp ? (tp === "lent" ? COLORS.teal : COLORS.debit) : "#ffffff08", color: type === tp ? "#0F1219" : COLORS.muted }}>{label}</button>
          ))}
        </div>
        <input type="text" placeholder="Person's name" value={person} onChange={(e) => setPerson(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        <input type="number" step="0.01" inputMode="decimal" placeholder="Amount (₹)" value={amount} onChange={(e) => setAmount(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        <div>
          <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>{type === "lent" ? "Given via" : "Received via"}</div>
          <div className="flex flex-wrap gap-2">
            {MODES.map((m) => (
              <button key={m} onClick={() => { setMode(m); setError(""); }} className="px-3 py-1.5 rounded-lg text-xs font-medium" style={{ background: mode === m ? COLORS.gold : "#ffffff08", color: mode === m ? "#1A1206" : COLORS.muted }}>{m}</button>
            ))}
          </div>
        </div>
        <div>
          <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>{CASH_MODES.includes(mode) ? "Cash account" : CREDIT_MODES.includes(mode) ? "Which credit card" : "Which bank account"}</div>
          {validAccounts.length === 0 ? (
            <div className="text-xs rounded-lg px-3 py-2" style={{ background: "#3a1f1f", border: `1px solid ${COLORS.debit}`, color: COLORS.debit }}>
              ⚠ No {CASH_MODES.includes(mode) ? "cash" : CREDIT_MODES.includes(mode) ? "credit card" : "bank"} account yet. Go to the Accounts tab and add one first, or pick a different mode above.
            </div>
          ) : (
            <select value={accountId} onChange={(e) => { setAccountId(e.target.value); setError(""); }} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle}>
              {validAccounts.map((a) => <option key={a.id} value={a.id}>{a.name}</option>)}
            </select>
          )}
        </div>
        <TagToggle tag={tag} setTag={setTag} />
        <input type="text" placeholder="Note (optional)" value={note} onChange={(e) => setNote(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        {error && <div className="text-xs rounded-lg px-3 py-2" style={{ background: "#3a1f1f", border: `1px solid ${COLORS.debit}`, color: COLORS.debit }}>{error}</div>}
        <button onClick={submit} className="w-full py-2.5 rounded-lg font-semibold text-sm mt-1" style={{ background: COLORS.gold, color: "#1A1206" }}>{editing ? "Save Changes" : "Save Entry"}</button>
      </div>
    </ModalShell>
  );
}

function AccountFormModal({ account, onClose, onSubmit }) {
  const [name, setName] = useState(account?.name || "");
  const [type, setType] = useState(account?.type || "bank");
  const [opening, setOpening] = useState(account?.opening != null ? String(account.opening) : "0");
  const [statementDay, setStatementDay] = useState(account?.statementDay ? String(account.statementDay) : "");
  const [dueDay, setDueDay] = useState(account?.dueDay ? String(account.dueDay) : "");
  const [creditLimit, setCreditLimit] = useState(account?.creditLimit ? String(account.creditLimit) : "");

  const inputStyle = { background: "#00000030", border: `1px solid ${COLORS.border}`, color: COLORS.text };

  const submit = () => {
    if (!name.trim()) return;
    const acc = { id: account?.id, name: name.trim(), type, opening: Number(opening) || 0 };
    if (type === "credit_card") {
      acc.statementDay = Number(statementDay) || undefined;
      acc.dueDay = Number(dueDay) || undefined;
      acc.creditLimit = Number(creditLimit) || undefined;
    }
    onSubmit(acc);
  };

  return (
    <ModalShell title={account ? "Edit Account" : "Add Account"} onClose={onClose}>
      <div className="space-y-3">
        <div className="flex gap-2">
          {ACCOUNT_TYPES.map((t) => (
            <button key={t.key} onClick={() => setType(t.key)} className="flex-1 py-2 rounded-lg text-xs font-medium" style={{ background: type === t.key ? COLORS.gold : "#ffffff08", color: type === t.key ? "#1A1206" : COLORS.muted }}>{t.label}</button>
          ))}
        </div>
        <input type="text" placeholder="Account name (e.g. HDFC Savings, Cash in Hand)" value={name} onChange={(e) => setName(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        <div>
          <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>{type === "credit_card" ? "Current outstanding (₹, if any)" : "Opening balance (₹)"}</div>
          <input type="number" step="0.01" inputMode="decimal" placeholder="0" value={opening} onChange={(e) => setOpening(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        </div>
        {type === "credit_card" && (
          <>
            <div className="grid grid-cols-2 gap-2">
              <div>
                <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>Statement day</div>
                <input type="number" placeholder="e.g. 5" value={statementDay} onChange={(e) => setStatementDay(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
              </div>
              <div>
                <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>Due day</div>
                <input type="number" placeholder="e.g. 20" value={dueDay} onChange={(e) => setDueDay(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
              </div>
            </div>
            <div>
              <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>Credit limit (₹, optional)</div>
              <input type="number" step="0.01" inputMode="decimal" placeholder="e.g. 100000" value={creditLimit} onChange={(e) => setCreditLimit(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
            </div>
          </>
        )}
        <button onClick={submit} className="w-full py-2.5 rounded-lg font-semibold text-sm mt-1" style={{ background: COLORS.gold, color: "#1A1206" }}>{account ? "Save Changes" : "Add Account"}</button>
      </div>
    </ModalShell>
  );
}

function ImportConfirmModal({ parsed, onClose, onConfirm }) {
  const [mode, setMode] = useState("merge");
  const counts = {
    txns: parsed.txnRows?.length || 0,
    accounts: parsed.accRows?.length || 0,
    borrows: parsed.borrowRows?.length || 0,
    recurring: parsed.recRows?.length || 0,
  };
  return (
    <ModalShell title="Restore Backup" onClose={onClose}>
      <div className="space-y-3">
        <div className="rounded-lg p-3 text-sm" style={{ background: "#00000030", border: `1px solid ${COLORS.border}` }}>
          Found <b>{counts.txns}</b> transactions, <b>{counts.accounts}</b> accounts, <b>{counts.borrows}</b> borrow/lend entries, <b>{counts.recurring}</b> recurring entries in this file.
        </div>
        <div className="space-y-2">
          <button
            onClick={() => setMode("merge")}
            className="w-full text-left rounded-lg p-3"
            style={{ background: mode === "merge" ? "#ffffff10" : "transparent", border: `1px solid ${mode === "merge" ? COLORS.gold : COLORS.border}` }}
          >
            <div className="text-sm font-semibold">Merge with current data</div>
            <div className="text-xs" style={{ color: COLORS.muted }}>Adds entries from the file on top of what you already have. Safe option.</div>
          </button>
          <button
            onClick={() => setMode("replace")}
            className="w-full text-left rounded-lg p-3"
            style={{ background: mode === "replace" ? "#ffffff10" : "transparent", border: `1px solid ${mode === "replace" ? COLORS.debit : COLORS.border}` }}
          >
            <div className="text-sm font-semibold flex items-center gap-1.5" style={{ color: COLORS.debit }}>
              <AlertTriangle size={14} /> Replace all data
            </div>
            <div className="text-xs" style={{ color: COLORS.muted }}>Erases everything currently in Money Book and replaces it with this file. Cannot be undone.</div>
          </button>
        </div>
        <button
          onClick={() => onConfirm(mode)}
          className="w-full py-2.5 rounded-lg font-semibold text-sm mt-1"
          style={{ background: mode === "replace" ? COLORS.debit : COLORS.gold, color: mode === "replace" ? "#fff" : "#1A1206" }}
        >
          {mode === "replace" ? "Erase & Restore" : "Merge & Restore"}
        </button>
      </div>
    </ModalShell>
  );
}

function ExportModal({ onClose, onExport }) {
  const today = new Date().toISOString().slice(0, 10);
  const [from, setFrom] = useState("");
  const [to, setTo] = useState("");
  const inputStyle = { background: "#00000030", border: `1px solid ${COLORS.border}`, color: COLORS.text };

  const preset = (label) => {
    if (label === "today") { setFrom(today); setTo(today); }
    else if (label === "week") {
      const d = new Date(); d.setDate(d.getDate() - 6);
      setFrom(d.toISOString().slice(0, 10)); setTo(today);
    } else if (label === "month") {
      const d = new Date(); d.setDate(1);
      setFrom(d.toISOString().slice(0, 10)); setTo(today);
    } else if (label === "all") { setFrom(""); setTo(""); }
  };

  return (
    <ModalShell title="Backup to Excel" onClose={onClose}>
      <div className="space-y-3">
        <div style={{ color: COLORS.muted }} className="text-xs">Choose what period to include in the backup file.</div>
        <div className="flex flex-wrap gap-2">
          {[["today", "Today"], ["week", "Last 7 Days"], ["month", "This Month"], ["all", "All Time"]].map(([k, label]) => (
            <button key={k} onClick={() => preset(k)} className="px-3 py-1.5 rounded-lg text-xs font-medium" style={{ background: "#ffffff08", color: COLORS.muted, border: `1px solid ${COLORS.border}` }}>{label}</button>
          ))}
        </div>
        <div className="grid grid-cols-2 gap-2">
          <div>
            <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>From (optional)</div>
            <input type="date" value={from} onChange={(e) => setFrom(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
          </div>
          <div>
            <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>To (optional)</div>
            <input type="date" value={to} onChange={(e) => setTo(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
          </div>
        </div>
        <div style={{ color: COLORS.muted }} className="text-[11px]">Leave both blank for a full all-time backup.</div>
        <button onClick={() => onExport(from, to)} className="w-full py-2.5 rounded-lg font-semibold text-sm mt-1 flex items-center justify-center gap-2" style={{ background: COLORS.gold, color: "#1A1206" }}>
          <Download size={15} /> Download Excel
        </button>
      </div>
    </ModalShell>
  );
}

function RecurringFormModal({ accounts, onClose, onSubmit }) {
  const [type, setType] = useState("debit");
  const [amount, setAmount] = useState("");
  const [mode, setMode] = useState("Cash");
  const [category, setCategory] = useState(CATEGORIES[0]);
  const [note, setNote] = useState("");
  const [dayOfMonth, setDayOfMonth] = useState("1");
  const [accountId, setAccountId] = useState(() => accountsForMode(accounts, "Cash")[0]?.id || "");
  const [tag, setTag] = useState("personal");
  const [error, setError] = useState("");

  const validAccounts = accountsForMode(accounts, mode);
  useEffect(() => {
    if (!validAccounts.find((a) => a.id === accountId)) setAccountId(validAccounts[0]?.id || "");
  }, [mode]);

  const inputStyle = { background: "#00000030", border: `1px solid ${COLORS.border}`, color: COLORS.text };

  const submit = () => {
    setError("");
    if (!amount || Number(amount) <= 0) { setError("Please enter a valid amount."); return; }
    if (!accountId) { setError(`No ${CASH_MODES.includes(mode) ? "cash" : CREDIT_MODES.includes(mode) ? "credit card" : "bank"} account found for "${mode}". Add one from the Accounts tab, or pick a different mode above.`); return; }
    onSubmit({ type, amount: Number(amount), mode, category, note, accountId, tag, dayOfMonth: Math.min(Math.max(Number(dayOfMonth) || 1, 1), 28) });
  };

  return (
    <ModalShell title="Add Recurring Entry" onClose={onClose}>
      <div className="space-y-3">
        <div className="flex gap-2">
          {["debit", "credit"].map((tp) => (
            <button key={tp} onClick={() => setType(tp)} className="flex-1 py-2 rounded-lg text-sm font-medium capitalize" style={{ background: type === tp ? (tp === "credit" ? COLORS.credit : COLORS.debit) : "#ffffff08", color: type === tp ? "#0F1219" : COLORS.muted }}>{tp}</button>
          ))}
        </div>
        <input type="number" step="0.01" inputMode="decimal" placeholder="Amount (₹)" value={amount} onChange={(e) => setAmount(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        <div>
          <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>Mode of payment</div>
          <div className="flex flex-wrap gap-2">
            {MODES.map((m) => (
              <button key={m} onClick={() => { setMode(m); setError(""); }} className="px-3 py-1.5 rounded-lg text-xs font-medium" style={{ background: mode === m ? COLORS.gold : "#ffffff08", color: mode === m ? "#1A1206" : COLORS.muted }}>{m}</button>
            ))}
          </div>
        </div>
        <div>
          <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>Account</div>
          {validAccounts.length === 0 ? (
            <div className="text-xs rounded-lg px-3 py-2" style={{ background: "#3a1f1f", border: `1px solid ${COLORS.debit}`, color: COLORS.debit }}>
              ⚠ No {CASH_MODES.includes(mode) ? "cash" : CREDIT_MODES.includes(mode) ? "credit card" : "bank"} account yet. Go to the Accounts tab and add one first, or pick a different mode above.
            </div>
          ) : (
            <select value={accountId} onChange={(e) => { setAccountId(e.target.value); setError(""); }} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle}>
              {validAccounts.map((a) => <option key={a.id} value={a.id}>{a.name}</option>)}
            </select>
          )}
        </div>
        <select value={category} onChange={(e) => setCategory(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle}>
          {CATEGORIES.map((c) => <option key={c} value={c}>{c}</option>)}
        </select>
        <TagToggle tag={tag} setTag={setTag} />
        <div>
          <div className="text-xs mb-1.5" style={{ color: COLORS.muted }}>Repeats on day of month</div>
          <input type="number" min="1" max="28" placeholder="1-28" value={dayOfMonth} onChange={(e) => setDayOfMonth(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        </div>
        <input type="text" placeholder="Note (e.g. Shop Rent, Staff Salary)" value={note} onChange={(e) => setNote(e.target.value)} className="w-full rounded-lg px-3 py-2 text-sm outline-none" style={inputStyle} />
        {error && <div className="text-xs rounded-lg px-3 py-2" style={{ background: "#3a1f1f", border: `1px solid ${COLORS.debit}`, color: COLORS.debit }}>{error}</div>}
        <button onClick={submit} className="w-full py-2.5 rounded-lg font-semibold text-sm mt-1" style={{ background: COLORS.gold, color: "#1A1206" }}>Save Recurring Entry</button>
      </div>
    </ModalShell>
  );
}
