import { useState, useMemo, useRef, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import { supabase } from "./supabaseClient";

// ─── CONSTANTS ────────────────────────────────────────────────────────────────
const DEFAULT_NSE_RATE = 3000;
const DEFAULT_MCX_SCRIPTS = [
  { script: "CRUDEOIL",   lotQty: 100,  rate: 40 },
  { script: "GOLD",       lotQty: 1,    rate: 30 },
  { script: "SILVER",     lotQty: 30,   rate: 25 },
  { script: "COPPER",     lotQty: 2500, rate: 20 },
  { script: "NATURALGAS", lotQty: 1250, rate: 35 },
];

const uid = () => Math.random().toString(36).slice(2);
const fmt = (n) =>
  n === undefined || n === null || isNaN(n) ? "—"
  : Number(n).toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

const defaultRow = () => ({
  id: uid(), Date: "", Action: "BUY", Qty: "", Price: "",
  Vol: "", Script: "", Type: "NORMAL", Exchange: "NSE",
});

// ─── BROKERAGE ────────────────────────────────────────────────────────────────
function calcBrk(trade, nseRate, mcxMap) {
  if (trade.Type === "FORWARD") return 0;
  const vol = parseFloat(trade.Vol) || 0;
  const qty = parseFloat(trade.Qty) || 0;
  const mcx = mcxMap[trade.Script.toUpperCase()];
  if (mcx || trade.Exchange === "MCX") {
    const { lotQty = 1, rate = 40 } = mcx || {};
    return (qty / lotQty) * rate;
  }
  return vol * (nseRate / 10_000_000);
}

function buildReport(trades, nseRate, mcxMap) {
  const groups = {};
  for (const t of trades) {
    const k = t.Script.toUpperCase() || "UNKNOWN";
    if (!groups[k]) groups[k] = { script: k, exchange: t.Exchange, buys: [], sells: [] };
    t.Action === "BUY" ? groups[k].buys.push(t) : groups[k].sells.push(t);
    groups[k].exchange = t.Exchange;
  }
  return Object.values(groups).map((g) => {
    const buyVol   = g.buys.reduce((s, t) => s + (parseFloat(t.Vol) || 0), 0);
    const sellVol  = g.sells.reduce((s, t) => s + (parseFloat(t.Vol) || 0), 0);
    const buyBrk   = g.buys.reduce((s, t) => s + calcBrk(t, nseRate, mcxMap), 0);
    const sellBrk  = g.sells.reduce((s, t) => s + calcBrk(t, nseRate, mcxMap), 0);
    const totalBrk = buyBrk + sellBrk;
    const gross    = sellVol - buyVol;
    const net      = gross - totalBrk;
    const noOf     = g.buys.length + g.sells.length;
    return { ...g, buyVol, sellVol, buyBrk, sellBrk, totalBrk, gross, net, noOf };
  });
}

// ─── PDF ──────────────────────────────────────────────────────────────────────
function generatePDF(report, tradeUsername, pdfTheme, dateFrom, dateTo) {
  const D = pdfTheme === "dark";
  const bg = D?"#0a0f1e":"#ffffff", cardBg=D?"#0f172a":"#f8faff", border=D?"#1e293b":"#e2e8f0";
  const txt=D?"#e2e8f0":"#1e293b", sub=D?"#94a3b8":"#64748b";
  const tblHead=D?"#111827":"#f1f5f9", tblTxt=D?"#94a3b8":"#475569", rowAlt=D?"#0f1f3d":"#f0f9ff";
  const green=D?"#4ade80":"#16a34a", red=D?"#f87171":"#dc2626", gold=D?"#fbbf24":"#d97706";
  const totalGross=report.reduce((s,r)=>s+r.gross,0);
  const totalBrk=report.reduce((s,r)=>s+r.totalBrk,0);
  const totalNet=report.reduce((s,r)=>s+r.net,0);
  const totalNoOf=report.reduce((s,r)=>s+r.noOf,0);
  const dateRangeText = dateFrom||dateTo
    ? `${dateFrom?new Date(dateFrom).toLocaleDateString("en-IN"):"Start"} → ${dateTo?new Date(dateTo).toLocaleDateString("en-IN"):"Today"}`
    : "All Dates";

  const scriptBlocks = report.map((g) => {
    const makeRows = (arr) => arr.map(t=>`<tr><td style="padding:8px 12px;color:${txt}">${t.Date}</td><td style="padding:8px 12px;color:${D?"#fde68a":"#92400e"}">${t.Qty}</td><td style="padding:8px 12px;color:${D?"#fde68a":"#92400e"}">₹${t.Price}</td><td style="padding:8px 12px;font-weight:600;color:${txt}">₹${fmt(parseFloat(t.Vol))}</td><td style="padding:8px 12px"><span style="background:${t.Type==="FORWARD"?"rgba(168,85,247,0.15)":"rgba(99,102,241,0.1)"};color:${t.Type==="FORWARD"?"#9333ea":"#6366f1"};padding:2px 7px;border-radius:4px;font-size:10px;font-weight:700">${t.Type}</span></td></tr>`).join("");
    return `<div style="margin-bottom:28px;border:1px solid ${border};border-radius:10px;overflow:hidden;background:${cardBg}"><div style="background:#1e3a8a;padding:10px 16px;display:flex;justify-content:space-between;align-items:center"><span style="color:white;font-weight:800;font-size:15px">${g.script}</span><span style="background:rgba(255,255,255,0.2);color:white;border-radius:4px;padding:2px 10px;font-size:11px;font-weight:700">${g.exchange}</span></div><div style="display:flex"><div style="flex:1;border-right:1px solid ${border}"><div style="background:rgba(22,163,74,0.12);padding:7px 14px;font-size:11px;font-weight:700;color:#16a34a">▲ BUY</div><table style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr style="background:${tblHead}"><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Date</th><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Qty</th><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Price</th><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Volume</th><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Type</th></tr></thead><tbody>${g.buys.length?makeRows(g.buys):`<tr><td colspan="5" style="padding:12px;text-align:center;color:${sub}">No buy trades</td></tr>`}</tbody><tfoot><tr style="background:rgba(22,163,74,0.1)"><td colspan="3" style="padding:8px 12px;color:#16a34a;font-weight:700">Total</td><td style="padding:8px 12px;color:#16a34a;font-weight:800">₹${fmt(g.buyVol)}</td><td></td></tr><tr style="background:rgba(234,179,8,0.06)"><td colspan="4" style="padding:7px 12px;color:${gold};font-size:11px">Buy Brokerage</td><td style="padding:7px 12px;color:${gold};font-weight:700">₹${fmt(g.buyBrk)}</td></tr></tfoot></table></div><div style="flex:1"><div style="background:rgba(220,38,38,0.12);padding:7px 14px;font-size:11px;font-weight:700;color:#dc2626">▼ SELL</div><table style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr style="background:${tblHead}"><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Date</th><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Qty</th><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Price</th><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Volume</th><th style="padding:7px 12px;text-align:left;color:${tblTxt};font-size:10px">Type</th></tr></thead><tbody>${g.sells.length?makeRows(g.sells):`<tr><td colspan="5" style="padding:12px;text-align:center;color:${sub}">No sell trades</td></tr>`}</tbody><tfoot><tr style="background:rgba(220,38,38,0.1)"><td colspan="3" style="padding:8px 12px;color:#dc2626;font-weight:700">Total</td><td style="padding:8px 12px;color:#dc2626;font-weight:800">₹${fmt(g.sellVol)}</td><td></td></tr><tr style="background:rgba(234,179,8,0.06)"><td colspan="4" style="padding:7px 12px;color:${gold};font-size:11px">Sell Brokerage</td><td style="padding:7px 12px;color:${gold};font-weight:700">₹${fmt(g.sellBrk)}</td></tr></tfoot></table></div></div><div style="display:flex;gap:20px;padding:10px 16px;background:${D?"rgba(0,0,0,0.3)":cardBg};border-top:1px solid ${border}"><span style="color:${sub};font-size:13px">Gross: <strong style="color:${txt}">₹${fmt(g.gross)}</strong></span><span style="color:${sub}">|</span><span style="color:${sub};font-size:13px">Brokerage: <strong style="color:${gold}">₹${fmt(g.totalBrk)}</strong></span><span style="color:${sub}">|</span><strong style="font-size:14px;color:${g.net>=0?green:red}">Net: ₹${fmt(g.net)} ${g.net>=0?"▲":"▼"}</strong></div></div>`;
  }).join("");

  const summaryRows = report.map((g,i)=>`<tr style="border-top:1px solid ${border};background:${i%2===0?"transparent":rowAlt}"><td style="padding:11px 14px"><span style="background:${g.exchange==="MCX"?"rgba(234,179,8,0.15)":"rgba(59,130,246,0.15)"};color:${g.exchange==="MCX"?gold:"#3b82f6"};border-radius:5px;padding:3px 10px;font-size:12px;font-weight:700">${g.exchange}</span></td><td style="padding:11px 14px;font-weight:800;color:${txt};font-size:14px">${g.script}</td><td style="padding:11px 14px;text-align:center;font-weight:700;color:${D?"#a5b4fc":"#6366f1"}">${g.noOf}</td><td style="padding:11px 14px;font-weight:700;color:${g.gross>=0?green:red}">₹${fmt(g.gross)}</td><td style="padding:11px 14px;font-weight:700;color:${gold}">₹${fmt(g.totalBrk)}</td><td style="padding:11px 14px;font-weight:800;font-size:14px;color:${g.net>=0?green:red}">₹${fmt(g.net)}</td></tr>`).join("");

  const html=`<!DOCTYPE html><html><head><meta charset="utf-8"/><title>Trade Report - ${tradeUsername||"Export"}</title><style>*{box-sizing:border-box;margin:0;padding:0}body{font-family:'Segoe UI',Arial,sans-serif;background:${bg};padding:36px;color:${txt}}@media print{body{padding:0}}</style></head><body><div style="max-width:1060px;margin:0 auto"><div style="background:linear-gradient(135deg,#1e3a8a,#2563eb);border-radius:14px;padding:30px 40px;text-align:center;margin-bottom:32px"><h1 style="color:white;font-size:28px;font-weight:800;margin-bottom:8px">Trade Summary Report</h1>${tradeUsername?`<div style="color:#bfdbfe;font-size:15px;margin-bottom:6px">Trader: <strong style="color:white;font-size:17px">${tradeUsername}</strong></div>`:""}<div style="display:inline-block;background:rgba(255,255,255,0.15);border-radius:8px;padding:6px 20px;margin:8px 0"><span style="color:#e0f2fe;font-size:13px;font-weight:600">📅 ${dateRangeText}</span></div><div style="color:#93c5fd;font-size:12px;margin-top:6px">Generated: ${new Date().toLocaleString("en-IN")} · Theme: ${pdfTheme.toUpperCase()}</div></div>${scriptBlocks}<div style="margin-top:36px;border:2px solid #1e3a8a;border-radius:12px;overflow:hidden"><div style="background:linear-gradient(90deg,#1e3a8a,#2563eb);padding:14px 20px;display:flex;justify-content:space-between;align-items:center"><span style="color:white;font-size:17px;font-weight:800">📊 Trade Summary</span><div style="display:flex;gap:16px;align-items:center">${dateFrom||dateTo?`<span style="color:#bfdbfe;font-size:12px;background:rgba(255,255,255,0.1);padding:4px 12px;border-radius:6px">📅 ${dateRangeText}</span>`:""}<span style="color:#bfdbfe;font-size:12px">Total: ${totalNoOf} trades</span></div></div><table style="width:100%;border-collapse:collapse;font-size:13px;background:${cardBg}"><thead><tr style="background:${tblHead}"><th style="padding:11px 14px;text-align:left;color:${tblTxt};font-size:11px;text-transform:uppercase">Exchange</th><th style="padding:11px 14px;text-align:left;color:${tblTxt};font-size:11px;text-transform:uppercase">Script</th><th style="padding:11px 14px;text-align:center;color:${tblTxt};font-size:11px;text-transform:uppercase">No. of Trades</th><th style="padding:11px 14px;text-align:left;color:${tblTxt};font-size:11px;text-transform:uppercase">Total Gross</th><th style="padding:11px 14px;text-align:left;color:${tblTxt};font-size:11px;text-transform:uppercase">Total Brk</th><th style="padding:11px 14px;text-align:left;color:${tblTxt};font-size:11px;text-transform:uppercase">Net P&L</th></tr></thead><tbody>${summaryRows}</tbody><tfoot><tr style="background:#1e3a8a;border-top:2px solid #2563eb"><td colspan="2" style="padding:13px 14px;color:white;font-weight:800;font-size:14px">GRAND TOTAL</td><td style="padding:13px 14px;text-align:center;color:#bfdbfe;font-weight:800">${totalNoOf}</td><td style="padding:13px 14px;font-weight:800;font-size:15px;color:${totalGross>=0?"#4ade80":"#f87171"}">₹${fmt(totalGross)}</td><td style="padding:13px 14px;font-weight:800;font-size:15px;color:#fbbf24">₹${fmt(totalBrk)}</td><td style="padding:13px 14px;font-weight:900;font-size:17px;color:${totalNet>=0?"#4ade80":"#f87171"}">₹${fmt(totalNet)}</td></tr></tfoot></table></div><div style="text-align:center;margin-top:20px;font-size:11px;color:${sub}">Trade System · ${new Date().toLocaleDateString("en-IN")}</div></div></body></html>`;
  const blob=new Blob([html],{type:"text/html"});
  const url=URL.createObjectURL(blob);
  const a=document.createElement("a");
  a.href=url;a.download=`trade_${tradeUsername||"report"}_${new Date().toISOString().slice(0,10)}.html`;
  a.click();URL.revokeObjectURL(url);
}

// ─── SPINNER ──────────────────────────────────────────────────────────────────
const Spinner = ({ size = 20, color = "#6366f1" }) => (
  <div style={{ width: size, height: size, border: `2px solid rgba(255,255,255,0.15)`, borderTopColor: color, borderRadius: "50%", animation: "spin 0.7s linear infinite", flexShrink: 0 }} />
);

// ─── MAIN APP ─────────────────────────────────────────────────────────────────
export default function App() {
  // ── Auth state ──
  const [currentUser, setCurrentUser] = useState(null);
  const [loginForm, setLoginForm]     = useState({ username: "", password: "" });
  const [loginErr, setLoginErr]       = useState("");
  const [loginLoading, setLoginLoading] = useState(false);

  // ── App state ──
  const [tab, setTab]                     = useState("Entry");
  const [trades, setTrades]               = useState([defaultRow()]);
  const [nseRate, setNseRate]             = useState(DEFAULT_NSE_RATE);
  const [mcxScripts, setMcxScripts]       = useState(DEFAULT_MCX_SCRIPTS);
  const [dateFrom, setDateFrom]           = useState("");
  const [dateTo, setDateTo]               = useState("");
  const [pdfTheme, setPdfTheme]           = useState("dark");
  const [tradeUsername, setTradeUsername] = useState("");
  const [excelPreview, setExcelPreview]   = useState(null);
  const [showPreview, setShowPreview]     = useState(false);
  const [saveStatus, setSaveStatus]       = useState(""); // "saving" | "saved" | "error"

  // ── User management (admin) ──
  const [users, setUsers]           = useState([]);
  const [usersLoading, setUsersLoading] = useState(false);
  const [newUser, setNewUser]       = useState({ username: "", password: "", role: "USER", name: "" });
  const [userErr, setUserErr]       = useState("");
  const [userLoading, setUserLoading] = useState(false);

  // ── Password modals ──
  const [showChangePwd, setShowChangePwd]   = useState(false);
  const [changePwdTarget, setChangePwdTarget] = useState(null);
  const [newPwd, setNewPwd]                 = useState("");
  const [confirmPwd, setConfirmPwd]         = useState("");
  const [pwdErr, setPwdErr]                 = useState("");
  const [pwdSuccess, setPwdSuccess]         = useState("");
  const [showSelfPwd, setShowSelfPwd]       = useState(false);
  const [selfOldPwd, setSelfOldPwd]         = useState("");
  const [selfNewPwd, setSelfNewPwd]         = useState("");
  const [selfConfirmPwd, setSelfConfirmPwd] = useState("");
  const [selfPwdErr, setSelfPwdErr]         = useState("");
  const [selfPwdSuccess, setSelfPwdSuccess] = useState("");

  // ── Data loading ──
  const [dataLoading, setDataLoading] = useState(false);

  const fileRef = useRef();
  const saveTimer = useRef(null);

  // ── Computed ──
  const mcxMap = useMemo(() => {
    const m = {};
    mcxScripts.forEach(s => { m[s.script.toUpperCase()] = s; });
    return m;
  }, [mcxScripts]);

  const filteredTrades = useMemo(() => {
    if (!dateFrom && !dateTo) return trades;
    return trades.filter(t => {
      if (!t.Date) return true;
      const p = t.Date.split("/");
      if (p.length !== 3) return true;
      const d = new Date(`${p[2]}-${p[1]}-${p[0]}`);
      if (isNaN(d)) return true;
      if (dateFrom && d < new Date(dateFrom)) return false;
      if (dateTo   && d > new Date(dateTo))   return false;
      return true;
    });
  }, [trades, dateFrom, dateTo]);

  const report     = useMemo(() => buildReport(filteredTrades, nseRate, mcxMap), [filteredTrades, nseRate, mcxMap]);
  const totalGross = report.reduce((s, r) => s + r.gross, 0);
  const totalBrk   = report.reduce((s, r) => s + r.totalBrk, 0);
  const totalNet   = report.reduce((s, r) => s + r.net, 0);

  // ── Load user data from Supabase after login ──
  const loadUserData = useCallback(async (user) => {
    setDataLoading(true);
    try {
      const { data, error } = await supabase
        .from("user_data")
        .select("*")
        .eq("username", user.username)
        .single();
      if (data && !error) {
        if (data.trades?.length)      setTrades(data.trades);
        if (data.nse_rate)            setNseRate(data.nse_rate);
        if (data.mcx_scripts?.length) setMcxScripts(data.mcx_scripts);
        if (data.trade_username)      setTradeUsername(data.trade_username);
      }
    } catch (e) { /* no data yet — that's fine */ }
    setDataLoading(false);
  }, []);

  // ── Auto-save trades to Supabase (debounced 2s) ──
  const triggerSave = useCallback(async (user, tradesData, nseRateData, mcxData, tradeUsernameData) => {
    if (!user) return;
    setSaveStatus("saving");
    try {
      const { error } = await supabase.from("user_data").upsert({
        username:       user.username,
        trades:         tradesData,
        nse_rate:       nseRateData,
        mcx_scripts:    mcxData,
        trade_username: tradeUsernameData,
        updated_at:     new Date().toISOString(),
      }, { onConflict: "username" });
      setSaveStatus(error ? "error" : "saved");
      setTimeout(() => setSaveStatus(""), 2500);
    } catch (e) {
      setSaveStatus("error");
      setTimeout(() => setSaveStatus(""), 2500);
    }
  }, []);

  // Debounced save whenever trades/settings change
  useEffect(() => {
    if (!currentUser) return;
    if (saveTimer.current) clearTimeout(saveTimer.current);
    saveTimer.current = setTimeout(() => {
      triggerSave(currentUser, trades, nseRate, mcxScripts, tradeUsername);
    }, 1500);
    return () => clearTimeout(saveTimer.current);
  }, [trades, nseRate, mcxScripts, tradeUsername, currentUser, triggerSave]);

  // ── LOGIN ──
  const handleLogin = async () => {
    setLoginErr("");
    const uname = loginForm.username.trim().toLowerCase();
    const pwd   = loginForm.password.trim();
    if (!uname || !pwd) { setLoginErr("Please enter username and password"); return; }
    setLoginLoading(true);
    try {
      const { data, error } = await supabase
        .from("users")
        .select("*")
        .ilike("username", uname)
        .eq("password", pwd)
        .single();
      if (error || !data) {
        setLoginErr("Invalid username or password.");
        setLoginLoading(false);
        return;
      }
      if (data.active === false) {
        setLoginErr("Your account is inactive. Contact admin.");
        setLoginLoading(false);
        return;
      }
      setCurrentUser(data);
      setTradeUsername(data.name || data.username);
      await loadUserData(data);
    } catch (e) {
      setLoginErr("Connection error. Check Supabase config.");
    }
    setLoginLoading(false);
  };

  // ── LOAD USERS (admin) ──
  const loadUsers = useCallback(async () => {
    setUsersLoading(true);
    const { data } = await supabase.from("users").select("*").order("created_at");
    if (data) setUsers(data);
    setUsersLoading(false);
  }, []);

  useEffect(() => {
    if (currentUser?.role === "ADMIN" && tab === "Users") loadUsers();
  }, [currentUser, tab, loadUsers]);

  // ── CREATE USER ──
  const createUser = async () => {
    setUserErr("");
    if (!newUser.username || !newUser.password) { setUserErr("Username and password required"); return; }
    if (newUser.password.length < 4) { setUserErr("Password min 4 characters"); return; }
    setUserLoading(true);
    const { error } = await supabase.from("users").insert({
      username: newUser.username.trim().toLowerCase(),
      password: newUser.password.trim(),
      name:     newUser.name.trim(),
      role:     newUser.role,
      active:   true,
    });
    if (error) {
      setUserErr(error.code === "23505" ? "Username already exists" : error.message);
    } else {
      setNewUser({ username: "", password: "", role: "USER", name: "" });
      await loadUsers();
    }
    setUserLoading(false);
  };

  // ── DELETE USER ──
  const deleteUser = async (id) => {
    if (id === currentUser.id) return;
    await supabase.from("users").delete().eq("id", id);
    await loadUsers();
  };

  // ── TOGGLE ACTIVE ──
  const toggleActive = async (user) => {
    if (user.id === currentUser.id) return;
    await supabase.from("users").update({ active: user.active === false ? true : false }).eq("id", user.id);
    await loadUsers();
  };

  // ── ADMIN CHANGE PASSWORD ──
  const openChangePwd = (user) => {
    setChangePwdTarget(user);
    setNewPwd(""); setConfirmPwd(""); setPwdErr(""); setPwdSuccess("");
    setShowChangePwd(true);
  };
  const submitChangePwd = async () => {
    if (!newPwd) { setPwdErr("Enter new password"); return; }
    if (newPwd.length < 4) { setPwdErr("Min 4 characters"); return; }
    if (newPwd !== confirmPwd) { setPwdErr("Passwords don't match"); return; }
    const { error } = await supabase.from("users").update({ password: newPwd }).eq("id", changePwdTarget.id);
    if (error) { setPwdErr(error.message); return; }
    setPwdSuccess(`Password updated for @${changePwdTarget.username} ✓`);
    setTimeout(() => { setShowChangePwd(false); setPwdSuccess(""); }, 1500);
    await loadUsers();
  };

  // ── SELF CHANGE PASSWORD ──
  const submitSelfPwd = async () => {
    if (!selfOldPwd || !selfNewPwd || !selfConfirmPwd) { setSelfPwdErr("All fields required"); return; }
    if (currentUser.password !== selfOldPwd) { setSelfPwdErr("Current password incorrect"); return; }
    if (selfNewPwd.length < 4) { setSelfPwdErr("Min 4 characters"); return; }
    if (selfNewPwd !== selfConfirmPwd) { setSelfPwdErr("Passwords don't match"); return; }
    const { error } = await supabase.from("users").update({ password: selfNewPwd }).eq("id", currentUser.id);
    if (error) { setSelfPwdErr(error.message); return; }
    setCurrentUser({ ...currentUser, password: selfNewPwd });
    setSelfPwdSuccess("Password changed ✓");
    setTimeout(() => { setShowSelfPwd(false); setSelfPwdSuccess(""); setSelfOldPwd(""); setSelfNewPwd(""); setSelfConfirmPwd(""); }, 1500);
  };

  // ── TRADES ──
  const updateTrade = (id, field, val) => {
    setTrades(prev => prev.map(r => {
      if (r.id !== id) return r;
      const up = { ...r, [field]: val };
      if (field === "Qty" || field === "Price") {
        const q = field === "Qty"   ? parseFloat(val) : parseFloat(r.Qty);
        const p = field === "Price" ? parseFloat(val) : parseFloat(r.Price);
        up.Vol = !isNaN(q) && !isNaN(p) ? (q * p).toFixed(2) : "";
      }
      return up;
    }));
  };
  const addTrade    = () => setTrades(p => [...p, defaultRow()]);
  const removeTrade = (id) => setTrades(p => p.filter(r => r.id !== id));

  // ── MCX ──
  const updateMcx = (i, f, v) => setMcxScripts(p => p.map((s, idx) => idx === i ? { ...s, [f]: v } : s));
  const addMcx    = () => setMcxScripts(p => [...p, { script: "", lotQty: 1, rate: 0 }]);
  const removeMcx = (i) => setMcxScripts(p => p.filter((_, idx) => idx !== i));

  // ── EXCEL ──
  const handleExcelFile = (e) => {
    const file = e.target.files[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      const wb = XLSX.read(ev.target.result, { type: "binary" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(ws, { defval: "" });
      const mapped = data.map(row => {
        const R = Object.fromEntries(Object.entries(row).map(([k, v]) => [k.trim().toUpperCase(), String(v).trim()]));
        const qty = R["QTY"]||R["QUANTITY"]||"", price = R["PRICE"]||R["RATE"]||"";
        const vol = parseFloat(qty)&&parseFloat(price)?(parseFloat(qty)*parseFloat(price)).toFixed(2):"";
        return { id: uid(), Date: R["DATE"]||"", Action: (R["ACTION"]||R["BUY/SELL"]||"BUY").toUpperCase(), Qty: qty, Price: price, Vol: vol, Script: (R["SCRIPT"]||R["SYMBOL"]||"").toUpperCase().replace(/[^A-Z0-9]/g,""), Type: (R["TYPE"]||"NORMAL").toUpperCase(), Exchange: (R["EXCHANGE"]||"NSE").toUpperCase() };
      });
      setExcelPreview(mapped); setShowPreview(true);
    };
    reader.readAsBinaryString(file); e.target.value = "";
  };
  const confirmImport = () => {
    setTrades(p => [...p.filter(r => r.Script || r.Date), ...excelPreview]);
    setShowPreview(false); setExcelPreview(null);
  };

  // ── STYLES ──
  const inp = { background:"rgba(255,255,255,0.07)", border:"1px solid rgba(255,255,255,0.12)", borderRadius:5, color:"white", padding:"6px 7px", fontSize:12, width:"100%", fontFamily:"inherit", transition:"border-color 0.2s" };
  const sel = (bg) => ({ ...inp, background:bg, cursor:"pointer", fontWeight:700, textAlign:"center", padding:"6px 4px" });
  const inpLg = { ...inp, fontSize:13, padding:"10px 12px", borderRadius:7 };

  // ══════════════════════════════════════════════
  // LOADING SCREEN
  // ══════════════════════════════════════════════
  if (dataLoading) return (
    <div style={{ minHeight:"100vh", background:"#070d1a", display:"flex", flexDirection:"column", alignItems:"center", justifyContent:"center", gap:16, fontFamily:"'Segoe UI',system-ui,sans-serif" }}>
      <style>{`@keyframes spin{to{transform:rotate(360deg)}}`}</style>
      <Spinner size={40} />
      <div style={{ color:"#64748b", fontSize:14 }}>Loading your data...</div>
    </div>
  );

  // ══════════════════════════════════════════════
  // LOGIN
  // ══════════════════════════════════════════════
  if (!currentUser) return (
    <div style={{ minHeight:"100vh", background:"linear-gradient(135deg,#070d1a,#0f1f3d,#070d1a)", display:"flex", alignItems:"center", justifyContent:"center", fontFamily:"'Segoe UI',system-ui,sans-serif", padding:16 }}>
      <style>{`
        @keyframes spin{to{transform:rotate(360deg)}}
        input::placeholder{color:rgba(255,255,255,0.25)}
        input:focus{outline:none;border-color:#6366f1!important;box-shadow:0 0 0 2px rgba(99,102,241,0.25)}
      `}</style>
      <div style={{ background:"rgba(255,255,255,0.04)", border:"1px solid rgba(99,102,241,0.3)", borderRadius:20, padding:"48px 36px", width:"100%", maxWidth:420, textAlign:"center" }}>
        <div style={{ width:64, height:64, background:"linear-gradient(135deg,#4f46e5,#7c3aed)", borderRadius:18, display:"flex", alignItems:"center", justifyContent:"center", fontSize:32, margin:"0 auto 20px" }}>📈</div>
        <h1 style={{ color:"white", fontSize:26, fontWeight:800, marginBottom:6 }}>Trade System</h1>
        <p style={{ color:"#64748b", fontSize:13, marginBottom:32 }}>Sign in to your account</p>
        {[
          { label:"Username", field:"username", ph:"Enter username", type:"text" },
          { label:"Password", field:"password", ph:"Enter password", type:"password" },
        ].map(({ label, field, ph, type }) => (
          <div key={field} style={{ textAlign:"left", marginBottom:16 }}>
            <label style={{ color:"#94a3b8", fontSize:11, fontWeight:700, display:"block", marginBottom:6, textTransform:"uppercase", letterSpacing:1 }}>{label}</label>
            <input type={type} placeholder={ph} value={loginForm[field]}
              onChange={e => setLoginForm(p => ({ ...p, [field]: e.target.value }))}
              onKeyDown={e => e.key==="Enter" && handleLogin()}
              style={{ ...inpLg, fontSize:14 }} />
          </div>
        ))}
        {loginErr && <div style={{ color:"#f87171", fontSize:13, marginBottom:12, padding:"10px 14px", background:"rgba(220,38,38,0.1)", borderRadius:8, border:"1px solid rgba(220,38,38,0.25)", textAlign:"left" }}>⚠ {loginErr}</div>}
        <button onClick={handleLogin} disabled={loginLoading}
          style={{ marginTop:8, width:"100%", background:"linear-gradient(135deg,#4f46e5,#7c3aed)", border:"none", borderRadius:10, color:"white", padding:"14px", fontSize:15, fontWeight:700, cursor:loginLoading?"wait":"pointer", display:"flex", alignItems:"center", justifyContent:"center", gap:10 }}>
          {loginLoading ? <><Spinner size={18} color="white"/><span>Signing in...</span></> : "Sign In →"}
        </button>
      </div>
    </div>
  );

  const TABS = currentUser.role === "ADMIN"
    ? ["Entry","Settings","Report","Users"]
    : ["Entry","Settings","Report"];

  // ══════════════════════════════════════════════
  // MAIN APP
  // ══════════════════════════════════════════════
  return (
    <div style={{ minHeight:"100vh", background:"#070d1a", fontFamily:"'Segoe UI',system-ui,sans-serif", color:"white" }}>
      <style>{`
        *{box-sizing:border-box}
        @keyframes spin{to{transform:rotate(360deg)}}
        @keyframes fi{from{opacity:0;transform:translateY(-4px)}to{opacity:1;transform:translateY(0)}}
        @keyframes mo{from{opacity:0;transform:scale(0.96)}to{opacity:1;transform:scale(1)}}
        input::placeholder{color:rgba(255,255,255,0.2)}
        input:focus,select:focus{outline:none;border-color:#6366f1!important;box-shadow:0 0 0 2px rgba(99,102,241,0.2)}
        select option{background:#1e293b;color:white}
        .tb:hover{background:rgba(255,255,255,0.07)!important}
        .ta{background:rgba(99,102,241,0.2)!important;border-bottom:2px solid #6366f1!important;color:white!important}
        .dl:hover{background:rgba(220,38,38,0.3)!important}
        .ab:hover{background:#4338ca!important}
        .eb:hover{background:#0284c7!important}
        .xb:hover{background:rgba(22,163,74,0.25)!important}
        .fi{animation:fi 0.2s ease}
        .mo{animation:mo 0.2s ease}
        ::-webkit-scrollbar{width:4px;height:4px}
        ::-webkit-scrollbar-thumb{background:#1e293b;border-radius:2px}
        .entry-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;width:100%;}
        .entry-head,.entry-grid{display:grid;grid-template-columns:100px 68px 68px 80px 115px 140px 98px 76px 30px;gap:5px;align-items:center;min-width:800px;}
        .entry-head{padding:9px 12px;}
        .entry-grid{padding:5px 12px;}
        @media(max-width:900px){
          .tab-bar{overflow-x:auto;-webkit-overflow-scrolling:touch;}
          .tab-bar button{white-space:nowrap;padding:11px 13px!important;font-size:12px!important;}
          .main-pad{padding:14px 10px!important;}
          .report-controls{flex-wrap:wrap!important;gap:8px!important;}
        }
      `}</style>

      {/* HEADER */}
      <div style={{ background:"linear-gradient(135deg,#0f172a,#1e1b4b)", borderBottom:"1px solid rgba(99,102,241,0.2)", padding:"12px 16px" }}>
        <div style={{ maxWidth:1300, margin:"0 auto", display:"flex", justifyContent:"space-between", alignItems:"center", flexWrap:"wrap", gap:10 }}>
          <div style={{ display:"flex", alignItems:"center", gap:12 }}>
            <div style={{ width:40, height:40, background:"linear-gradient(135deg,#4f46e5,#7c3aed)", borderRadius:11, display:"flex", alignItems:"center", justifyContent:"center", fontSize:22 }}>📈</div>
            <div>
              <div style={{ fontSize:10, color:"#6366f1", fontWeight:700, letterSpacing:3, textTransform:"uppercase" }}>TRADE ENGINE</div>
              <div style={{ fontSize:18, fontWeight:800 }}>Trade Summary System</div>
            </div>
          </div>
          <div style={{ display:"flex", gap:8, alignItems:"center", flexWrap:"wrap" }}>
            {/* Save status indicator */}
            {saveStatus && (
              <div style={{ display:"flex", alignItems:"center", gap:6, background:saveStatus==="saved"?"rgba(22,163,74,0.1)":saveStatus==="error"?"rgba(220,38,38,0.1)":"rgba(99,102,241,0.1)", border:`1px solid ${saveStatus==="saved"?"rgba(22,163,74,0.25)":saveStatus==="error"?"rgba(220,38,38,0.25)":"rgba(99,102,241,0.25)"}`, borderRadius:7, padding:"5px 12px", fontSize:12 }}>
                {saveStatus==="saving" ? <><Spinner size={12}/><span style={{color:"#a5b4fc"}}>Saving...</span></> : saveStatus==="saved" ? <span style={{color:"#4ade80"}}>✓ Saved</span> : <span style={{color:"#f87171"}}>⚠ Save failed</span>}
              </div>
            )}
            {[
              {l:"Gross",v:totalGross},{l:"Brokerage",v:totalBrk,fc:"#fbbf24"},{l:"Net P&L",v:totalNet},
            ].map(c=>(
              <div key={c.l} style={{ background:"rgba(255,255,255,0.05)", border:"1px solid rgba(255,255,255,0.08)", borderRadius:8, padding:"6px 12px", textAlign:"center" }}>
                <div style={{ fontSize:9, color:"#64748b", textTransform:"uppercase", letterSpacing:1 }}>{c.l}</div>
                <div style={{ fontSize:13, fontWeight:800, color:c.fc||(c.v>=0?"#4ade80":"#f87171") }}>₹{fmt(c.v)}</div>
              </div>
            ))}
            {/* User info */}
            <div style={{ background:"rgba(255,255,255,0.05)", border:"1px solid rgba(255,255,255,0.08)", borderRadius:8, padding:"6px 10px", display:"flex", alignItems:"center", gap:8 }}>
              <div style={{ width:30, height:30, background:`linear-gradient(135deg,${currentUser.role==="ADMIN"?"#7c3aed,#4f46e5":"#0369a1,#0284c7"})`, borderRadius:7, display:"flex", alignItems:"center", justifyContent:"center", fontSize:16 }}>
                {currentUser.role==="ADMIN"?"👑":"👤"}
              </div>
              <div>
                <div style={{ fontSize:12, fontWeight:700 }}>{currentUser.name||currentUser.username}</div>
                <div style={{ fontSize:9, color:currentUser.role==="ADMIN"?"#a78bfa":"#60a5fa", textTransform:"uppercase", letterSpacing:1 }}>{currentUser.role}</div>
              </div>
              <button onClick={()=>{setShowSelfPwd(true);setSelfOldPwd("");setSelfNewPwd("");setSelfConfirmPwd("");setSelfPwdErr("");setSelfPwdSuccess("");}}
                style={{ background:"rgba(99,102,241,0.15)", border:"1px solid rgba(99,102,241,0.25)", borderRadius:5, color:"#a5b4fc", padding:"3px 8px", fontSize:10, cursor:"pointer" }}>
                🔑 Pwd
              </button>
              <button onClick={()=>setCurrentUser(null)} style={{ background:"rgba(220,38,38,0.1)", border:"1px solid rgba(220,38,38,0.2)", borderRadius:5, color:"#f87171", padding:"3px 8px", fontSize:10, cursor:"pointer" }}>
                Logout
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* TABS */}
      <div className="tab-bar" style={{ background:"#0c1528", borderBottom:"1px solid rgba(255,255,255,0.05)", display:"flex", padding:"0 16px" }}>
        {TABS.map(t=>(
          <button key={t} className={`tb ${tab===t?"ta":""}`} onClick={()=>setTab(t)}
            style={{ background:"transparent", border:"none", borderBottom:"2px solid transparent", color:tab===t?"white":"#64748b", padding:"13px 18px", fontSize:13, fontWeight:600, cursor:"pointer", transition:"all 0.2s" }}>
            {t==="Entry"?"📋 Entry":t==="Settings"?"⚙️ Settings":t==="Report"?"📊 Report":"👥 Users"}
          </button>
        ))}
      </div>

      <div className="main-pad" style={{ maxWidth:1300, margin:"0 auto", padding:"20px 14px" }}>

        {/* ════════ ENTRY TAB ════════ */}
        {tab==="Entry" && (
          <div>
            <div style={{ display:"flex", gap:10, marginBottom:12, alignItems:"center", flexWrap:"wrap" }}>
              <div style={{ display:"flex", alignItems:"center", gap:8, background:"rgba(251,191,36,0.06)", border:"1px solid rgba(251,191,36,0.2)", borderRadius:10, padding:"9px 14px", flex:1, minWidth:220 }}>
                <span style={{ fontSize:16 }}>👤</span>
                <span style={{ fontSize:11, color:"#94a3b8", fontWeight:700, whiteSpace:"nowrap" }}>Trader:</span>
                <input type="text" placeholder="Trader / client name" value={tradeUsername}
                  onChange={e=>setTradeUsername(e.target.value)}
                  style={{ ...inp, border:"none", background:"transparent", fontSize:14, fontWeight:700, color:"#fbbf24", flex:1, padding:0 }} />
              </div>
              <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleExcelFile} style={{ display:"none" }} />
              <button className="xb" onClick={()=>fileRef.current.click()}
                style={{ background:"rgba(22,163,74,0.12)", border:"1px solid rgba(22,163,74,0.28)", borderRadius:10, color:"#4ade80", padding:"10px 16px", fontSize:13, fontWeight:700, cursor:"pointer", transition:"all 0.2s", whiteSpace:"nowrap" }}>
                📤 Import Excel
              </button>
            </div>

            <div style={{ background:"rgba(255,255,255,0.02)", border:"1px solid rgba(255,255,255,0.07)", borderRadius:14, overflow:"hidden" }}>
              <div className="entry-wrap">
                <div className="entry-head" style={{ background:"rgba(99,102,241,0.15)", borderBottom:"1px solid rgba(99,102,241,0.2)" }}>
                  {["Date","Action","Qty","Price ₹","Vol (Auto)","Script","Type","Exch",""].map(h=>(
                    <div key={h} style={{ color:"#a5b4fc", fontSize:10, fontWeight:700, textTransform:"uppercase", letterSpacing:0.5, whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}>{h}</div>
                  ))}
                </div>
                {trades.map(row=>(
                  <div key={row.id} className="entry-grid fi" style={{ borderBottom:"1px solid rgba(255,255,255,0.04)" }}>
                    <input type="text" placeholder="DD/MM/YYYY" value={row.Date} onChange={e=>updateTrade(row.id,"Date",e.target.value)} style={inp}/>
                    <select value={row.Action} onChange={e=>updateTrade(row.id,"Action",e.target.value)} style={sel(row.Action==="BUY"?"rgba(22,163,74,0.3)":"rgba(220,38,38,0.3)")}>
                      <option>BUY</option><option>SELL</option>
                    </select>
                    <input type="number" placeholder="0" value={row.Qty} onChange={e=>updateTrade(row.id,"Qty",e.target.value)} style={{...inp,color:"#fde68a"}}/>
                    <input type="number" placeholder="0.00" step="0.01" value={row.Price} onChange={e=>updateTrade(row.id,"Price",e.target.value)} style={{...inp,color:"#fde68a"}}/>
                    <div style={{ background:"rgba(99,102,241,0.1)", border:"1px solid rgba(99,102,241,0.2)", borderRadius:5, padding:"6px 7px", fontSize:11, color:"#a5b4fc", fontWeight:700, minHeight:32, display:"flex", alignItems:"center", overflow:"hidden" }}>
                      {row.Vol?`₹ ${Number(row.Vol).toLocaleString("en-IN")}`:<span style={{color:"rgba(148,163,184,0.3)",fontWeight:400}}>Qty×Price</span>}
                    </div>
                    <input type="text" placeholder="e.g. GOLD" value={row.Script} onChange={e=>updateTrade(row.id,"Script",e.target.value.toUpperCase().replace(/[^A-Z0-9]/g,""))} style={{...inp,color:"#fbbf24",fontWeight:700}}/>
                    <select value={row.Type} onChange={e=>updateTrade(row.id,"Type",e.target.value)} style={sel(row.Type==="FORWARD"?"rgba(168,85,247,0.25)":"rgba(255,255,255,0.06)")}>
                      <option>NORMAL</option><option>FORWARD</option>
                    </select>
                    <select value={row.Exchange} onChange={e=>updateTrade(row.id,"Exchange",e.target.value)} style={sel(row.Exchange==="MCX"?"rgba(234,179,8,0.25)":"rgba(59,130,246,0.25)")}>
                      <option>NSE</option><option>MCX</option>
                    </select>
                    <div style={{ display:"flex", alignItems:"center", justifyContent:"center" }}>
                      <button className="dl" onClick={()=>removeTrade(row.id)} disabled={trades.length===1}
                        style={{ background:"rgba(220,38,38,0.08)", border:"1px solid rgba(220,38,38,0.2)", borderRadius:6, color:"#f87171", width:28, height:28, fontSize:12, cursor:trades.length===1?"not-allowed":"pointer", opacity:trades.length===1?0.3:1, display:"flex", alignItems:"center", justifyContent:"center" }}>✕</button>
                    </div>
                  </div>
                ))}
              </div>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"12px 14px", background:"rgba(0,0,0,0.25)", borderTop:"1px solid rgba(255,255,255,0.04)", flexWrap:"wrap", gap:8 }}>
                <div style={{ display:"flex", gap:8, alignItems:"center" }}>
                  <button className="ab" onClick={addTrade} style={{ background:"#4f46e5", border:"none", borderRadius:8, color:"white", padding:"9px 16px", fontSize:13, fontWeight:700, cursor:"pointer", transition:"all 0.2s" }}>+ Add Row</button>
                  <span style={{ color:"#475569", fontSize:12 }}>{trades.length} trades</span>
                </div>
                <div style={{ display:"flex", gap:8, flexWrap:"wrap" }}>
                  <button onClick={()=>setTab("Report")} style={{ background:"rgba(99,102,241,0.15)", border:"1px solid rgba(99,102,241,0.3)", borderRadius:8, color:"#a5b4fc", padding:"9px 14px", fontSize:13, fontWeight:600, cursor:"pointer" }}>View Report →</button>
                  <button className="eb" onClick={()=>generatePDF(report,tradeUsername,pdfTheme,dateFrom,dateTo)} style={{ background:"#0369a1", border:"none", borderRadius:8, color:"white", padding:"9px 16px", fontSize:13, fontWeight:700, cursor:"pointer", transition:"all 0.2s" }}>⬇ Export PDF</button>
                </div>
              </div>
            </div>
            <div style={{ marginTop:10, background:"rgba(22,163,74,0.04)", border:"1px solid rgba(22,163,74,0.12)", borderRadius:8, padding:"10px 14px", fontSize:12, color:"#64748b" }}>
              <span style={{ color:"#4ade80", fontWeight:700 }}>📤 Excel: </span>
              <code style={{ color:"#fde68a", background:"rgba(255,255,255,0.05)", padding:"1px 6px", borderRadius:3 }}>Date | Action | Qty | Price | Script | Type | Exchange</code>
              <span> — Vol auto-calculated · </span>
              <span style={{ color:"#4ade80" }}>✓ Auto-saved to cloud</span>
            </div>
          </div>
        )}

        {/* ════════ SETTINGS TAB ════════ */}
        {tab==="Settings" && (
          <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(280px,1fr))", gap:20 }}>
            <div style={{ background:"rgba(59,130,246,0.05)", border:"1px solid rgba(59,130,246,0.2)", borderRadius:14, padding:24 }}>
              <div style={{ fontSize:11, color:"#60a5fa", fontWeight:700, letterSpacing:2, textTransform:"uppercase", marginBottom:16 }}>🔵 NSE Brokerage</div>
              <label style={{ fontSize:12, color:"#94a3b8", display:"block", marginBottom:6 }}>Rate per Crore (₹)</label>
              <input type="number" value={nseRate} onChange={e=>setNseRate(parseFloat(e.target.value)||0)} style={{...inpLg,color:"#60a5fa",fontWeight:700}}/>
              <div style={{ marginTop:14, background:"rgba(59,130,246,0.07)", border:"1px solid rgba(59,130,246,0.12)", borderRadius:8, padding:12, fontSize:12, color:"#94a3b8" }}>
                <code style={{ color:"#7dd3fc" }}>Brk = Vol × (Rate ÷ 1,00,00,000)</code>
                <div style={{ marginTop:6, color:"#64748b" }}>₹5,00,000 @ 3000 = <strong style={{color:"#4ade80"}}>₹150</strong></div>
              </div>
            </div>
            <div style={{ background:"rgba(234,179,8,0.04)", border:"1px solid rgba(234,179,8,0.2)", borderRadius:14, padding:24 }}>
              <div style={{ fontSize:11, color:"#fbbf24", fontWeight:700, letterSpacing:2, textTransform:"uppercase", marginBottom:16 }}>🟡 MCX Scripts</div>
              <div style={{ display:"grid", gridTemplateColumns:"1.5fr 1fr 1fr 34px", gap:8, marginBottom:8 }}>
                {["Script","Lot Qty","Rate/Lot ₹",""].map(h=><div key={h} style={{ fontSize:10, color:"#fbbf24", fontWeight:700, textTransform:"uppercase" }}>{h}</div>)}
              </div>
              {mcxScripts.map((s,i)=>(
                <div key={i} style={{ display:"grid", gridTemplateColumns:"1.5fr 1fr 1fr 34px", gap:8, marginBottom:7 }}>
                  <input type="text" value={s.script} onChange={e=>updateMcx(i,"script",e.target.value.toUpperCase())} style={{...inp,color:"#fbbf24",fontWeight:700}} placeholder="SYMBOL"/>
                  <input type="number" value={s.lotQty} onChange={e=>updateMcx(i,"lotQty",parseFloat(e.target.value)||1)} style={inp}/>
                  <input type="number" value={s.rate} onChange={e=>updateMcx(i,"rate",parseFloat(e.target.value)||0)} style={{...inp,color:"#4ade80"}}/>
                  <button className="dl" onClick={()=>removeMcx(i)} style={{ background:"rgba(220,38,38,0.08)", border:"1px solid rgba(220,38,38,0.2)", borderRadius:6, color:"#f87171", width:30, height:30, cursor:"pointer", display:"flex", alignItems:"center", justifyContent:"center" }}>✕</button>
                </div>
              ))}
              <button onClick={addMcx} style={{ marginTop:8, background:"rgba(234,179,8,0.08)", border:"1px dashed rgba(234,179,8,0.3)", borderRadius:8, color:"#fbbf24", padding:"8px 16px", fontSize:12, fontWeight:600, cursor:"pointer", width:"100%" }}>+ Add MCX Script</button>
            </div>
          </div>
        )}

        {/* ════════ REPORT TAB ════════ */}
        {tab==="Report" && (
          <div>
            <div className="report-controls" style={{ display:"flex", gap:10, marginBottom:16, alignItems:"center", flexWrap:"wrap", background:"rgba(255,255,255,0.02)", border:"1px solid rgba(255,255,255,0.07)", borderRadius:12, padding:"12px 16px" }}>
              <span style={{ fontSize:12, color:"#94a3b8", fontWeight:700 }}>📅 Date Filter:</span>
              <div style={{ display:"flex", alignItems:"center", gap:6 }}>
                <span style={{ fontSize:11, color:"#64748b", fontWeight:600 }}>FROM</span>
                <input type="date" value={dateFrom} onChange={e=>setDateFrom(e.target.value)} style={{...inp,width:"auto",color:"#a5b4fc",fontSize:12}}/>
              </div>
              <div style={{ display:"flex", alignItems:"center", gap:6 }}>
                <span style={{ fontSize:11, color:"#64748b", fontWeight:600 }}>TO</span>
                <input type="date" value={dateTo} onChange={e=>setDateTo(e.target.value)} style={{...inp,width:"auto",color:"#a5b4fc",fontSize:12}}/>
              </div>
              {(dateFrom||dateTo)&&<button onClick={()=>{setDateFrom("");setDateTo("");}} style={{ background:"rgba(220,38,38,0.1)", border:"1px solid rgba(220,38,38,0.2)", borderRadius:6, color:"#f87171", padding:"6px 12px", fontSize:12, cursor:"pointer" }}>✕ Clear</button>}
              <div style={{ marginLeft:"auto", display:"flex", gap:8, alignItems:"center", flexWrap:"wrap" }}>
                <div style={{ display:"flex", alignItems:"center", gap:8, background:"rgba(255,255,255,0.04)", border:"1px solid rgba(255,255,255,0.08)", borderRadius:8, padding:"6px 12px" }}>
                  <span style={{ fontSize:11, color:"#64748b", fontWeight:600 }}>PDF:</span>
                  <button onClick={()=>setPdfTheme(p=>p==="dark"?"light":"dark")}
                    style={{ background:pdfTheme==="dark"?"#0f172a":"#f0f4f8", border:`2px solid ${pdfTheme==="dark"?"#6366f1":"#2563eb"}`, borderRadius:20, padding:"4px 14px", fontSize:12, fontWeight:700, cursor:"pointer", color:pdfTheme==="dark"?"white":"#1e293b", transition:"all 0.2s", minWidth:85 }}>
                    {pdfTheme==="dark"?"🌑 Dark":"☀️ Light"}
                  </button>
                </div>
                <button className="eb" onClick={()=>generatePDF(report,tradeUsername,pdfTheme,dateFrom,dateTo)} style={{ background:"#0369a1", border:"none", borderRadius:8, color:"white", padding:"10px 18px", fontSize:13, fontWeight:700, cursor:"pointer", transition:"all 0.2s" }}>⬇ Export PDF</button>
              </div>
            </div>

            {report.length===0 ? (
              <div style={{ textAlign:"center", padding:60, color:"#475569", border:"1px solid rgba(255,255,255,0.05)", borderRadius:14 }}>No trades for selected date range.</div>
            ) : (
              <>
                {report.map(g=>(
                  <div key={g.script} style={{ marginBottom:18, background:"rgba(255,255,255,0.02)", border:"1px solid rgba(255,255,255,0.07)", borderRadius:14, overflow:"hidden" }}>
                    <div style={{ background:"linear-gradient(90deg,rgba(30,58,138,0.9),rgba(37,99,235,0.4))", padding:"11px 16px", display:"flex", justifyContent:"space-between", alignItems:"center", flexWrap:"wrap", gap:8 }}>
                      <div style={{ display:"flex", alignItems:"center", gap:10 }}>
                        <span style={{ fontSize:15, fontWeight:800 }}>{g.script}</span>
                        <span style={{ background:g.exchange==="MCX"?"rgba(234,179,8,0.3)":"rgba(59,130,246,0.3)", border:`1px solid ${g.exchange==="MCX"?"rgba(234,179,8,0.4)":"rgba(59,130,246,0.4)"}`, borderRadius:5, padding:"2px 10px", fontSize:11, fontWeight:700, color:g.exchange==="MCX"?"#fbbf24":"#60a5fa" }}>{g.exchange}</span>
                        <span style={{ fontSize:11, color:"#64748b" }}>{g.noOf} trades</span>
                      </div>
                      <div style={{ fontSize:14, fontWeight:800, color:g.net>=0?"#4ade80":"#f87171" }}>Net: ₹{fmt(g.net)}</div>
                    </div>
                    <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(280px,1fr))" }}>
                      {[
                        {side:"BUY",rows:g.buys,vol:g.buyVol,brk:g.buyBrk,c:"#4ade80",bg:"rgba(22,163,74,0.08)",lbl:"▲ BUY"},
                        {side:"SELL",rows:g.sells,vol:g.sellVol,brk:g.sellBrk,c:"#f87171",bg:"rgba(220,38,38,0.08)",lbl:"▼ SELL"},
                      ].map(({side,rows,vol,brk,c,bg,lbl})=>(
                        <div key={side} style={{ borderRight:side==="BUY"?"1px solid rgba(255,255,255,0.05)":"none" }}>
                          <div style={{ background:bg, padding:"7px 14px", fontSize:11, fontWeight:700, color:c }}>{lbl}</div>
                          <div style={{ overflowX:"auto" }}>
                            <table style={{ width:"100%", borderCollapse:"collapse", fontSize:12, minWidth:280 }}>
                              <thead><tr style={{ background:"rgba(0,0,0,0.2)" }}>
                                {["Date","Qty","Price","Volume","Type"].map(h=><th key={h} style={{ padding:"7px 10px", textAlign:"left", color:"#64748b", fontWeight:600, fontSize:11 }}>{h}</th>)}
                              </tr></thead>
                              <tbody>
                                {rows.length===0?<tr><td colSpan={5} style={{ padding:"12px", color:"#334155", textAlign:"center" }}>No {side.toLowerCase()} trades</td></tr>
                                :rows.map(t=>(
                                  <tr key={t.id} style={{ borderTop:"1px solid rgba(255,255,255,0.04)" }}>
                                    <td style={{ padding:"8px 10px", color:"#cbd5e1", whiteSpace:"nowrap" }}>{t.Date}</td>
                                    <td style={{ padding:"8px 10px", color:"#fde68a" }}>{t.Qty}</td>
                                    <td style={{ padding:"8px 10px", color:"#fde68a" }}>₹{t.Price}</td>
                                    <td style={{ padding:"8px 10px", color:"#e2e8f0", fontWeight:600 }}>₹{fmt(parseFloat(t.Vol))}</td>
                                    <td style={{ padding:"8px 10px" }}><span style={{ background:t.Type==="FORWARD"?"rgba(168,85,247,0.2)":"rgba(99,102,241,0.15)", color:t.Type==="FORWARD"?"#c084fc":"#a5b4fc", borderRadius:4, padding:"2px 7px", fontSize:10, fontWeight:700 }}>{t.Type}</span></td>
                                  </tr>
                                ))}
                              </tbody>
                              <tfoot>
                                <tr style={{ background:bg }}><td colSpan={3} style={{ padding:"8px 10px", color:c, fontWeight:700 }}>Total</td><td style={{ padding:"8px 10px", color:c, fontWeight:800 }}>₹{fmt(vol)}</td><td/></tr>
                                <tr style={{ background:"rgba(251,191,36,0.04)" }}><td colSpan={4} style={{ padding:"6px 10px", color:"#fbbf24", fontSize:11 }}>{side} Brokerage</td><td style={{ padding:"6px 10px", color:"#fbbf24", fontWeight:700 }}>₹{fmt(brk)}</td></tr>
                              </tfoot>
                            </table>
                          </div>
                        </div>
                      ))}
                    </div>
                    <div style={{ display:"flex", gap:16, padding:"10px 14px", background:"rgba(0,0,0,0.2)", borderTop:"1px solid rgba(255,255,255,0.05)", flexWrap:"wrap", alignItems:"center" }}>
                      <span style={{ color:"#94a3b8", fontSize:13 }}>Gross: <strong style={{color:"#e2e8f0"}}>₹{fmt(g.gross)}</strong></span>
                      <span style={{ color:"#1e293b" }}>|</span>
                      <span style={{ color:"#94a3b8", fontSize:13 }}>Brokerage: <strong style={{color:"#fbbf24"}}>₹{fmt(g.totalBrk)}</strong></span>
                      <span style={{ color:"#1e293b" }}>|</span>
                      <strong style={{ fontSize:14, color:g.net>=0?"#4ade80":"#f87171" }}>Net: ₹{fmt(g.net)} {g.net>=0?"▲":"▼"}</strong>
                      {(g.buys.some(t=>t.Type==="FORWARD")||g.sells.some(t=>t.Type==="FORWARD"))&&<span style={{ marginLeft:"auto", background:"rgba(168,85,247,0.1)", border:"1px solid rgba(168,85,247,0.25)", borderRadius:4, padding:"2px 8px", fontSize:10, color:"#c084fc", fontWeight:700 }}>FORWARD — No Brokerage</span>}
                    </div>
                  </div>
                ))}
                {/* Summary */}
                <div style={{ background:"rgba(255,255,255,0.02)", border:"1px solid rgba(99,102,241,0.2)", borderRadius:14, overflow:"hidden" }}>
                  <div style={{ background:"linear-gradient(90deg,rgba(30,58,138,0.9),rgba(37,99,235,0.5))", padding:"12px 16px", display:"flex", justifyContent:"space-between", alignItems:"center", flexWrap:"wrap", gap:8 }}>
                    <span style={{ fontSize:15, fontWeight:800 }}>📊 Trade Summary</span>
                    <div style={{ display:"flex", gap:12, alignItems:"center", flexWrap:"wrap" }}>
                      {(dateFrom||dateTo)&&<span style={{ background:"rgba(255,255,255,0.1)", borderRadius:6, padding:"3px 10px", fontSize:11, color:"#bfdbfe" }}>📅 {dateFrom?new Date(dateFrom).toLocaleDateString("en-IN"):"Start"} → {dateTo?new Date(dateTo).toLocaleDateString("en-IN"):"Today"}</span>}
                      <span style={{ color:"#93c5fd", fontSize:12 }}>{report.reduce((s,r)=>s+r.noOf,0)} trades</span>
                    </div>
                  </div>
                  <div style={{ overflowX:"auto" }}>
                    <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13, minWidth:500 }}>
                      <thead><tr style={{ background:"rgba(0,0,0,0.3)" }}>
                        {["Exchange","Script","No. of Trades","Total Gross","Total Brk","Net P&L"].map(h=>(
                          <th key={h} style={{ padding:"10px 14px", textAlign:"left", color:"#64748b", fontWeight:700, fontSize:11, textTransform:"uppercase", whiteSpace:"nowrap" }}>{h}</th>
                        ))}
                      </tr></thead>
                      <tbody>
                        {report.map((g,i)=>(
                          <tr key={g.script} style={{ borderTop:"1px solid rgba(255,255,255,0.05)", background:i%2===0?"transparent":"rgba(255,255,255,0.01)" }}>
                            <td style={{ padding:"10px 14px" }}><span style={{ background:g.exchange==="MCX"?"rgba(234,179,8,0.2)":"rgba(59,130,246,0.2)", color:g.exchange==="MCX"?"#fbbf24":"#60a5fa", borderRadius:5, padding:"3px 10px", fontSize:12, fontWeight:700 }}>{g.exchange}</span></td>
                            <td style={{ padding:"10px 14px", fontWeight:700, color:"#e2e8f0" }}>{g.script}</td>
                            <td style={{ padding:"10px 14px", textAlign:"center", color:"#a5b4fc", fontWeight:700 }}>{g.noOf}</td>
                            <td style={{ padding:"10px 14px", fontWeight:700, color:g.gross>=0?"#4ade80":"#f87171" }}>₹{fmt(g.gross)}</td>
                            <td style={{ padding:"10px 14px", fontWeight:700, color:"#fbbf24" }}>₹{fmt(g.totalBrk)}</td>
                            <td style={{ padding:"10px 14px", fontWeight:800, fontSize:14, color:g.net>=0?"#4ade80":"#f87171" }}>₹{fmt(g.net)}</td>
                          </tr>
                        ))}
                      </tbody>
                      <tfoot>
                        <tr style={{ background:"rgba(99,102,241,0.2)", borderTop:"2px solid rgba(99,102,241,0.4)" }}>
                          <td colSpan={2} style={{ padding:"12px 14px", color:"white", fontWeight:800, fontSize:14 }}>GRAND TOTAL</td>
                          <td style={{ padding:"12px 14px", textAlign:"center", color:"#a5b4fc", fontWeight:800 }}>{report.reduce((s,r)=>s+r.noOf,0)}</td>
                          <td style={{ padding:"12px 14px", fontWeight:800, fontSize:15, color:totalGross>=0?"#4ade80":"#f87171" }}>₹{fmt(totalGross)}</td>
                          <td style={{ padding:"12px 14px", fontWeight:800, fontSize:15, color:"#fbbf24" }}>₹{fmt(totalBrk)}</td>
                          <td style={{ padding:"12px 14px", fontWeight:900, fontSize:16, color:totalNet>=0?"#4ade80":"#f87171" }}>₹{fmt(totalNet)}</td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                </div>
              </>
            )}
          </div>
        )}

        {/* ════════ USERS TAB ════════ */}
        {tab==="Users" && currentUser.role==="ADMIN" && (
          <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(300px,1fr))", gap:20 }}>
            <div style={{ background:"rgba(99,102,241,0.05)", border:"1px solid rgba(99,102,241,0.2)", borderRadius:14, padding:24 }}>
              <div style={{ fontSize:11, color:"#a5b4fc", fontWeight:700, letterSpacing:2, textTransform:"uppercase", marginBottom:20 }}>➕ Create New User</div>
              {[
                {label:"Full Name",field:"name",ph:"e.g. Rahul Sharma",type:"text"},
                {label:"Username",field:"username",ph:"e.g. rahul01",type:"text"},
                {label:"Password",field:"password",ph:"Min 4 characters",type:"password"},
              ].map(({label,field,ph,type})=>(
                <div key={field} style={{ marginBottom:14 }}>
                  <label style={{ fontSize:11, color:"#94a3b8", display:"block", marginBottom:5, fontWeight:600, textTransform:"uppercase", letterSpacing:0.5 }}>{label}</label>
                  <input type={type} placeholder={ph} value={newUser[field]} onChange={e=>setNewUser(p=>({...p,[field]:e.target.value}))} style={inpLg}/>
                </div>
              ))}
              <div style={{ marginBottom:16 }}>
                <label style={{ fontSize:11, color:"#94a3b8", display:"block", marginBottom:5, fontWeight:600, textTransform:"uppercase", letterSpacing:0.5 }}>Role</label>
                <select value={newUser.role} onChange={e=>setNewUser(p=>({...p,role:e.target.value}))} style={{...inpLg, background:newUser.role==="ADMIN"?"rgba(168,85,247,0.2)":"rgba(59,130,246,0.2)", fontWeight:700}}>
                  <option value="USER">USER</option><option value="ADMIN">ADMIN</option>
                </select>
              </div>
              {userErr&&<div style={{ color:"#f87171", fontSize:12, marginBottom:12, padding:"8px 12px", background:"rgba(220,38,38,0.08)", borderRadius:6, border:"1px solid rgba(220,38,38,0.2)" }}>⚠ {userErr}</div>}
              <button onClick={createUser} disabled={userLoading}
                style={{ width:"100%", background:"linear-gradient(135deg,#4f46e5,#7c3aed)", border:"none", borderRadius:9, color:"white", padding:"12px", fontSize:14, fontWeight:700, cursor:userLoading?"wait":"pointer", display:"flex", alignItems:"center", justifyContent:"center", gap:8 }}>
                {userLoading?<><Spinner size={16} color="white"/><span>Creating...</span></>:"Create User"}
              </button>
            </div>

            <div style={{ background:"rgba(255,255,255,0.02)", border:"1px solid rgba(255,255,255,0.07)", borderRadius:14, padding:24 }}>
              <div style={{ fontSize:11, color:"#a5b4fc", fontWeight:700, letterSpacing:2, textTransform:"uppercase", marginBottom:20, display:"flex", justifyContent:"space-between", alignItems:"center" }}>
                <span>👥 All Users ({users.length})</span>
                {usersLoading&&<Spinner size={14}/>}
              </div>
              {users.map(u=>(
                <div key={u.id} style={{ display:"flex", alignItems:"center", gap:8, padding:"10px 12px", background:"rgba(255,255,255,0.03)", border:`1px solid ${u.active===false?"rgba(220,38,38,0.2)":"rgba(255,255,255,0.06)"}`, borderRadius:10, marginBottom:10, flexWrap:"wrap" }}>
                  <div style={{ width:38, height:38, background:`linear-gradient(135deg,${u.active===false?"#374151,#1f2937":u.role==="ADMIN"?"#7c3aed,#4f46e5":"#0369a1,#0284c7"})`, borderRadius:9, display:"flex", alignItems:"center", justifyContent:"center", fontSize:18, flexShrink:0, opacity:u.active===false?0.5:1 }}>
                    {u.role==="ADMIN"?"👑":"👤"}
                  </div>
                  <div style={{ flex:1, minWidth:90 }}>
                    <div style={{ fontWeight:700, color:u.active===false?"#475569":"white", fontSize:13 }}>{u.name||u.username}</div>
                    <div style={{ fontSize:11, color:"#64748b" }}>@{u.username}</div>
                  </div>
                  <span style={{ background:u.role==="ADMIN"?"rgba(168,85,247,0.2)":"rgba(59,130,246,0.2)", color:u.role==="ADMIN"?"#c084fc":"#60a5fa", borderRadius:5, padding:"3px 8px", fontSize:10, fontWeight:700 }}>{u.role}</span>
                  {/* Active/Inactive toggle */}
                  {u.id!==currentUser.id?(
                    <button onClick={()=>toggleActive(u)}
                      style={{ background:u.active===false?"rgba(220,38,38,0.12)":"rgba(22,163,74,0.12)", border:`1px solid ${u.active===false?"rgba(220,38,38,0.3)":"rgba(22,163,74,0.3)"}`, borderRadius:6, color:u.active===false?"#f87171":"#4ade80", padding:"4px 10px", fontSize:11, fontWeight:700, cursor:"pointer", whiteSpace:"nowrap", minWidth:82 }}>
                      {u.active===false?"⛔ Inactive":"✅ Active"}
                    </button>
                  ):(
                    <span style={{ background:"rgba(22,163,74,0.1)", border:"1px solid rgba(22,163,74,0.2)", borderRadius:6, color:"#4ade80", padding:"4px 10px", fontSize:11, fontWeight:700, minWidth:82, textAlign:"center" }}>✅ Active</span>
                  )}
                  <button onClick={()=>openChangePwd(u)} style={{ background:"rgba(99,102,241,0.15)", border:"1px solid rgba(99,102,241,0.25)", borderRadius:6, color:"#a5b4fc", padding:"4px 9px", fontSize:11, cursor:"pointer", whiteSpace:"nowrap" }}>🔑 Pwd</button>
                  <button className="dl" onClick={()=>deleteUser(u.id)} disabled={u.id===currentUser.id}
                    style={{ background:"rgba(220,38,38,0.08)", border:"1px solid rgba(220,38,38,0.2)", borderRadius:6, color:"#f87171", width:28, height:28, fontSize:12, cursor:u.id===currentUser.id?"not-allowed":"pointer", opacity:u.id===currentUser.id?0.3:1, display:"flex", alignItems:"center", justifyContent:"center", flexShrink:0 }}>✕</button>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>

      {/* ════════ EXCEL PREVIEW MODAL ════════ */}
      {showPreview&&excelPreview&&(
        <div style={{ position:"fixed", inset:0, background:"rgba(0,0,0,0.85)", display:"flex", alignItems:"center", justifyContent:"center", zIndex:9999, padding:16 }} onClick={e=>e.target===e.currentTarget&&setShowPreview(false)}>
          <div className="mo" style={{ background:"#0f172a", border:"1px solid rgba(99,102,241,0.3)", borderRadius:16, width:"100%", maxWidth:940, maxHeight:"88vh", display:"flex", flexDirection:"column" }}>
            <div style={{ padding:"16px 22px", borderBottom:"1px solid rgba(255,255,255,0.07)", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
              <div><div style={{ fontSize:16, fontWeight:800 }}>📤 Excel Import Preview</div><div style={{ fontSize:12, color:"#64748b", marginTop:3 }}>{excelPreview.length} rows — confirm to import</div></div>
              <button onClick={()=>setShowPreview(false)} style={{ background:"rgba(255,255,255,0.07)", border:"none", borderRadius:8, color:"#94a3b8", width:32, height:32, fontSize:16, cursor:"pointer" }}>✕</button>
            </div>
            <div style={{ overflowY:"auto", padding:"14px 18px", flex:1 }}>
              <div style={{ overflowX:"auto" }}>
                <table style={{ width:"100%", borderCollapse:"collapse", fontSize:12, minWidth:600 }}>
                  <thead><tr style={{ background:"rgba(99,102,241,0.15)" }}>{["#","Date","Action","Qty","Price","Vol","Script","Type","Exchange"].map(h=><th key={h} style={{ padding:"9px 11px", textAlign:"left", color:"#a5b4fc", fontWeight:700, fontSize:11, textTransform:"uppercase" }}>{h}</th>)}</tr></thead>
                  <tbody>{excelPreview.map((r,i)=>(
                    <tr key={i} style={{ borderTop:"1px solid rgba(255,255,255,0.04)", background:i%2===0?"transparent":"rgba(255,255,255,0.02)" }}>
                      <td style={{ padding:"8px 11px", color:"#475569" }}>{i+1}</td>
                      <td style={{ padding:"8px 11px", color:"#cbd5e1" }}>{r.Date}</td>
                      <td style={{ padding:"8px 11px" }}><span style={{ background:r.Action==="BUY"?"rgba(22,163,74,0.2)":"rgba(220,38,38,0.2)", color:r.Action==="BUY"?"#4ade80":"#f87171", borderRadius:4, padding:"2px 8px", fontWeight:700, fontSize:11 }}>{r.Action}</span></td>
                      <td style={{ padding:"8px 11px", color:"#fde68a" }}>{r.Qty}</td>
                      <td style={{ padding:"8px 11px", color:"#fde68a" }}>{r.Price}</td>
                      <td style={{ padding:"8px 11px", color:"#a5b4fc" }}>{r.Vol?`₹${Number(r.Vol).toLocaleString("en-IN")}`:"—"}</td>
                      <td style={{ padding:"8px 11px", color:"#fbbf24", fontWeight:700 }}>{r.Script}</td>
                      <td style={{ padding:"8px 11px" }}><span style={{ background:r.Type==="FORWARD"?"rgba(168,85,247,0.15)":"rgba(99,102,241,0.1)", color:r.Type==="FORWARD"?"#c084fc":"#a5b4fc", borderRadius:4, padding:"2px 7px", fontSize:10, fontWeight:700 }}>{r.Type}</span></td>
                      <td style={{ padding:"8px 11px", color:r.Exchange==="MCX"?"#fbbf24":"#60a5fa", fontWeight:700 }}>{r.Exchange}</td>
                    </tr>
                  ))}</tbody>
                </table>
              </div>
            </div>
            <div style={{ padding:"14px 22px", borderTop:"1px solid rgba(255,255,255,0.07)", display:"flex", gap:10, justifyContent:"flex-end" }}>
              <button onClick={()=>setShowPreview(false)} style={{ background:"rgba(255,255,255,0.06)", border:"1px solid rgba(255,255,255,0.1)", borderRadius:8, color:"#94a3b8", padding:"10px 20px", fontSize:13, fontWeight:600, cursor:"pointer" }}>Cancel</button>
              <button onClick={confirmImport} style={{ background:"linear-gradient(135deg,#059669,#047857)", border:"none", borderRadius:8, color:"white", padding:"10px 26px", fontSize:13, fontWeight:700, cursor:"pointer" }}>✓ Import {excelPreview.length} Rows</button>
            </div>
          </div>
        </div>
      )}

      {/* ════════ ADMIN CHANGE PWD MODAL ════════ */}
      {showChangePwd&&changePwdTarget&&(
        <div style={{ position:"fixed", inset:0, background:"rgba(0,0,0,0.85)", display:"flex", alignItems:"center", justifyContent:"center", zIndex:9999, padding:16 }} onClick={e=>e.target===e.currentTarget&&setShowChangePwd(false)}>
          <div className="mo" style={{ background:"#0f172a", border:"1px solid rgba(99,102,241,0.3)", borderRadius:16, width:"100%", maxWidth:400, padding:32 }}>
            <div style={{ fontSize:16, fontWeight:800, marginBottom:4 }}>🔑 Change Password</div>
            <div style={{ fontSize:13, color:"#64748b", marginBottom:24 }}>For: <strong style={{color:"#a5b4fc"}}>@{changePwdTarget.username}</strong></div>
            {[{label:"New Password",val:newPwd,set:setNewPwd,ph:"Enter new password"},{label:"Confirm Password",val:confirmPwd,set:setConfirmPwd,ph:"Confirm password"}].map(({label,val,set,ph})=>(
              <div key={label} style={{ marginBottom:14 }}>
                <label style={{ fontSize:11, color:"#94a3b8", display:"block", marginBottom:5, fontWeight:600, textTransform:"uppercase" }}>{label}</label>
                <input type="password" placeholder={ph} value={val} onChange={e=>set(e.target.value)} style={inpLg}/>
              </div>
            ))}
            {pwdErr&&<div style={{ color:"#f87171", fontSize:12, marginBottom:12, padding:"8px 12px", background:"rgba(220,38,38,0.08)", borderRadius:6 }}>⚠ {pwdErr}</div>}
            {pwdSuccess&&<div style={{ color:"#4ade80", fontSize:12, marginBottom:12, padding:"8px 12px", background:"rgba(22,163,74,0.08)", borderRadius:6 }}>✓ {pwdSuccess}</div>}
            <div style={{ display:"flex", gap:10 }}>
              <button onClick={()=>setShowChangePwd(false)} style={{ flex:1, background:"rgba(255,255,255,0.06)", border:"1px solid rgba(255,255,255,0.1)", borderRadius:8, color:"#94a3b8", padding:"11px", fontSize:13, fontWeight:600, cursor:"pointer" }}>Cancel</button>
              <button onClick={submitChangePwd} style={{ flex:1, background:"linear-gradient(135deg,#4f46e5,#7c3aed)", border:"none", borderRadius:8, color:"white", padding:"11px", fontSize:13, fontWeight:700, cursor:"pointer" }}>Save Password</button>
            </div>
          </div>
        </div>
      )}

      {/* ════════ SELF CHANGE PWD MODAL ════════ */}
      {showSelfPwd&&(
        <div style={{ position:"fixed", inset:0, background:"rgba(0,0,0,0.85)", display:"flex", alignItems:"center", justifyContent:"center", zIndex:9999, padding:16 }} onClick={e=>e.target===e.currentTarget&&setShowSelfPwd(false)}>
          <div className="mo" style={{ background:"#0f172a", border:"1px solid rgba(99,102,241,0.3)", borderRadius:16, width:"100%", maxWidth:400, padding:32 }}>
            <div style={{ fontSize:16, fontWeight:800, marginBottom:4 }}>🔑 Change My Password</div>
            <div style={{ fontSize:13, color:"#64748b", marginBottom:24 }}>Logged in as: <strong style={{color:"#a5b4fc"}}>@{currentUser.username}</strong></div>
            {[{label:"Current Password",val:selfOldPwd,set:setSelfOldPwd,ph:"Current password"},{label:"New Password",val:selfNewPwd,set:setSelfNewPwd,ph:"New password"},{label:"Confirm New",val:selfConfirmPwd,set:setSelfConfirmPwd,ph:"Confirm new password"}].map(({label,val,set,ph})=>(
              <div key={label} style={{ marginBottom:14 }}>
                <label style={{ fontSize:11, color:"#94a3b8", display:"block", marginBottom:5, fontWeight:600, textTransform:"uppercase" }}>{label}</label>
                <input type="password" placeholder={ph} value={val} onChange={e=>set(e.target.value)} style={inpLg}/>
              </div>
            ))}
            {selfPwdErr&&<div style={{ color:"#f87171", fontSize:12, marginBottom:12, padding:"8px 12px", background:"rgba(220,38,38,0.08)", borderRadius:6 }}>⚠ {selfPwdErr}</div>}
            {selfPwdSuccess&&<div style={{ color:"#4ade80", fontSize:12, marginBottom:12, padding:"8px 12px", background:"rgba(22,163,74,0.08)", borderRadius:6 }}>✓ {selfPwdSuccess}</div>}
            <div style={{ display:"flex", gap:10 }}>
              <button onClick={()=>setShowSelfPwd(false)} style={{ flex:1, background:"rgba(255,255,255,0.06)", border:"1px solid rgba(255,255,255,0.1)", borderRadius:8, color:"#94a3b8", padding:"11px", fontSize:13, fontWeight:600, cursor:"pointer" }}>Cancel</button>
              <button onClick={submitSelfPwd} style={{ flex:1, background:"linear-gradient(135deg,#4f46e5,#7c3aed)", border:"none", borderRadius:8, color:"white", padding:"11px", fontSize:13, fontWeight:700, cursor:"pointer" }}>Save Password</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
