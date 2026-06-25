'use client';
import React, { useState, useMemo, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import { LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, BarChart, Bar } from "recharts";
import { Upload, X, RotateCcw, AlertTriangle, FileSpreadsheet, Trash2, Trophy } from "lucide-react";

/* ---------------- theme ---------------- */
const C = {
    bg: "#0f1117", panel: "#171a22", panel2: "#1d212b", line: "#262b36",
    ink: "#e8ebf2", muted: "#8b93a4", faint: "#5b6373",
    accent: "#6d7bff", good: "#34d39a", warn: "#f5b15c", bad: "#f06b6b", info: "#56c2e6", gold: "#e7c463",
};
const mono = "ui-monospace, SFMono-Regular, Menlo, Consolas, monospace";

/* ---------------- helpers (NaN-safe) ---------------- */
const num = (n) => (Number.isFinite(+n) ? +n : 0);
const inr = (n) => "\u20B9" + Math.round(num(n)).toLocaleString("en-IN");
const fmt = (n) => Math.round(num(n)).toLocaleString("en-IN");
const pct = (a, b) => (b > 0 ? (a / b) * 100 : 0);
const pc = (n) => (n == null ? "\u2014" : num(n).toFixed(0) + "%");
const normKey = (s) => String(s ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");

function normBrand(b) {
    if (typeof b !== "string") return "Unknown";
    const x = b.trim().toLowerCase();
    if (x.startsWith("settle")) return "Settle My Loan";
    if (x === "singledebt business") return "SingleDebt Business";
    if (x.startsWith("singledebt")) return "SingleDebt";
    if (x.startsWith("taurus")) return "Taurus Collection";
    if (x.startsWith("the settlement")) return "The Settlement Company";
    return b.trim();
}
function brandFromName(fn) {
    const x = (fn || "").toLowerCase();
    if (x.includes("sml") || x.includes("settle")) return "Settle My Loan";
    if (x.includes("taurus") || /\btc\b/.test(x)) return "Taurus Collection";
    return "SingleDebt";
}
function cleanSource(s) { if (typeof s !== "string") return "(unknown)"; return s.replace(/\u00e2\u20ac\u201c/g, "\u2013").trim() || "(unknown)"; }
function bucketOutstanding(v) {
    if (typeof v !== "string") return null;
    const t = v.toLowerCase().replace(/\s+/g, "");
    const m = { "below1.5lakh": "Below 1.5L", "1.5lakhto5lakhs": "1.5L\u20135L", "5lakhsto10lakhs": "5L\u201310L", "10lakhsto20lakhs": "10L\u201320L", "20lakhs+": "20L+" };
    return m[t] || null;
}
const OUT_ORDER = ["Below 1.5L", "1.5L\u20135L", "5L\u201310L", "10L\u201320L", "20L+"];
function toDate(v) {
    if (v instanceof Date && !isNaN(v)) return v;
    if (typeof v === "string") {
        const s = v.trim();
        let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
        if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
        m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
        if (m) { let y = +m[3]; if (y < 100) y += 2000; return new Date(y, +m[1] - 1, +m[2]); }
        const d = new Date(s); if (!isNaN(d)) return d;
    }
    return null;
}
const ym = (d) => (d ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}` : "?");
const ymd = (d) => (d ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}` : "");

/* ---------------- parsing ---------------- */
function parseWorkbook(arrayBuffer, fileName) {
    const wb = XLSX.read(arrayBuffer, { type: "array", cellDates: true });
    const out = { leads: [], spend: [], payments: [], kinds: [] };
    const gb = brandFromName(fileName);
    for (const name of wb.SheetNames) {
        const ws = wb.Sheets[name];
        let rows; try { rows = XLSX.utils.sheet_to_json(ws, { defval: null, raw: true }); } catch { continue; }
        if (!rows.length) continue;
        const keys = Object.keys(rows[0] || {}); const has = (k) => keys.includes(k);

        if (has("Lead Quality") || (has("disposition") && has("Source") && has("CreatedOn"))) {
            for (const r of rows) {
                const d = toDate(r["CreatedOn"]);
                out.leads.push({
                    brand: gb, quality: String(r["Lead Quality"] ?? "Unknown").trim(),
                    disposition: String(r["disposition"] ?? "Unknown").trim(),
                    source: cleanSource(r["Source"]), skey: normKey(r["Source"]),
                    agent: String(r["agent_name"] ?? "Unassigned").trim(),
                    city: String(r["City"] ?? "Unknown").trim() || "Unknown",
                    outstanding: bucketOutstanding(r["outstanding"]),
                    converted: String(r["disposition"] ?? "").trim() === "Converted",
                    ym: ym(d), ymd: ymd(d), day: d ? d.getDate() : null,
                });
            }
            out.kinds.push("leads");
        } else if (has("Amount spent (INR)") && has("Account name")) {
            for (const r of rows) {
                const d = toDate(r["Reporting starts"]);
                out.spend.push({
                    brand: normBrand(r["Brand Name"]), account: String(r["Account name"] ?? "").trim(),
                    campaign: String(r["Campaign name"] ?? "").trim(), ad: String(r["Ad name"] ?? "").trim() || "(unnamed ad)",
                    ckey: normKey(r["Campaign name"]), akey: normKey(r["Ad name"]),
                    spend: num(r["Amount spent (INR)"]), ym: ym(d),
                });
            }
            out.kinds.push("spend");
        } else if (has("Amountpaid") && (has("Source") || has("ZohoID"))) {
            for (const r of rows) {
                const d = toDate(r["Date"]) || toDate(r["DataDate"]);
                out.payments.push({
                    brand: gb, source: cleanSource(r["Source"]), skey: normKey(r["Source"]),
                    amount: num(r["Amountpaid"]), datatype: String(r["Datatype"] ?? "Unknown").trim(),
                    agent: String(r["TransferTo"] ?? "").trim(), ym: ym(d), ymd: ymd(d),
                });
            }
            out.kinds.push("payment");
        }
    }
    return out;
}

/* ---------------- compute ---------------- */
function group(arr, keyFn) {
    const m = new Map();
    for (const x of arr) { const k = keyFn(x); if (!m.has(k)) m.set(k, []); m.get(k).push(x); }
    return m;
}
// leads matched to an ad/campaign key
function matchLeadKey(adkey, ckey, leadKeys) {
    if (adkey && leadKeys.has(adkey)) return adkey;
    if (ckey && leadKeys.has(ckey)) return ckey;
    for (const k of leadKeys) {
        if (k && adkey && (k.startsWith(adkey) || adkey.startsWith(k)) && Math.min(k.length, adkey.length) >= 8) return k;
    }
    return null;
}
function compute(leads, spend, payments) {
    const N = leads.length;
    const q = (name) => leads.filter((l) => l.quality === name).length;
    const productive = q("Productive");
    const converted = leads.filter((l) => l.converted).length;
    const totalSpend = spend.reduce((a, b) => a + b.spend, 0);
    const enroll = payments.length;
    const revenue = payments.reduce((a, p) => a + p.amount, 0);

    const leadsByKey = group(leads, (l) => l.skey);
    const leadKeySet = new Set([...leadsByKey.keys()].filter(Boolean));

    // ALL ADS table (spend always; CPL where leads match)
    const adMap = group(spend, (s) => s.brand + "||" + s.ad);
    const ads = [...adMap.values()].map((rows) => {
        const s0 = rows[0]; const sp = rows.reduce((a, b) => a + b.spend, 0);
        const lk = matchLeadKey(s0.akey, s0.ckey, leadKeySet);
        const lr = lk ? leadsByKey.get(lk) : [];
        const ld = lr.length; const prod = lr.filter((r) => r.quality === "Productive").length;
        return {
            brand: s0.brand, ad: s0.ad, campaign: s0.campaign, spend: sp, leads: ld,
            prodPct: pct(prod, ld), cpl: ld ? sp / ld : null, matched: !!lk
        };
    }).sort((a, b) => b.spend - a.spend);

    // campaign performance (ROI) - union of leads+payment sources, attach spend
    const camp = new Map();
    const getC = (k, raw) => { if (!camp.has(k)) camp.set(k, { name: raw, key: k, leads: 0, prod: 0, enroll: 0, revenue: 0, spend: 0 }); return camp.get(k); };
    for (const l of leads) { if (!l.skey) continue; const c = getC(l.skey, l.source); c.leads++; if (l.quality === "Productive") c.prod++; }
    for (const p of payments) { if (!p.skey) continue; const c = getC(p.skey, p.source); c.enroll++; c.revenue += p.amount; }
    let matchedSpend = 0;
    for (const s of spend) {
        const k = matchLeadKey(s.akey, s.ckey, new Set(camp.keys()));
        if (k) { camp.get(k).spend += s.spend; matchedSpend += s.spend; }
    }
    const campArr = [...camp.values()].map((c) => ({
        ...c, prodPct: pct(c.prod, c.leads),
        cpl: c.leads ? c.spend / c.leads : null, costPerEnroll: c.enroll && c.spend ? c.spend / c.enroll : null,
        roi: c.spend ? (c.revenue / c.spend) * 100 : null
    }));
    const campaignsPaid = campArr.filter((c) => c.spend > 0).sort((a, b) => b.revenue - a.revenue);
    const channelsNoSpend = campArr.filter((c) => c.spend === 0 && c.enroll > 0).sort((a, b) => b.revenue - a.revenue);
    const bestKey = campaignsPaid.length ? campaignsPaid.slice().sort((a, b) => (b.roi || 0) - (a.roi || 0))[0].key : null;

    const dtMap = group(payments, (p) => p.datatype);
    const datatypes = [...dtMap.entries()].map(([name, rows]) => ({ name, count: rows.length, revenue: rows.reduce((a, p) => a + p.amount, 0) })).sort((a, b) => b.count - a.count);

    const srcMap = group(leads, (l) => l.source);
    const sources = [...srcMap.entries()].map(([name, rows]) => {
        const p = rows.filter((r) => r.quality === "Productive").length;
        const nc = rows.filter((r) => r.quality === "Not Contactable").length;
        return {
            name, leads: rows.length, productive: p, prodPct: pct(p, rows.length), ncPct: pct(nc, rows.length),
            flag: rows.length >= 300 && pct(p, rows.length) < 5 && rows.filter((r) => r.converted).length === 0
        };
    }).sort((a, b) => b.leads - a.leads);

    const agMap = group(leads.filter((l) => l.agent && l.agent !== "0" && l.agent !== "Unassigned"), (l) => l.agent);
    const agents = [...agMap.entries()].map(([name, rows]) => ({
        name, leads: rows.length,
        prodPct: pct(rows.filter((r) => r.quality === "Productive").length, rows.length),
        converted: rows.filter((r) => r.converted).length
    })).filter((a) => a.leads >= 50).sort((a, b) => b.prodPct - a.prodPct);

    const dpMap = group(leads, (l) => l.disposition);
    const dispositions = [...dpMap.entries()].map(([name, rows]) => ({ name, count: rows.length, pct: pct(rows.length, N) })).sort((a, b) => b.count - a.count).slice(0, 15);

    const bsMap = group(spend, (s) => s.brand);
    const brandSpend = [...bsMap.entries()].map(([name, rows]) => {
        const sp = rows.reduce((a, b) => a + b.spend, 0);
        const bl = leads.filter((l) => l.brand === name).length;
        const en = payments.filter((p) => p.brand === name).length;
        const rev = payments.filter((p) => p.brand === name).reduce((a, p) => a + p.amount, 0);
        return { name, spend: sp, leads: bl, enroll: en, revenue: rev, cpl: bl ? sp / bl : null, roi: sp ? (rev / sp) * 100 : null };
    }).sort((a, b) => b.spend - a.spend);

    const dayMap = group(leads.filter((l) => l.day), (l) => l.ymd);
    const daily = [...dayMap.entries()].map(([k, rows]) => ({ key: k, label: k.slice(5), leads: rows.length, productive: rows.filter((r) => r.quality === "Productive").length })).sort((a, b) => a.key.localeCompare(b.key));

    const monthsSet = new Set([...leads.map((l) => l.ym), ...spend.map((s) => s.ym), ...payments.map((p) => p.ym)].filter((x) => x !== "?"));
    const monthly = [...monthsSet].sort().map((mo) => {
        const ld = leads.filter((l) => l.ym === mo);
        return {
            month: mo, leads: ld.length, enroll: payments.filter((p) => p.ym === mo).length,
            spend: spend.filter((s) => s.ym === mo).reduce((a, b) => a + b.spend, 0),
            revenue: payments.filter((p) => p.ym === mo).reduce((a, p) => a + p.amount, 0)
        };
    });

    const oMap = group(leads.filter((l) => l.outstanding), (l) => l.outstanding);
    const outstanding = OUT_ORDER.map((k) => ({ name: k, count: (oMap.get(k) || []).length })).filter((x) => x.count > 0);
    const quality = ["Productive", "Non - Productive", "Not Contactable", "Not Dialed"].map((k) => ({ name: k, count: q(k), pct: pct(q(k), N) })).filter((x) => x.count > 0);

    return {
        N, productive, converted, totalSpend, enroll, revenue,
        cpl: N ? totalSpend / N : 0, costPerEnroll: enroll ? totalSpend / enroll : 0, roi: totalSpend ? (revenue / totalSpend) * 100 : 0,
        matchedSpend, bestKey, ads, campaignsPaid, channelsNoSpend, datatypes,
        sources, agents, dispositions, brandSpend, daily, monthly, outstanding, quality
    };
}

/* detail for the click-to-describe panel */
function buildDetail(detail, leads, spend, payments) {
    if (!detail) return null;
    const key = normKey(detail.name);
    let lf, pf, sf;
    if (detail.kind === "agent") { lf = (l) => l.agent === detail.name; pf = (p) => p.agent === detail.name; sf = () => false; }
    else if (detail.kind === "ad") { lf = (l) => l.skey === key || (l.skey && key && (l.skey.startsWith(key) || key.startsWith(l.skey)) && Math.min(l.skey.length, key.length) >= 8); pf = (p) => p.skey === key; sf = (s) => s.ad === detail.name; }
    else { lf = (l) => l.source === detail.name; pf = (p) => p.source === detail.name; sf = (s) => s.akey === key || s.ckey === key; }
    const L = leads.filter(lf), P = payments.filter(pf), S = spend.filter(sf);
    const prod = L.filter((l) => l.quality === "Productive").length;
    const spendSum = S.reduce((a, b) => a + b.spend, 0);
    const revenue = P.reduce((a, b) => a + b.amount, 0);
    const disp = [...group(L, (l) => l.disposition).entries()].map(([n, r]) => ({ n, c: r.length })).sort((a, b) => b.c - a.c).slice(0, 6);
    const cities = [...group(L, (l) => l.city).entries()].map(([n, r]) => ({ n, c: r.length })).sort((a, b) => b.c - a.c).slice(0, 6);
    const daily = [...group(L.filter((l) => l.day), (l) => l.ymd).entries()].map(([k, r]) => ({ label: k.slice(5), leads: r.length })).sort((a, b) => a.label.localeCompare(b.label));
    return {
        kind: detail.kind, name: detail.name, leads: L.length, prod, prodPct: pct(prod, L.length),
        enroll: P.length, revenue, spend: spendSum, cpl: L.length && spendSum ? spendSum / L.length : null, disp, cities, daily
    };
}

/* ---------------- UI bits ---------------- */
function Card({ children, style }) { return <div style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 12, padding: 16, ...style }}>{children}</div>; }
function Kpi({ lab, val, meta, color }) {
    return <div style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 12, padding: "13px 15px" }}>
        <div style={{ fontSize: 10.5, color: C.muted, textTransform: "uppercase", letterSpacing: ".04em" }}>{lab}</div>
        <div style={{ fontSize: 21, fontWeight: 700, marginTop: 5, color: color || C.ink, fontVariantNumeric: "tabular-nums" }}>{val}</div>
        <div style={{ fontSize: 11, color: C.faint, marginTop: 3 }}>{meta}</div>
    </div>;
}
function SectionTitle({ children }) {
    return <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12, fontWeight: 600, textTransform: "uppercase", letterSpacing: ".06em", color: C.muted, margin: "26px 0 12px" }}>{children}<span style={{ flex: 1, height: 1, background: C.line }} /></div>;
}
function Chip({ label, active, onClick, color }) {
    return <button onClick={onClick} style={{ cursor: "pointer", border: `1px solid ${active ? (color || C.accent) : C.line}`, background: active ? (color || C.accent) + "22" : "transparent", color: active ? (color || C.accent) : C.muted, borderRadius: 20, padding: "4px 11px", fontSize: 12, fontWeight: 600, fontFamily: "inherit" }}>{label}</button>;
}
const qColor = (n) => ({ "Productive": C.good, "Non - Productive": C.warn, "Not Contactable": C.bad, "Not Dialed": C.faint }[n] || "#888");
function pctPill(p) { const c = p >= 20 ? C.good : p >= 8 ? C.warn : C.bad; return <span style={{ background: c + "22", color: c, borderRadius: 20, padding: "2px 8px", fontSize: 11, fontWeight: 600, fontFamily: mono }}>{num(p).toFixed(1)}%</span>; }
function roiPill(r) { if (r == null) return <span style={{ color: C.faint }}>{"\u2014"}</span>; const c = r >= 200 ? C.good : r >= 100 ? C.warn : C.bad; return <span style={{ background: c + "22", color: c, borderRadius: 20, padding: "2px 8px", fontSize: 11, fontWeight: 700, fontFamily: mono }}>{r.toFixed(0)}%</span>; }
const th = { textAlign: "right", color: C.muted, fontWeight: 500, fontSize: 11, textTransform: "uppercase", letterSpacing: ".03em", padding: "0 0 8px", borderBottom: `1px solid ${C.line}`, whiteSpace: "nowrap" };
const td = { padding: "8px 0", borderBottom: "1px solid #20242e", textAlign: "right", fontVariantNumeric: "tabular-nums", fontFamily: mono, fontSize: 12 };
const tdL = { ...td, textAlign: "left", fontFamily: "inherit", color: C.ink };

/* ---------------- error boundary ---------------- */
class Boundary extends React.Component {
    constructor(p) { super(p); this.state = { error: null }; }
    static getDerivedStateFromError(error) { return { error }; }
    render() {
        if (this.state.error) return (
            <div style={{ background: C.bg, color: C.ink, minHeight: "100vh", fontFamily: "Inter, sans-serif", padding: 30 }}>
                <div style={{ maxWidth: 720, margin: "40px auto", background: C.panel, border: `1px solid ${C.bad}`, borderRadius: 12, padding: 22 }}>
                    <div style={{ display: "flex", gap: 8, alignItems: "center", color: C.bad, fontWeight: 700, fontSize: 16 }}><AlertTriangle size={18} /> Something broke while rendering</div>
                    <p style={{ color: C.muted, fontSize: 13, lineHeight: 1.6 }}>The page did not crash &mdash; this replaced it. Reload and re-upload. If it repeats, copy the text below and send it.</p>
                    <pre style={{ background: C.bg, border: `1px solid ${C.line}`, borderRadius: 8, padding: 12, fontSize: 11, color: C.warn, overflow: "auto" }}>{String(this.state.error && this.state.error.message)}</pre>
                    <button onClick={() => window.location.reload()} style={{ cursor: "pointer", background: C.accent, border: "none", color: "#fff", borderRadius: 8, padding: "8px 16px", fontSize: 13, fontWeight: 600 }}>Reload page</button>
                </div>
            </div>
        );
        return this.props.children;
    }
}

/* ---------------- main ---------------- */
function DashboardInner() {
    const [files, setFiles] = useState([]);
    const [leads, setLeads] = useState([]);
    const [spend, setSpend] = useState([]);
    const [payments, setPayments] = useState([]);
    const [busy, setBusy] = useState(false);
    const [err, setErr] = useState("");
    const [f, setF] = useState({ brands: new Set(), months: new Set(), qualities: new Set(), sources: new Set(), agents: new Set(), from: "", to: "" });
    const [detail, setDetail] = useState(null);
    const fileInput = useRef(null);

    const handleFiles = useCallback(async (fileList) => {
        setBusy(true); setErr("");
        const skipped = [], newL = [], newS = [], newP = [], newF = [];
        for (const file of Array.from(fileList || [])) {
            try {
                const buf = await file.arrayBuffer();
                const parsed = parseWorkbook(buf, file.name);
                if (!parsed.kinds.length) { skipped.push(file.name); continue; }
                const id = file.name + ":" + Date.now() + ":" + Math.random();
                parsed.leads.forEach((r) => newL.push({ ...r, _fid: id }));
                parsed.spend.forEach((r) => newS.push({ ...r, _fid: id }));
                parsed.payments.forEach((r) => newP.push({ ...r, _fid: id }));
                const taggable = parsed.leads.length || parsed.payments.length;
                newF.push({ id, name: file.name, brand: taggable ? brandFromName(file.name) : null, leadCount: parsed.leads.length, spendCount: parsed.spend.length, payCount: parsed.payments.length });
            } catch (e) { skipped.push(file.name + " (" + (e && e.message) + ")"); }
        }
        if (newL.length) setLeads((p) => [...p, ...newL]);
        if (newS.length) setSpend((p) => [...p, ...newS]);
        if (newP.length) setPayments((p) => [...p, ...newP]);
        if (newF.length) setFiles((p) => [...p, ...newF]);
        if (skipped.length) setErr("Skipped (no leads/spend/payment layout): " + skipped.join(", "));
        setBusy(false);
    }, []);

    const reassignBrand = (id, brand) => {
        setFiles((p) => p.map((x) => (x.id === id ? { ...x, brand } : x)));
        setLeads((p) => p.map((r) => (r._fid === id ? { ...r, brand } : r)));
        setPayments((p) => p.map((r) => (r._fid === id ? { ...r, brand } : r)));
    };
    const removeFile = (id) => {
        setFiles((p) => p.filter((x) => x.id !== id));
        setLeads((p) => p.filter((r) => r._fid !== id));
        setSpend((p) => p.filter((r) => r._fid !== id));
        setPayments((p) => p.filter((r) => r._fid !== id));
    };
    const resetFilters = () => setF({ brands: new Set(), months: new Set(), qualities: new Set(), sources: new Set(), agents: new Set(), from: "", to: "" });
    const clearAll = () => { setFiles([]); setLeads([]); setSpend([]); setPayments([]); resetFilters(); setErr(""); setDetail(null); };

    const opts = useMemo(() => {
        const B = new Set(), M = new Set(), Q = new Set(); let lo = "", hi = "";
        const seeDate = (d) => { if (d) { if (!lo || d < lo) lo = d; if (!hi || d > hi) hi = d; } };
        leads.forEach((l) => { B.add(l.brand); if (l.ym !== "?") M.add(l.ym); Q.add(l.quality); seeDate(l.ymd); });
        spend.forEach((s) => { B.add(s.brand); if (s.ym !== "?") M.add(s.ym); });
        payments.forEach((p) => { B.add(p.brand); if (p.ym !== "?") M.add(p.ym); seeDate(p.ymd); });
        return { brands: [...B].sort(), months: [...M].sort(), qualities: [...Q].sort(), minDate: lo, maxDate: hi };
    }, [leads, spend, payments]);

    const toggle = (dim, val) => setF((p) => { const n = new Set(p[dim]); n.has(val) ? n.delete(val) : n.add(val); return { ...p, [dim]: n }; });
    const setDate = (which, val) => setF((p) => ({ ...p, [which]: val }));
    const anyFilter = f.brands.size || f.months.size || f.qualities.size || f.sources.size || f.agents.size || f.from || f.to;

    const inRange = (d) => (!f.from || (d && d >= f.from)) && (!f.to || (d && d <= f.to));
    const fLeads = useMemo(() => leads.filter((l) =>
        (!f.brands.size || f.brands.has(l.brand)) && (!f.months.size || f.months.has(l.ym)) &&
        (!f.qualities.size || f.qualities.has(l.quality)) && (!f.sources.size || f.sources.has(l.source)) &&
        (!f.agents.size || f.agents.has(l.agent)) && inRange(l.ymd)), [leads, f]);
    const fSpend = useMemo(() => spend.filter((s) =>
        (!f.brands.size || f.brands.has(s.brand)) && (!f.months.size || f.months.has(s.ym))), [spend, f]);
    const fPays = useMemo(() => payments.filter((p) =>
        (!f.brands.size || f.brands.has(p.brand)) && (!f.months.size || f.months.has(p.ym)) &&
        (!f.sources.size || f.sources.has(p.source)) && inRange(p.ymd)), [payments, f]);

    const m = useMemo(() => compute(fLeads, fSpend, fPays), [fLeads, fSpend, fPays]);
    const det = useMemo(() => buildDetail(detail, fLeads, fSpend, fPays), [detail, fLeads, fSpend, fPays]);
    const hasData = leads.length || spend.length || payments.length;
    const open = (kind, name) => setDetail({ kind, name });

    return (
        <div style={{ background: C.bg, color: C.ink, minHeight: "100vh", fontFamily: "Inter, -apple-system, Segoe UI, Roboto, sans-serif" }}>
            <div style={{ maxWidth: 1180, margin: "0 auto", padding: "26px 20px 60px" }}>

                <div style={{ display: "flex", flexWrap: "wrap", justifyContent: "space-between", alignItems: "baseline", gap: 8, borderBottom: `1px solid ${C.line}`, paddingBottom: 14 }}>
                    <div>
                        <div style={{ fontSize: 20, fontWeight: 700 }}><span style={{ color: C.accent }}>Lead</span> Management Dashboard</div>
                        <div style={{ color: C.muted, fontSize: 12.5, marginTop: 3 }}>Leads + Meta spend + payments &rarr; CPL per ad, enrolments, campaign ROI.</div>
                    </div>
                    {hasData ? <button onClick={clearAll} style={{ cursor: "pointer", background: "transparent", border: `1px solid ${C.line}`, color: C.muted, borderRadius: 8, padding: "6px 11px", fontSize: 12, display: "flex", gap: 6, alignItems: "center" }}><Trash2 size={13} />Clear all</button> : null}
                </div>

                <div onDragOver={(e) => e.preventDefault()} onDrop={(e) => { e.preventDefault(); handleFiles(e.dataTransfer.files); }}
                    style={{ marginTop: 16, border: `1.5px dashed ${C.line}`, borderRadius: 12, padding: hasData ? "14px 16px" : "28px 16px", textAlign: "center", background: C.panel }}>
                    <input ref={fileInput} type="file" accept=".xlsx,.xls" multiple style={{ display: "none" }} onChange={(e) => handleFiles(e.target.files)} />
                    <Upload size={hasData ? 18 : 26} color={C.accent} style={{ marginBottom: 6 }} />
                    <div style={{ fontSize: hasData ? 13 : 15, fontWeight: 600 }}>
                        {busy ? "Reading\u2026" : "Drop Excel files here, or "}
                        {!busy ? <button onClick={() => fileInput.current && fileInput.current.click()} style={{ cursor: "pointer", background: "none", border: "none", color: C.accent, fontWeight: 700, fontSize: "inherit", textDecoration: "underline" }}>browse</button> : null}
                    </div>
                    {!hasData ? <div style={{ color: C.muted, fontSize: 12, marginTop: 8, lineHeight: 1.6 }}>Add any of: <b style={{ color: C.ink }}>leads file</b>, <b style={{ color: C.ink }}>Meta spend file</b>, <b style={{ color: C.ink }}>payment file</b>. Extra sheets are ignored automatically.</div> : null}
                    {err ? <div style={{ color: C.warn, fontSize: 12, marginTop: 8 }}><AlertTriangle size={12} style={{ verticalAlign: "middle" }} /> {err}</div> : null}
                </div>

                {files.length > 0 ? (
                    <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginTop: 12 }}>
                        {files.map((file) => {
                            const taggable = file.leadCount || file.payCount;
                            const desc = [file.leadCount && `${fmt(file.leadCount)} leads`, file.spendCount && `${file.spendCount} ads`, file.payCount && `${file.payCount} payments`].filter(Boolean).join(" \u00b7 ");
                            return <div key={file.id} style={{ display: "flex", alignItems: "center", gap: 8, background: C.panel2, border: `1px solid ${C.line}`, borderRadius: 8, padding: "6px 10px", fontSize: 12 }}>
                                <FileSpreadsheet size={14} color={file.payCount ? C.gold : file.leadCount ? C.good : C.info} />
                                <span style={{ color: C.ink, maxWidth: 200, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{file.name}</span>
                                <span style={{ color: C.faint, fontFamily: mono, fontSize: 11 }}>{desc}</span>
                                {taggable ? <select value={file.brand} onChange={(e) => reassignBrand(file.id, e.target.value)} style={{ background: C.bg, color: C.ink, border: `1px solid ${C.line}`, borderRadius: 6, fontSize: 11, padding: "2px 4px" }}>
                                    {["SingleDebt", "Settle My Loan", "Taurus Collection", "The Settlement Company", "SingleDebt Business"].map((b) => <option key={b} value={b}>{b}</option>)}
                                </select> : null}
                                <button onClick={() => removeFile(file.id)} style={{ cursor: "pointer", background: "none", border: "none", color: C.faint, padding: 0, display: "flex" }}><X size={13} /></button>
                            </div>;
                        })}
                    </div>
                ) : null}

                {!hasData ? null : (
                    <>
                        <div style={{ background: "linear-gradient(90deg,#2a2032,#1d212b)", border: "1px solid #3a2e44", borderRadius: 10, padding: "10px 14px", margin: "18px 0 4px", fontSize: 12, color: "#d7c7e6", lineHeight: 1.5 }}>
                            <b style={{ color: "#f0e3ff" }}>Tip:</b> select one brand for accurate CPL/ROI. Spend is reported per month, so the date filter narrows leads &amp; enrolments by day but CPL/ROI stay month-level. Click any table row for a full breakdown.
                        </div>

                        <SectionTitle>Filters {anyFilter ? <button onClick={resetFilters} style={{ cursor: "pointer", background: "none", border: "none", color: C.accent, fontSize: 11, display: "flex", gap: 4, alignItems: "center" }}><RotateCcw size={11} />reset</button> : null}</SectionTitle>
                        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                            {opts.brands.length > 1 ? <FilterRow label="Brand">{opts.brands.map((b) => <Chip key={b} label={b} active={f.brands.has(b)} onClick={() => toggle("brands", b)} />)}</FilterRow> : null}
                            {opts.months.length > 1 ? <FilterRow label="Month">{opts.months.map((mn) => <Chip key={mn} label={mn} active={f.months.has(mn)} onClick={() => toggle("months", mn)} color={C.info} />)}</FilterRow> : null}
                            <FilterRow label="Quality">{opts.qualities.map((qn) => <Chip key={qn} label={qn} active={f.qualities.has(qn)} onClick={() => toggle("qualities", qn)} color={qColor(qn)} />)}</FilterRow>
                            <FilterRow label="Dates">
                                <input type="date" value={f.from} min={opts.minDate} max={opts.maxDate} onChange={(e) => setDate("from", e.target.value)} style={dateInput} />
                                <span style={{ color: C.faint, fontSize: 12 }}>to</span>
                                <input type="date" value={f.to} min={opts.minDate} max={opts.maxDate} onChange={(e) => setDate("to", e.target.value)} style={dateInput} />
                            </FilterRow>
                            {(f.sources.size || f.agents.size) ? <FilterRow label="Drill">
                                {[...f.sources].map((s) => <Chip key={"s" + s} label={"src: " + s} active onClick={() => toggle("sources", s)} />)}
                                {[...f.agents].map((a) => <Chip key={"a" + a} label={"agent: " + a} active onClick={() => toggle("agents", a)} color={C.good} />)}
                            </FilterRow> : null}
                        </div>

                        <SectionTitle>Headline {anyFilter ? "(filtered)" : ""}</SectionTitle>
                        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(135px,1fr))", gap: 11 }}>
                            <Kpi lab="Ad spend" val={inr(m.totalSpend)} meta="selected" />
                            <Kpi lab="Leads" val={fmt(m.N)} meta="dialer" />
                            <Kpi lab="Cost / lead" val={m.N ? inr(m.cpl) : "\u2014"} meta="spend \u00F7 leads" color={C.accent} />
                            <Kpi lab="Productive" val={fmt(m.productive)} meta={pct(m.productive, m.N).toFixed(1) + "%"} color={C.good} />
                            <Kpi lab="Enrolments" val={fmt(m.enroll)} meta="payments" color={C.gold} />
                            <Kpi lab="Revenue" val={inr(m.revenue)} meta="amount paid" color={C.good} />
                            <Kpi lab="ROI" val={m.totalSpend ? pc(m.roi) : "\u2014"} meta="revenue \u00F7 spend" color={m.roi >= 100 ? C.good : C.bad} />
                            <Kpi lab="Cost / enrolment" val={m.enroll ? inr(m.costPerEnroll) : "\u2014"} meta="spend \u00F7 enrolments" color={C.warn} />
                        </div>

                        {/* ALL ADS — spend & CPL */}
                        <SectionTitle>Every ad &mdash; spend &amp; CPL ({m.ads.length})</SectionTitle>
                        <Card style={{ overflowX: "auto" }}>
                            <div style={{ fontSize: 12, color: C.muted, marginBottom: 10 }}>Spend is always shown. CPL appears only when the ad name matches a lead Source. Click a row for the breakdown.</div>
                            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                                <thead><tr><th style={{ ...th, textAlign: "left" }}>Ad</th><th style={th}>Brand</th><th style={th}>Spend</th><th style={th}>Leads</th><th style={th}>Prod %</th><th style={th}>CPL</th></tr></thead>
                                <tbody>
                                    {m.ads.map((a, i) => (
                                        <tr key={a.brand + a.ad + i} onClick={() => open("ad", a.ad)} style={{ cursor: "pointer" }}>
                                            <td style={tdL}>{a.ad}</td>
                                            <td style={{ ...td, color: C.faint, fontFamily: "inherit" }}>{a.brand}</td>
                                            <td style={td}>{inr(a.spend)}</td>
                                            <td style={td}>{a.leads ? fmt(a.leads) : "\u2014"}</td>
                                            <td style={td}>{a.leads ? a.prodPct.toFixed(1) + "%" : "\u2014"}</td>
                                            <td style={{ ...td, color: a.cpl ? C.accent : C.faint }}>{a.cpl ? inr(a.cpl) : "\u2014"}</td>
                                        </tr>
                                    ))}
                                </tbody>
                            </table>
                        </Card>

                        {m.campaignsPaid.length ? (
                            <>
                                <SectionTitle>Campaign ROI &mdash; spend vs enrolments</SectionTitle>
                                <Card style={{ overflowX: "auto" }}>
                                    <div style={{ fontSize: 12, color: C.muted, marginBottom: 10 }}><Trophy size={12} color={C.gold} style={{ verticalAlign: "middle" }} /> = best ROI. Matched spend {inr(m.matchedSpend)} of {inr(m.totalSpend)}. Click a row for detail.</div>
                                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                                        <thead><tr><th style={{ ...th, textAlign: "left" }}>Campaign</th><th style={th}>Spend</th><th style={th}>Leads</th><th style={th}>Enrol</th><th style={th}>Revenue</th><th style={th}>Cost/enrol</th><th style={th}>ROI</th></tr></thead>
                                        <tbody>
                                            {m.campaignsPaid.slice(0, 25).map((c) => (
                                                <tr key={c.key} onClick={() => open("campaign", c.name)} style={{ cursor: "pointer" }}>
                                                    <td style={tdL}>{c.key === m.bestKey ? <Trophy size={12} color={C.gold} style={{ verticalAlign: "middle", marginRight: 5 }} /> : null}{c.name}</td>
                                                    <td style={td}>{inr(c.spend)}</td><td style={td}>{fmt(c.leads)}</td><td style={td}>{c.enroll}</td>
                                                    <td style={{ ...td, color: C.good }}>{inr(c.revenue)}</td>
                                                    <td style={td}>{c.costPerEnroll ? inr(c.costPerEnroll) : "\u2014"}</td><td style={td}>{roiPill(c.roi)}</td>
                                                </tr>
                                            ))}
                                        </tbody>
                                    </table>
                                </Card>
                            </>
                        ) : null}

                        {(m.channelsNoSpend.length || m.datatypes.length) ? (
                            <div style={{ display: "grid", gridTemplateColumns: "1.4fr 1fr", gap: 16, marginTop: 16 }}>
                                {m.channelsNoSpend.length ? <Card style={{ overflowX: "auto" }}>
                                    <h3 style={{ fontSize: 13, margin: "0 0 4px" }}>Enrolments with no ad spend</h3>
                                    <div style={{ fontSize: 11.5, color: C.muted, marginBottom: 10 }}>Organic / inbound / reference &mdash; not Meta ads.</div>
                                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                                        <thead><tr><th style={{ ...th, textAlign: "left" }}>Channel</th><th style={th}>Enrol</th><th style={th}>Revenue</th></tr></thead>
                                        <tbody>{m.channelsNoSpend.slice(0, 10).map((c) => <tr key={c.key} onClick={() => open("campaign", c.name)} style={{ cursor: "pointer" }}><td style={tdL}>{c.name}</td><td style={td}>{c.enroll}</td><td style={{ ...td, color: C.good }}>{inr(c.revenue)}</td></tr>)}</tbody>
                                    </table>
                                </Card> : <div />}
                                {m.datatypes.length ? <Card>
                                    <h3 style={{ fontSize: 13, margin: "0 0 12px" }}>Enrolment source type</h3>
                                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                                        <thead><tr><th style={{ ...th, textAlign: "left" }}>Type</th><th style={th}>Count</th><th style={th}>Revenue</th></tr></thead>
                                        <tbody>{m.datatypes.map((d) => <tr key={d.name}><td style={tdL}>{d.name}</td><td style={td}>{d.count}</td><td style={{ ...td, color: C.good }}>{inr(d.revenue)}</td></tr>)}</tbody>
                                    </table>
                                </Card> : <div />}
                            </div>
                        ) : null}

                        {m.daily.length > 1 ? (
                            <>
                                <SectionTitle>Daily lead flow</SectionTitle>
                                <Card>
                                    <ResponsiveContainer width="100%" height={220}>
                                        <LineChart data={m.daily}>
                                            <CartesianGrid stroke="#20242e" /><XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 10 }} /><YAxis tick={{ fill: C.muted, fontSize: 10 }} />
                                            <Tooltip contentStyle={{ background: C.panel2, border: `1px solid ${C.line}`, borderRadius: 8, color: C.ink }} />
                                            <Line type="monotone" dataKey="leads" stroke={C.accent} strokeWidth={2} dot={false} />
                                            <Line type="monotone" dataKey="productive" stroke={C.good} strokeWidth={2} dot={false} />
                                        </LineChart>
                                    </ResponsiveContainer>
                                    <Legend items={[["Leads", C.accent], ["Productive", C.good]]} />
                                </Card>
                            </>
                        ) : null}

                        <SectionTitle>Ad source performance (lead quality)</SectionTitle>
                        <Card style={{ overflowX: "auto" }}>
                            <div style={{ fontSize: 12, color: C.muted, marginBottom: 10 }}><span style={{ color: C.bad, fontWeight: 600 }}>FLAG</span> = 300+ leads, under 5% productive, zero conversions. Click a row for detail.</div>
                            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                                <thead><tr><th style={{ ...th, textAlign: "left" }}>Ad source</th><th style={th}>Leads</th><th style={th}>Prod</th><th style={th}>Prod %</th><th style={th}>Not contact %</th><th style={th}></th></tr></thead>
                                <tbody>{m.sources.slice(0, 30).map((s) => <tr key={s.name} onClick={() => open("source", s.name)} style={{ cursor: "pointer" }}>
                                    <td style={tdL}>{s.name}</td><td style={td}>{fmt(s.leads)}</td><td style={td}>{s.productive}</td><td style={td}>{pctPill(s.prodPct)}</td><td style={td}>{s.ncPct.toFixed(1)}%</td><td style={td}>{s.flag ? <span style={{ color: C.bad, fontWeight: 600 }}>&#9888;</span> : null}</td>
                                </tr>)}</tbody>
                            </table>
                        </Card>

                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginTop: 16 }}>
                            <Card>
                                <h3 style={{ fontSize: 13, margin: "0 0 12px" }}>Lead quality mix &mdash; click to filter</h3>
                                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}><tbody>
                                    {m.quality.map((qq) => <React.Fragment key={qq.name}>
                                        <tr onClick={() => toggle("qualities", qq.name)} style={{ cursor: "pointer" }}>
                                            <td style={tdL}><span style={{ display: "inline-block", width: 9, height: 9, borderRadius: 2, marginRight: 7, background: qColor(qq.name) }} />{qq.name}</td><td style={td}>{fmt(qq.count)}</td><td style={td}>{qq.pct.toFixed(1)}%</td>
                                        </tr>
                                        <tr><td colSpan={3} style={{ padding: "0 0 6px", border: "none" }}><div style={{ height: 6, borderRadius: 4, background: "#262b36" }}><div style={{ height: "100%", borderRadius: 4, width: qq.pct + "%", background: qColor(qq.name) }} /></div></td></tr>
                                    </React.Fragment>)}
                                </tbody></table>
                            </Card>
                            <Card style={{ overflowX: "auto" }}>
                                <h3 style={{ fontSize: 13, margin: "0 0 12px" }}>By brand &mdash; spend, CPL, ROI</h3>
                                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                                    <thead><tr><th style={{ ...th, textAlign: "left" }}>Brand</th><th style={th}>Spend</th><th style={th}>Leads</th><th style={th}>CPL</th><th style={th}>Enrol</th><th style={th}>ROI</th></tr></thead>
                                    <tbody>{m.brandSpend.map((b) => <tr key={b.name} onClick={() => toggle("brands", b.name)} style={{ cursor: "pointer" }}>
                                        <td style={tdL}>{b.name}</td><td style={td}>{inr(b.spend)}</td><td style={td}>{fmt(b.leads)}</td><td style={{ ...td, color: b.cpl ? C.accent : C.faint }}>{b.cpl ? inr(b.cpl) : "\u2014"}</td><td style={td}>{b.enroll}</td><td style={td}>{roiPill(b.roi)}</td>
                                    </tr>)}</tbody>
                                </table>
                            </Card>
                        </div>

                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginTop: 16 }}>
                            <Card style={{ overflowX: "auto" }}>
                                <h3 style={{ fontSize: 13, margin: "0 0 12px" }}>Disposition breakdown</h3>
                                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}><tbody>{m.dispositions.map((d) => <tr key={d.name}><td style={tdL}>{d.name}</td><td style={td}>{fmt(d.count)}</td><td style={td}>{d.pct.toFixed(1)}%</td></tr>)}</tbody></table>
                            </Card>
                            <Card style={{ overflowX: "auto" }}>
                                <h3 style={{ fontSize: 13, margin: "0 0 12px" }}>Agent productivity &mdash; click for detail</h3>
                                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                                    <thead><tr><th style={{ ...th, textAlign: "left" }}>Agent</th><th style={th}>Leads</th><th style={th}>Prod %</th><th style={th}>Conv</th></tr></thead>
                                    <tbody>{m.agents.map((a) => <tr key={a.name} onClick={() => open("agent", a.name)} style={{ cursor: "pointer" }}><td style={tdL}>{a.name}</td><td style={td}>{fmt(a.leads)}</td><td style={td}>{pctPill(a.prodPct)}</td><td style={td}>{a.converted}</td></tr>)}</tbody>
                                </table>
                            </Card>
                        </div>

                        {m.outstanding.length ? (
                            <>
                                <SectionTitle>Debt size of incoming leads</SectionTitle>
                                <Card>{m.outstanding.map((o) => {
                                    const mx = Math.max(1, ...m.outstanding.map((x) => x.count)); return (
                                        <div key={o.name} style={{ marginBottom: 11 }}>
                                            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12.5 }}><span>{o.name}</span><span style={{ fontFamily: mono }}>{fmt(o.count)}</span></div>
                                            <div style={{ height: 6, borderRadius: 4, background: "#262b36", marginTop: 4 }}><div style={{ height: "100%", borderRadius: 4, width: (o.count / mx) * 100 + "%", background: C.info }} /></div>
                                        </div>);
                                })}</Card>
                            </>
                        ) : null}
                    </>
                )}
            </div>

            {/* DETAIL PANEL (click to describe) */}
            {det ? (
                <div onClick={() => setDetail(null)} style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.6)", display: "flex", justifyContent: "center", alignItems: "flex-start", padding: "40px 16px", overflowY: "auto", zIndex: 50 }}>
                    <div onClick={(e) => e.stopPropagation()} style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 14, padding: 20, maxWidth: 620, width: "100%" }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 10 }}>
                            <div>
                                <div style={{ fontSize: 11, color: C.muted, textTransform: "uppercase", letterSpacing: ".05em" }}>{det.kind}</div>
                                <div style={{ fontSize: 16, fontWeight: 700, marginTop: 2 }}>{det.name}</div>
                            </div>
                            <button onClick={() => setDetail(null)} style={{ cursor: "pointer", background: "none", border: `1px solid ${C.line}`, color: C.muted, borderRadius: 8, padding: 6, display: "flex" }}><X size={15} /></button>
                        </div>
                        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(110px,1fr))", gap: 10, marginTop: 14 }}>
                            <Mini lab="Leads" val={fmt(det.leads)} />
                            <Mini lab="Productive" val={det.prodPct.toFixed(1) + "%"} color={C.good} />
                            {det.spend ? <Mini lab="Spend" val={inr(det.spend)} /> : null}
                            {det.cpl ? <Mini lab="CPL" val={inr(det.cpl)} color={C.accent} /> : null}
                            {det.enroll ? <Mini lab="Enrolments" val={fmt(det.enroll)} color={C.gold} /> : null}
                            {det.revenue ? <Mini lab="Revenue" val={inr(det.revenue)} color={C.good} /> : null}
                        </div>
                        {det.daily.length > 1 ? <div style={{ marginTop: 16 }}>
                            <ResponsiveContainer width="100%" height={140}>
                                <BarChart data={det.daily}><XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 9 }} /><Tooltip contentStyle={{ background: C.panel2, border: `1px solid ${C.line}`, borderRadius: 8, color: C.ink }} /><Bar dataKey="leads" fill={C.accent} radius={[3, 3, 0, 0]} /></BarChart>
                            </ResponsiveContainer>
                        </div> : null}
                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginTop: 14 }}>
                            <div>
                                <div style={{ fontSize: 11, color: C.muted, marginBottom: 6, textTransform: "uppercase" }}>Top dispositions</div>
                                {det.disp.map((d) => <div key={d.n} style={{ display: "flex", justifyContent: "space-between", fontSize: 12, padding: "3px 0" }}><span style={{ color: C.ink }}>{d.n}</span><span style={{ fontFamily: mono, color: C.muted }}>{d.c}</span></div>)}
                            </div>
                            <div>
                                <div style={{ fontSize: 11, color: C.muted, marginBottom: 6, textTransform: "uppercase" }}>Top cities</div>
                                {det.cities.map((d) => <div key={d.n} style={{ display: "flex", justifyContent: "space-between", fontSize: 12, padding: "3px 0" }}><span style={{ color: C.ink }}>{d.n}</span><span style={{ fontFamily: mono, color: C.muted }}>{d.c}</span></div>)}
                            </div>
                        </div>
                        {(det.kind === "source" || det.kind === "agent") ? (
                            <button onClick={() => { toggle(det.kind === "agent" ? "agents" : "sources", det.name); setDetail(null); }} style={{ cursor: "pointer", marginTop: 16, background: C.accent, border: "none", color: "#fff", borderRadius: 8, padding: "8px 14px", fontSize: 12.5, fontWeight: 600 }}>Filter dashboard to this</button>
                        ) : null}
                    </div>
                </div>
            ) : null}
        </div>
    );
}

const dateInput = { background: C.bg, color: C.ink, border: `1px solid ${C.line}`, borderRadius: 8, fontSize: 12, padding: "4px 8px", fontFamily: "inherit", colorScheme: "dark" };
function FilterRow({ label, children }) { return <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}><span style={{ fontSize: 11, color: C.faint, width: 54, textTransform: "uppercase", letterSpacing: ".04em" }}>{label}</span>{children}</div>; }
function Legend({ items }) { return <div style={{ display: "flex", gap: 14, marginTop: 8, fontSize: 11.5, color: C.muted }}>{items.map(([l, c]) => <span key={l}><span style={{ display: "inline-block", width: 9, height: 9, borderRadius: 2, marginRight: 5, background: c }} />{l}</span>)}</div>; }
function Mini({ lab, val, color }) { return <div style={{ background: C.panel2, border: `1px solid ${C.line}`, borderRadius: 9, padding: "9px 11px" }}><div style={{ fontSize: 10, color: C.muted, textTransform: "uppercase" }}>{lab}</div><div style={{ fontSize: 16, fontWeight: 700, color: color || C.ink, marginTop: 2, fontFamily: mono }}>{val}</div></div>; }

export default function Dashboard() { return <Boundary><DashboardInner /></Boundary>; }