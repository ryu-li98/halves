/* Halves — split trip expenses between two people.
   Core math + file parsing up top (no DOM), UI below. */
"use strict";

/* =====================================================================
   CORE
   ===================================================================== */
const Core = (() => {
  const CURRENCIES = [
    ["USD", "US dollar", "$"], ["JPY", "Japanese yen", "¥"], ["THB", "Thai baht", "฿"], ["SGD", "Singapore dollar", "S$"],
    ["PEN", "Peruvian sol", "S/"], ["EUR", "Euro", "€"], ["GBP", "British pound", "£"], ["MXN", "Mexican peso", "MX$"],
    ["CAD", "Canadian dollar", "CA$"], ["KRW", "Korean won", "₩"], ["IDR", "Indonesian rupiah", "Rp"], ["MYR", "Malaysian ringgit", "RM"],
    ["VND", "Vietnamese dong", "₫"], ["PHP", "Philippine peso", "₱"], ["AUD", "Australian dollar", "A$"], ["CHF", "Swiss franc", "CHF "],
    ["COP", "Colombian peso", "COL$"], ["BRL", "Brazilian real", "R$"], ["HKD", "Hong Kong dollar", "HK$"], ["TWD", "Taiwan dollar", "NT$"],
    ["CNY", "Chinese yuan", "CN¥"], ["INR", "Indian rupee", "₹"], ["DOP", "Dominican peso", "RD$"], ["CRC", "Costa Rican colón", "₡"],
  ];
  const CUR_NAMES = {
    "JAPANESE YEN": "JPY", "YEN": "JPY", "PERUVIAN SOL": "PEN", "PERUVIAN NUEVO SOL": "PEN", "NUEVO SOL": "PEN", "PERUVIAN SOLES": "PEN",
    "THAI BAHT": "THB", "BAHT": "THB", "SINGAPORE DOLLAR": "SGD", "EURO": "EUR", "EUROS": "EUR", "BRITISH POUND": "GBP",
    "POUND STERLING": "GBP", "MEXICAN PESO": "MXN", "CANADIAN DOLLAR": "CAD", "KOREAN WON": "KRW", "SOUTH KOREAN WON": "KRW",
    "INDONESIAN RUPIAH": "IDR", "MALAYSIAN RINGGIT": "MYR", "VIETNAMESE DONG": "VND", "PHILIPPINE PESO": "PHP",
    "AUSTRALIAN DOLLAR": "AUD", "SWISS FRANC": "CHF", "COLOMBIAN PESO": "COP", "BRAZILIAN REAL": "BRL", "HONG KONG DOLLAR": "HKD",
    "NEW TAIWAN DOLLAR": "TWD", "CHINESE YUAN": "CNY", "YUAN RENMINBI": "CNY", "INDIAN RUPEE": "INR", "DOMINICAN PESO": "DOP",
    "COSTA RICAN COLON": "CRC",
  };

  const round2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
  const pad = n => String(n).padStart(2, "0");
  const iso = (y, m, d) => `${y}-${pad(m)}-${pad(d)}`;
  const clean = s => String(s ?? "").replace(/\s+/g, " ").trim();

  /* ---------- CSV ---------- */
  function parseCSV(text) {
    text = String(text).replace(/^﻿/, "");
    const first = text.split(/\r?\n/, 1)[0] || "";
    const cnt = ch => first.split(ch).length - 1;
    const delim = [",", ";", "\t"].sort((a, b) => cnt(b) - cnt(a))[0];
    const rows = []; let row = [], cell = "", q = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) {
        if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; }
        else cell += c;
      } else if (c === '"') q = true;
      else if (c === delim) { row.push(cell); cell = ""; }
      else if (c === "\n" || c === "\r") {
        if (c === "\r" && text[i + 1] === "\n") i++;
        row.push(cell); rows.push(row); row = []; cell = "";
      } else cell += c;
    }
    if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
    return rows.filter(r => r.some(v => String(v).trim() !== ""));
  }

  /* ---------- XLSX (zip + XML, no library) ---------- */
  async function unzip(buf) {
    const dv = new DataView(buf), u8 = new Uint8Array(buf), dec = new TextDecoder();
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65558); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error("This file isn't a valid .xlsx workbook.");
    const n = dv.getUint16(eocd + 10, true); let p = dv.getUint32(eocd + 16, true);
    const files = {};
    for (let k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      const nlen = dv.getUint16(p + 28, true), elen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true);
      files[dec.decode(u8.subarray(p + 46, p + 46 + nlen))] = { method, csize, off };
      p += 46 + nlen + elen + clen;
    }
    return {
      async text(name) {
        const f = files[name]; if (!f) return null;
        const start = f.off + 30 + dv.getUint16(f.off + 26, true) + dv.getUint16(f.off + 28, true);
        const data = u8.slice(start, start + f.csize);
        let out = data;
        if (f.method === 8) {
          const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
          out = new Uint8Array(await new Response(stream).arrayBuffer());
        } else if (f.method !== 0) throw new Error("Unsupported compression in workbook.");
        return dec.decode(out);
      },
    };
  }
  const tags = (node, name) => Array.from(node.getElementsByTagNameNS("*", name));
  const colIndex = ref => { let n = 0; for (const ch of ref.replace(/\d+/g, "")) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
  function isDateFmt(id, code) {
    if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58)) return true;
    if (!code) return false;
    const c = code.replace(/"[^"]*"|\[[^\]]*\]|\\./g, "");
    return /[dy]/i.test(c) || (/m/i.test(c) && !/[h0#]/i.test(c));
  }
  async function readXLSX(buf) {
    const zip = await unzip(buf);
    const parse = s => new DOMParser().parseFromString(s, "application/xml");
    const wb = parse(await zip.text("xl/workbook.xml"));
    const relsTxt = await zip.text("xl/_rels/workbook.xml.rels");
    const rels = {};
    if (relsTxt) for (const r of tags(parse(relsTxt), "Relationship")) rels[r.getAttribute("Id")] = r.getAttribute("Target");
    const ssTxt = await zip.text("xl/sharedStrings.xml");
    const ss = ssTxt ? tags(parse(ssTxt), "si").map(si => tags(si, "t").filter(t => t.parentNode.localName !== "rPh").map(t => t.textContent).join("")) : [];
    const dateStyle = [];
    const stTxt = await zip.text("xl/styles.xml");
    if (stTxt) {
      const st = parse(stTxt), fmts = {};
      for (const f of tags(st, "numFmt")) fmts[f.getAttribute("numFmtId")] = f.getAttribute("formatCode");
      const xfs = tags(st, "cellXfs")[0];
      if (xfs) for (const xf of Array.from(xfs.children)) { const id = +xf.getAttribute("numFmtId") || 0; dateStyle.push(isDateFmt(id, fmts[id])); }
    }
    const sheets = [];
    for (const sh of tags(wb, "sheet")) {
      const rid = sh.getAttribute("r:id") || sh.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
      let target = rels[rid] || ""; target = target.startsWith("/") ? target.slice(1) : "xl/" + target.replace(/^\.\//, "");
      const x = await zip.text(target); if (!x) continue;
      const rows = [];
      for (const r of tags(parse(x), "row")) {
        const out = [];
        for (const c of tags(r, "c")) {
          const ref = c.getAttribute("r"), t = c.getAttribute("t"), s = +c.getAttribute("s") || 0;
          const v = tags(c, "v")[0]?.textContent;
          let val = "";
          if (t === "s") val = ss[+v] ?? "";
          else if (t === "inlineStr") val = tags(c, "t").map(n => n.textContent).join("");
          else if (t === "b") val = v === "1";
          else if (t === "str" || t === "e") val = v ?? "";
          else if (v != null && v !== "") { const num = +v; val = dateStyle[s] ? excelDate(num) : num; }
          out[ref ? colIndex(ref) : out.length] = val;
        }
        rows[(+r.getAttribute("r") || rows.length + 1) - 1] = Array.from(out, v => v ?? "");
      }
      sheets.push({ name: sh.getAttribute("name"), rows: Array.from(rows, r => r || []) });
    }
    return sheets;
  }
  function excelDate(n) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n * 864e5));
    return iso(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  }

  /* ---------- values ---------- */
  function parseAmount(v) {
    if (typeof v === "number") return v;
    if (v == null) return NaN;
    let s = String(v).trim(); if (!s) return NaN;
    let neg = /^\(.*\)$/.test(s) || /^-|^−|-$|\bCR$/i.test(s);
    s = s.replace(/[^\d.]/g, "");
    if (!s) return NaN;
    const n = parseFloat(s);
    return isNaN(n) ? NaN : (neg ? -n : n);
  }
  function parseDate(v) {
    if (v instanceof Date && !isNaN(v)) return iso(v.getFullYear(), v.getMonth() + 1, v.getDate());
    if (typeof v === "number") return v > 20000 && v < 80000 ? excelDate(v) : "";
    const s = String(v ?? "").trim(); let m;
    if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return iso(+m[1], +m[2], +m[3]);
    if ((m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})\b/))) { let y = +m[3]; if (y < 100) y += 2000; return iso(y, +m[1], +m[2]); }
    if (/^\d{5}(\.\d+)?$/.test(s)) return parseDate(+s);
    const t = Date.parse(s);
    if (!isNaN(t) && /[a-z]/i.test(s)) { const d = new Date(t); return iso(d.getFullYear(), d.getMonth() + 1, d.getDate()); }
    return "";
  }
  function extractLocal(v) {
    if (v == null || v === "") return null;
    if (typeof v === "number") return { local: v, cur: "" };
    const s = String(v);
    const m = s.match(/Foreign Spend Amount:\s*([\d,]+(?:\.\d+)?)\s+([A-Za-z][A-Za-z .]*?)\s*(?:Commission|$)/i);
    if (m) { const name = clean(m[2]).toUpperCase(); return { local: parseFloat(m[1].replace(/,/g, "")), cur: CUR_NAMES[name] || name }; }
    if (/^\s*[-(]?[\d,]+(\.\d+)?\)?\s*$/.test(s)) return { local: Math.abs(parseAmount(s)), cur: "" };
    return null;
  }

  /* ---------- statement formats ---------- */
  const PRESETS = [
    { name: "American Express", has: ["date", "description", "amount", "extended details"], date: "date", desc: "description", amount: "amount", local: "extended details", charges: "pos" },
    { name: "American Express", has: ["date", "description", "amount"], date: "date", desc: "description", amount: "amount", charges: "pos", also: ["card member"] },
    { name: "Chase", has: ["transaction date", "post date", "description", "category", "type", "amount"], date: "transaction date", desc: "description", amount: "amount", charges: "neg" },
    { name: "Capital One", has: ["transaction date", "posted date", "description", "debit", "credit"], date: "transaction date", desc: "description", debit: "debit", credit: "credit" },
    { name: "Discover", has: ["trans. date", "post date", "description", "amount"], date: "trans. date", desc: "description", amount: "amount", charges: "pos" },
    { name: "Citi", has: ["status", "date", "description", "debit", "credit"], date: "date", desc: "description", debit: "debit", credit: "credit" },
    { name: "Apple Card", has: ["transaction date", "clearing date", "description", "merchant", "amount (usd)"], date: "transaction date", desc: "merchant", amount: "amount (usd)", charges: "pos" },
    { name: "Bank of America", has: ["posted date", "payee", "amount"], date: "posted date", desc: "payee", amount: "amount", charges: "neg" },
    { name: "Wells Fargo / generic", has: ["date", "description", "amount"], date: "date", desc: "description", amount: "amount" },
  ];
  const norm = h => clean(h).toLowerCase();

  function detectHeader(rows) {
    for (let i = 0; i < Math.min(rows.length, 25); i++) {
      const r = (rows[i] || []).map(norm);
      if (r.filter(Boolean).length < 3) continue;
      if (r.some(c => /date/.test(c)) && r.some(c => /amount|debit|credit|charge/.test(c))) return i;
    }
    return -1;
  }

  function guessMapping(rows, hIdx) {
    const head = (rows[hIdx] || []).map(norm);
    const find = name => head.indexOf(name);
    const m = { date: -1, desc: -1, amount: -1, debit: -1, credit: -1, local: -1, mode: "single", charges: "pos", preset: "" };
    const preset = PRESETS.find(p => p.has.every(h => head.includes(h)));
    if (preset) {
      m.preset = preset.name;
      m.date = find(preset.date); m.desc = find(preset.desc);
      if (preset.debit) { m.mode = "split"; m.debit = find(preset.debit); m.credit = find(preset.credit); }
      else m.amount = find(preset.amount);
      if (preset.local) m.local = find(preset.local);
    } else {
      const pick = re => head.findIndex(h => re.test(h));
      m.date = pick(/trans.*date|^date$/); if (m.date < 0) m.date = pick(/date/);
      m.desc = pick(/description|merchant|payee|narrative|details|name|memo/);
      m.amount = pick(/^amount|amount/);
      m.debit = pick(/debit|withdraw|charge/); m.credit = pick(/credit|deposit|payment/);
      if (m.amount < 0 && m.debit >= 0) m.mode = "split";
      m.local = pick(/extended|foreign|original/);
    }
    if (m.mode === "single" && m.amount >= 0) {
      // Decide the sign from the data unless the preset knows it.
      let pos = 0, neg = 0;
      for (let i = hIdx + 1; i < Math.min(rows.length, hIdx + 200); i++) {
        const a = parseAmount(rows[i]?.[m.amount]); if (isNaN(a) || !a) continue;
        a > 0 ? pos++ : neg++;
      }
      m.charges = preset?.charges || (neg > pos ? "neg" : "pos");
    }
    return m;
  }

  /* Every column you didn't map to date/description/amount is kept as a detail for the Sort card. */
  const SKIP_DETAIL = /^(card ?member|account|acct|card (no|number)|card #|account #|balance|running bal)/i;
  function cleanDetail(v) {
    if (v instanceof Date) return "";
    let s = String(v ?? "").replace(/Foreign Spend Amount:[\s\S]*$/i, "");
    const parts = s.split(/\r?\n/).map(clean).filter(Boolean);
    return [...new Set(parts)].join(" · ");
  }
  function details(r, head, m, desc) {
    const used = new Set([m.date, m.desc, m.amount, m.debit, m.credit].filter(i => i >= 0));
    const out = [];
    head.forEach((h, i) => {
      const name = clean(h); if (!name || used.has(i) || SKIP_DETAIL.test(name)) return;
      const v = cleanDetail(r[i]);
      if (!v || v.toUpperCase() === desc.toUpperCase()) return;
      out.push([name, v]);
    });
    // category-like columns first
    return out.sort((a, b) => (/categor|type/i.test(b[0]) ? 1 : 0) - (/categor|type/i.test(a[0]) ? 1 : 0));
  }
  function mapRows(rows, hIdx, m) {
    const out = [], head = rows[hIdx] || [];
    for (let i = hIdx + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const date = parseDate(r[m.date]);
      const desc = clean(r[m.desc]);
      if (!date || !desc) continue;
      let amt;
      if (m.mode === "split") {
        const d = parseAmount(r[m.debit]), c = parseAmount(r[m.credit]);
        if (isNaN(d) && isNaN(c)) continue;
        amt = (isNaN(d) ? 0 : Math.abs(d)) - (isNaN(c) ? 0 : Math.abs(c));
      } else {
        const a = parseAmount(r[m.amount]); if (isNaN(a)) continue;
        amt = m.charges === "neg" ? -a : a;
      }
      const lc = m.local >= 0 ? extractLocal(r[m.local]) : null;
      out.push({ date, desc, amount: round2(amt), local: lc ? lc.local : null, cur: lc ? lc.cur : "", extra: details(r, head, m, desc) });
    }
    return withKeys(out);
  }
  function withKeys(list) {
    const seen = {};
    for (const t of list) {
      const k = `${t.date}|${t.desc.toUpperCase()}|${t.amount.toFixed(2)}`;
      seen[k] = (seen[k] || 0) + 1;
      t.key = `${k}|${seen[k]}`;
    }
    return list;
  }
  const signature = (rows, hIdx) => (rows[hIdx] || []).map(norm).join("|");

  /* ---------- the math ----------
     Each row has a payer (0, 1, or "pool" = cash you both put in) and an owner
     ("shared", 0, 1, "skip", or null = not decided yet).
     effect() is how much person 1 owes person 0 because of that row.        */
  function usd(t, S) {
    if (!t.manual) return t.amount;
    if (t.cur && t.cur !== "USD") return S.rate > 0 ? t.amt / S.rate : 0;
    return t.amt;
  }
  function payerOf(t, S) {
    if (t.manual) return t.payer;
    const s = S.sources.find(x => x.id === t.src);
    return s ? s.payer : 0;
  }
  function effect(t, S) {
    const a = usd(t, S), o = t.owner, p = payerOf(t, S);
    if (o == null || o === "skip" || !isFinite(a)) return 0;
    if (p === 0) return o === "shared" ? a / 2 : o === 1 ? a : 0;
    if (p === 1) return o === "shared" ? -a / 2 : o === 0 ? -a : 0;
    if (p === "pool") return o === 1 ? a / 2 : o === 0 ? -a / 2 : 0;
    return 0;
  }
  const KINDS = { cash: "Cash withdrawals", cashbuy: "Cash purchases", pretrip: "Pre-trip", other: "Other expenses" };
  function balance(S) {
    const groups = new Map();
    const g = (id, name, payer) => {
      if (!groups.has(id)) groups.set(id, { id, name, payer, shared: 0, own0: 0, own1: 0, skip: 0, un: 0, n: 0, eff: 0 });
      return groups.get(id);
    };
    for (const s of S.sources) g(s.id, s.name, s.payer);
    let net = 0, un = 0;
    const paid = [0, 0], share = [0, 0];
    for (const t of S.txns) {
      const grp = t.manual ? g("m:" + (t.kind || "other"), KINDS[t.kind || "other"], null) : g(t.src, "?", 0);
      const a = usd(t, S), e = effect(t, S);
      grp.n++; grp.eff += e; net += e;
      if (t.owner != null && t.owner !== "skip" && isFinite(a)) {
        const p = payerOf(t, S);
        if (p === "pool") { paid[0] += a / 2; paid[1] += a / 2; } else if (p === 0 || p === 1) paid[p] += a;
        if (t.owner === "shared") { share[0] += a / 2; share[1] += a / 2; } else share[t.owner] += a;
      }
      if (t.owner == null) { grp.un++; un++; }
      else if (t.owner === "skip") grp.skip++;
      else if (t.owner === "shared") grp.shared += a;
      else if (t.owner === 0) grp.own0 += a;
      else if (t.owner === 1) grp.own1 += a;
    }
    return { net: round2(net), unassigned: un, groups: [...groups.values()], paid, share };
  }

  return { CURRENCIES, parseCSV, readXLSX, parseAmount, parseDate, extractLocal, detectHeader, guessMapping, mapRows, withKeys, signature, usd, payerOf, effect, balance, round2, KINDS, PRESETS };
})();

if (typeof module !== "undefined" && module.exports) module.exports = Core;

/* =====================================================================
   UI
   ===================================================================== */
if (typeof document !== "undefined") (function boot() {
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const uid = () => Math.random().toString(36).slice(2, 10);
  const money = (n, sign = false) => {
    const s = "$" + Math.abs(n).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return n < -0.004 ? "−" + s : (sign && n > 0.004 ? "+" + s : s);
  };
  const sym = c => (Core.CURRENCIES.find(x => x[0] === c) || [, , c ? c + " " : ""])[2];
  const localStr = (n, c) => {
    const dec = ["JPY", "KRW", "VND", "IDR", "CLP", "COP", "CRC"].includes(c) ? 0 : 2;
    return sym(c) + Number(n).toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
  };
  const ink = hex => {
    const h = hex.replace("#", ""); const n = parseInt(h.length === 3 ? h.replace(/./g, "$&$&") : h, 16);
    const [r, g, b] = [n >> 16 & 255, n >> 8 & 255, n & 255].map(v => { v /= 255; return v <= .03928 ? v / 12.92 : ((v + .055) / 1.055) ** 2.4; });
    return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.36 ? "#000" : "#fff";
  };
  const PALETTE = ["#ff453a", "#ff9f0a", "#ffd60a", "#30d158", "#63e6e2", "#40c8e0", "#64d2ff", "#0a84ff", "#5e5ce6", "#bf5af2", "#ff375f", "#ac8e68", "#b2384a", "#d86d3a", "#1e8c86", "#0f5f7a", "#8d3a9c", "#3b8fd4", "#f5f5f7", "#c7c7cc", "#8e8e93", "#636366", "#48484a", "#2c2c2e"];
  const DRAFT = "halves.draft";
  // carry over data saved under the app's old name (Expense Calculator)
  try {
    for (const [o, n] of [["expense-calculator.draft", "halves.draft"], ["expense-calculator.geo3", "halves.geo"], ["expense-calculator-theme", "halves-theme"]])
      if (localStorage.getItem(n) == null && localStorage.getItem(o) != null) localStorage.setItem(n, localStorage.getItem(o));
  } catch (e) { /* storage unavailable */ }
  const dObj = s => { const [y, m, d] = s.split("-").map(Number); return new Date(y, m - 1, d); };
  const isoOf = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  const todayIso = () => isoOf(new Date());

  /* ---------- state ---------- */
  const fresh = () => ({
    name: "Untitled trip", currency: "USD", rate: 1,
    people: [{ name: "", color: "#64d2ff" }, { name: "", color: "#ff375f" }],
    sources: [], txns: [],
  });
  function normalize(o) {
    const S = Object.assign(fresh(), o || {});
    S.people = [0, 1].map(i => Object.assign(fresh().people[i], (o && o.people && o.people[i]) || {}));
    S.sources = Array.isArray(S.sources) ? S.sources : [];
    S.txns = Array.isArray(S.txns) ? S.txns : [];
    S.rate = +S.rate || 1;
    delete S.app; delete S.v; delete S.start; delete S.end; // trip dates were removed from the app
    return S;
  }
  let S = fresh();
  const PEOPLE = () => S.people.map((p, i) => ({ ...p, name: p.name || `Person ${i + 1}` }));
  let fileHandle = null, fileName = "", dirty = false;
  // online (shared) trip, managed by cloud.js through window.HalvesApp; null while working on a local trip
  let online = null;
  const hooks = {};
  const undo = [], redo = [];
  const ui = { filter: "all", src: "all", q: "", sel: new Set(), focus: null, later: new Set(), inboxFocus: false, current: null, lock: null, shown: null, peerRows: new Map(), backwards: false, movedAt: 0 };

  try { const d = JSON.parse(localStorage.getItem(DRAFT) || "null"); if (d && d.S) { S = normalize(d.S); fileName = d.fileName || ""; dirty = !!d.dirty; } } catch (e) { /* storage unavailable */ }

  let pushT = 0;
  function persist() {
    renderSync();
    if (online) { clearTimeout(pushT); pushT = setTimeout(() => hooks.push && hooks.push(), 450); return; }
    try { localStorage.setItem(DRAFT, JSON.stringify({ S, fileName, dirty })); } catch (e) { /* ignore */ }
  }
  function readDraft() {
    try { const d = JSON.parse(localStorage.getItem(DRAFT) || "null"); if (d && d.S) return { S: normalize(d.S), fileName: d.fileName || "", dirty: !!d.dirty }; } catch (e) { /* ignore */ }
    return { S: fresh(), fileName: "", dirty: false };
  }
  function change(fn, msg) {
    undo.push(JSON.stringify(S)); if (undo.length > 150) undo.shift(); redo.length = 0;
    fn(); dirty = true; persist(); render();
    if (msg) status(msg); else if (!online) status(fileName ? `Unsaved changes to ${fileName}` : "Draft kept in this browser", false, true);
  }
  function doUndo(dir) {
    const from = dir < 0 ? undo : redo, to = dir < 0 ? redo : undo;
    if (!from.length) { status(dir < 0 ? "Nothing to undo" : "Nothing to redo"); return; }
    to.push(JSON.stringify(S)); S = normalize(JSON.parse(from.pop()));
    dirty = true; persist(); render(); status(dir < 0 ? "Undone" : "Redone");
  }
  const statusEl = $("#status");
  let statusTimer = 0;
  function status(t, bad = false, quiet = false) {
    statusEl.textContent = t; statusEl.classList.toggle("bad", bad);
    clearTimeout(statusTimer);
    if (quiet) { statusEl.classList.remove("show"); return; }
    statusEl.classList.add("show");
    statusTimer = setTimeout(() => statusEl.classList.remove("show"), bad ? 6000 : 3200);
  }

  /* ---------- header ---------- */
  const top = $("#top");
  new ResizeObserver(() => document.documentElement.style.setProperty("--headh", top.offsetHeight + "px")).observe(top);
  addEventListener("scroll", () => top.classList.toggle("scrolled", scrollY > 4), { passive: true });

  const fmtDate = s => s ? dObj(s).toLocaleDateString("en-US", { weekday: "short", month: "short", day: "numeric", year: "numeric" }) : "Pick a date";
  function syncDateBtns(root = document) {
    for (const b of $$(".datebtn", root)) {
      const inp = document.getElementById(b.dataset.for);
      b.textContent = fmtDate(inp.value); b.classList.toggle("empty", !inp.value);
    }
  }

  /* ---------- render ---------- */
  function render() {
    const tn = $("#tripName"); if (document.activeElement !== tn) tn.value = S.name;
    document.title = (S.name && S.name !== "Untitled trip" ? S.name + " · " : "") + "Halves";
    renderScale(); renderStrip(); renderInbox(); renderBoard(); renderSync();
  }

  function counts() {
    const c = { all: 0, un: 0, shared: 0, 0: 0, 1: 0, skip: 0 };
    for (const t of S.txns) { c.all++; c[t.owner == null ? "un" : t.owner]++; }
    return c;
  }
  const owedLabel = (eff, A, B) => Math.abs(eff) < 0.005 ? "no effect" : eff > 0 ? `owed to ${esc(A)}` : `owed to ${esc(B)}`;

  /* 1. the scale: person · balance · person */
  function renderScale() {
    const b = Core.balance(S), c = counts(), [A, B] = PEOPLE();
    const net = b.net, even = Math.abs(net) < 0.005;
    const debtor = net > 0 ? B : A, creditor = net > 0 ? A : B;
    const dot = p => `<i style="--c:${p.color}"></i>`;
    const who = even ? "All square" : `${dot(debtor)}${esc(debtor.name)} <span class="hs">owes</span> ${dot(creditor)}${esc(creditor.name)}`;
    const trip = S.name && S.name !== "Untitled trip" ? `<span class="hs"> · ${esc(S.name)}</span>` : "";
    const total = b.paid[0] + b.paid[1];
    const pct = total > 0 ? Math.min(50, Math.abs(net) / total * 100) : 0;
    const tug = even ? "" : net > 0 ? `<i style="--tc:${A.color};right:50%;left:${50 - pct}%"></i>` : `<i style="--tc:${B.color};left:50%;right:${50 - pct}%"></i>`;
    const sorted = c.all - c.un, frac = c.all ? sorted / c.all : 0, R = 17, C = 2 * Math.PI * R;
    const person = i => {
      const p = PEOPLE()[i];
      return `<div class="pp${i ? " b" : ""}" title="${c[i]} row${c[i] === 1 ? "" : "s"} just ${esc(p.name)}'s">
        <div class="who"><button class="sw" style="--c:${p.color}" data-color="${i}" aria-label="${esc(p.name)} colour" aria-haspopup="dialog"></button>
        <input class="inline" data-pname="${i}" value="${esc(S.people[i].name)}" placeholder="Person ${i + 1}" aria-label="Person ${i + 1} name" title="Type a name" spellcheck="false" autocomplete="off"></div>
        <div class="figs num"><span>Paid <b>${money(b.paid[i])}</b></span><span>Share <b>${money(b.share[i])}</b></span></div></div>`;
    };
    $("#scale").innerHTML = `
      <div class="settle">
        <div class="owes">${who}${trip}</div>
        <div class="big num">${money(Math.abs(even ? 0 : net))}</div>
      </div>
      <div class="duel">
        ${person(0)}
        <div class="tug" role="img" aria-label="${even ? "Even" : `${esc(creditor.name)} is owed`}">${tug}</div>
        ${person(1)}
      </div>
      <div class="side">
        <div class="ring${c.un ? " warn" : ""}" role="img" aria-label="${sorted} of ${c.all} sorted">
          <svg viewBox="0 0 40 40" aria-hidden="true"><circle cx="20" cy="20" r="${R}" class="rt"/><circle cx="20" cy="20" r="${R}" class="rf" style="stroke-dasharray:${C};stroke-dashoffset:${C * (1 - frac)}"/></svg>
          <span class="num">${c.all ? Math.round(frac * 100) + "%" : "—"}</span>
        </div>
        <div class="sidetxt">
          <span class="prog${c.un ? " warn" : ""} num">${c.all ? (c.un ? `${c.un} unsorted` : "All sorted") : "No rows yet"}</span>
          <span class="mid-tools"><button class="btn small ghost" data-act="export" ${S.txns.length ? "" : "disabled"}>Export CSV</button><button class="btn small ghost" data-act="copy" ${S.txns.length ? "" : "disabled"}>Copy</button></span>
        </div>
      </div>`;
  }

  /* 2. strip of money sources */
  function srcInfo(id) {
    const b = Core.balance(S);
    if (id === "manual") {
      const gs = b.groups.filter(g => g.id.startsWith("m:") && g.n);
      return { gs, n: gs.reduce((a, g) => a + g.n, 0), un: gs.reduce((a, g) => a + g.un, 0), eff: gs.reduce((a, g) => a + g.eff, 0) };
    }
    return b.groups.find(x => x.id === id) || { n: 0, un: 0, eff: 0, shared: 0, own0: 0, own1: 0, skip: 0 };
  }
  function renderStrip() {
    const [A, B] = PEOPLE().map(p => p.name);
    const pill = (id, name, col, g) => `<button class="spill" data-menu="${id}" aria-haspopup="dialog" style="--pc:${col}">
        <i aria-hidden="true"></i><b>${esc(name)}</b><span class="sa num">${money(Math.abs(g.eff))}${Math.abs(g.eff) >= 0.005 ? ` to ${esc(g.eff > 0 ? A : B)}` : ""}</span>${g.un ? `<span class="sl num">${g.un} left</span>` : ""}</button>`;
    let html = S.sources.map(s => pill(s.id, s.name, PEOPLE()[s.payer]?.color || "#8e8e93", srcInfo(s.id))).join("");
    const m = srcInfo("manual");
    if (m.n) html += pill("manual", "Cash & extras", "#8e8e93", m);
    $("#strip").innerHTML = html || `<span class="none">No cards or cash yet</span>`;
  }
  function openSourceMenu(id, focusSel) {
    const anchor = $(`#strip [data-menu="${CSS.escape(id)}"]`); if (!anchor) { closePop(false); return; }
    const [A, B] = PEOPLE().map(p => p.name);
    const g = srcInfo(id);
    const brk = [g.shared && `Split ${money(g.shared)}`, g.own0 && `${esc(A)} ${money(g.own0)}`, g.own1 && `${esc(B)} ${money(g.own1)}`, g.skip && `${g.skip} skipped`].filter(Boolean).join(" · ");
    const sorted = `<div class="mini" aria-hidden="true"><i style="width:${g.n ? (g.n - g.un) / g.n * 100 : 0}%"></i></div>`;
    openPop(anchor, "menu", p => {
      if (id === "manual") {
        p.setAttribute("aria-label", "Cash & extras");
        p.innerHTML = `<div class="sm-h"><span class="sw static" style="--c:#8e8e93" aria-hidden="true"></span><b>Cash & extras</b></div>
          <div class="sm-eff num">${money(Math.abs(g.eff))}<small>${owedLabel(g.eff, A, B)}</small></div>${sorted}
          <div class="sm-meta num">${g.n} item${g.n === 1 ? "" : "s"} added by hand${g.un ? ` · <span class="w">${g.un} unsorted</span>` : ""}<br>${g.gs.map(x => `${esc(x.name)}: ${money(Math.abs(x.eff))} ${owedLabel(x.eff, A, B)}`).join("<br>")}</div>
          <div class="sm-acts"><button class="btn small" data-act="add">Add expense</button><button class="btn small ghost" data-show="manual">Show in ledger</button></div>`;
      } else {
        const s = S.sources.find(x => x.id === id), col = PEOPLE()[s.payer]?.color || "#8e8e93";
        p.setAttribute("aria-label", s.name);
        p.innerHTML = `<div class="sm-h"><span class="sw static" style="--c:${col}" aria-hidden="true"></span><input class="inline" data-sname="${s.id}" value="${esc(s.name)}" aria-label="Card name" spellcheck="false"></div>
          <div class="sm-row"><span class="lbl">Paid by</span><div class="own" role="radiogroup" aria-label="Who pays this card">${PEOPLE().map((pp, i) =>
            `<button type="button" role="radio" data-payer="${i}" data-sid="${s.id}" style="--oc:${pp.color};--oi:${ink(pp.color)}" aria-checked="${s.payer === i}">${esc(pp.name)}</button>`).join("")}</div></div>
          <div class="sm-eff num">${money(Math.abs(g.eff))}<small>${owedLabel(g.eff, A, B)}</small></div>${sorted}
          <div class="sm-meta num">${g.n} rows${g.un ? ` · <span class="w">${g.un} unsorted</span>` : g.n ? " · all sorted" : ""}${s.preset ? ` · ${esc(s.preset)}` : ""}${brk ? `<br>${brk}` : ""}</div>
          <div class="sm-acts"><button class="btn small" data-more="${s.id}">Import more</button><button class="btn small ghost" data-show="${s.id}">Show in ledger</button><button class="btn small ghost danger" data-sdel="${s.id}">Remove</button></div>`;
      }
      p.onclick = srcClick; p.onchange = srcChange; p.onkeydown = blurOnEnter;
      requestAnimationFrame(() => (focusSel && p.querySelector(focusSel) || p.querySelector("button, input"))?.focus({ preventScroll: true }));
    });
  }

  /* 3a. sort one row at a time */
  function inboxList() {
    const q = S.txns.filter(t => t.owner == null).sort((a, b) => (a.date || "0").localeCompare(b.date || "0") || a.desc.localeCompare(b.desc));
    let list = q.filter(t => !ui.later.has(t.id));
    if (!list.length && q.length) { ui.later.clear(); list = q; }
    return { q, list };
  }
  let inboxRendering = false;
  function renderInbox() {
    inboxRendering = true;
    try { drawInbox(); } finally { inboxRendering = false; }
    paintPeers();
    if (hooks.rendered) hooks.rendered();
  }
  // A loose merchant key so "AplPay MOBILE ICOCA OSAKA JP" matches its other charges.
  const merchantKey = d => d.toUpperCase().replace(/^(APLPAY|SQ \*|TST\*|PAYPAL \*)\s*/, "").replace(/[^A-Z ]/g, " ").split(/\s+/).filter(Boolean).slice(0, 2).join(" ");
  /* ---------- where the money went: categories ---------- */
  // the statement's own category (Amex "Restaurant-Bar & Café", Chase "Food & Drink", ...) grouped into plain names
  const CAT_COLOR = { "Food & drink": "#ff9f0a", Groceries: "#30d158", Shopping: "#bf5af2", Lodging: "#64d2ff", "Flights & tours": "#0a84ff",
    Transport: "#ffd60a", "Phone & internet": "#5e5ce6", Activities: "#ff375f", Health: "#63e6e2", Cash: "#ac8e68", "Pre-trip": "#d86d3a", Other: "#8e8e93" };
  function categoryOf(t) {
    if (t.manual) return t.kind === "cash" || t.kind === "cashbuy" ? "Cash" : t.kind === "pretrip" ? "Pre-trip" : "Other";
    const c = field(t, /categor/i);
    if (!c) return "Other";
    if (/grocer|supermarket/i.test(c)) return "Groceries";
    if (/restaurant|bar\b|caf[eé]|food|dining|drink/i.test(c)) return "Food & drink";
    if (/lodging|hotel/i.test(c)) return "Lodging";
    if (/airline|air travel|travel agenc|flight/i.test(c)) return "Flights & tours";
    if (/transport|taxi|rail|transit|gas|fuel|parking|car rental|auto/i.test(c)) return "Transport";
    if (/communication|internet|phone|telecom|cable/i.test(c)) return "Phone & internet";
    if (/pharmac|drug|health|medical/i.test(c)) return "Health";
    if (/entertainment|recreation|amusement|attraction/i.test(c)) return "Activities";
    if (/merchandise|retail|shop|store|cloth|electronic|book|department|hardware/i.test(c)) return "Shopping";
    if (/travel/i.test(c)) return "Flights & tours";
    return "Other";
  }
  function categoriesHTML() {
    const tot = new Map();
    for (const t of S.txns) {
      if (t.owner === "skip") continue;
      const g = categoryOf(t);
      tot.set(g, (tot.get(g) || 0) + Core.usd(t, S));
    }
    let other = tot.get("Other") || 0; tot.delete("Other");
    let rows = [...tot].filter(([, v]) => Math.abs(v) >= 0.005).sort((a, b) => b[1] - a[1]);
    other += rows.slice(7).reduce((s, [, v]) => s + v, 0); rows = rows.slice(0, 7);
    if (Math.abs(other) >= 0.005) rows.push(["Other", other]);
    const sum = rows.reduce((s, [, v]) => s + v, 0);
    if (!rows.length || sum <= 0) return "";
    return `<div class="cats" aria-label="Spending by category">
      <div class="ch"><b>Where it went</b><span class="num">${money(sum)}</span></div>
      <div class="cbar" aria-hidden="true">${rows.filter(([, v]) => v > 0).map(([g, v]) => `<i style="--c:${CAT_COLOR[g]};flex:${v}" title="${esc(g)} ${money(v)}"></i>`).join("")}</div>
      <div class="clist">${rows.map(([g, v]) => `<div class="crow" style="--c:${CAT_COLOR[g]}"><i></i><span>${esc(g)}</span><b class="num">${money(v)}</b><em class="num">${Math.round(v / sum * 100)}%</em></div>`).join("")}</div>
    </div>`;
  }

  function drawInbox() {
    const { q, list } = inboxList(), box = $("#inbox");
    const picked = ui.current && S.txns.find(x => x.id === ui.current);
    if (!picked) ui.current = null;
    let t = picked;
    if (!t) {
      // stay on the row already showing; otherwise take the next one. While you're both sorting, one of you
      // works from the oldest charge and the other from the newest, so your cards never land on the same row.
      const order = ui.backwards ? [...list].reverse() : list;
      t = (ui.lock && list.find(x => x.id === ui.lock)) || order.find(x => !ui.peerRows.has(x.id)) || order[0];
    }
    ui.lock = t && t.owner == null ? t.id : null;
    ui.shown = t ? t.id : null;
    ui.shown = t ? t.id : null;
    const head = `<div class="sechead"><h2>Sort <span class="hs">${q.length ? `${q.length} left` : "one at a time"}</span></h2></div>`;
    const [A, B] = PEOPLE();
    const ownLabel = o => o === "shared" ? ["Split", "var(--fg)"] : o === "skip" ? ["Skip", "var(--faint)"] : [PEOPLE()[o].name, PEOPLE()[o].color];
    if (!t) {
      box.innerHTML = head + `<div class="tcard done">${S.txns.length ? `<div class="tickbig" aria-hidden="true"></div><b>Everything's sorted</b><p>Every row counts toward the balance. Change any of them in the ledger.</p>`
        : `<b>Nothing to sort yet</b><p>Import a statement and its rows will come up here one at a time.</p>`}</div>`;
      const cats = categoriesHTML();
      if (cats) box.querySelector(".tcard.done").insertAdjacentHTML("beforeend", `<div class="done-cats">${cats}</div>`);
      return;
    }
    const p = Core.payerOf(t, S), pc = p === "pool" ? "#8e8e93" : PEOPLE()[p]?.color, pn = p === "pool" ? "shared cash" : PEOPLE()[p]?.name;
    const src = t.manual ? Core.KINDS[t.kind || "other"] : (S.sources.find(s => s.id === t.src)?.name || "");
    const loc = t.manual ? (t.cur && t.cur !== "USD" ? localStr(t.amt, t.cur) : "") : (t.local != null ? localStr(t.local, t.cur || S.currency) : "");
    const date = t.date ? dObj(t.date).toLocaleDateString("en-US", { weekday: "long", month: "long", day: "numeric", year: "numeric" }) : "No date";
    const total = S.txns.length, done = total - q.length;
    // how earlier charges at the same merchant were sorted (a reminder, never applied automatically)
    const mk = merchantKey(t.desc), seen = {};
    if (mk) for (const x of S.txns) if (x !== t && x.owner != null && merchantKey(x.desc) === mk) seen[x.owner] = (seen[x.owner] || 0) + 1;
    const hist = Object.entries(seen).map(([o, n]) => { const [l, c] = ownLabel(parseOwner(o)); return `<span class="hpill" style="--oc:${c}"><i></i>${esc(l)} <b class="num">×${n}</b></span>`; }).join("");
    const detRows = t.manual
      ? [["Type", Core.KINDS[t.kind || "other"].replace(/s$/, "")], t.cur && t.cur !== "USD" ? ["Converted at", `1 USD = ${S.rate} ${t.cur}`] : null].filter(Boolean)
      : (t.extra || []);
    const det = detRows.map(([k, v]) => `<dt>${esc(k)}</dt><dd>${esc(v)}</dd>`).join("");
    const resort = t.owner != null;
    box.innerHTML = head + `
      <div class="tcard" tabindex="0" data-id="${t.id}" aria-label="${esc(t.desc)}, ${money(Core.usd(t, S))}. Press 1 Split, 2 ${esc(A.name)}, 3 ${esc(B.name)}, 0 Skip${resort ? "" : ", L for later"}.">
        <div class="ttop">
          <div class="tmeta"><span class="tdate">${date}</span><span class="tpos num">${done + 1 <= total ? `${Math.min(done + 1, total)} of ${total}` : ""}</span></div>
          <span class="src"><i style="--pc:${pc}"></i>${esc(src)} · paid by ${esc(pn)}</span>
        </div>
        <div class="tmid">
          <span class="m">${esc(t.desc)}</span>
          <span class="a num">${money(Core.usd(t, S))}</span>
          ${loc ? `<span class="loc num">${loc}</span>` : ""}
          ${t.note ? `<span class="note">${esc(t.note)}</span>` : ""}
          ${t.manual ? "" : `<div class="tmap" id="tmap" data-id="${t.id}"></div>`}
          ${det ? `<dl class="tdet">${det}</dl>` : ""}
          ${hist ? `<div class="hist"><span>Earlier at ${esc(mk.toLowerCase().replace(/\b\w/g, c => c.toUpperCase()))}</span>${hist}</div>` : ""}
        </div>
        <div class="perf" aria-hidden="true"></div>
        <div class="tbot">
          ${categoriesHTML()}
          <div class="tfoot"><span>${resort
            ? `<button class="btn small ghost" data-back>Back to unsorted</button>`
            : `<button class="btn small ghost" data-later>Later <kbd style="font-size:11px;opacity:.6">L</kbd></button>`}<button class="btn small ghost" data-undo ${undo.length ? "" : "disabled"}>Undo</button></span></div>
        </div>
      </div>`;
    if (!t.manual) showMap(t, list[1]);
    if (ui.inboxFocus) box.querySelector(".tcard").focus({ preventScroll: true });
  }

  /* ---------- board ---------- */
  function visible() {
    const q = ui.q.trim().toLowerCase();
    return S.txns.filter(t => {
      if (ui.filter === "un" && t.owner != null) return false;
      if (ui.filter !== "all" && ui.filter !== "un" && String(t.owner) !== ui.filter) return false;
      if (ui.src === "manual" && !t.manual) return false;
      if (ui.src !== "all" && ui.src !== "manual" && t.src !== ui.src) return false;
      if (q && !(t.desc + " " + (t.note || "")).toLowerCase().includes(q)) return false;
      return true;
    }).sort((a, b) => (a.date || "0").localeCompare(b.date || "0") || (a.manual ? 1 : 0) - (b.manual ? 1 : 0) || a.desc.localeCompare(b.desc));
  }

  function ownButtons(owner, label = "Belongs to") {
    const [A, B] = PEOPLE();
    const opt = (o, text, cls, c, i = c.startsWith("#") ? ink(c) : "var(--on-fg)") => `<button type="button" role="radio" data-o="${o}" class="${cls}" style="--oc:${c};--oi:${i}" aria-checked="${String(owner) === String(o)}">${esc(text)}</button>`;
    return `<div class="own" role="radiogroup" aria-label="${label}">${opt("shared", "Split", "o-sh", "var(--fg)")}${opt(0, A.name, "o-a", A.color)}${opt(1, B.name, "o-b", B.color)}${opt("skip", "Skip", "o-skip", "var(--field)", "var(--muted)")}</div>`;
  }

  function renderBoard() {
    const c = counts();
    const f = [["all", "All", "var(--faint)"], ["un", "Unassigned", "var(--warn)"], ["shared", "Split", "var(--fg)"], ["0", PEOPLE()[0].name, PEOPLE()[0].color], ["1", PEOPLE()[1].name, PEOPLE()[1].color], ["skip", "Skipped", "var(--line)"]];
    $("#filters").innerHTML = f.map(([k, t, col]) => `<button class="fchip" data-f="${k}" aria-pressed="${ui.filter === k}" style="--c:${col}"><i></i>${esc(t)} <b>${c[k]}</b></button>`).join("");
    const sf = $("#srcFilter");
    sf.innerHTML = `<option value="all">All cards</option>` + S.sources.map(s => `<option value="${s.id}" data-color="${PEOPLE()[s.payer]?.color}">${esc(s.name)}</option>`).join("") + `<option value="manual" data-color="#8e8e93">Added by hand</option>`;
    if (ui.src !== "all" && ui.src !== "manual" && !S.sources.some(s => s.id === ui.src)) ui.src = "all";
    sf.value = ui.src;

    const list = visible();
    for (const id of [...ui.sel]) if (!S.txns.some(t => t.id === id)) ui.sel.delete(id);
    $("#txCount").textContent = list.length === S.txns.length ? `${S.txns.length}` : `${list.length} of ${S.txns.length}`;
    const box = $("#rows");
    const hadFocus = box.contains(document.activeElement);
    if (!S.txns.length) {
      box.innerHTML = `<div class="board-empty"><b>No transactions yet</b>Import a card statement (CSV or Excel), or add cash and pre-trip expenses by hand.</div>`;
    } else if (!list.length) {
      box.innerHTML = `<div class="board-empty"><b>Nothing here</b>No rows match these filters.</div>`;
    } else {
      let html = "", day = null;
      for (const t of list) {
        if (t.date !== day) {
          day = t.date;
          html += `<div class="day"><b>${day ? dObj(day).toLocaleDateString("en-US", { weekday: "short", month: "short", day: "numeric", year: "numeric" }) : "No date"}</b></div>`;
        }
        const p = Core.payerOf(t, S), pc = p === "pool" ? "#8e8e93" : PEOPLE()[p]?.color;
        const pn = p === "pool" ? "shared cash" : PEOPLE()[p]?.name;
        const src = t.manual ? (Core.KINDS[t.kind || "other"] + ` · paid by ${pn}`) : (S.sources.find(s => s.id === t.src)?.name || "");
        const loc = t.manual ? (t.cur && t.cur !== "USD" ? localStr(t.amt, t.cur) : "") : (t.local != null ? localStr(t.local, t.cur || S.currency) : "");
        const meta = [src, loc, t.note].filter(Boolean).map(esc).join(" · ");
        const a = Core.usd(t, S);
        const cls = (t.owner == null ? "un" : t.owner === "skip" ? "skip" : "") + (ui.shown === t.id ? " cur" : "");
        html += `<div class="row ${cls}${ui.focus === t.id ? " focus" : ""}" data-id="${t.id}" tabindex="0" aria-label="${esc(t.desc)} ${money(a)}">
          <input type="checkbox" class="cb" data-sel aria-label="Select ${esc(t.desc)}" ${ui.sel.has(t.id) ? "checked" : ""}>
          <i class="pdot" style="--pc:${pc}" title="Paid by ${esc(pn)}"></i>
          <span class="txt">${t.manual ? `<button class="ds" data-edit>${esc(t.desc)}</button>` : `<span class="ds" title="${esc(t.desc)}">${esc(t.desc)}</span>`}<span class="mt">${meta}</span></span>
          <span class="amt num${a < 0 ? " neg" : ""}">${money(a)}</span>
          ${ownButtons(t.owner)}
          ${t.manual ? `<button class="x" data-del aria-label="Delete ${esc(t.desc)}">×</button>` : `<span class="xs"></span>`}
        </div>`;
      }
      box.innerHTML = html;
    }
    renderBulk();
    paintPeers();
    if (ui.focus) {
      const el = box.querySelector(`[data-id="${CSS.escape(ui.focus)}"]`);
      if (el && hadFocus && !ui.inboxFocus) { el.focus({ preventScroll: true }); el.scrollIntoView({ block: "nearest" }); }
    }
  }

  /* who else is looking at which row (online trips): a small tag in their colour */
  function paintPeers() {
    for (const el of $$(".ptag")) el.remove();
    for (const [id, list] of ui.peerRows) {
      const tags = list.map(p => `<span class="ptag" style="--pc:${p.color}" title="${esc(p.name)} has this row open">${esc(p.name)}</span>`).join("");
      const row = $(`#rows [data-id="${CSS.escape(id)}"] .ds`);
      if (row) row.insertAdjacentHTML("afterend", `<span class="ptags">${tags}</span>`);
      const card = $(`#inbox .tcard[data-id="${CSS.escape(id)}"] .tmeta`);
      if (card) card.insertAdjacentHTML("beforeend", `<span class="ptags">${list.map(p => `<span class="ptag" style="--pc:${p.color}">${esc(p.name)} is here too</span>`).join("")}</span>`);
    }
    for (const el of $$(".ptags:empty")) el.remove();
  }

  function renderBulk() {
    const bar = $("#bulk");
    if (!ui.sel.size) { bar.hidden = true; return; }
    bar.hidden = false;
    bar.innerHTML = `<span class="n">${ui.sel.size} selected</span>${ownButtons(null, "Assign selected rows")}
      <button class="btn small ghost" data-ball>Select all shown</button><button class="btn small ghost" data-bclear>Clear</button>`;
  }

  /* ---------- assigning ---------- */
  const parseOwner = v => v === "shared" || v === "skip" ? v : Number(v);
  function assign(ids, owner) {
    const order = visible().map(t => t.id);
    const last = ids[ids.length - 1], idx = order.indexOf(last);
    change(() => { for (const t of S.txns) if (ids.includes(t.id)) t.owner = t.owner === owner && ids.length === 1 ? null : owner; });
    return order[idx + 1] || order[idx - 1] || null;
  }

  $("#rows").addEventListener("click", e => {
    const row = e.target.closest(".row"); if (!row) return;
    const id = row.dataset.id;
    const ob = e.target.closest(".own button");
    if (ob) { ui.focus = id; assign([id], parseOwner(ob.dataset.o)); return; }
    if (e.target.matches("[data-sel]")) {
      e.target.checked ? ui.sel.add(id) : ui.sel.delete(id);
      if (e.shiftKey && ui.lastSel) {
        const order = visible().map(t => t.id), a = order.indexOf(ui.lastSel), b = order.indexOf(id);
        if (a >= 0 && b >= 0) for (const x of order.slice(Math.min(a, b), Math.max(a, b) + 1)) e.target.checked ? ui.sel.add(x) : ui.sel.delete(x);
        renderBoard();
      }
      ui.lastSel = id; renderBulk(); return;
    }
    if (e.target.closest("[data-edit]")) { openEditor(S.txns.find(t => t.id === id)); return; }
    if (e.target.closest("[data-del]")) {
      const t = S.txns.find(x => x.id === id);
      change(() => { S.txns = S.txns.filter(x => x.id !== id); }, `Deleted “${t.desc}”. Ctrl+Z to undo.`); return;
    }
    ui.focus = id;
    showInSort(id);
  });
  // Clicking a ledger row brings it up in the Sort card (to check it or change it there).
  function showInSort(id) {
    ui.current = id;
    renderInbox();
    for (const r of $$(".row.cur", $("#rows"))) r.classList.remove("cur");
    $(`#rows [data-id="${CSS.escape(id)}"]`)?.classList.add("cur");
    if (matchMedia("(max-width: 1099px)").matches) $("#inbox").scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth", block: "start" });
  }
  $("#rows").addEventListener("focusin", e => { const r = e.target.closest(".row"); if (r) ui.focus = r.dataset.id; });
  $("#rows").addEventListener("keydown", e => {
    const row = e.target.closest(".row"); if (!row || e.target !== row) return;
    const id = row.dataset.id, t = S.txns.find(x => x.id === id);
    const keys = { "1": "shared", "2": 0, "3": 1, "0": "skip", "x": "skip", "s": "shared" };
    if (e.key in keys && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault(); const next = assign([id], keys[e.key]);
      if (next) { ui.focus = next; renderBoard(); }
      return;
    }
    const rows = $$(".row", $("#rows")), i = rows.indexOf(row);
    if (e.key === "ArrowDown" || e.key === "j") { e.preventDefault(); rows[i + 1]?.focus(); }
    else if (e.key === "ArrowUp" || e.key === "k") { e.preventDefault(); rows[i - 1]?.focus(); }
    else if (e.key === " ") { e.preventDefault(); ui.sel.has(id) ? ui.sel.delete(id) : ui.sel.add(id); row.querySelector("[data-sel]").checked = ui.sel.has(id); renderBulk(); }
    else if (e.key === "Enter" && t.manual) { e.preventDefault(); openEditor(t); }
    else if ((e.key === "Delete" || e.key === "Backspace") && t.manual) { e.preventDefault(); row.querySelector("[data-del]").click(); }
  });
  $("#bulk").addEventListener("click", e => {
    const ob = e.target.closest(".own button");
    if (ob) { const ids = [...ui.sel]; const o = parseOwner(ob.dataset.o); change(() => { for (const t of S.txns) if (ui.sel.has(t.id)) t.owner = o; }, `Assigned ${ids.length} rows.`); ui.sel.clear(); renderBoard(); return; }
    if (e.target.closest("[data-ball]")) { for (const t of visible()) ui.sel.add(t.id); renderBoard(); return; }
    if (e.target.closest("[data-bclear]")) { ui.sel.clear(); renderBoard(); }
  });
  $("#filters").addEventListener("click", e => { const b = e.target.closest("[data-f]"); if (!b) return; ui.filter = b.dataset.f; renderBoard(); });
  $("#srcFilter").addEventListener("change", e => { ui.src = e.target.value; renderBoard(); });
  $("#search").addEventListener("input", e => { ui.q = e.target.value; renderBoard(); });

  /* ---------- header / settings events ---------- */
  $("#tripName").addEventListener("change", e => change(() => { S.name = e.target.value.trim() || "Untitled trip"; }));
  $("#tripName").addEventListener("keydown", e => { if (e.key === "Enter") e.target.blur(); });
  function blurOnEnter(e) { if (e.key === "Enter" && e.target.matches("input")) e.target.blur(); }
  function srcChange(e) {
    const t = e.target;
    if (t.dataset.pname != null) { const i = +t.dataset.pname; change(() => { S.people[i].name = t.value.trim(); }); }
    if (t.dataset.sname) {
      const id = t.dataset.sname, menuOpen = ps && ps.kind === "menu";
      change(() => { const s = S.sources.find(x => x.id === id); if (s) s.name = t.value.trim() || s.name; });
      if (menuOpen) openSourceMenu(id, "[data-sname]");
    }
  }
  function srcClick(e) {
    const sw = e.target.closest("[data-color]");
    if (sw) {
      const i = +sw.dataset.color;
      openColor(sw, PEOPLE()[i].color, PEOPLE()[i].name, (hex, live) => {
        if (live) sw.style.setProperty("--c", hex); else change(() => { S.people[i].color = hex; });
      });
      return;
    }
    const menu = e.target.closest("[data-menu]");
    if (menu) { if (ps && ps.anchor === menu) closePop(true); else openSourceMenu(menu.dataset.menu); return; }
    const pay = e.target.closest("[data-payer]");
    if (pay) { const id = pay.dataset.sid, i = +pay.dataset.payer; change(() => { S.sources.find(x => x.id === id).payer = i; }); openSourceMenu(id, `[data-payer="${i}"]`); return; }
    const act = e.target.closest("[data-act]")?.dataset.act;
    const m = e.target.closest("[data-more]"), d = e.target.closest("[data-sdel]"), sh = e.target.closest("[data-show]");
    if (act || m || d || sh) closePop(false);
    if (act === "export") exportCSV();
    if (act === "copy") copySummary();
    if (act === "import") { importTarget = null; $("#fileImport").click(); }
    if (act === "add") openEditor(null);
    if (m) { importTarget = m.dataset.more; $("#fileImport").click(); }
    if (sh) { ui.src = sh.dataset.show; ui.filter = "all"; renderBoard(); $("#board").scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth", block: "start" }); }
    if (d) { const s = S.sources.find(x => x.id === d.dataset.sdel); change(() => { S.sources = S.sources.filter(x => x !== s); S.txns = S.txns.filter(t => t.src !== s.id); }, `Removed ${s.name} and its rows. Ctrl+Z to undo.`); }
  }
  for (const id of ["#scale", "#srcbar"]) {
    const el = $(id);
    el.addEventListener("keydown", blurOnEnter);
    el.addEventListener("change", srcChange);
    el.addEventListener("click", srcClick);
  }

  /* ---------- map: where the charge happened ----------
     Looks the place up with OpenStreetMap's Nominatim (at most one request per second,
     every answer cached) and draws OpenStreetMap tiles. Only the merchant name, city and
     country are sent; never amounts. Results are saved on the row (t.geo). */
  const GEO_KEY = "halves.geo", GEO_V = 3;
  let geoCache = {};
  try { geoCache = JSON.parse(localStorage.getItem(GEO_KEY) || "{}"); } catch (e) { /* ignore */ }
  const COUNTRY = { JAPAN: "jp", PERU: "pe", THAILAND: "th", SINGAPORE: "sg", "UNITED STATES": "us", USA: "us", MEXICO: "mx", CANADA: "ca",
    "UNITED KINGDOM": "gb", FRANCE: "fr", SPAIN: "es", ITALY: "it", GERMANY: "de", PORTUGAL: "pt", "SOUTH KOREA": "kr", KOREA: "kr",
    CHINA: "cn", TAIWAN: "tw", "HONG KONG": "hk", INDONESIA: "id", MALAYSIA: "my", VIETNAM: "vn", PHILIPPINES: "ph", AUSTRALIA: "au",
    COLOMBIA: "co", BRAZIL: "br", CHILE: "cl", ARGENTINA: "ar", "COSTA RICA": "cr", "DOMINICAN REPUBLIC": "do", NETHERLANDS: "nl", SWITZERLAND: "ch" };
  const field = (t, re) => (t.extra || []).find(([k]) => re.test(k))?.[1] || "";

  /* --- reading a statement row for a place to search (works for any country) --- */
  // statement category lines, e.g. "GROCERY STORE", "BAR/NIGHTCLUB", "CAMERA & PHOTO SUPPLY"
  const CATEGORY_RE = /\b(STORES?|RESTAURANTS?|RETAIL|SUPPL(Y|IES)|SERVICES?|NIGHTCLUB|LODGING|MERCHANDISE|PHARMAC(Y|IES)|DRUG STORES?|GROCER(Y|IES)|NETWORK|ENTERTAINMENT|TRANSPORTATION|AGENC(Y|IES)|MISC|SPECIALTY|DEPARTMENT|FAST FOOD|CAMERA & PHOTO|PROFESSIONAL|EATING PLACES)\b|\//;
  // charges with no physical place: online shops, ride-hailing, transit-card top-ups, refunds, fees
  const NO_PLACE_RE = /\b(ONLINE|INTERNET|WWW\.|\.COM\b|AMAZON|APPLE\.COM|GOOGLE \*|NETFLIX|SPOTIFY|STEAM|PAYMENT|THANK YOU|AUTOPAY|GLOBAL BLUE|TAX ?FREE|TAX REFUND|VAT REFUND|INTEREST CHARGE|ANNUAL FEE|LATE FEE|FOREIGN TRANSACTION|MOBILE (ICOCA|SUICA|PASMO)|ICOCA|SUICA|PASMO|EZ-?LINK|RABBIT CARD|TOP ?UP|SMART EX|GRAB\*?|UBER|LYFT|BOLT\.EU|AIRBNB|BOOKING\.COM|EXPEDIA|AGODA|KLOOK|TRIP\.COM)\b/i;
  // card-terminal companies: their address is their head office, not the shop
  const PROCESSOR_RE = /^(CULQI|OPENPAY|NIUBIZ|IZIPAY|VISANET|SUMUP|STRIPE|SQUARE|PAYPAL|MERCADO ?PAGO|OMISE|2C2P|KSHER|GB ?PRIME ?PAY|ADYEN|PAYU|DLOCAL|EBANX|XENDIT|MIDTRANS|ZETTLE|IZETTLE|PAYMONGO|ALIPAY|WECHAT ?PAY)\b/i;
  const NO_PLACE_CAT = /internet|online|fees|adjustment|payment|interest|insurance|subscription/i;
  // words for administrative areas, dropped to make a simpler fallback search
  const ADMIN_RE = /\b(DISTRICT|PROVINCE|PREFECTURE|MUNICIPALITY|CITY OF|KHET|AMPHOE|TAMBON|CHANGWAT|MUANG)\b/g;
  const ADMIN_SUFFIX_RE = /(?<=[A-Z]{3})(SHI|KU|FU|KEN|CHO|MACHI)$/;
  const stripPrefix = v => v.replace(/^(APLPAY\s+|GPAY\s+|SPAY\s+)?([A-Z]{2,5}\s?\*\s?)?/i, "").replace(/[*#]/g, " ").replace(/\s+/g, " ").trim();
  const decodeLine = v => v.split(/\s+/).filter(w => !/\d{4,}/.test(w)).join(" ").trim();
  const compact = v => stripPrefix(v).toUpperCase().replace(/[^A-Z]/g, "");
  const isCode = v => /^[A-Z]{2}$/.test(v);
  const lcp = (a, b) => { let i = 0; while (i < a.length && i < b.length && a[i] === b[i]) i++; return i; };
  function parseRow(t) {
    const desc = t.desc || "";
    const cat = field(t, /categor/i);
    if (NO_PLACE_RE.test(desc) || NO_PLACE_CAT.test(cat)) return { noPlace: true };
    const countryName = field(t, /country/i).toUpperCase();
    // keep every line in its position: [header codes or category] merchant, city, state/country code, [trailer]
    const raw = field(t, /extended/i).split(" · ").map(x => x.trim()).filter(Boolean);
    const lines = raw.map(decodeLine);
    const dC = compact(desc), dWords = new Set(stripPrefix(desc).toUpperCase().split(/[^A-Z]+/).filter(w => w.length > 2));
    let mi = -1, best = 0;
    lines.forEach((x, i) => {
      if (!x || x === "*" || isCode(x)) return;
      const words = stripPrefix(x).toUpperCase().split(/[^A-Z]+/).filter(w => w.length > 2);
      const score = Math.max(words.filter(w => dWords.has(w)).length * 10, lcp(compact(x), dC) >= 5 ? lcp(compact(x), dC) : 0);
      if (score > best) { best = score; mi = i; }
    });
    const okCity = v => v && v !== "*" && !isCode(v) && !CATEGORY_RE.test(v) && !/\d/.test(v);
    let name = mi >= 0 ? stripPrefix(lines[mi]) : stripPrefix(desc).replace(/\s+[A-Z]{2}$/, "");
    let city = mi >= 0 && okCity(lines[mi + 1]) ? lines[mi + 1] : "";
    const codeAfter = mi >= 0 ? [lines[mi + 1], lines[mi + 2]].find(v => v && isCode(v)) : "";
    const [cityF, stateF] = field(t, /city/i).split(" · ").map(x => (x || "").trim());
    if (!city && okCity(cityF)) city = cityF;
    // "BIC CAMERA AKIHABARA -CHIYODA-KU": the part after " -" is the neighbourhood
    let area = "";
    const dash = name.match(/^(.*?\S)\s+-\s*(.+)$/);
    if (dash) { name = dash[1]; area = dash[2].replace(/-[A-Z]{1,4}\b/g, " ").replace(/-/g, " ").replace(/\s+/g, " ").trim(); }
    if (countryName) name = name.replace(new RegExp(`\\s+${countryName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}$`, "i"), "");
    name = name.replace(/\s+[A-Z]{2}$/, "").trim();
    if (countryName) area = area.replace(new RegExp(`\\s*\\b${countryName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}$`, "i"), "").trim();
    // a card-terminal company's location is its head office, so only the name of the shop (if any) is kept
    const viaProcessor = PROCESSOR_RE.test(name);
    if (viaProcessor) { name = ""; city = ""; area = ""; }
    return { viaProcessor, name, city, area, state: stateF || (codeAfter && codeAfter !== countryName.slice(0, 2) ? codeAfter : ""), countryName,
      cc: COUNTRY[countryName] || (!countryName && codeAfter ? codeAfter.toLowerCase() : "") };
  }
  // context from the whole statement: city names it uses, and where you were each day
  function geoContext(all) {
    const rows = all.filter(x => !x.manual).map(x => ({ t: x, p: parseRow(x) })).filter(r => !r.p.noPlace && !r.p.viaProcessor);
    const places = new Set(rows.map(r => r.p.city).filter(Boolean).map(c => c.toUpperCase()));
    const byDay = {};
    for (const r of rows) if (r.p.city) (byDay[r.t.date] ||= []).push(r.p.city.toUpperCase());
    const mode = list => { const n = {}; let top = "", hi = 0; for (const c of list || []) { n[c] = (n[c] || 0) + 1; if (n[c] > hi) { hi = n[c]; top = c; } } return top; };
    const dayPlace = date => {
      if (byDay[date]) return mode(byDay[date]);
      const d = dObj(date), near = [-1, 1].map(k => { const x = new Date(d); x.setDate(d.getDate() + k); return isoOf(x); });
      return mode(near.flatMap(x => byDay[x] || []));
    };
    return { places, dayPlace };
  }
  function geoQueries(t, ctx = { places: new Set(), dayPlace: () => "" }) {
    const p = parseRow(t);
    if (p.noPlace) return { cc: "", list: [], noPlace: true };
    let { name, city, area, state, countryName, cc } = p;
    // merchant and city glued together by fixed-width statement columns ("KYOTOUSHIMITSKYOTO")
    if (!city) {
      const nc = name.toUpperCase().replace(/\s+/g, "");
      for (const pl of [...ctx.places].sort((a, b) => b.length - a.length)) {
        const pc = pl.replace(/\s+/g, "");
        if (pc.length >= 4 && nc.length > pc.length + 2 && nc.endsWith(pc)) {
          city = pl;
          let cut = name.length; for (let i = 0, k = 0; i < name.length; i++) if (name[i] !== " " && ++k === nc.length - pc.length) { cut = i + 1; break; }
          name = name.slice(0, cut).trim(); break;
        }
      }
    }
    const usSt = cc === "us" ? state : "";
    const where = [city, usSt].filter(Boolean).join(", ");
    const simple = city.split(/\s+/).map(w => w.replace(ADMIN_SUFFIX_RE, "")).join(" ").replace(ADMIN_RE, "").replace(/\s+/g, " ").trim();
    const where2 = simple && simple !== city ? [simple, usSt].filter(Boolean).join(", ") : "";
    const addr = field(t, /address/i).split(" · ")[0], zip = field(t, /zip|postal/i);
    const short = name.split(" ").slice(0, 2).join(" ");
    const q = [];
    // US street addresses on statements are real; abroad they are often wrong, so they are not used there
    if (cc === "us" && addr && /\d/.test(addr) && (zip || where)) q.push({ q: `${addr}, ${where}${zip ? " " + zip : ""}`, kind: "exact" });
    if (name && area) q.push({ q: `${name}, ${area}${city ? ", " + city : ""}`, kind: "exact" });
    if (name && where) q.push({ q: `${name}, ${where}`, kind: "exact" });
    if (name && where2) q.push({ q: `${name}, ${where2}`, kind: "exact" });
    if (short && short !== name && where) q.push({ q: `${short}, ${where}`, kind: "exact" });
    // no city on the statement (chain stores): use the city of your other charges that day
    const day = !where && !area && t.date ? ctx.dayPlace(t.date) : "";
    if (p.viaProcessor) return { cc, list: day ? [{ q: day, kind: "city" }] : countryName ? [{ q: countryName, kind: "country" }] : [] };
    if (name && day) q.push({ q: `${name}, ${day}`, kind: "guess" });
    if (name && !day) q.push({ q: name, kind: "guess" });
    if (area) q.push({ q: `${area}${city ? ", " + city : ""}`, kind: "city" });
    if (where) q.push({ q: where, kind: "city" });
    if (where2) q.push({ q: where2, kind: "city" });
    if (day) q.push({ q: day, kind: "city" });
    if (countryName) q.push({ q: countryName, kind: "country" });
    const seen = new Set();
    return { cc, list: q.filter(x => x.q && !seen.has(x.q.toUpperCase()) && seen.add(x.q.toUpperCase())) };
  }
  let geoChain = Promise.resolve(), geoLast = 0;
  function nominatim(q, cc) {
    const key = cc + "|" + q.toUpperCase();
    if (key in geoCache) return Promise.resolve(geoCache[key]);
    geoChain = geoChain.then(async () => {
      if (key in geoCache) return geoCache[key];
      const wait = geoLast + 1100 - Date.now(); if (wait > 0) await new Promise(r => setTimeout(r, wait));
      geoLast = Date.now();
      const url = `https://nominatim.openstreetmap.org/search?format=jsonv2&limit=1&accept-language=en${cc ? `&countrycodes=${cc}` : ""}&q=${encodeURIComponent(q)}`;
      const res = await fetch(url, { headers: { Accept: "application/json" } });
      if (!res.ok) throw new Error("lookup failed");
      const hit = (await res.json())[0];
      const out = hit ? { lat: +hit.lat, lon: +hit.lon, name: hit.display_name } : null;
      geoCache[key] = out;
      try { localStorage.setItem(GEO_KEY, JSON.stringify(geoCache)); } catch (e) { /* ignore */ }
      return out;
    });
    return geoChain;
  }
  async function locate(t) {
    if (t.geo && t.geo.v === GEO_V) return t.geo;
    const { cc, list, noPlace } = geoQueries(t, geoContext(S.txns));
    if (noPlace) { t.geo = { none: true, noPlace: true, v: GEO_V }; persist(); return t.geo; }
    for (const { q, kind } of list) {
      const hit = await nominatim(q, cc);
      if (hit) { t.geo = { ...hit, kind, v: GEO_V }; persist(); return t.geo; }
    }
    t.geo = { none: true, v: GEO_V }; persist();
    return t.geo;
  }
  function showMap(t, next) {
    const box = $("#tmap"); if (!box) return;
    if (t.geo && t.geo.v === GEO_V) drawMap(box, t.geo);
    else {
      box.className = "tmap loading"; box.innerHTML = `<span class="mmsg">Finding location…</span>`;
      locate(t).then(g => { const b = $("#tmap"); if (b && b.dataset.id === t.id) drawMap(b, g); })
        .catch(() => { const b = $("#tmap"); if (b && b.dataset.id === t.id) { b.className = "tmap none"; b.innerHTML = `<span class="mmsg">Map unavailable offline</span>`; } });
    }
    if (next && !next.manual && !(next.geo && next.geo.v === GEO_V)) locate(next).catch(() => {}); // look one row ahead
  }
  function drawMap(box, g, z) {
    if (!g || g.none) { box.className = "tmap none"; box.innerHTML = `<span class="mmsg">${g && g.noPlace ? "No physical location (online, transit card, ride or refund)" : "No location on the statement for this one"}</span>`; return; }
    box.className = "tmap"; // full size before measuring (the "finding location" state is shorter)
    const kind = g.kind || (g.approx ? "city" : "exact");
    z = z || box._z || { exact: 16, guess: 15, city: 11, country: 5 }[kind]; box._z = z;
    const W = box.clientWidth || 420, H = box.clientHeight || 180, n = 2 ** z;
    const px = (g.lon + 180) / 360 * n * 256;
    const lr = g.lat * Math.PI / 180, py = (1 - Math.log(Math.tan(lr) + 1 / Math.cos(lr)) / Math.PI) / 2 * n * 256;
    const x0 = px - W / 2, y0 = py - H / 2;
    // Esri basemaps (no key needed, work from a local file): dark grey canvas + labels in dark mode, street map in light mode
    const ESRI = "https://server.arcgisonline.com/ArcGIS/rest/services/";
    const layers = document.documentElement.dataset.theme === "light"
      ? ["World_Street_Map"] : ["Canvas/World_Dark_Gray_Base", "Canvas/World_Dark_Gray_Reference"];
    box._g = g;
    let tiles = "";
    for (let tx = Math.floor(x0 / 256); tx <= Math.floor((x0 + W) / 256); tx++)
      for (let ty = Math.floor(y0 / 256); ty <= Math.floor((y0 + H) / 256); ty++) {
        if (ty < 0 || ty >= n) continue;
        const wx = ((tx % n) + n) % n;
        for (const L of layers) tiles += `<img alt="" draggable="false" src="${ESRI}${L}/MapServer/tile/${z}/${ty}/${wx}" style="left:${Math.round(tx * 256 - x0)}px;top:${Math.round(ty * 256 - y0)}px">`;
      }
    const short = (g.name || "").split(",").slice(0, 3).join(",");
    box.className = "tmap";
    box.innerHTML = `<div class="tiles" aria-hidden="true">${tiles}</div>
      <span class="pin${kind === "city" || kind === "country" ? " area" : ""}" aria-hidden="true"></span>
      <div class="mzoom"><button type="button" data-z="1" aria-label="Zoom in">+</button><button type="button" data-z="-1" aria-label="Zoom out">−</button></div>
      <a class="mcap" href="https://www.openstreetmap.org/?mlat=${g.lat}&mlon=${g.lon}#map=${z}/${g.lat}/${g.lon}" target="_blank" rel="noopener" title="${esc(g.name || "")}">${kind !== "exact" ? `<b>${{ guess: "Best guess", city: "City only", country: "Country only" }[kind]}</b> · ` : ""}${esc(short)}</a>
      <span class="mattr">Esri, HERE, Garmin, © <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener">OpenStreetMap</a></span>`;
    // Esri's dark canvas stops at zoom 16; the street map goes to 19
    const maxZ = document.documentElement.dataset.theme === "light" ? 19 : 16;
    const zoomTo = nz => { nz = Math.max(3, Math.min(maxZ, nz)); if (nz !== box._z) drawMap(box, box._g, nz); };
    box.querySelector(".mzoom").onclick = e => {
      const b = e.target.closest("[data-z]"); if (b) zoomTo(box._z + +b.dataset.z);
    };
    // scroll wheel / trackpad (including pinch) zooms the map instead of scrolling the page
    if (!box._wheel) {
      box._wheel = true;
      let acc = 0, last = 0;
      box.addEventListener("wheel", e => {
        if (!box._g || box._g.none) return;
        e.preventDefault();
        acc += e.deltaY * (e.deltaMode === 1 ? 40 : e.deltaMode === 2 ? 400 : 1) * (e.ctrlKey ? 3 : 1);
        const now = performance.now();
        if (Math.abs(acc) < 60 || now - last < 110) return;
        last = now;
        const step = acc < 0 ? 1 : -1; acc = 0;
        const mz = document.documentElement.dataset.theme === "light" ? 19 : 16;
        const nz = Math.max(3, Math.min(mz, box._z + step));
        if (nz !== box._z) drawMap(box, box._g, nz);
      }, { passive: false });
    }
  }

  /* inbox */
  const inbox = $("#inbox");
  function inboxAssign(id, o) {
    ui.inboxFocus = true; ui.current = null;
    const t = S.txns.find(x => x.id === id);
    if (t && t.owner === o) { renderInbox(); return; } // re-picking the same answer just moves on
    assign([id], o);
  }
  inbox.addEventListener("click", e => {
    const card = inbox.querySelector(".tcard"); if (!card) return;
    const id = card.dataset.id;
    ui.inboxFocus = true;
    if (e.target.closest("[data-later]")) { ui.later.add(id); renderInbox(); return; }
    if (e.target.closest("[data-back]")) { ui.current = null; change(() => { S.txns.find(x => x.id === id).owner = null; }); return; }
    if (e.target.closest("[data-undo]")) doUndo(-1);
  });
  inbox.addEventListener("keydown", e => {
    const card = e.target.closest(".tcard"); if (!card || e.ctrlKey || e.metaKey || e.altKey) return;
    const keys = { "1": "shared", "2": 0, "3": 1, "0": "skip", "x": "skip", "s": "shared" };
    if (e.key in keys && ui.movedAt && Date.now() - ui.movedAt < 450) { e.preventDefault(); return; } // the card just changed under you
    if (e.key in keys) { e.preventDefault(); inboxAssign(card.dataset.id, keys[e.key]); }
    else if ((e.key === "l" || e.key === "L") && card.querySelector("[data-later]")) { e.preventDefault(); ui.inboxFocus = true; ui.later.add(card.dataset.id); renderInbox(); }
  });
  inbox.addEventListener("focusout", e => { if (!inboxRendering && !inbox.contains(e.relatedTarget)) ui.inboxFocus = false; });
  $("#rows").addEventListener("focusin", () => { ui.inboxFocus = false; });

  /* ---------- popovers ---------- */
  const pop = $("#pop"); let ps = null;
  function openPop(anchor, kind, build) {
    closePop(false);
    ps = { anchor, kind };
    pop.className = "pop " + kind; pop.hidden = false; pop.innerHTML = "";
    pop.style.minWidth = kind === "list" ? anchor.getBoundingClientRect().width + "px" : "";
    build(pop);
    anchor.setAttribute("aria-expanded", "true");
    placePop();
    pop.classList.remove("in"); void pop.offsetWidth; pop.classList.add("in");
  }
  function placePop() {
    if (!ps) return;
    const a = ps.anchor.getBoundingClientRect(), w = pop.offsetWidth, h = pop.offsetHeight;
    let topY = a.bottom + 8, origin = "top";
    if (topY + h > innerHeight - 12 && a.top - 8 - h > 12) { topY = a.top - 8 - h; origin = "bottom"; }
    topY = Math.max(12, Math.min(topY, innerHeight - h - 12));
    // header menus hang right-aligned under their button; other popovers start at the anchor's left edge
    const want = ps.kind.startsWith("cmenu") ? a.right - w : a.left;
    const left = Math.max(8, Math.min(want, innerWidth - w - 8));
    pop.style.top = topY + "px"; pop.style.left = left + "px";
    pop.style.transformOrigin = `${Math.round(a.left + a.width / 2 - left)}px ${origin}`;
  }
  function closePop(refocus = true) {
    if (!ps) return;
    const a = ps.anchor; ps = null;
    if (pop.contains(document.activeElement)) document.activeElement.blur(); // commits a pending rename
    if (a.getAttribute("aria-haspopup") === "menu") a.setAttribute("aria-expanded", "false"); else a.removeAttribute("aria-expanded");
    pop.hidden = true; pop.innerHTML = "";
    if (refocus && a.isConnected) a.focus();
  }
  document.addEventListener("pointerdown", e => { if (ps && !pop.contains(e.target) && !ps.anchor.contains(e.target)) closePop(false); }, true);
  addEventListener("resize", placePop);
  addEventListener("scroll", () => ps && placePop(), true);

  /* calendar */
  document.addEventListener("click", e => {
    const b = e.target.closest(".datebtn"); if (!b) return;
    if (ps && ps.anchor === b) { closePop(true); return; }
    openCal(b);
  });
  function openCal(btn) {
    const input = document.getElementById(btn.dataset.for);
    // Start on the expense's date, else the newest transaction's date, else today.
    const latest = S.txns.reduce((m, t) => (t.date && t.date > m ? t.date : m), "");
    let focusIso = input.value || latest || todayIso();
    let view = dObj(focusIso); view.setDate(1);
    const hints = { eDate: "Picks the day of this expense." };
    openPop(btn, "cal", p => {
      p.setAttribute("aria-label", "Choose date");
      const draw = (focus = false) => {
        const y = view.getFullYear(), m = view.getMonth();
        const first = new Date(y, m, 1), startD = new Date(y, m, 1 - first.getDay());
        let cells = "";
        for (let i = 0; i < 42; i++) {
          const d = new Date(startD); d.setDate(startD.getDate() + i);
          const s = isoOf(d), cls = ["cd"];
          if (d.getMonth() !== m) cls.push("o");
          if (s === input.value) cls.push("sel");
          if (s === todayIso()) cls.push("td");
          const dis = false;
          cells += `<button type="button" class="${cls.join(" ")}" data-d="${s}" tabindex="${s === focusIso ? 0 : -1}" ${dis ? "disabled" : ""} aria-label="${d.toDateString()}" ${s === input.value ? 'aria-current="date"' : ""}>${d.getDate()}</button>`;
        }
        p.innerHTML = `<div class="cal-h"><button class="nav" data-nav="-1" aria-label="Previous month">‹</button><b aria-live="polite">${view.toLocaleDateString("en-US", { month: "long", year: "numeric" })}</b><button class="nav" data-nav="1" aria-label="Next month">›</button></div>
          <div class="wk" aria-hidden="true">${"SMTWTFS".split("").map(c => `<span>${c}</span>`).join("")}</div><div class="days" role="grid">${cells}</div>
          <p class="cal-f">${hints[input.id] || ""}${input.id === "eDate" && input.value ? ` <button class="btn small ghost" data-clear style="margin-left:4px">Clear</button>` : ""}</p>`;
        if (focus) p.querySelector(`[data-d="${focusIso}"]`)?.focus();
      };
      draw(true);
      p.onclick = e => {
        const n = e.target.closest("[data-nav]");
        if (n) { view.setMonth(view.getMonth() + +n.dataset.nav); focusIso = isoOf(view); draw(); return; }
        if (e.target.closest("[data-clear]")) { input.value = ""; input.dispatchEvent(new Event("change", { bubbles: true })); syncDateBtns(); closePop(true); return; }
        const d = e.target.closest("[data-d]");
        if (d && !d.disabled) { input.value = d.dataset.d; input.dispatchEvent(new Event("change", { bubbles: true })); syncDateBtns(); closePop(true); }
      };
      p.onkeydown = e => {
        const d = e.target.closest("[data-d]"); if (!d) return;
        const step = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -7, ArrowDown: 7 }[e.key];
        let nd = dObj(d.dataset.d);
        if (step) nd.setDate(nd.getDate() + step);
        else if (e.key === "PageUp") nd.setMonth(nd.getMonth() - 1);
        else if (e.key === "PageDown") nd.setMonth(nd.getMonth() + 1);
        else return;
        e.preventDefault(); focusIso = isoOf(nd);
        view = new Date(nd.getFullYear(), nd.getMonth(), 1); draw(true);
      };
    });
  }

  /* dropdown lists replace every <select> popup */
  document.addEventListener("mousedown", e => {
    const s = e.target.closest("select"); if (!s || s.disabled || e.button !== 0) return;
    e.preventDefault(); s.focus();
    if (ps && ps.anchor === s) { closePop(true); return; }
    openList(s);
  }, true);
  document.addEventListener("keydown", e => {
    const s = e.target; if (s.tagName !== "SELECT") return;
    if (["Enter", " ", "F4"].includes(e.key) || (e.altKey && (e.key === "ArrowDown" || e.key === "ArrowUp"))) { e.preventDefault(); openList(s); }
  }, true);
  function openList(sel) {
    openPop(sel, "list", p => {
      const opts = Array.from(sel.options);
      p.innerHTML = `<div role="listbox" aria-label="${esc(sel.getAttribute("aria-label") || "Options")}">${opts.map((o, i) =>
        `<div class="lo" role="option" tabindex="-1" data-i="${i}" aria-selected="${o.selected}">${o.dataset.color ? `<i style="--c:${o.dataset.color}"></i>` : ""}${esc(o.textContent)}</div>`).join("")}</div>`;
      const items = $$(".lo", p), cur = items[Math.max(0, sel.selectedIndex)];
      requestAnimationFrame(() => { cur?.focus({ preventScroll: true }); if (cur) p.scrollTop = cur.offsetTop - p.clientHeight / 2 + cur.offsetHeight / 2; });
      const pick = i => { if (sel.selectedIndex !== i) { sel.selectedIndex = i; sel.dispatchEvent(new Event("change", { bubbles: true })); } closePop(true); };
      p.onclick = e => { const o = e.target.closest(".lo"); if (o) pick(+o.dataset.i); };
      p.onkeydown = e => {
        const i = items.indexOf(document.activeElement);
        const go = n => { e.preventDefault(); items[Math.max(0, Math.min(items.length - 1, n))]?.focus(); };
        if (e.key === "ArrowDown") go(i + 1); else if (e.key === "ArrowUp") go(i - 1);
        else if (e.key === "PageDown") go(i + 8); else if (e.key === "PageUp") go(i - 8);
        else if (e.key === "Home") go(0); else if (e.key === "End") go(items.length - 1);
        else if (e.key === "Enter" || e.key === " ") { e.preventDefault(); if (i >= 0) pick(i); }
        else if (e.key === "Tab") closePop(false);
      };
    });
  }

  /* colour bubbles */
  function openColor(anchor, hex, title, onPick) {
    if (ps && ps.anchor === anchor) { closePop(true); return; }
    openPop(anchor, "color", p => {
      p.setAttribute("aria-label", "Choose colour");
      p.innerHTML = `<h4>${esc(title)}</h4><div class="cgrid" role="listbox">${PALETTE.map(c => `<button class="cs${c.toLowerCase() === hex.toLowerCase() ? " sel" : ""}" style="--c:${c}" data-c="${c}" aria-label="${c}" tabindex="-1"></button>`).join("")}</div>
        <div class="cfoot"><span class="cur" style="--c:${hex}"></span><span class="hex num">${hex.toUpperCase()}</span><label class="btn small more">More colors<input type="color" value="${hex}" aria-label="Custom colour"></label></div>`;
      const bs = $$(".cs", p); (bs.find(b => b.classList.contains("sel")) || bs[0]).focus();
      p.onclick = e => { const b = e.target.closest(".cs"); if (b) { onPick(b.dataset.c, false); closePop(true); } };
      const ci = $("input[type=color]", p);
      ci.oninput = () => { $(".cur", p).style.setProperty("--c", ci.value); $(".hex", p).textContent = ci.value.toUpperCase(); onPick(ci.value, true); };
      ci.onchange = () => onPick(ci.value, false);
      p.onkeydown = e => {
        const i = bs.indexOf(document.activeElement); if (i < 0) return;
        const step = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -9, ArrowDown: 9 }[e.key];
        if (step) { e.preventDefault(); bs[Math.max(0, Math.min(bs.length - 1, i + step))].focus(); }
      };
    });
  }

  /* ---------- manual expense editor ---------- */
  const ed = $("#editor"); let edT = null;
  function openEditor(t) {
    edT = t;
    const d = t ? { ...t } : { kind: "cash", date: "", desc: "", amt: "", cur: S.currency, payer: 0, owner: "shared", note: "" };
    ed.hidden = false;
    ed.innerHTML = `<h3 id="edTitle">${t ? "Edit expense" : "New expense"}</h3>
      <p class="note">For cash, things bought before the trip, or anything that isn't on an imported statement.</p>
      <div class="egrid">
        <label for="eKind">Type</label><select class="field" id="eKind">${Object.entries(Core.KINDS).map(([k, v]) => `<option value="${k}" ${d.kind === k ? "selected" : ""}>${v.replace(/s$/, "").replace("Pre-trip", "Pre-trip purchase")}</option>`).join("")}</select>
        <label id="eDateL">Date</label><div><button type="button" class="datebtn" data-for="eDate" aria-haspopup="dialog" aria-labelledby="eDateL"></button><input type="date" id="eDate" hidden value="${esc(d.date || "")}"></div>
        <label for="eDesc">Description</label><input type="text" id="eDesc" value="${esc(d.desc)}" placeholder="ATM withdrawal" autocomplete="off">
        <label for="eAmt">Amount</label><div class="amtrow"><input type="number" class="num" id="eAmt" step="0.01" value="${d.amt === "" ? "" : d.amt}" placeholder="0"><select class="field" id="eCur" aria-label="Currency">
          ${[...new Set(["USD", S.currency, d.cur].filter(Boolean))].map(c => `<option ${c === d.cur ? "selected" : ""}>${c}</option>`).join("")}</select></div>
        <span class="conv num" id="eConv"></span>
        <label for="ePayer">Paid by</label><select class="field" id="ePayer">
          ${PEOPLE().map((p, i) => `<option value="${i}" data-color="${p.color}" ${d.payer === i ? "selected" : ""}>${esc(p.name)}</option>`).join("")}
          <option value="pool" data-color="#8e8e93" ${d.payer === "pool" ? "selected" : ""}>Shared cash (money you both put in)</option></select>
        <label>Belongs to</label><div id="eOwn">${ownButtons(d.owner)}</div>
        <label for="eNote">Note</label><input type="text" id="eNote" value="${esc(d.note || "")}" placeholder="Optional" autocomplete="off">
      </div>
      <p class="note" id="eHint"></p>
      <div class="eact">${t ? `<button class="btn ghost" id="eDel">Delete</button>` : "<span></span>"}<div class="r"><button class="btn ghost" id="eCancel">Cancel</button><button class="btn primary" id="eOk">${t ? "Save changes" : "Add"}</button></div></div>`;
    $(".own", ed).classList.add("wide");
    syncDateBtns(ed);
    ed.classList.remove("in"); void ed.offsetWidth; ed.classList.add("in");
    const upd = () => {
      const amt = parseFloat($("#eAmt").value), cur = $("#eCur").value, payer = $("#ePayer").value;
      $("#eConv").textContent = cur !== "USD" && amt ? (S.rate > 0 && cur === S.currency ? `≈ ${money(amt / S.rate)} at 1 USD = ${S.rate} ${cur}` : `Set a rate for ${cur} in Currency`) : "";
      $("#eHint").textContent = payer === "pool"
        ? "Shared cash: bought with cash you both put in. If it belongs to one person, the other gets half of it back."
        : { cash: "A cash withdrawal is usually Split: whoever took it out gets half back.", cashbuy: "Something bought with your own cash.", pretrip: "Bookings or gear bought before the trip.", other: "" }[$("#eKind").value];
      $("#eHint").classList.remove("bad");
    };
    upd();
    ed.oninput = ed.onchange = upd;
    ed.onclick = e => {
      const ob = e.target.closest("#eOwn button");
      if (ob) { $$("#eOwn button", ed).forEach(b => b.setAttribute("aria-checked", String(b === ob))); return; }
      if (e.target.id === "eCancel") closeEditor();
      if (e.target.id === "eDel") { const id = edT.id; closeEditor(); change(() => { S.txns = S.txns.filter(x => x.id !== id); }, "Deleted. Ctrl+Z to undo."); }
      if (e.target.id === "eOk") saveEditor();
    };
    ed.onkeydown = e => { if (e.key === "Enter" && e.target.matches("input[type=text],input[type=number]")) { e.preventDefault(); saveEditor(); } };
    setTimeout(() => $(t ? "#eDesc" : "#eAmt").focus(), 30);
  }
  function saveEditor() {
    const desc = $("#eDesc").value.trim(), amt = parseFloat($("#eAmt").value);
    const on = $("#eOwn button[aria-checked=true]", ed);
    const hint = $("#eHint");
    if (!desc || !amt) { hint.textContent = !desc ? "Add a description." : "Enter an amount."; hint.classList.add("bad"); return; }
    const pv = $("#ePayer").value;
    const rec = {
      manual: true, kind: $("#eKind").value, date: $("#eDate").value, desc, amt: Core.round2(amt), cur: $("#eCur").value,
      payer: pv === "pool" ? "pool" : +pv, owner: on ? parseOwner(on.dataset.o) : null, note: $("#eNote").value.trim(),
    };
    const id = edT ? edT.id : uid();
    closeEditor();
    change(() => {
      const i = S.txns.findIndex(x => x.id === id);
      if (i >= 0) S.txns[i] = { ...S.txns[i], ...rec }; else S.txns.push({ id, ...rec });
    }, edT ? `Updated “${desc}”.` : `Added “${desc}”.`);
    ui.focus = id; renderBoard();
  }
  function closeEditor() { ed.hidden = true; ed.innerHTML = ""; edT = null; }

  /* ---------- import ---------- */
  let importTarget = null, imp = null;
  $("#fileImport").addEventListener("change", async e => {
    const f = e.target.files[0]; e.target.value = ""; if (!f) return;
    try {
      let sheets;
      if (/\.xls[xm]$/i.test(f.name)) sheets = await Core.readXLSX(await f.arrayBuffer());
      else if (/\.xls$/i.test(f.name)) throw new Error("Old .xls files aren't supported. Save it as .xlsx or CSV first.");
      else sheets = [{ name: "CSV", rows: Core.parseCSV(await f.text()) }];
      if (!sheets.length) throw new Error("That file has no sheets.");
      openImporter(f.name, sheets);
    } catch (err) { status(err.message || "Couldn't read that file.", true); }
  });

  function openImporter(name, sheets) {
    const si = Math.max(0, sheets.findIndex(s => Core.detectHeader(s.rows) >= 0));
    imp = { name, sheets, si, target: importTarget || "new", newName: "", newPayer: 0 };
    setSheet(si);
    $("#scrim").hidden = false;
    drawImporter();
    const sh = $("#sheet"); sh.classList.remove("in"); void sh.offsetWidth; sh.classList.add("in");
  }
  function setSheet(i) {
    imp.si = i;
    const rows = imp.sheets[i].rows;
    imp.hdr = Math.max(0, Core.detectHeader(rows));
    const sig = Core.signature(rows, imp.hdr);
    const src = S.sources.find(s => s.id === imp.target);
    imp.map = src && src.sig === sig && src.map ? { ...src.map } : Core.guessMapping(rows, imp.hdr);
  }
  function importPreview() {
    const rows = imp.sheets[imp.si].rows;
    const m = imp.map;
    const ok = m.date >= 0 && m.desc >= 0 && (m.mode === "split" ? m.debit >= 0 || m.credit >= 0 : m.amount >= 0);
    const list = ok ? Core.mapRows(rows, imp.hdr, m) : [];
    const have = new Set(S.txns.filter(t => t.src === imp.target).map(t => t.key));
    for (const t of list) t.dup = have.has(t.key);
    const bare = new Set(S.txns.filter(t => t.src === imp.target && !(t.extra && t.extra.length)).map(t => t.key));
    const fill = list.filter(t => t.dup && bare.has(t.key) && t.extra.length);
    return { ok, list, fresh: list.filter(t => !t.dup), fill };
  }
  function drawImporter() {
    const sh = $("#sheet"), rows = imp.sheets[imp.si].rows, m = imp.map;
    const head = rows[imp.hdr] || [];
    const width = Math.max(...rows.slice(imp.hdr, imp.hdr + 30).map(r => r.length), 0);
    const letter = i => { let s = ""; i++; while (i) { s = String.fromCharCode(65 + (i - 1) % 26) + s; i = Math.floor((i - 1) / 26); } return s; };
    const colOpts = (cur, none) => (none ? `<option value="-1" ${cur < 0 ? "selected" : ""}>${none}</option>` : "") +
      Array.from({ length: width }, (_, i) => `<option value="${i}" ${cur === i ? "selected" : ""}>${letter(i)} · ${esc(String(head[i] ?? "").slice(0, 40) || "(blank)")}</option>`).join("");
    const pv = importPreview();
    const isNew = imp.target === "new";
    const radio = (id, val, opts) => `<div class="own" role="radiogroup" id="${id}">${opts.map(([v, t]) => `<button type="button" role="radio" data-v="${v}" style="--oc:var(--fg);--oi:var(--on-fg)" aria-checked="${val === v}">${t}</button>`).join("")}</div>`;
    const cur = S.currency;
    sh.innerHTML = `<h3 id="shTitle">Import statement</h3>
      <p class="sub">${esc(imp.name)} · ${m.preset ? `Looks like ${esc(m.preset)}` : "Format not recognised. Check the columns below."}</p>
      <div class="sgrid">
        ${imp.sheets.length > 1 ? `<label for="iSheet">Sheet</label><select class="field" id="iSheet">${imp.sheets.map((s, i) => `<option value="${i}" ${i === imp.si ? "selected" : ""}>${esc(s.name)}</option>`).join("")}</select>` : ""}
        <label for="iTarget">Card</label><select class="field" id="iTarget">
          ${S.sources.map(s => `<option value="${s.id}" data-color="${PEOPLE()[s.payer]?.color}" ${imp.target === s.id ? "selected" : ""}>${esc(s.name)}</option>`).join("")}
          <option value="new" ${isNew ? "selected" : ""}>New card…</option></select>
        ${isNew ? `<label for="iName">Card name</label><input type="text" id="iName" value="${esc(imp.newName)}" placeholder="${esc(PEOPLE()[imp.newPayer].name)} – ${esc(m.preset && !/generic/.test(m.preset) ? m.preset : "Card")}" autocomplete="off">
          <label for="iPayer">Paid by</label><select class="field" id="iPayer">${PEOPLE().map((p, i) => `<option value="${i}" data-color="${p.color}" ${imp.newPayer === i ? "selected" : ""}>${esc(p.name)}</option>`).join("")}</select>` : ""}
      </div>
      <div class="sec">Columns</div>
      <div class="sgrid">
        <label for="iHdr">Header row</label><select class="field" id="iHdr">${rows.slice(0, 25).map((r, i) => `<option value="${i}" ${i === imp.hdr ? "selected" : ""}>Row ${i + 1} · ${esc(r.filter(v => v !== "").slice(0, 3).join(", ").slice(0, 50))}</option>`).join("")}</select>
        <label for="iDate">Date</label><select class="field" id="iDate">${colOpts(m.date, "Choose…")}</select>
        <label for="iDesc">Description</label><select class="field" id="iDesc">${colOpts(m.desc, "Choose…")}</select>
        <label>Amounts are in</label>${radio("iMode", m.mode, [["single", "One column"], ["split", "Debit + credit columns"]])}
        ${m.mode === "single" ? `<label for="iAmt">Amount</label><select class="field" id="iAmt">${colOpts(m.amount, "Choose…")}</select>
          <label>Charges show as</label>${radio("iSign", m.charges, [["pos", "Positive"], ["neg", "Negative"]])}`
        : `<label for="iDebit">Debit (charges)</label><select class="field" id="iDebit">${colOpts(m.debit, "None")}</select>
          <label for="iCredit">Credit (refunds)</label><select class="field" id="iCredit">${colOpts(m.credit, "None")}</select>`}
        <label for="iLocal">Local amount</label><select class="field" id="iLocal">${colOpts(m.local, "None")}</select>
      </div>
      <p class="hint">Charges should show as positive amounts below, and refunds as negative. Local amount is optional and only for display.</p>
      <div class="sec">Preview</div>
      ${pv.ok ? `<table class="prev"><thead><tr><th>Date</th><th>Description</th><th class="r">USD</th><th class="r">Local</th></tr></thead><tbody>
        ${pv.list.slice(0, 8).map(t => `<tr class="${t.dup ? "dup" : ""}"><td>${t.date}</td><td>${esc(t.desc)}${t.dup ? " · already imported" : ""}</td><td class="r">${money(t.amount)}</td><td class="r">${t.local != null ? localStr(t.local, t.cur || cur) : ""}</td></tr>`).join("")}
      </tbody></table>
      <p class="counts num">${pv.list.length} rows found · ${pv.fresh.length} new${pv.list.length - pv.fresh.length ? ` · ${pv.list.length - pv.fresh.length} already imported` : ""}${pv.list.length > 8 ? " · showing first 8" : ""}</p>`
      : `<p class="note bad">Choose the date, description and amount columns.</p>`}
      <div class="eact"><span></span><div class="r"><button class="btn ghost" id="iCancel">Cancel</button><button class="btn primary" id="iOk" ${pv.ok && (pv.fresh.length || pv.fill.length) ? "" : "disabled"}>${!pv.fresh.length && pv.fill.length ? `Add details to ${pv.fill.length} row${pv.fill.length === 1 ? "" : "s"}` : `Import ${pv.fresh.length} row${pv.fresh.length === 1 ? "" : "s"}`}</button></div></div>`;
  }
  $("#sheet").addEventListener("change", e => {
    const t = e.target, v = t.value, refocus = t.id;
    if (t.id === "iName") { imp.newName = v; return; }
    if (t.id === "iSheet") setSheet(+v);
    else if (t.id === "iTarget") { imp.target = v; setSheet(imp.si); }
    else if (t.id === "iPayer") imp.newPayer = +v;
    else if (t.id === "iHdr") { imp.hdr = +v; const g = Core.guessMapping(imp.sheets[imp.si].rows, imp.hdr); imp.map = g; }
    else { const k = { iDate: "date", iDesc: "desc", iAmt: "amount", iDebit: "debit", iCredit: "credit", iLocal: "local" }[t.id]; if (k) imp.map[k] = +v; }
    drawImporter(); document.getElementById(refocus)?.focus();
  });
  $("#sheet").addEventListener("input", e => { if (e.target.id === "iName") imp.newName = e.target.value; });
  $("#sheet").addEventListener("click", e => {
    const r = e.target.closest(".own button");
    if (r) { const g = r.parentNode.id; if (g === "iMode") imp.map.mode = r.dataset.v; if (g === "iSign") imp.map.charges = r.dataset.v; drawImporter(); $(`#${g} [data-v="${r.dataset.v}"]`)?.focus(); return; }
    if (e.target.id === "iCancel") closeImporter();
    if (e.target.id === "iOk") commitImport();
  });
  $("#scrim").addEventListener("pointerdown", e => { if (e.target.id === "scrim") closeImporter(); });
  function closeImporter() { $("#scrim").hidden = true; $("#sheet").innerHTML = ""; imp = null; importTarget = null; }
  function commitImport() {
    const pv = importPreview(); if (!pv.fresh.length && !pv.fill.length) return;
    const rows = imp.sheets[imp.si].rows, sig = Core.signature(rows, imp.hdr);
    let sid = imp.target, label;
    change(() => {
      let src = S.sources.find(s => s.id === sid);
      if (!src) {
        const nm = imp.newName.trim() || $("#iName")?.placeholder || "Card";
        src = { id: uid(), name: nm, payer: imp.newPayer }; S.sources.push(src); sid = src.id;
      }
      src.map = { ...imp.map }; src.sig = sig; src.preset = imp.map.preset || src.preset || "";
      label = src.name;
      for (const t of pv.fresh) S.txns.push({ id: uid(), src: sid, key: t.key, date: t.date, desc: t.desc, amount: t.amount, local: t.local, cur: t.cur, extra: t.extra, owner: null });
      const byKey = new Map(pv.fill.map(t => [t.key, t.extra]));
      for (const t of S.txns) if (t.src === sid && byKey.has(t.key)) t.extra = byKey.get(t.key);
    });
    status(pv.fresh.length
      ? `Imported ${pv.fresh.length} rows into ${label}. Sort them below: 1 Split, 2 ${PEOPLE()[0].name}, 3 ${PEOPLE()[1].name}, 0 Skip, L later.`
      : `Added statement details to ${pv.fill.length} rows in ${label}.`);
    closeImporter();
    ui.inboxFocus = true; renderInbox();
  }

  /* ---------- files ---------- */
  const slug = s => (s || "trip").replace(/[\\/:*?"<>|]+/g, "").trim() || "trip";
  const payload = () => JSON.stringify({ app: "halves", v: 1, ...S }, null, 2);
  async function save(as = false) {
    try {
      if (!as && fileHandle) {
        const w = await fileHandle.createWritable(); await w.write(payload()); await w.close();
      } else if (window.showSaveFilePicker) {
        fileHandle = await showSaveFilePicker({ suggestedName: slug(S.name) + ".halves.json", types: [{ description: "Halves trip", accept: { "application/json": [".json"] } }] });
        const w = await fileHandle.createWritable(); await w.write(payload()); await w.close();
        fileName = fileHandle.name;
      } else {
        fileName = slug(S.name) + ".halves.json";
        const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([payload()], { type: "application/json" })); a.download = fileName; a.click();
        setTimeout(() => URL.revokeObjectURL(a.href), 4000);
      }
      dirty = false; persist(); status(`Saved to ${fileName}`);
    } catch (e) { if (e.name !== "AbortError") status("Couldn't save: " + e.message, true); }
  }
  async function open() {
    try {
      if (window.showOpenFilePicker) {
        const [h] = await showOpenFilePicker({ types: [{ description: "Halves trip", accept: { "application/json": [".json"] } }] });
        await load(await (await h.getFile()).text(), h.name, h);
      } else $("#fileOpen").click();
    } catch (e) { if (e.name !== "AbortError") status("Couldn't open: " + e.message, true); }
  }
  function leaveOnline() {
    if (!online) return;
    const j = JSON.stringify(S);
    online = null; clearTimeout(pushT);
    if (hooks.leave) hooks.leave(j);
    undo.length = 0; redo.length = 0;
  }
  async function load(text, name, handle = null) {
    const o = JSON.parse(text);
    if (!o || !Array.isArray(o.txns)) throw new Error("that isn't a Halves trip file");
    leaveOnline();
    undo.push(JSON.stringify(S)); redo.length = 0;
    S = normalize(o); fileHandle = handle; fileName = name; dirty = false; ui.sel.clear(); ui.filter = "all"; ui.src = "all";
    persist(); render(); status(`Opened ${name}`);
  }
  $("#fileOpen").addEventListener("change", async e => { const f = e.target.files[0]; e.target.value = ""; if (f) try { await load(await f.text(), f.name); } catch (err) { status("Couldn't open: " + err.message, true); } });
  // the one primary pill: Save for a file, Share for an online trip
  $("#bSave").addEventListener("click", e => { if (online && hooks.share) hooks.share(e.currentTarget); else save(false); });
  $("#bSaveAs").addEventListener("click", () => save(true));
  // signed in: Open lists your online trips first (cloud.js); otherwise it opens a file
  $("#bOpen").addEventListener("click", () => openFromMenu($("#bMore")));
  function openFromMenu(anchor) { if (hooks.open && hooks.open(anchor)) return; open(); }

  /* ⋯ menu: the occasional file actions. Each keeps its shortcut, which works without opening the menu. */
  const MAC = /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);
  const keys = (k, shift) => (MAC ? `${shift ? "⇧" : ""}⌘${k}` : `Ctrl+${shift ? "Shift+" : ""}${k}`);
  $("#bMore").addEventListener("click", e => {
    const btn = e.currentTarget;
    if (ps && ps.anchor === btn) { closePop(true); return; }
    const item = (m, label, k) => `<button type="button" class="cm-act" data-m="${m}" role="menuitem"><span>${label}</span>${k ? `<kbd>${k}</kbd>` : ""}</button>`;
    const canPut = !online && hooks.signedIn && hooks.signedIn();
    window.HalvesApp.openMenu(btn,
      item("new", "New trip") + item("open", "Open…", keys("O")) +
      `<div class="cm-sep"></div>` +
      (canPut ? item("online", "Put online to share") : "") +
      item("saveas", online ? "Download a copy" : "Save as…", keys("S", true)),
      m => {
        closePop(false);
        if (m === "new") $("#bNew").click();
        else if (m === "open") openFromMenu(btn);
        else if (m === "online") hooks.putOnline && hooks.putOnline();
        else if (m === "saveas") save(true);
      }, "more-menu");
  });
  $("#bNew").addEventListener("click", () => {
    leaveOnline();
    change(() => { S = fresh(); S.people = JSON.parse(undo[undo.length - 1]).people; }, "Started a new trip. Ctrl+Z brings the last one back.");
    fileHandle = null; fileName = ""; ui.sel.clear(); ui.filter = "all"; ui.src = "all"; persist(); render();
  });

  function exportCSV() {
    const [A, B] = PEOPLE().map(p => p.name);
    const q = v => { const s = String(v ?? ""); return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
    const ownerName = o => o == null ? "Unassigned" : o === "shared" ? "Split" : o === "skip" ? "Skip" : PEOPLE()[o].name;
    const lines = [["Date", "Description", "Source", "Paid by", "Belongs to", "USD", "Local", "Currency", `Effect (+ = ${B} owes ${A})`, "Note"].join(",")];
    for (const t of [...S.txns].sort((a, b) => (a.date || "").localeCompare(b.date || ""))) {
      const p = Core.payerOf(t, S);
      lines.push([t.date, t.desc, t.manual ? Core.KINDS[t.kind || "other"] : S.sources.find(s => s.id === t.src)?.name, p === "pool" ? "Shared cash" : PEOPLE()[p].name,
        ownerName(t.owner), Core.usd(t, S).toFixed(2), t.manual ? (t.cur !== "USD" ? t.amt : "") : t.local ?? "", t.manual ? t.cur : t.cur, Core.effect(t, S).toFixed(2), t.note].map(q).join(","));
    }
    const net = Core.balance(S).net;
    lines.push("", q(net >= 0 ? `${B} owes ${A}` : `${A} owes ${B}`) + "," + Math.abs(net).toFixed(2));
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([lines.join("\r\n")], { type: "text/csv" })); a.download = slug(S.name) + " split.csv"; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    status("Exported CSV");
  }
  function copySummary() {
    const b = Core.balance(S), [A, B] = PEOPLE().map(p => p.name);
    const lines = [`${S.name}`, b.net >= 0 ? `${B} owes ${A} ${money(b.net)}` : `${A} owes ${B} ${money(-b.net)}`, ""];
    for (const g of b.groups) if (g.n) lines.push(`${g.id.startsWith("m:") ? g.name : S.sources.find(s => s.id === g.id)?.name}: ${money(g.eff, true)}`);
    navigator.clipboard?.writeText(lines.join("\n")).then(() => status("Summary copied"), () => status("Couldn't copy", true));
  }

  /* ---------- light / dark theme ----------
     The round sun/moon button left of New. Dark is the default; the choice is remembered. */
  const THEME_KEY = "halves-theme";
  function syncThemeBtn() {
    const b = $("#bTheme"); if (!b) return;
    const t = document.documentElement.dataset.theme === "light" ? "Switch to dark mode" : "Switch to light mode";
    b.setAttribute("aria-label", t); b.title = t;
  }
  function toggleTheme() {
    const root = document.documentElement, light = root.dataset.theme !== "light";
    root.classList.add("theme-anim");
    if (light) root.dataset.theme = "light"; else delete root.dataset.theme;
    try { localStorage.setItem(THEME_KEY, light ? "light" : "dark"); } catch (e) { /* ignore */ }
    syncThemeBtn();
    const m = $("#tmap"); if (m && m._g) drawMap(m, m._g, m._z);
    clearTimeout(toggleTheme.t);
    toggleTheme.t = setTimeout(() => root.classList.remove("theme-anim"), 350);
  }
  $("#bTheme").addEventListener("click", toggleTheme);
  syncThemeBtn();

  /* ---------- global keys ---------- */
  document.addEventListener("keydown", e => {
    if (e.key === "Escape") {
      if (ps) { e.preventDefault(); closePop(true); return; }
      if (!$("#scrim").hidden) { closeImporter(); return; }
      if (!ed.hidden) { closeEditor(); return; }
    }
    const mod = e.ctrlKey || e.metaKey; if (!mod) return;
    const k = e.key.toLowerCase(), inText = e.target.matches("input[type=text], input[type=number], input:not([type]), textarea, .inline");
    if (k === "s") { e.preventDefault(); save(e.shiftKey); }
    else if (k === "o") { e.preventDefault(); open(); }
    else if (k === "z" && !inText) { e.preventDefault(); doUndo(e.shiftKey ? 1 : -1); }
    else if (k === "y" && !inText) { e.preventDefault(); doUndo(1); }
  });
  addEventListener("beforeunload", () => { if (online) { if (hooks.push) hooks.push(); } else persist(); });

  /* ---------- interface for cloud.js (online, shared trips) ---------- */
  /* the small save indicator left of the people: a cloud for online trips, a page for files.
     The full sentence goes in its tooltip; news goes to the fading status notice. */
  let syncText = "";
  function setSync(t) { syncText = t || ""; renderSync(); }
  const ICO = {
    cloudOk: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 18.5h10.2a4.2 4.2 0 0 0 .5-8.4A6 6 0 0 0 6.1 9.3 4.6 4.6 0 0 0 7 18.5Z"/><path d="m9.6 13.6 1.9 1.9 3.5-3.6"/></svg>`,
    cloudBusy: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 18.5h10.2a4.2 4.2 0 0 0 .5-8.4A6 6 0 0 0 6.1 9.3 4.6 4.6 0 0 0 7 18.5Z"/><path class="spin" d="M12 11.2v4.6M9.9 13.6 12 11.4l2.1 2.2"/></svg>`,
    cloudOff: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 18.5h10.2a4.2 4.2 0 0 0 .5-8.4A6 6 0 0 0 6.1 9.3 4.6 4.6 0 0 0 7 18.5Z"/><path d="M4 4l16 16"/></svg>`,
    fileOk: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 3.5H7.5a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h9a2 2 0 0 0 2-2V8Z"/><path d="M14 3.5V8h4.5"/><path d="m9.4 14 1.9 1.9 3.4-3.5"/></svg>`,
    fileDirty: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 3.5H7.5a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h9a2 2 0 0 0 2-2V8Z"/><path d="M14 3.5V8h4.5"/><circle class="dot" cx="12" cy="14.2" r="2.3" fill="currentColor" stroke="none"/></svg>`,
  };
  const SHARE_ICO = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="9" cy="8" r="3.3"/><path d="M3.5 19.5a5.5 5.5 0 0 1 11 0"/><path d="M16 5.2a3.3 3.3 0 0 1 0 6M17.8 14.4a5.5 5.5 0 0 1 2.7 5.1"/></svg>`;
  var syncReady = true; // renderSync can be reached from persist() before these constants exist
  function renderSync() {
    if (!syncReady) return;
    const el = $("#sync"), b = $("#bSave"); if (!el || !b) return;
    let ico, label, cls, full;
    if (online) {
      full = syncText || "Online";
      if (/^Saving/.test(full)) [ico, label, cls] = [ICO.cloudBusy, "Saving…", "busy"];
      else if (/Offline|Can't reach|access|Couldn't/.test(full)) [ico, label, cls] = [ICO.cloudOff, "Offline", "warn"];
      else if (/^Opening/.test(full)) [ico, label, cls] = [ICO.cloudBusy, "Opening…", "busy"];
      else [ico, label, cls] = [ICO.cloudOk, "Saved", ""];
    } else if (dirty || !fileName) {
      full = fileName ? `Unsaved changes in ${fileName}` : "Not saved to a file yet (a draft is kept in this browser)";
      [ico, label, cls] = [ICO.fileDirty, fileName ? "Unsaved" : "Not saved", "dirty"];
    } else { full = `Saved to ${fileName}`; [ico, label, cls] = [ICO.fileOk, "Saved", ""]; }
    el.className = "sync" + (cls ? " " + cls : "");
    el.innerHTML = `${ico}<span>${label}</span>`;
    el.title = full; el.setAttribute("aria-label", full);
    const share = !!online;
    if (b.classList.contains("share-btn") !== share) {
      b.innerHTML = share ? `${SHARE_ICO}<span>Share</span>` : "Save";
      b.classList.toggle("share-btn", share);
      b.title = share ? "See who this trip is shared with, or share it" : "Save to a file";
      b.setAttribute("aria-label", share ? "Share" : "Save");
    }
  }
  function resetView() { ui.sel.clear(); ui.later.clear(); ui.current = null; ui.lock = null; ui.filter = "all"; ui.src = "all"; closePop(false); }
  window.HalvesApp = {
    hooks,
    json: () => JSON.stringify(S),
    title: () => S.name || "Untitled trip",
    isOnline: () => !!online,
    // don't rebuild the page under someone typing a name or using a menu
    busy: () => { const a = document.activeElement; return !!ps || !!(a && a.id !== "search" && a.matches && a.matches("#top input, #scale input, #pop input")); },
    enterCloud(info, obj) {
      if (!online) persist(); // keep the local trip as this browser's draft
      online = info; S = normalize(obj); fileHandle = null; fileName = ""; dirty = false;
      undo.length = 0; redo.length = 0; resetView(); closeEditor(); if (!$("#scrim").hidden) closeImporter();
      render();
    },
    leaveCloud() {
      online = null; clearTimeout(pushT);
      const d = readDraft(); S = d.S; fileName = d.fileName; dirty = d.dirty; fileHandle = null;
      undo.length = 0; redo.length = 0; resetView(); ui.peerRows = new Map(); ui.backwards = false; setSync("");
      render();
    },
    openLocalDraft() { this.leaveCloud(); },
    // someone else's edits arrived: show them, and rebase your undo history onto them
    applyRemote(obj, remap) {
      S = normalize(obj);
      for (const st of [undo, redo]) for (let i = 0; i < st.length; i++) st[i] = remap(st[i]);
      render();
    },
    setSync,
    toast: (t, bad) => status(t, bad),
    openFile: () => open(),
    openMenu(btn, html, onPick, cls) {
      openPop(btn, "cmenu" + (cls ? " " + cls : ""), p => {
        p.innerHTML = html; p.setAttribute("role", "menu");
        p.onclick = e => { const b = e.target.closest("[data-m]"); if (b) onPick(b.dataset.m); };
        p.onkeydown = e => {
          const items = $$("[data-m]", p), i = items.indexOf(document.activeElement);
          if (!items.length) return;
          if (e.key === "ArrowDown") { e.preventDefault(); items[(i + 1) % items.length].focus(); }
          else if (e.key === "ArrowUp") { e.preventDefault(); items[(i - 1 + items.length) % items.length].focus(); }
        };
        requestAnimationFrame(() => $("[data-m]", p)?.focus({ preventScroll: true }));
      });
    },
    closeMenu: () => closePop(true),
    menuAnchor: () => ps && ps.anchor,
    viewRow: () => ui.shown,
    rowLabel: id => (S.txns.find(t => t.id === id) || {}).desc || "",
    setPeers(list, myEmail) {
      const m = new Map();
      for (const p of list) if (p.row && S.txns.some(t => t.id === p.row)) m.set(p.row, [...(m.get(p.row) || []), p]);
      ui.peerRows = m;
      const wasBackwards = !!ui.backwards;
      ui.backwards = list.some(p => p.email < myEmail); // with a partner here, the later email sorts newest-first
      // both of you on the same unsorted row (e.g. right after one of you opened the trip): the newest-first one moves
      const clash = !ui.current && ui.lock && m.get(ui.lock);
      if ((clash && ui.backwards) || (ui.backwards !== wasBackwards && !ui.current && ui.lock && ui.backwards)) {
        ui.lock = null; ui.movedAt = Date.now();
        renderInbox();
        $("#inbox .tcard")?.classList.add("flash");
      } else paintPeers();
    },
    goToRow(id) {
      if (!S.txns.some(t => t.id === id)) return;
      ui.filter = "all"; ui.src = "all"; ui.q = ""; $("#search").value = ""; renderBoard();
      showInSort(id);
      $(`#rows [data-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: "center" });
    },
  };

  render();
  if (dirty || fileName) status(dirty ? "Restored your draft" : `Opened ${fileName}`);
})();
