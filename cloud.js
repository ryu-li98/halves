/* Halves: online trips.
   Sign in with Google, keep trips in Firebase (Firestore), share a trip with your travel partner by email, and see
   each other's sorting as it happens. app.js does everything else; this file talks to it through window.HalvesApp.

   How syncing works (same as Trip Planner): the trip is stored as one JSON string. Each edit is sent a moment after
   you make it, inside a transaction that merges it with whatever is on the server. Rows, cards and sources are
   merged by id, so two people sorting different rows never undo each other; only when both of you change the very
   same row at the same time does the later save win. Edits that haven't reached the server yet are kept on this
   device, so closing the tab while offline doesn't lose them.

   While you both sort, each Sort card skips the row the other person has open, so you never land on the same one. */

import { initializeApp } from "https://www.gstatic.com/firebasejs/12.19.0/firebase-app.js";
import {
  getAuth,
  GoogleAuthProvider,
  signInWithPopup,
  signInWithRedirect,
  getRedirectResult,
  onAuthStateChanged,
  signOut,
} from "https://www.gstatic.com/firebasejs/12.19.0/firebase-auth.js";
import {
  getFirestore,
  doc,
  collection,
  query,
  where,
  onSnapshot,
  runTransaction,
  setDoc,
  updateDoc,
  deleteDoc,
  serverTimestamp,
  arrayUnion,
  arrayRemove,
} from "https://www.gstatic.com/firebasejs/12.19.0/firebase-firestore.js";

// Not a secret: every Firebase web app ships this. Access is controlled by the Firestore security rules.
const firebaseConfig = {
  apiKey: "AIzaSyBih7spN71uIxoStN05H4d--lUcS5znfX4",
  authDomain: "halves-50ef4.firebaseapp.com",
  projectId: "halves-50ef4",
  storageBucket: "halves-50ef4.firebasestorage.app",
  messagingSenderId: "220289553169",
  appId: "1:220289553169:web:8a4a9902cbbdb8b302b2b0",
};

const TA = window.HalvesApp;
const fb = initializeApp(firebaseConfig);
const auth = getAuth(fb);
const db = getFirestore(fb);

const LAST_KEY = "halves-online"; // the online trip that was open last, reopened on the next visit
const PEND = (id) => "halves-unsynced:" + id + ":" + (me ? me.email : ""); // edits not on the server yet
const MAX_BYTES = 950000; // a Firestore document holds up to 1 MiB
const $ = (id) => document.getElementById(id);
const esc = (s) =>
  String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
const lower = (e) => String(e || "").trim().toLowerCase();
const wait = (ms) => new Promise((r) => setTimeout(r, ms));

let me = null; // { email, name, photo }
let trips = []; // online trips you can open: [{ id, title, rows, unsorted, owner, ownerName, members, updatedAt }]
let tripsUnsub = null;
let cur = null; // the open online trip

/* ---------- merging ----------
   Three-way merge of plain JSON: what you started from (b), your version (l) and the server's (r).
   Lists of things with an id (rows, cards) are matched by id; other lists (the two people) by position.
   Where only one side changed something, that change is kept; where both changed the same value, yours wins.
   Something one side deleted and the other edited is kept. */
const MISSING = undefined;
const same = (a, b) => a === b || JSON.stringify(a) === JSON.stringify(b);
const isObj = (v) => v !== null && typeof v === "object" && !Array.isArray(v);
const byId = (a) => Array.isArray(a) && a.length > 0 && a.every((x) => isObj(x) && typeof x.id === "string");

function merge(b, l, r) {
  if (same(l, r)) return l;
  if (same(b, l)) return r;
  if (same(b, r)) return l;
  if (isObj(l) && isObj(r)) {
    const bo = isObj(b) ? b : {},
      out = {};
    for (const k of new Set([...Object.keys(l), ...Object.keys(r)])) {
      const v = merge(bo[k], l[k], r[k]);
      if (v !== MISSING) out[k] = v;
    }
    return out;
  }
  if (Array.isArray(l) && Array.isArray(r)) {
    const ba = Array.isArray(b) ? b : [];
    if ((byId(l) || l.length === 0) && (byId(r) || r.length === 0) && (byId(ba) || ba.length === 0) && (l.length || r.length)) {
      const bm = new Map(ba.map((x) => [x.id, x])),
        rm = new Map(r.map((x) => [x.id, x])),
        lm = new Map(l.map((x) => [x.id, x])),
        out = [];
      for (const x of l) {
        if (rm.has(x.id)) out.push(merge(bm.get(x.id), x, rm.get(x.id)));
        else if (!bm.has(x.id) || !same(bm.get(x.id), x)) out.push(x); // yours, or edited by you after they deleted it
      }
      for (const x of r)
        if (!lm.has(x.id) && (!bm.has(x.id) || !same(bm.get(x.id), x))) out.push(x); // theirs, new or edited
      return out;
    }
    const n = l.length !== ba.length ? l.length : r.length,
      out = [];
    for (let i = 0; i < n; i++) {
      const v = merge(ba[i], l[i], r[i]);
      out.push(v === MISSING ? (l[i] ?? r[i]) : v);
    }
    return out;
  }
  return l === MISSING && !same(b, r) ? r : l; // both changed it: yours wins
}
const mergeJ = (bJ, lJ, rJ) => {
  if (rJ === bJ) return lJ;
  if (lJ === bJ) return rJ;
  return JSON.stringify(merge(JSON.parse(bJ), JSON.parse(lJ), JSON.parse(rJ)));
};

/* ---------- status ---------- */
function status(t, bad) {
  if (cur) TA.setSync(t, bad);
}
function flashMsg(t, bad) {
  TA.toast(t, bad);
}

/* ---------- opening an online trip ---------- */
function tripRef(id) {
  return doc(db, "trips", id);
}
function summary(json) {
  const S = JSON.parse(json),
    tx = S.txns || [];
  return { title: S.name || "Untitled trip", rows: tx.length, unsorted: tx.filter((t) => t.owner == null).length };
}
function setUrl(id) {
  try {
    const u = new URL(location.href);
    if (id) u.searchParams.set("trip", id);
    else u.searchParams.delete("trip");
    history.replaceState(null, "", u);
  } catch (e) {}
}

function openTrip(id) {
  if (!me) return;
  if (cur && cur.id === id) return;
  closeTrip(true);
  const c = (cur = {
    id,
    ref: tripRef(id),
    baseJ: null, // the server's version your trip was last brought up to date with
    baseRev: 0, // its revision number (each save adds one)
    sentJ: null, // the last version of yours that's been merged into the server
    pendingJ: null, // a server version held back while you're typing or using a menu
    pushing: false,
    again: false,
    retry: null,
    unsub: null,
    presUnsub: null,
    peers: [],
    owner: "",
    members: [],
    opened: false,
  });
  setUrl(id);
  try {
    localStorage.setItem(LAST_KEY, id);
  } catch (e) {}
  flashMsg("Opening online trip…");
  c.unsub = onSnapshot(
    c.ref,
    (snap) => {
      if (cur !== c) return;
      if (!snap.exists()) {
        gone("This online trip was deleted.");
        return;
      }
      const d = snap.data();
      c.owner = d.owner;
      c.ownerName = d.ownerName || d.owner;
      c.members = d.members || [];
      if (!c.opened) {
        c.opened = true;
        let local = d.json,
          saved = null;
        try {
          saved = JSON.parse(localStorage.getItem(PEND(id)) || "null");
        } catch (e) {}
        // edits from last time that never made it to the server
        if (saved && saved.baseJ && saved.localJ) local = mergeJ(saved.baseJ, saved.localJ, d.json);
        c.baseJ = d.json;
        c.baseRev = d.rev || 0;
        TA.enterCloud({ id, owner: c.owner }, JSON.parse(local));
        startPresence(c);
        renderPeers();
        if (TA.json() !== c.baseJ) push();
        else {
          clearPending(c);
          status(onlineText(c));
        }
        if (shareOpen) renderShare();
        return;
      }
      if (shareOpen) renderShare();
      if (d.json === c.baseJ && !c.pushing && !c.pendingJ) status(onlineText(c)); // only who it's shared with changed
      incorporate(c, d.json, d.rev || 0);
    },
    (err) => {
      if (cur !== c) return;
      if (err && err.code === "permission-denied")
        gone(c.opened ? "You no longer have access to this trip." : "This trip hasn't been shared with you.");
      else status("Can't reach the online trip right now. Retrying…", true);
    },
  );
}

function onlineText(c) {
  const n = c.members.length;
  return n > 1 ? `Shared with ${n - 1 === 1 ? firstOf(c.members.find((e) => e !== me.email)) : n - 1 + " people"} · saved` : "Online · saved";
}
const firstOf = (email) => String(email || "").split("@")[0];

/* the trip went away (deleted, or you were removed): go back to what you had offline */
function gone(msg) {
  const c = cur;
  if (!c) return;
  clearPending(c);
  c.baseJ = null; // nothing to send back
  closeTrip(true);
  try {
    localStorage.removeItem(LAST_KEY);
  } catch (e) {}
  if (c.opened) TA.openLocalDraft();
  flashMsg(msg, true);
}

function closeTrip(leaveApp, lastJ) {
  const c = cur;
  if (!c) return;
  const lj = lastJ != null ? lastJ : c.opened && TA.isOnline() ? TA.json() : null;
  cur = null;
  if (c.baseJ && lj && lj !== c.baseJ && lj !== c.sentJ) sendDetached(c, lj);
  if (c.unsub) c.unsub();
  if (c.presUnsub) c.presUnsub();
  clearTimeout(c.retry);
  clearTimeout(c.holdT);
  clearInterval(c.beat);
  deleteDoc(doc(db, "trips", c.id, "presence", me ? me.email : "x")).catch(() => {});
  setUrl(null);
  if (leaveApp && TA.isOnline()) {
    TA.hooks.leave = null;
    TA.leaveCloud();
    TA.hooks.leave = onLeave;
  }
  TA.setSync("");
  renderPeers();
}

/* app.js is leaving the online trip (New, Open a file, another online trip): send anything unsent first */
function onLeave(lastJ) {
  const c = cur;
  if (!c) return;
  try {
    localStorage.removeItem(LAST_KEY);
  } catch (e) {}
  closeTrip(false, lastJ);
}
async function sendDetached(c, lJ) {
  try {
    await runTransaction(db, async (tx) => {
      const s = await tx.get(c.ref);
      if (!s.exists()) return;
      const M = mergeJ(c.baseJ, lJ, s.data().json);
      tx.update(c.ref, {
        json: M,
        ...summary(M),
        rev: (s.data().rev || 0) + 1,
        updatedAt: serverTimestamp(),
        updatedBy: me.email,
      });
    });
    clearPending(c);
  } catch (e) {
    // stays in this device's unsynced copy; it's merged in the next time the trip is opened
  }
}

/* ---------- bringing in the other person's edits ---------- */
function incorporate(c, rJ, rev) {
  if (rev < c.baseRev) return; // older than what we already have
  if (rJ === c.baseJ && !c.pendingJ) return;
  if (TA.busy()) {
    // don't rebuild the page under someone who's typing or using a menu; try again in a moment
    c.pendingJ = rJ;
    c.pendingRev = rev;
    clearTimeout(c.holdT);
    c.holdT = setTimeout(() => cur === c && c.pendingJ && incorporate(c, c.pendingJ, c.pendingRev), 400);
    return;
  }
  c.pendingJ = null;
  const oldJ = TA.json(),
    newJ = mergeJ(c.baseJ, oldJ, rJ);
  c.baseJ = rJ;
  c.baseRev = rev;
  if (newJ !== oldJ) {
    const oldS = JSON.parse(oldJ),
      newS = JSON.parse(newJ);
    TA.applyRemote(JSON.parse(newJ), (snapJ) => {
      try {
        return JSON.stringify(merge(oldS, JSON.parse(snapJ), newS));
      } catch (e) {
        return snapJ;
      }
    });
  }
  if (newJ !== rJ) push();
  else if (!c.pushing) {
    c.sentJ = newJ;
    clearPending(c);
    status(onlineText(c));
  }
}

/* ---------- sending your edits ---------- */
function keepPending(c) {
  try {
    localStorage.setItem(PEND(c.id), JSON.stringify({ baseJ: c.baseJ, localJ: TA.json() }));
  } catch (e) {}
}
function clearPending(c) {
  try {
    localStorage.removeItem(PEND(c.id));
  } catch (e) {}
}

async function push() {
  const c = cur;
  if (!c || !c.baseJ || !me) return;
  keepPending(c);
  if (c.pushing) {
    c.again = true;
    return;
  }
  // your version and the server version it was built on, taken together: other people's edits can arrive (and move
  // c.baseJ on) while this save is in flight, and merging against that newer base would undo their edits
  const L0 = TA.json(),
    B0 = c.baseJ;
  if (L0 === c.baseJ || L0 === c.sentJ) {
    if (!c.pendingJ) clearPending(c);
    status(onlineText(c));
    return;
  }
  if (L0.length > MAX_BYTES) {
    status("This trip is too big to save online. Save it as a file instead.", true);
    return;
  }
  c.pushing = true;
  c.again = false;
  clearTimeout(c.retry);
  status("Saving…");
  try {
    const [M, rev] = await runTransaction(db, async (tx) => {
      const s = await tx.get(c.ref);
      if (!s.exists()) throw Object.assign(new Error("deleted"), { code: "not-found" });
      const M = mergeJ(B0, L0, s.data().json),
        rev = (s.data().rev || 0) + 1;
      tx.update(c.ref, { json: M, ...summary(M), rev, updatedAt: serverTimestamp(), updatedBy: me.email });
      return [M, rev];
    });
    c.pushing = false;
    if (cur !== c) return;
    c.sentJ = L0;
    if (M === L0) {
      if (rev >= c.baseRev) {
        c.baseJ = M;
        c.baseRev = rev;
      }
    } else incorporate(c, M, rev); // the server had the other person's edits too: bring them in
    const now = TA.json();
    if (c.again || (now !== c.sentJ && now !== c.baseJ)) push();
    else {
      clearPending(c);
      status(onlineText(c));
    }
  } catch (e) {
    c.pushing = false;
    if (cur !== c) return;
    if (e && e.code === "not-found") return gone("This online trip was deleted.");
    if (e && e.code === "permission-denied") return gone("You no longer have access to this trip.");
    status("Offline · your changes are kept and will sync when you're back online", true);
    c.retry = setTimeout(push, 5000);
  }
}
window.addEventListener("online", () => cur && push());

/* ---------- who else is sorting, and which row they have open ---------- */
const PEER_COLORS = ["#ff9f0a", "#30d158", "#64d2ff", "#bf5af2", "#ff375f", "#ffd60a"];
function colorFor(email) {
  let h = 0;
  for (const ch of email) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return PEER_COLORS[h % PEER_COLORS.length];
}
const firstName = (p) => (p.name || p.email || "?").split(/[\s@]/)[0];

function startPresence(c) {
  const pref = doc(db, "trips", c.id, "presence", me.email);
  let lastRow = undefined,
    lastSent = 0;
  const send = (force) => {
    if (cur !== c) return;
    const row = TA.viewRow() || "";
    if (!force && row === lastRow && Date.now() - lastSent < 25000) return;
    lastRow = row;
    lastSent = Date.now();
    setDoc(pref, { name: me.name, photo: me.photo || "", row, at: serverTimestamp() }).catch(() => {});
  };
  c.sendPresence = send;
  send(true);
  c.beat = setInterval(() => {
    send(false);
    renderPeers(); // drops people who've gone quiet
  }, 5000);
  c.presUnsub = onSnapshot(
    collection(db, "trips", c.id, "presence"),
    (qs) => {
      if (cur !== c) return;
      c.peers = [];
      qs.forEach((s) => {
        const d = s.data();
        if (s.id === me.email) {
          // our own check-in, stamped by Google: how far this device's clock is from Google's
          if (d.at && d.at.toMillis && !(s.metadata && s.metadata.hasPendingWrites)) c.skew = d.at.toMillis() - Date.now();
          return;
        }
        const at = d.at && d.at.toMillis ? d.at.toMillis() : serverNow(c);
        c.peers.push({ email: s.id, name: d.name, photo: d.photo, row: d.row, at });
      });
      renderPeers();
    },
    () => {},
  );
}
window.addEventListener("pagehide", () => {
  if (cur && me) deleteDoc(doc(db, "trips", cur.id, "presence", me.email)).catch(() => {});
});

/* Google's time, worked out from our own check-in, so a fast or slow computer clock can't hide anyone */
const serverNow = (c) => Date.now() + ((c && c.skew) || 0);
function livePeers() {
  if (!cur) return [];
  const now = serverNow(cur);
  return cur.peers.filter((p) => now - p.at < 75000);
}
function avatar(p, cls) {
  const col = colorFor(p.email);
  return p.photo
    ? `<span class="${cls}" style="--pc:${col}"><img src="${esc(p.photo)}" alt="" referrerpolicy="no-referrer"></span>`
    : `<span class="${cls}" style="--pc:${col}">${esc(firstName(p).slice(0, 1).toUpperCase())}</span>`;
}
function renderPeers() {
  const box = $("peers");
  if (!box) return;
  const ps = livePeers();
  box.innerHTML = ps
    .map((p) => {
      const what = p.row && TA.rowLabel(p.row) ? `is sorting ${TA.rowLabel(p.row)}` : "is here";
      return `<button type="button" class="peer" data-peer="${esc(p.email)}" title="${esc(firstName(p))} ${esc(what)}" aria-label="${esc(firstName(p))} ${esc(what)}. Go there.">${avatar(p, "av")}</button>`;
    })
    .join("");
  box.hidden = !ps.length;
  TA.setPeers(ps.map((p) => ({ email: p.email, name: firstName(p), color: colorFor(p.email), row: p.row })), me ? me.email : "");
}

/* ---------- menus ---------- */
const openMenu = (...a) => TA.openMenu(...a),
  closeMenu = () => TA.closeMenu();

function sharedWith(t) {
  const others = (t.members || []).filter((e) => e !== me.email);
  if (!others.length) return "Only you";
  if (t.owner !== me.email) return `Shared by ${t.ownerName || t.owner}`;
  return "Shared with " + others.map(firstOf).join(", ");
}
function rowsText(t) {
  if (!t.rows) return "No rows yet";
  return `${t.rows} rows` + (t.unsorted ? ` · ${t.unsorted} unsorted` : " · all sorted");
}

/* Open: your online trips, then the file options */
function openTripsMenu(btn) {
  const online = TA.isOnline();
  const list = [...trips].sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
  const html =
    `<div class="cm-h">Online trips</div>` +
    (list.length
      ? list
          .map(
            (t) =>
              `<button type="button" class="cm-trip${cur && cur.id === t.id ? " on" : ""}" data-m="trip:${esc(t.id)}" role="menuitem"><span class="cm-t">${esc(t.title || "Untitled trip")}</span><span class="cm-s">${esc(rowsText(t))} · ${esc(sharedWith(t))}</span></button>`,
          )
          .join("")
      : `<div class="cm-empty">No online trips yet.</div>`) +
    `<div class="cm-sep"></div>` +
    (online ? "" : `<button type="button" class="cm-act" data-m="upload" role="menuitem">Put this trip online</button>`) +
    `<button type="button" class="cm-act" data-m="file" role="menuitem">Open a file…</button>`;
  openMenu(btn, html, (m) => {
    closeMenu();
    if (m.startsWith("trip:")) {
      const id = m.slice(5);
      if (!cur || cur.id !== id) openTrip(id);
    } else if (m === "upload") putOnline();
    else if (m === "file") TA.openFile();
  }, "trips-menu");
}

function openAcctMenu(btn) {
  const html =
    `<div class="cm-me">${avatar({ ...me, email: me.email }, "av av-lg")}<div><div class="cm-t">${esc(me.name)}</div><div class="cm-s">${esc(me.email)}</div></div></div>` +
    `<div class="cm-sep"></div>` +
    `<button type="button" class="cm-act" data-m="out" role="menuitem">Sign out</button>`;
  openMenu(btn, html, async (m) => {
    closeMenu();
    if (m === "out") {
      if (cur) await flush();
      await signOut(auth);
    }
  });
}

/* move the trip that's open now into your online trips */
async function putOnline(thenShare = true) {
  if (!me) return;
  const ref = doc(collection(db, "trips")),
    json = TA.json();
  if (json.length > MAX_BYTES) return flashMsg("This trip is too big to put online.", true);
  flashMsg("Putting this trip online…");
  try {
    await setDoc(ref, {
      rev: 1,
      owner: me.email,
      ownerName: me.name,
      members: [me.email],
      json,
      ...summary(json),
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
      updatedBy: me.email,
    });
    openTrip(ref.id);
    if (thenShare) setTimeout(() => cur && cur.id === ref.id && openShare(), 600);
  } catch (e) {
    flashMsg("Couldn't put the trip online: " + (e.message || e.code), true);
  }
}

/* wait for unsent edits (used before signing out) */
async function flush() {
  for (let i = 0; i < 20 && cur && (cur.pushing || TA.json() !== cur.baseJ); i++) {
    if (!cur.pushing) push();
    await wait(250);
  }
}

/* ---------- Share ---------- */
let shareOpen = false,
  confirmDel = false,
  shareMsg = ["", false];
function ensureShare() {
  let el = $("share");
  if (el) return el;
  el = document.createElement("div");
  el.className = "scrim";
  el.id = "share";
  el.hidden = true;
  el.innerHTML = `<div class="sheet share-dlg in" role="dialog" aria-modal="true" aria-labelledby="share-t"></div>`;
  document.body.appendChild(el);
  el.addEventListener("click", onShareClick);
  el.addEventListener("submit", (ev) => {
    ev.preventDefault();
    addMember();
  });
  el.addEventListener("keydown", (ev) => {
    if (ev.key === "Escape") {
      ev.preventDefault();
      ev.stopPropagation();
      closeShare();
    }
  });
  return el;
}
function openShare() {
  if (!cur) return;
  shareOpen = true;
  confirmDel = false;
  shareMsg = ["", false];
  const el = ensureShare();
  renderShare();
  el.hidden = false;
  const inp = el.querySelector("#share-email");
  (inp || el.querySelector("button")).focus();
}
function closeShare() {
  const el = $("share");
  if (!el) return;
  el.hidden = true;
  shareOpen = false;
  $("bSave")?.focus();
}
function renderShare(msg, bad) {
  const el = $("share");
  if (!el || !cur) return;
  if (msg !== undefined) shareMsg = [msg, !!bad];
  [msg, bad] = shareMsg;
  const focusedEmail = document.activeElement && document.activeElement.id === "share-email";
  const owner = cur.owner === me.email,
    dlg = el.querySelector(".share-dlg"),
    typed = (dlg.querySelector("#share-email") || {}).value || "";
  const people = [cur.owner, ...cur.members.filter((e) => e !== cur.owner)];
  dlg.innerHTML =
    `<h3 id="share-t">Share “${esc(TA.title())}”</h3>` +
    `<ul class="sh-list">${people
      .map(
        (e) =>
          `<li>${avatar({ email: e, name: e === me.email ? me.name : e, photo: e === me.email ? me.photo : "" }, "av")}<span class="sh-e">${esc(e)}${e === me.email ? " (you)" : ""}</span><span class="sh-r">${e === cur.owner ? "Owner" : "Can edit"}</span>${owner && e !== cur.owner ? `<button type="button" class="x sh-x" data-rm="${esc(e)}" aria-label="Stop sharing with ${esc(e)}" title="Stop sharing">×</button>` : ""}</li>`,
      )
      .join("")}</ul>` +
    (owner
      ? `<form class="sh-add"><input id="share-email" class="field" type="email" autocomplete="email" placeholder="Their Google account email" aria-label="Email to share with" value="${esc(typed)}"><button type="submit" class="btn primary">Share</button></form>`
      : `<p class="note">Only ${esc(cur.ownerName || cur.owner)} can share this trip with more people.</p>`) +
    `<p class="sh-msg${bad ? " bad" : ""}" role="status">${esc(msg || "")}</p>` +
    `<div class="eact">${owner ? `<button type="button" class="btn small ghost sh-del${confirmDel ? " armed" : ""}" data-sh="del">${confirmDel ? "Delete for everyone?" : "Delete online trip"}</button>` : "<span></span>"}<div class="r"><button type="button" class="btn ghost" data-sh="link">Copy link</button><button type="button" class="btn save" data-sh="done">Done</button></div></div>`;
  if (focusedEmail && $("share-email")) $("share-email").focus();
}
async function onShareClick(ev) {
  const el = $("share");
  if (ev.target === el) return closeShare();
  const b = ev.target.closest("button");
  if (!b) return;
  if (b.dataset.rm) {
    try {
      await updateDoc(cur.ref, { members: arrayRemove(b.dataset.rm) });
      renderShare(`Stopped sharing with ${b.dataset.rm}.`);
    } catch (e) {
      renderShare("Couldn't change who it's shared with: " + (e.message || e.code), true);
    }
    return;
  }
  const a = b.dataset.sh;
  if (a === "done") closeShare();
  else if (a === "link") {
    const u = new URL(location.href);
    u.search = "?trip=" + cur.id;
    u.hash = "";
    try {
      await navigator.clipboard.writeText(u.href);
      renderShare("Link copied. It only opens for people the trip is shared with.");
    } catch (e) {
      renderShare(u.href);
    }
  } else if (a === "del") {
    if (!confirmDel) {
      confirmDel = true;
      renderShare("Click again to delete this trip for everyone. Save a copy as a file first if you want to keep it.", true);
      return;
    }
    try {
      const c = cur;
      closeShare();
      await deleteDoc(c.ref);
      gone("Deleted the online trip.");
    } catch (e) {
      renderShare("Couldn't delete it: " + (e.message || e.code), true);
    }
  }
}
async function addMember() {
  const inp = $("share-email"),
    e = lower(inp && inp.value);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e)) return renderShare("Type a full email address.", true);
  if (cur.members.includes(e)) return renderShare(`${e} already has this trip.`, true);
  try {
    inp.value = "";
    await updateDoc(cur.ref, { members: arrayUnion(e) });
    renderShare(`Shared with ${e}. They sign in with that Google account and find it under Open, or you can send them the link.`);
  } catch (err) {
    renderShare("Couldn't share it: " + (err.message || err.code), true);
  }
}

/* ---------- signing in ---------- */
async function signIn() {
  if (location.protocol === "file:")
    return flashMsg("Sign-in only works on the website, not on a copy opened from your computer.", true);
  const p = new GoogleAuthProvider();
  p.setCustomParameters({ prompt: "select_account" });
  try {
    await signInWithPopup(auth, p);
  } catch (e) {
    const c = e && e.code;
    if (c === "auth/popup-blocked" || c === "auth/operation-not-supported-in-this-environment")
      return signInWithRedirect(auth, p).catch((er) => flashMsg("Couldn't sign in: " + (er.message || er.code), true));
    if (c === "auth/popup-closed-by-user" || c === "auth/cancelled-popup-request") return;
    if (c === "auth/unauthorized-domain")
      return flashMsg("Sign-in isn't allowed from this address yet (add it under Authorized domains in Firebase).", true);
    flashMsg("Couldn't sign in: " + ((e && e.message) || c), true);
  }
}
getRedirectResult(auth).catch(() => {});

function renderAcct() {
  const b = $("f-acct");
  if (!b) return;
  b.hidden = false; // shown once this file has loaded
  if (me) {
    b.className = "acct-btn signed";
    b.innerHTML = avatar(me, "av");
    b.title = `${me.name} (${me.email})`;
    b.setAttribute("aria-label", `Account: ${me.email}`);
    b.setAttribute("aria-haspopup", "menu");
  } else {
    b.className = "btn ghost acct-btn";
    b.textContent = "Sign in";
    b.title = "Sign in with Google to keep trips online and share them";
    b.setAttribute("aria-label", "Sign in with Google");
    b.removeAttribute("aria-haspopup");
  }
}

onAuthStateChanged(auth, (u) => {
  if (tripsUnsub) tripsUnsub();
  tripsUnsub = null;
  trips = [];
  if (!u || !u.email) {
    me = null;
    renderAcct();
    if (cur) {
      closeTrip(true);
      TA.openLocalDraft();
    }
    const want = new URL(location.href).searchParams.get("trip");
    if (want) flashMsg("Sign in to open this shared trip.", false);
    return;
  }
  me = { email: lower(u.email), name: u.displayName || u.email.split("@")[0], photo: u.photoURL || "" };
  renderAcct();
  tripsUnsub = onSnapshot(
    query(collection(db, "trips"), where("members", "array-contains", me.email)),
    (qs) => {
      trips = [];
      qs.forEach((s) => {
        const d = s.data();
        trips.push({
          id: s.id,
          title: d.title,
          rows: d.rows || 0,
          unsorted: d.unsorted || 0,
          owner: d.owner,
          ownerName: d.ownerName,
          members: d.members || [],
          updatedAt: d.updatedAt && d.updatedAt.toMillis ? d.updatedAt.toMillis() : 0,
        });
      });
    },
    () => {},
  );
  // reopen the trip from the link, or the online trip you had open last time
  let want = new URL(location.href).searchParams.get("trip");
  if (!want)
    try {
      want = localStorage.getItem(LAST_KEY);
    } catch (e) {}
  if (want) openTrip(want);
});

/* ---------- wiring into the page ---------- */
TA.hooks.push = push;
TA.hooks.leave = onLeave;
TA.hooks.rendered = () => cur && cur.sendPresence && cur.sendPresence(false);
TA.hooks.share = () => (cur ? openShare() : putOnline());
TA.hooks.putOnline = () => putOnline();
TA.hooks.signedIn = () => !!me;
TA.hooks.open = (btn) => {
  if (!me) return false;
  if (TA.menuAnchor() === btn && document.querySelector(".pop.trips-menu")) closeMenu();
  else openTripsMenu(btn);
  return true;
};

document.addEventListener("click", (ev) => {
  const b = ev.target.closest("button");
  if (!b) return;
  if (b.id === "f-acct") {
    if (TA.menuAnchor() === b) return closeMenu();
    me ? openAcctMenu(b) : signIn();
  } else if (b.dataset.peer) {
    const p = livePeers().find((x) => x.email === b.dataset.peer);
    if (p && p.row) TA.goToRow(p.row);
  }
});
renderAcct();

/* exposed for tests */
window.__halvesCloud = { merge };
