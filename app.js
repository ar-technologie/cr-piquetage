/* CR Piquetage — application terrain
   Dossiers SharePoint · CR multi-photos · GPS + horodatage incrustés · hors ligne · envoi Graph + PDF */
(() => {
"use strict";

/* ---------- utilitaires ---------- */
const $ = s => document.querySelector(s);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const pad = n => String(n).padStart(2, "0");
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const fmtDate = d => `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()}`;
const fmtTime = d => `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
const fmtDT = d => `${fmtDate(d)} ${fmtTime(d)}`;
const stamp = d => `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
const tzOff = d => { const o = -d.getTimezoneOffset(), s = o >= 0 ? "+" : "-", a = Math.abs(o); return `${s}${pad(Math.floor(a / 60))}:${pad(a % 60)}`; };
const isoLocal = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${fmtTime(d)}${tzOff(d)}`;
const ascii = s => String(s ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^\x20-\x7e]/g, "");
const safeName = s => String(s ?? "").replace(/[\\/:*?"<>|#%]/g, "-").replace(/\s+/g, " ").trim().slice(0, 80) || "dossier";
const sleep = ms => new Promise(r => setTimeout(r, ms));
let toastT;
function toast(msg, ms = 2600) { const t = $("#toast"); t.textContent = msg; t.style.display = "block"; clearTimeout(toastT); toastT = setTimeout(() => t.style.display = "none", ms); }

/* ---------- configuration ---------- */
const BASE = Object.assign({}, window.CR_CONFIG || {});
let CFG = Object.assign({}, BASE);
try { Object.assign(CFG, JSON.parse(localStorage.getItem("crp.cfg") || "{}")); } catch {}
const DEMO = () => !CFG.clientId;

/* ---------- stockage local (IndexedDB) ---------- */
let dbp;
function db() {
  if (dbp) return dbp;
  dbp = new Promise((res, rej) => {
    const r = indexedDB.open("cr-piquetage", 1);
    r.onupgradeneeded = () => {
      const d = r.result;
      d.createObjectStore("crs", { keyPath: "id" });
      const p = d.createObjectStore("photos", { keyPath: "id" }); p.createIndex("crId", "crId");
      d.createObjectStore("kv");
    };
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
  return dbp;
}
async function tx(store, mode, fn) {
  const d = await db();
  return new Promise((res, rej) => {
    const t = d.transaction(store, mode), s = t.objectStore(store); let out;
    const r = fn(s); if (r) r.onsuccess = () => out = r.result;
    t.oncomplete = () => res(out); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error);
  });
}
const put = (st, v, k) => tx(st, "readwrite", s => s.put(v, k));
const get = (st, k) => tx(st, "readonly", s => s.get(k));
const del = (st, k) => tx(st, "readwrite", s => s.delete(k));
const all = st => tx(st, "readonly", s => s.getAll());
const hydrate = p => { if (p && p.data && !p.blob) p.blob = new Blob([p.data], { type: p.type || "image/jpeg" }); return p; };
const photosOf = async crId => (await tx("photos", "readonly", s => s.index("crId").getAll(crId))).map(hydrate);
const getPhoto = async id => hydrate(await get("photos", id));
// iPhone : un Blob gardé dans IndexedDB peut devenir illisible ; on stocke les octets (ArrayBuffer).
async function savePhoto(p) {
  const q = { ...p };
  if (q.blob) { if (!q.data) { q.data = await q.blob.arrayBuffer(); q.type = q.blob.type || "image/jpeg"; } delete q.blob; }
  return put("photos", q);
}
const withTimeout = (pr, ms, msg) => Promise.race([pr, new Promise((_, j) => setTimeout(() => j(new Error(msg)), ms))]);
if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});

/* ---------- authentification Microsoft 365 ---------- */
const SCOPES = ["User.Read", "Mail.Read", "Files.ReadWrite.All", "Sites.ReadWrite.All"];
let pca = null, account = null;
async function initAuth() {
  if (DEMO()) { account = { name: "Piqueteur (démo)", username: "demo" }; return; }
  if (!window.msal) { toast("Bibliothèque de connexion absente"); return; }
  pca = new msal.PublicClientApplication({
    auth: { clientId: CFG.clientId, authority: `https://login.microsoftonline.com/${CFG.tenantId || "organizations"}`, redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: "localStorage", storeAuthStateInCookie: true }
  });
  try {
    const r = await pca.handleRedirectPromise();
    if (r && r.account) pca.setActiveAccount(r.account);
  } catch (e) { console.warn(e); toast("Connexion : " + (e.errorMessage || e.message)); }
  account = pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
}
const login = () => pca && pca.loginRedirect({ scopes: SCOPES, prompt: "select_account" });
async function token() {
  if (!pca || !account) throw new Error("Non connecté à Microsoft 365");
  try { return (await withTimeout(pca.acquireTokenSilent({ scopes: SCOPES, account }), 30000, "Connexion Microsoft trop longue : vérifiez le réseau, ou déconnectez-vous puis reconnectez-vous")).accessToken; }
  catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError) { await pca.acquireTokenRedirect({ scopes: SCOPES, account }); }
    throw e;
  }
}
const author = () => (account && (account.name || account.username)) || "Piqueteur";

/* ---------- Microsoft Graph ---------- */
const G = "https://graph.microsoft.com/v1.0";
const encPath = p => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");
async function graph(path, opt = {}, tries = 4) {
  const t = await token();
  const ac = new AbortController(), to = setTimeout(() => ac.abort(), opt.body instanceof Blob ? 180000 : 45000);
  const r = await fetch(path.startsWith("http") ? path : G + path, {
    ...opt, signal: ac.signal, headers: { Authorization: "Bearer " + t, ...(opt.json ? { "Content-Type": "application/json" } : {}), ...(opt.headers || {}) },
    body: opt.json ? JSON.stringify(opt.json) : opt.body
  }).catch(e => { throw new Error(e.name === "AbortError" ? "SharePoint ne répond pas (réseau trop lent ?)" : "Réseau : " + e.message); }).finally(() => clearTimeout(to));
  if ((r.status === 429 || r.status >= 500) && tries > 1) { await sleep((+r.headers.get("Retry-After") || 2) * 1000); return graph(path, opt, tries - 1); }
  if (opt.allow404 && r.status === 404) return null;
  if (!r.ok) { let m = r.status + ""; try { m = (await r.json()).error.message; } catch {} throw new Error("SharePoint : " + m); }
  return r.status === 204 ? null : r.json();
}
let driveId = null;
async function drive() {
  if (driveId) return driveId;
  const cached = await get("kv", "drive").catch(() => null);
  const key = `${CFG.spHost}|${CFG.sitePath}|${CFG.library}`;
  if (cached && cached.key === key) return driveId = cached.id;
  const site = await graph(`/sites/${CFG.spHost}:${CFG.sitePath.startsWith("/") ? "" : "/"}${CFG.sitePath}`);
  const ds = await graph(`/sites/${site.id}/drives?$select=id,name,webUrl`);
  const d = ds.value.find(x => x.name.toLowerCase() === CFG.library.toLowerCase()) || ds.value.find(x => /documents/i.test(x.name));
  if (!d) throw new Error(`Bibliothèque « ${CFG.library} » introuvable sur le site`);
  await put("kv", { key, id: d.id }, "drive");
  return driveId = d.id;
}
const ROOTS = () => { const r = CFG.rootFolders || CFG.rootFolder || "BEIN"; return (Array.isArray(r) ? r : String(r).split(/[;,]/)).map(x => x.trim()).filter(Boolean); };
const normRef = s => ascii(s).toUpperCase().replace(/[^A-Z0-9]/g, "");
const sameDossier = (folderName, ref) => { const a = normRef(folderName), b = normRef(ref); return !!b && (a === b || a.startsWith(b) || (b.length >= 8 && a.includes(b))); };
async function listDossiers() {
  const d = await drive();
  const lists = await Promise.all(ROOTS().map(async root => {
    let url = `/drives/${d}/root:/${encPath(root)}:/children?$select=id,name,folder,lastModifiedDateTime,webUrl&$top=999`, out = [];
    try { while (url) { const r = await graph(url); out.push(...r.value.filter(x => x.folder)); url = r["@odata.nextLink"]; } } catch (e) { console.warn("dossier racine", root, e); }
    return out.map(x => ({ id: x.id, name: x.name, root, modified: x.lastModifiedDateTime, webUrl: x.webUrl }));
  }));
  return lists.flat();
}
function rootFor(ref) {
  const pre = (normRef(ref).match(/^[A-Z]+/) || [""])[0], count = {};
  if (pre) for (const d of dossiers) if (normRef(d.name).startsWith(pre) && /\d/.test(normRef(d.name).slice(pre.length, pre.length + 1))) count[d.root] = (count[d.root] || 0) + 1;
  const best = Object.entries(count).sort((a, b) => b[1] - a[1])[0];
  return best ? best[0] : ROOTS()[0];
}
async function childFolder(parentId, name, conflict = "fail", d) {
  d = d || await drive();
  if (conflict === "fail") { const ex = await graph(`/drives/${d}/items/${parentId}:/${encodeURIComponent(name)}`, { allow404: true }); if (ex) return ex; }
  return graph(`/drives/${d}/items/${parentId}/children`, { method: "POST", json: { name, folder: {}, "@microsoft.graph.conflictBehavior": conflict } });
}
async function uploadFile(folderId, name, blob, onPart, d) {
  d = d || await drive();
  if (blob.size < 3.5 * 1024 * 1024) return graph(`/drives/${d}/items/${folderId}:/${encodeURIComponent(name)}:/content`, { method: "PUT", body: blob, headers: { "Content-Type": blob.type || "application/octet-stream" } });
  const s = await graph(`/drives/${d}/items/${folderId}:/${encodeURIComponent(name)}:/createUploadSession`, { method: "POST", json: { item: { "@microsoft.graph.conflictBehavior": "rename" } } });
  const CH = 320 * 1024 * 10; let res;
  for (let i = 0; i < blob.size; i += CH) {
    const part = blob.slice(i, Math.min(i + CH, blob.size));
    let r = null;
    for (let t = 0; t < 4 && !(r && r.ok); t++) {
      if (t) await sleep(2000 * t);
      const ac = new AbortController(), to = setTimeout(() => ac.abort(), 120000);
      r = await fetch(s.uploadUrl, { method: "PUT", body: part, signal: ac.signal, headers: { "Content-Range": `bytes ${i}-${i + part.size - 1}/${blob.size}` } }).catch(() => null).finally(() => clearTimeout(to));
    }
    if (!r || !r.ok) throw new Error("Envoi interrompu" + (r ? " (" + r.status + ")" : " : réseau"));
    if (r.status === 200 || r.status === 201) res = await r.json();
    onPart && onPart((i + part.size) / blob.size);
  }
  return res;
}

/* ---------- dossiers ---------- */
const DEMO_DOSSIERS = ["FI-2026-0412 · Lyon 8e · Rue Laënnec", "FI-2026-0418 · Villeurbanne · Cours Émile Zola", "FI-2026-0431 · Bron · Av. Franklin Roosevelt", "FI-2026-0437 · Vénissieux · Rue Paul Bert", "FI-2026-0440 · Caluire · Chemin de Wette-Faval"]
  .map((n, i) => ({ id: "demo" + i, name: n, modified: new Date(Date.now() - i * 864e5).toISOString() }));
let dossiers = [];
async function loadDossiers(force) {
  const c = await get("kv", "dossiers").catch(() => null);
  if (c) { dossiers = c.list; renderDossiers(); }
  if (DEMO()) { dossiers = DEMO_DOSSIERS; renderDossiers(); return; }
  if (!account || !navigator.onLine) return;
  if (!force && c && Date.now() - c.at < 5 * 60e3) return;
  try { dossiers = await listDossiers(); await put("kv", { at: Date.now(), list: dossiers }, "dossiers"); renderDossiers(); }
  catch (e) { toast(e.message, 5000); }
}
function renderDossiers() {
  const q = ascii($("#q").value).toLowerCase().trim(), qn = normRef(q);
  if (q.length < 2) { $("#dossiers").innerHTML = `<li class="empty">${dossiers.length ? `Tapez une référence ou un nom pour chercher parmi ${dossiers.length} dossiers.` : account ? "Aucun dossier chargé. Actualisez avec du réseau." : "Connectez-vous pour voir les dossiers."}</li>`; return; }
  const list = dossiers.filter(d => !q || ascii(d.name).toLowerCase().includes(q) || (qn.length >= 3 && normRef(d.name).includes(qn)) || ascii(d.root || "").toLowerCase().includes(q)).sort((a, b) => (b.modified || "").localeCompare(a.modified || ""));
  $("#dossiers").innerHTML = list.length ? list.slice(0, 200).map(d => `<li data-d="${esc(d.id)}"><span class="n">${esc(d.name)}${d.root ? `<br><span class="mut">${esc(d.root)}</span>` : ""}</span><span class="d">${d.modified ? esc(fmtDate(new Date(d.modified))) : ""}</span></li>`).join("")
    : `<li class="empty">${dossiers.length ? "Aucun dossier ne correspond." : (account ? "Aucun dossier chargé. Actualisez avec du réseau." : "Connectez-vous pour voir les dossiers.")}</li>`;
}


/* ---------- planning des interventions (mail « PLANNING DES INTERVENTIONS » envoyé la veille) ---------- */
const MOIS = { janvier: 0, fevrier: 1, mars: 2, avril: 3, mai: 4, juin: 5, juillet: 6, aout: 7, septembre: 8, octobre: 9, novembre: 10, decembre: 11 };
const LABELS = { rdv: ["rendez-vous", "rendez vous", "rdv"], adresse: ["adresse"], client: ["client", "tel client", "telephone"], commentaire: ["commentaire", "commentaires"], dossier: ["dossier"], depart: ["depart"] };
const REF = /^([A-Z]{1,5}(?:-[A-Z]{1,4})*-?[A-Z]{0,3}\d{4,}(?:[\/-]?[A-Z0-9]+)*)(?=\s|$)/;
function tokens(src, html) {
  const out = [];
  if (html) {
    const doc = new DOMParser().parseFromString(src, "text/html");
    doc.querySelectorAll("script,style,head,title").forEach(n => n.remove());
    const walk = n => {
      if (n.nodeType === 3) { const t = n.textContent.replace(/\s+/g, " ").trim(); if (t) out.push({ t }); return; }
      if (n.nodeType !== 1) return;
      if (n.tagName === "A" && n.getAttribute("href")) { out.push({ t: n.textContent.replace(/\s+/g, " ").trim(), href: n.getAttribute("href") }); return; }
      n.childNodes.forEach(walk);
    };
    if (doc.body) walk(doc.body);
  } else src.split(/\r?\n|\t/).forEach(l => {
    l = l.replace(/\s+/g, " ").trim(); if (!l) return;
    const u = l.match(/<?(https?:\/\/[^\s>]+)>?/); out.push(u ? { t: l.replace(u[0], "").trim(), href: u[1] } : { t: l });
  });
  return out;
}
function label(t, html) {
  const a = ascii(t).toLowerCase().trim();
  for (const [k, ws] of Object.entries(LABELS)) for (const w of ws) {
    if (a === w || a === w + ":" || a === w + " :") return { k, rest: "" };
    if (!html && (a.startsWith(w + " ") || a.startsWith(w + ":"))) return { k, rest: t.trim().slice(w.length).replace(/^[\s:]+/, "") };
  }
  return null;
}
function parsePlanning(src) {
  const html = /<(table|div|td|p|br|span|a)\b/i.test(src), tk = tokens(src, html);
  const full = ascii(tk.map(x => x.t).join(" ")).toLowerCase();
  const DRE = /(?:lundi|mardi|mercredi|jeudi|vendredi|samedi|dimanche)\s+(\d{1,2})(?:er)?\s+([a-z]+)\s+(\d{4})/;
  const toD = m => m && MOIS[m[2]] != null ? `${m[3]}-${pad(MOIS[m[2]] + 1)}-${pad(m[1])}` : null;
  // Date du planning : celle qui suit le titre « planning des interventions », jamais celle d'un en-tête de transfert (« Envoyé : … »).
  const hp = full.lastIndexOf("planning des interventions");
  let date = hp >= 0 ? toD(full.slice(hp, hp + 160).match(DRE)) : null;
  if (!date) { const clean = full.replace(/(envoye|sent|date|le)\s*:?\s*(?:lundi|mardi|mercredi|jeudi|vendredi|samedi|dimanche)\s+\d{1,2}(?:er)?\s+[a-z]+\s+\d{4}[^a-z]{0,12}/g, " "); date = toD(clean.match(DRE)); }
  const items = []; let it = null, key = null, depart = [], inDepart = false;
  for (let i = 0; i < tk.length; i++) {
    const x = tk[i], t = x.t, r = !x.href && t.match(REF);
    if (/^total\b/i.test(t)) { key = null; continue; }
    if (/^\d{1,2}$/.test(t) && tk[i + 1] && REF.test(tk[i + 1].t)) continue;
    if (r) {
      const prev = tk[i - 1] && tk[i - 1].t;
      inDepart = false;
      it = { ref: r[1], num: /^\d{1,2}$/.test(prev) ? +prev : items.length + 1, head: [t.slice(r[1].length).trim()], rdv: [], adresse: [], client: [], commentaire: [], dossierUrl: null, tel: null };
      items.push(it); key = "head"; continue;
    }
    const l = label(t, html);
    if (!l && /^(point de )?depart\b/i.test(ascii(t).trim())) { inDepart = true; key = null; continue; }
    if (l) { key = l.k; if (key === "depart") inDepart = true; if (inDepart && !it && key === "adresse") key = "depart"; if (l.rest) x.t = l.rest; else { if (!x.href) continue; } }
    if (!key) continue;
    if (key === "depart") { depart.push(x.t); continue; }
    if (!it) continue;
    if (key === "dossier") { if (x.href && !it.dossierUrl) it.dossierUrl = x.href; continue; }
    if (key === "client" && x.href && /^tel:/i.test(x.href)) it.tel = x.href.slice(4);
    if (x.t) it[key].push(x.t);
  }
  const out = items.map(a => {
    const h = a.head.join(" ").replace(/\s+/g, " ").trim().split(" ").filter(Boolean);
    let code = "", pq = "";
    if (h.length > 1 && /^[A-Z]{1,4}$/.test(h[0])) { code = h.slice(0, 2).join(" "); pq = h.slice(2).join(" "); } else pq = h.join(" ");
    let adr = a.adresse.join(" ").replace(/\s+/g, " ").trim(), lat = null, lon = null;
    const g = adr.match(/(-?\d{1,2}\.\d{3,})\s*[,;]\s*(-?\d{1,3}\.\d{3,})/);
    if (g) { lat = +g[1]; lon = +g[2]; adr = adr.replace(g[0], "").replace(/\s+/g, " ").trim(); }
    const rv = a.rdv.join(" ").match(/(\d{1,2})\s*[h:]+\s*(\d{2})?/i);
    const ph = (a.tel || a.client.join(" ")).match(/\+?\d[\d .-]{8,}\d/);
    return { num: a.num, ref: a.ref, code, suivi: pq, rdv: rv ? `${pad(rv[1])}:${rv[2] || "00"}` : a.rdv.join(" "), adresse: adr, lat, lon,
      client: ph ? ph[0].replace(/[ .-]/g, "") : a.client.join(" "), commentaire: a.commentaire.join(" "), dossierUrl: a.dossierUrl };
  });
  return { date, depart: depart.join(" ").trim(), items: out };
}
const todayStr = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const dayLabel = s => { const [y, mo, d] = s.split("-").map(Number); const dt = new Date(y, mo - 1, d); const l = dt.toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long" }); return l.charAt(0).toUpperCase() + l.slice(1); };
const demoTomorrow = () => { const d = new Date(Date.now() + 864e5); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const DEMO_PLANNING = () => ({ date: todayStr(), depart: "15 Rue des Dunes, 40110", items: [
  { num: 1, ref: "AGN600620", code: "SJ 9I", suivi: "ILEF", rdv: "09:30", adresse: "69 Allée de Brichard 47240 LAFOX", client: "0600000001", commentaire: "réception", dossierUrl: null },
  { num: 2, ref: "AGN500093", code: "SJ 72", suivi: "AMENI", rdv: "11:30", adresse: "05 rue des Noyers, 47500 SAINT-VITE", client: "0600000002", commentaire: "Réception (sans retard svp)", dossierUrl: null },
  { num: 4, ref: "AGN601388", code: "SJ 72", suivi: "ILEF", rdv: "14:00", adresse: "Rue des anciens combattants d'Algérie", lat: 44.190646, lon: 0.602661, client: "0600000003", commentaire: "", dossierUrl: null },
  { num: 5, ref: "AGN601411", code: "SJ 72", suivi: "AMENI", rdv: "15:30", adresse: "10 RUE LAFFON à BON ENCONTRE", client: "0600000004", commentaire: "Sans retard svp (rdv avec la mairie)", dossierUrl: null },
  { num: 6, ref: "AGN601405", code: "SJ 9i", suivi: "ILEF", rdv: "16:30", adresse: "1714 RTE LAMARQUE à CASTELCULIER", client: "0600000005", commentaire: "", dossierUrl: null }] });

let plannings = {}, dayShown = null;
const ymd = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
function dateFromText(t) {
  const a = ascii(t).toLowerCase();
  let m = a.match(/(\d{1,2})(?:er)?\s+([a-z]+)\s+(\d{4})/); if (m && MOIS[m[2]] != null) return `${m[3]}-${pad(MOIS[m[2]] + 1)}-${pad(m[1])}`;
  m = a.match(/(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/); if (m) return `${m[3].length === 2 ? "20" + m[3] : m[3]}-${pad(m[2])}-${pad(m[1])}`;
  return null;
}
async function fetchPlannings() {
  const terms = [...new Set([CFG.planningSearch || "PLANNING DES INTERVENTIONS", "PLANNING DES INTERVENTIONS", "planning"])], seen = new Map();
  for (const t of terms) {
    try { const r = await graph(`/me/messages?$search=${encodeURIComponent('"' + t + '"')}&$top=50&$select=id,subject,receivedDateTime,from,body`); for (const m of r.value) seen.set(m.id, m); }
    catch (e) { console.warn("recherche planning", t, e); }
  }
  const lim = Date.now() - 10 * 864e5, res = {};
  const msgs = [...seen.values()].filter(m => Date.parse(m.receivedDateTime) > lim).sort((a, b) => b.receivedDateTime.localeCompare(a.receivedDateTime));
  for (const msg of msgs) {
    const subj = msg.subject || "", html = (msg.body && msg.body.content) || "";
    if (!/planning/i.test(subj + " " + html.slice(0, 20000).replace(/<[^>]+>/g, " "))) continue;
    let p = parsePlanning(html);
    if (!p.items.length && /planning des interventions/i.test(subj + " " + html.slice(0, 20000).replace(/<[^>]+>/g, " "))) { try { const t = await graph(`/me/messages/${msg.id}?$select=body`, { headers: { Prefer: 'outlook.body-content-type="text"' } }); p = parsePlanning((t.body && t.body.content) || ""); } catch {} }
    p.items = p.items.filter(i => i.adresse || i.rdv || i.dossierUrl);
    if (!p.items.length) continue;
    // Sans date lisible : objet du mail, sinon reçu avant midi = planning du jour même, après midi = planning du lendemain.
    if (!p.date) p.date = dateFromText(subj) || (() => { const d = new Date(msg.receivedDateTime); if (d.getHours() >= 12) d.setDate(d.getDate() + 1); return ymd(d); })();
    p.dateSure = !!p.date;
    const from = ((msg.from && msg.from.emailAddress && msg.from.emailAddress.address) || "").toLowerCase(), cur = res[p.date];
    if (!cur) res[p.date] = { ...p, received: msg.receivedDateTime, source: "mail", senders: [from] };
    else if (!cur.senders.includes(from)) {
      for (const it of p.items) if (!cur.items.some(x => normRef(x.ref) === normRef(it.ref))) cur.items.push(it);
      cur.senders.push(from); if (!cur.depart && p.depart) cur.depart = p.depart;
    }
  }
  return res;
}
async function loadPlannings(force) {
  const c = await get("kv", "plannings").catch(() => null);
  if (c) plannings = c.days || {};
  if (DEMO()) { const p = DEMO_PLANNING(); plannings[p.date] = plannings[p.date] && plannings[p.date].source === "collé" ? plannings[p.date] : { ...p, source: "démo" }; }
  renderDay();
  if (DEMO() || !account || !navigator.onLine) return;
  if (!force && c && Date.now() - c.at < 10 * 60e3) return;
  try { const f = await fetchPlannings(); Object.assign(plannings, f); await savePlannings(); renderDay(); if (force) toast(Object.keys(f).length ? "Planning à jour" : "Aucun mail de planning trouvé"); }
  catch (e) { toast("Planning : " + e.message, 5000); }
}
async function savePlannings() {
  const lim = new Date(Date.now() - 14 * 864e5), ls = `${lim.getFullYear()}-${pad(lim.getMonth() + 1)}-${pad(lim.getDate())}`;
  for (const k of Object.keys(plannings)) if (k < ls) delete plannings[k];
  await put("kv", { at: Date.now(), days: plannings }, "plannings");
}
const mapsDest = it => it.lat != null ? `${it.lat},${it.lon}` : it.adresse;
const mapsLink = it => `https://www.google.com/maps/dir/?api=1&destination=${encodeURIComponent(mapsDest(it))}&travelmode=driving`;
const fmtTel = t => String(t || "").replace(/^(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})$/, "$1 $2 $3 $4 $5");
async function renderDay() {
  const t = new Date(), shift = n => { const d = new Date(t); d.setDate(d.getDate() + n); return ymd(d); };
  const days = [[shift(-1), "Hier"], [shift(0), "Aujourd'hui"], [shift(1), "Demain"]];
  if (!days.some(([d]) => d === dayShown)) dayShown = days[1][0];
  $("#day-chips").innerHTML = days.map(([d, l]) => { const n = plannings[d] ? plannings[d].items.length : 0; return `<button class="chip${d === dayShown ? " on" : ""}" data-day="${d}">${l} <span class="cn">${n || "–"}</span></button>`; }).join("");
  const p = plannings[dayShown], lab = days.find(([d]) => d === dayShown)[1];
  $("#day-title").textContent = dayLabel(dayShown);
  if (!p) { $("#itv").innerHTML = `<li class="empty">${account || DEMO() ? `Aucun planning reçu pour ${lab === "Aujourd'hui" ? "aujourd'hui" : lab.toLowerCase()}. Touchez « Actualiser » après réception du mail.` : "Connectez-vous pour récupérer le planning envoyé par mail."}</li>`; $("#route").hidden = true; return; }
  const list = p.items;
  const crs = await all("crs");
  $("#itv").innerHTML = list.map(it => {
    const cr = crs.filter(c => c.itv && c.itv.ref === it.ref).sort((a, b) => b.updatedAt - a.updatedAt)[0];
    const st = !cr ? "" : cr.status === "envoye" ? `<span class="pill ok">CR envoyé ✓</span>` : cr.status === "brouillon" ? `<span class="pill">CR en cours</span>` : `<span class="pill red">CR à envoyer</span>`;
    return `<li class="card-i"><div class="tm">${esc(it.rdv)}</div><div class="bd">
      <div class="rf"><b>${esc(it.ref)}</b> <span class="mut">${esc(it.code)}</span>${it.suivi ? ` <span class="pill">Suivi ${esc(it.suivi)}</span>` : ""} ${st}</div>
      <div>${esc(it.adresse)}${it.lat != null ? `<br><span class="mut">${it.lat}, ${it.lon}</span>` : ""}</div>
      ${it.commentaire ? `<div class="cm">${esc(it.commentaire)}</div>` : ""}
      <div class="ac"><a class="btn ghost" href="${esc(mapsLink(it))}" target="_blank" rel="noopener">Y aller</a>${it.client ? `<a class="btn ghost" href="tel:${esc(it.client)}">${esc(fmtTel(it.client))}</a>` : ""}<button class="btn red" data-itv="${esc(it.ref)}">${cr ? "Ouvrir le CR" : "Faire le CR"}</button></div>
    </div></li>`; }).join("");
  const pts = list.map(mapsDest); $("#route").hidden = !pts.length;
  if (pts.length) $("#route").href = `https://www.google.com/maps/dir/?api=1${p.depart ? `&origin=${encodeURIComponent(p.depart)}` : ""}&destination=${encodeURIComponent(pts[pts.length - 1])}${pts.length > 1 ? `&waypoints=${encodeURIComponent(pts.slice(0, -1).join("|"))}` : ""}&travelmode=driving`;
}
async function openIntervention(ref) {
  const p = plannings[dayShown], it = p && p.items.find(i => i.ref === ref); if (!it) return;
  const crs = (await all("crs")).filter(c => c.itv && c.itv.ref === ref).sort((a, b) => b.updatedAt - a.updatedAt);
  if (crs[0]) { cur = crs[0]; return showCR(); }
  const known = dossiers.find(d => sameDossier(d.name, ref));
  cur = newCR(known || { id: null, name: ref, link: it.dossierUrl }, { ...it, date: dayShown });
  if (!known && it.dossierUrl) cur.dossier.link = it.dossierUrl;
  await put("crs", cur); showCR();
}

/* ---------- comptes rendus ---------- */
let cur = null; // CR ouvert
const newCR = (d, itv) => ({ id: uid(), itv: itv || (d.itv) || null, dossier: { id: d.id || null, name: d.name, webUrl: d.webUrl || null, link: d.link || null, driveId: d.driveId || null }, createdAt: isoLocal(new Date()), updatedAt: Date.now(), author: author(),
  comment: "", contact: { ok: false, nom: "", qual: "", tel: "", mail: "", note: "" }, status: "brouillon", uploaded: {}, remote: null });
async function openDossier(d) {
  const crs = await all("crs");
  const open = crs.find(c => c.dossier.name === d.name && c.status !== "envoye");
  cur = open || newCR(d); if (!open) await put("crs", cur);
  showCR();
}
async function saveCur() { if (!cur) return; cur.updatedAt = Date.now(); if (cur.status === "erreur") cur.status = "brouillon"; await put("crs", cur); }
let saveT; const saveSoon = () => { clearTimeout(saveT); saveT = setTimeout(saveCur, 400); };

async function renderHome() {
  $("#demo-banner").hidden = !DEMO();
  $("#net").textContent = navigator.onLine ? "En ligne" : "Hors ligne"; $("#net").className = "pill " + (navigator.onLine ? "ok" : "warn");
  $("#user").textContent = account ? author() : "Non connecté";
  $("#b-login").hidden = !!account || DEMO();
  const crs = (await all("crs")).sort((a, b) => b.updatedAt - a.updatedAt);
  const counts = {}; for (const p of await all("photos")) counts[p.crId] = (counts[p.crId] || 0) + 1;
  const li = c => `<li data-cr="${esc(c.id)}"><span class="num">${counts[c.id] || 0}</span><span class="n">${esc(c.dossier.name)}<br><span class="mut">${c.status === "erreur" ? "⚠ " + esc(c.error || "Erreur d'envoi") : esc(fmtDT(new Date(c.updatedAt)))}</span></span><span class="d">${{ brouillon: "Brouillon", a_envoyer: "En attente", erreur: "À renvoyer", envoye: "Envoyé" }[c.status]}</span></li>`;
  const pend = crs.filter(c => c.status === "a_envoyer" || c.status === "erreur");
  $("#pending-sec").hidden = !pend.length; $("#pending-n").textContent = pend.length; $("#pending").innerHTML = pend.map(li).join("");

  renderDossiers(); renderDay();
}

async function showCR() {
  view("v-cr");
  $("#cr-dossier").textContent = cur.dossier.name;
  $("#cr-sub").textContent = `Commencé le ${fmtDT(new Date(cur.createdAt))} · ${cur.author}`;
  { const kd = cur.dossier.root ? cur.dossier : dossiers.find(d => d.id === cur.dossier.id) || dossiers.find(d => sameDossier(d.name, (cur.itv && cur.itv.ref) || cur.dossier.name));
    if (kd && kd.root) $("#cr-sub").textContent += ` · SharePoint : ${kd.root} / ${kd.folderName || kd.name}`; }
  const st = { brouillon: ["", "Brouillon enregistré sur le téléphone"], a_envoyer: ["warn", "En attente de réseau pour l'envoi"], erreur: ["red", "Envoi échoué : " + (cur.error || "")], envoye: ["ok", "Envoyé dans SharePoint"] }[cur.status];
  $("#cr-status").innerHTML = `<span class="pill ${st[0]}">${esc(st[1])}</span>` + (cur.remote && cur.remote.webUrl ? ` <a href="${esc(cur.remote.webUrl)}" target="_blank" rel="noopener">Ouvrir le dossier</a>` : "");
  const iv = cur.itv; $("#cr-itv").hidden = !iv;
  if (iv) $("#cr-itv").innerHTML = `<div><b>RDV ${esc(iv.rdv)}</b>${iv.date ? " · " + esc(dayLabel(iv.date)) : ""}${iv.code ? ` · <span class="mut">${esc(iv.code)}</span>` : ""}${iv.suivi ? ` · Suivi <b>${esc(iv.suivi)}</b>` : ""}</div><div>${esc(iv.adresse)}</div>${iv.commentaire ? `<div class="cm">${esc(iv.commentaire)}</div>` : ""}<div class="ac"><a class="btn ghost" href="${esc(mapsLink(iv))}" target="_blank" rel="noopener">Y aller</a>${iv.client ? `<a class="btn ghost" href="tel:${esc(iv.client)}">Client ${esc(fmtTel(iv.client))}</a>` : ""}${iv.dossierUrl ? `<a class="btn ghost" href="${esc(iv.dossierUrl)}" target="_blank" rel="noopener">Dossier</a>` : ""}</div>`;
  $("#comment").value = cur.comment;
  const c = cur.contact; $("#c-ok").checked = c.ok; $("#c-fields").hidden = !c.ok;
  $("#c-nom").value = c.nom; $("#c-qual").value = c.qual; $("#c-tel").value = c.tel; $("#c-mail").value = c.mail; $("#c-note").value = c.note;
  const ro = cur.status === "envoye";
  document.querySelectorAll("#v-cr textarea,#v-cr input,#v-cr select").forEach(e => e.disabled = ro);
  $("#b-send").disabled = ro; $("#b-shot2").disabled = ro;
  await renderPhotos();
}
async function renderPhotos() {
  const everything = (await photosOf(cur.id)).sort((a, b) => a.takenAt.localeCompare(b.takenAt));
  const ps = everything.filter(p => !isVid(p)), vs = everything.filter(isVid);
  $("#ph-n").textContent = ps.length; $("#vid-n").textContent = vs.length;
  const roV = cur.status === "envoye";
  $("#videos").innerHTML = vs.map((v, i) => `<div class="ph vid" data-p="${esc(v.id)}">${v.thumb ? `<img src="${v.thumb}" alt="Vidéo ${i + 1}" data-play>` : `<div class="vph" data-play>▶</div>`}
    <div class="meta"><b>Vidéo ${i + 1}</b> · ${esc(fmtDur(v.duration))} · ${esc(fmtSize(v.size))}<br>${esc(fmtDT(new Date(v.takenAt)))}<br>${v.lat != null ? `${v.lat.toFixed(6)}, ${v.lon.toFixed(6)} <span class="mut">(à l'ajout)</span>` : `<span style="color:var(--red)">GPS non disponible</span>`}</div>
    <textarea data-note placeholder="Note de la vidéo" ${roV ? "disabled" : ""}>${esc(v.note)}</textarea>
    ${roV ? "" : `<div class="row"><span class="mut"></span><button class="x" data-del>Supprimer</button></div>`}</div>`).join("")
    + (roV ? "" : `<button class="shot gal" id="b-vid"><span>▶</span>Vidéo de la galerie</button>`);
  const ro = cur.status === "envoye";
  $("#photos").innerHTML = ps.map((p, i) => `<div class="ph" data-p="${esc(p.id)}"><img src="${p.thumb}" alt="Photo ${i + 1}" data-zoom>
    <div class="meta"><b>N° ${i + 1}</b> · ${esc(fmtDT(new Date(p.takenAt)))}${p.source === "galerie" ? ` · <span style="color:var(--warn)">galerie</span>` : ""}<br>${p.lat != null ? `${p.lat.toFixed(6)}, ${p.lon.toFixed(6)}${p.acc ? ` ±${Math.round(p.acc)} m` : ""}` : `<span style="color:var(--red)">GPS non disponible</span>`}</div>
    <textarea data-note placeholder="Note de la photo" ${ro ? "disabled" : ""}>${esc(p.note)}</textarea>
    ${ro ? "" : `<div class="row"><span class="mut"></span><button class="x" data-del>Supprimer</button></div>`}</div>`).join("")
    + (ro ? "" : `<button class="shot" id="b-shot"><span>＋</span>Prendre une photo</button><button class="shot gal" id="b-gal"><span>▦</span>Depuis la galerie</button>`);
}

/* ---------- appareil photo + GPS ---------- */
let stream = null, facing = "environment", gpsWatch = null, pos = null, clockT = null, pending = null, shotsThisSession = 0;
function gpsState() {
  if (!pos) return ["red", "GPS : recherche…"];
  const age = (Date.now() - pos.at) / 1000;
  if (age > 30) return ["red", "GPS : signal perdu"];
  return [pos.acc <= 15 ? "ok" : pos.acc <= 50 ? "warn" : "red", `GPS ±${Math.round(pos.acc)} m`];
}
function overlayLines(d) {
  const l = [cur.dossier.name, `${fmtDate(d)}  ${fmtTime(d)}  (UTC${tzOff(d)})`];
  l.push(pos && (Date.now() - pos.at) < 30000 ? `GPS ${pos.lat.toFixed(6)}, ${pos.lon.toFixed(6)}  ±${Math.round(pos.acc)} m${pos.alt != null ? `  alt ${Math.round(pos.alt)} m` : ""}` : "GPS NON DISPONIBLE");
  l.push(author());
  return l;
}
function tickCam() {
  const [cls, txt] = gpsState(); const g = $("#gps"); g.className = "pill " + cls; g.textContent = txt;
  const d = new Date(); $("#clock").textContent = fmtTime(d);
  $("#ov").innerHTML = overlayLines(d).map(esc).join("<br>");
}
async function openCam(from) {
  camReturn = from === "v-view" ? "v-view" : "v-cr"; if (camReturn === "v-view") leaveViewer();
  view("v-cam", true); updCamUi(); shotsThisSession = 0; $("#cam-n").textContent = "0";
  $("#review").classList.remove("on"); $("#cam-bot").style.display = ""; $("#preview").hidden = true; $("#cam-err").style.display = "none";
  if (navigator.geolocation) {
    gpsWatch = navigator.geolocation.watchPosition(p => { pos = { lat: p.coords.latitude, lon: p.coords.longitude, acc: p.coords.accuracy, alt: p.coords.altitude, at: Date.now(), gpsAt: p.timestamp }; },
      e => { if (e.code === 1) camErr("La localisation est refusée. Autorisez-la pour cette appli dans les réglages du téléphone : sans elle, les photos ne seront pas géolocalisées."); },
      { enableHighAccuracy: true, maximumAge: 0, timeout: 20000 });
  }
  clockT = setInterval(tickCam, 500); tickCam();
  await startStream();
}
async function startStream() {
  if (stream) stream.getTracks().forEach(t => t.stop());
  try {
    stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: facing }, width: { ideal: 3840 }, height: { ideal: 2160 } } });
    $("#video").srcObject = stream; await $("#video").play().catch(() => {}); camCaps();
  } catch (e) { camErr("Impossible d'ouvrir l'appareil photo (" + e.name + "). Autorisez la caméra pour cette appli, et ouvrez-la en HTTPS."); }
}
function camErr(m) { const el = $("#cam-err"); el.textContent = m; el.style.display = "flex"; }
function closeCam(to) {
  clearInterval(clockT); if (gpsWatch != null) navigator.geolocation.clearWatch(gpsWatch); gpsWatch = null;
  setTorch(false);
  if (stream) stream.getTracks().forEach(t => t.stop()); stream = null; pending = null;
  renderPhotos();
  if ((to || camReturn) === "v-view" && viewerDoc) showViewer(); else view("v-cr");
}
function dms(deg) { const a = Math.abs(deg), d = Math.floor(a), m = Math.floor((a - d) * 60), s = Math.round(((a - d) * 60 - m) * 60 * 1000); return [[d, 1], [m, 1], [s, 1000]]; }
function exifDT(d) { return `${d.getFullYear()}:${pad(d.getMonth() + 1)}:${pad(d.getDate())} ${fmtTime(d)}`; }
async function capture() {
  const v = $("#video"); if (!v.videoWidth) return toast("Caméra pas prête");
  const d = new Date(), lines = overlayLines(d), P = pos && (Date.now() - pos.at) < 30000 ? { ...pos } : null;
  if (flashMode === "flash") { await setTorch(true); await sleep(450); }
  const dz = zoomCap ? 1 : digital, sw = v.videoWidth / dz, sh = v.videoHeight / dz, sx = (v.videoWidth - sw) / 2, sy = (v.videoHeight - sh) / 2;
  let w = Math.round(sw), h = Math.round(sh); const k = Math.min(1, CFG.maxPhotoSide / Math.max(w, h)); w = Math.round(w * k); h = Math.round(h * k);
  const c = document.createElement("canvas"); c.width = w; c.height = h; const x = c.getContext("2d");
  x.drawImage(v, sx, sy, sw, sh, 0, 0, w, h);
  if (flashMode === "flash") setTorch(false);
  const fs = Math.max(16, Math.round(Math.min(w, h) / 30)), lh = Math.round(fs * 1.3), band = lh * lines.length + fs;
  x.fillStyle = "rgba(0,0,0,.6)"; x.fillRect(0, h - band, w, band);
  x.fillStyle = "#e4002b"; x.fillRect(0, h - band, Math.round(fs * .35), band);
  x.font = `600 ${fs}px Archivo, Arial, sans-serif`; x.textBaseline = "top";
  lines.forEach((t, i) => { x.fillStyle = i === 2 && !P ? "#ff6b6b" : "#fff"; x.fillText(t, fs, h - band + fs / 2 + i * lh, w - fs * 1.5); });
  let url = c.toDataURL("image/jpeg", CFG.jpegQuality);
  try {
    const z = { "0th": {}, Exif: {}, GPS: {} };
    z["0th"][piexif.ImageIFD.ImageDescription] = ascii(`${cur.dossier.name} | CR piquetage`);
    z["0th"][piexif.ImageIFD.Artist] = ascii(author()); z["0th"][piexif.ImageIFD.Software] = "CR Piquetage";
    z["0th"][piexif.ImageIFD.DateTime] = exifDT(d); z.Exif[piexif.ExifIFD.DateTimeOriginal] = exifDT(d); z.Exif[piexif.ExifIFD.DateTimeDigitized] = exifDT(d);
    if (P) {
      z.GPS[piexif.GPSIFD.GPSVersionID] = [2, 3, 0, 0];
      z.GPS[piexif.GPSIFD.GPSLatitudeRef] = P.lat >= 0 ? "N" : "S"; z.GPS[piexif.GPSIFD.GPSLatitude] = dms(P.lat);
      z.GPS[piexif.GPSIFD.GPSLongitudeRef] = P.lon >= 0 ? "E" : "W"; z.GPS[piexif.GPSIFD.GPSLongitude] = dms(P.lon);
      if (P.alt != null) { z.GPS[piexif.GPSIFD.GPSAltitudeRef] = P.alt < 0 ? 1 : 0; z.GPS[piexif.GPSIFD.GPSAltitude] = [Math.round(Math.abs(P.alt) * 100), 100]; }
      z.GPS[piexif.GPSIFD.GPSHPositioningError] = [Math.round(P.acc * 100), 100];
      const u = new Date(P.gpsAt || Date.now());
      z.GPS[piexif.GPSIFD.GPSDateStamp] = `${u.getUTCFullYear()}:${pad(u.getUTCMonth() + 1)}:${pad(u.getUTCDate())}`;
      z.GPS[piexif.GPSIFD.GPSTimeStamp] = [[u.getUTCHours(), 1], [u.getUTCMinutes(), 1], [u.getUTCSeconds(), 1]];
    }
    url = piexif.insert(piexif.dump(z), url);
  } catch (e) { console.warn("EXIF", e); }
  const blob = dataURLtoBlob(url);
  const t = document.createElement("canvas"), tk = 480 / Math.max(w, h); t.width = Math.round(w * tk); t.height = Math.round(h * tk);
  t.getContext("2d").drawImage(c, 0, 0, t.width, t.height);
  pending = { id: uid(), crId: cur.id, blob, thumb: t.toDataURL("image/jpeg", .7), takenAt: isoLocal(d), lat: P ? P.lat : null, lon: P ? P.lon : null, acc: P ? P.acc : null, alt: P ? P.alt : null, w, h, note: "" };
  $("#preview").src = URL.createObjectURL(blob); $("#preview").hidden = false;
  $("#cam-bot").style.display = "none"; $("#review").classList.add("on"); $("#r-note").value = "";
  if (!P) toast("Attention : photo sans position GPS", 3500);
}
async function keep(done) {
  if (!pending) return; pending.note = $("#r-note").value.trim(); await savePhoto(pending); await saveCur();
  shotsThisSession++; $("#cam-n").textContent = shotsThisSession; URL.revokeObjectURL($("#preview").src); pending = null;
  if (done) return closeCam();
  $("#preview").hidden = true; $("#review").classList.remove("on"); $("#cam-bot").style.display = "";
}
function retake() { pending = null; URL.revokeObjectURL($("#preview").src); $("#preview").hidden = true; $("#review").classList.remove("on"); $("#cam-bot").style.display = ""; }


/* ---------- photos importées depuis la galerie ---------- */
function exifInfo(dataUrl) {
  try {
    const e = piexif.load(dataUrl), x = e.Exif || {}, g = e.GPS || {};
    let date = null; const dt = x[piexif.ExifIFD.DateTimeOriginal] || (e["0th"] || {})[piexif.ImageIFD.DateTime];
    if (dt) { const m = String(dt).match(/(\d{4}):(\d{2}):(\d{2}) (\d{2}):(\d{2}):(\d{2})/); if (m) date = new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5], +m[6]); }
    const deg = r => r ? r[0][0] / r[0][1] + r[1][0] / r[1][1] / 60 + r[2][0] / r[2][1] / 3600 : null;
    let lat = deg(g[piexif.GPSIFD.GPSLatitude]), lon = deg(g[piexif.GPSIFD.GPSLongitude]);
    if (lat != null && g[piexif.GPSIFD.GPSLatitudeRef] === "S") lat = -lat;
    if (lon != null && g[piexif.GPSIFD.GPSLongitudeRef] === "W") lon = -lon;
    if (lat === 0 && lon === 0) lat = lon = null;
    return { date, lat, lon };
  } catch { return { date: null, lat: null, lon: null }; }
}
function dataURLtoBlob(u) {
  const i = u.indexOf(","), bin = atob(u.slice(i + 1)), a = new Uint8Array(bin.length);
  for (let k = 0; k < bin.length; k++) a[k] = bin.charCodeAt(k);
  return new Blob([a], { type: (u.slice(5, i).split(";")[0]) || "image/jpeg" });
}
async function decodeImage(f) {
  const u = URL.createObjectURL(f);
  try { const im = new Image(); im.decoding = "async"; im.src = u; if (im.decode) await im.decode(); else await new Promise((r, j) => { im.onload = r; im.onerror = j; }); return im; }
  catch (e) { try { return await createImageBitmap(f); } catch { throw new Error("format d'image non lu (" + (f.type || "inconnu") + ")"); } }
  finally { setTimeout(() => URL.revokeObjectURL(u), 60000); }
}
async function readExif(f) {
  try {
    const buf = new Uint8Array(await f.slice(0, 262144).arrayBuffer());
    if (buf[0] !== 0xFF || buf[1] !== 0xD8) return { date: null, lat: null, lon: null };
    let bin = ""; for (let k = 0; k < buf.length; k += 8192) bin += String.fromCharCode.apply(null, buf.subarray(k, k + 8192));
    return exifInfo(bin);
  } catch { return { date: null, lat: null, lon: null }; }
}
const fileToDataURL = f => new Promise((r, j) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.onerror = j; fr.readAsDataURL(f); });
function hereNow() { return new Promise(res => { if (!navigator.geolocation) return res(null);
  navigator.geolocation.getCurrentPosition(p => res({ lat: p.coords.latitude, lon: p.coords.longitude, acc: p.coords.accuracy, alt: p.coords.altitude }), () => res(null), { enableHighAccuracy: true, timeout: 15000, maximumAge: 60000 }); }); }
async function importFiles(files) {
  if (!files.length) return;
  toast(`Ajout de ${files.length} photo(s)…`, 6000);
  const here = await hereNow(); let n = 0, noGps = 0; const errs = [];
  for (const f of files) {
    try {
      const ex = await readExif(f);
      const bmp = await decodeImage(f);
      let w = bmp.naturalWidth || bmp.width, h = bmp.naturalHeight || bmp.height;
      if (!w || !h) throw new Error("image vide"); const k = Math.min(1, CFG.maxPhotoSide / Math.max(w, h)); w = Math.round(w * k); h = Math.round(h * k);
      const c = document.createElement("canvas"); c.width = w; c.height = h; const x = c.getContext("2d"); x.drawImage(bmp, 0, 0, w, h);
      const taken = ex.date || (f.lastModified ? new Date(f.lastModified) : new Date());
      const gps = ex.lat != null ? { lat: ex.lat, lon: ex.lon, acc: null, src: "photo" } : here ? { ...here, src: "ajout" } : null;
      if (!gps) noGps++;
      const lines = [cur.dossier.name,
        `${fmtDate(taken)}  ${fmtTime(taken)}  ${ex.date ? "(date de la photo)" : "(date du fichier)"}`,
        gps ? `GPS ${gps.lat.toFixed(6)}, ${gps.lon.toFixed(6)}${gps.acc ? `  ±${Math.round(gps.acc)} m` : ""}  ${gps.src === "photo" ? "(position de la photo)" : "(position à l'ajout)"}` : "GPS NON DISPONIBLE",
        `${author()} · photo importée de la galerie le ${fmtDT(new Date())}`];
      const fs = Math.max(16, Math.round(Math.min(w, h) / 30)), lh = Math.round(fs * 1.3), band = lh * lines.length + fs;
      x.fillStyle = "rgba(0,0,0,.6)"; x.fillRect(0, h - band, w, band); x.fillStyle = "#b86e00"; x.fillRect(0, h - band, Math.round(fs * .35), band);
      x.font = `600 ${fs}px Archivo, Arial, sans-serif`; x.textBaseline = "top";
      lines.forEach((t, i) => { x.fillStyle = i === 2 && !gps ? "#ff6b6b" : "#fff"; x.fillText(t, fs, h - band + fs / 2 + i * lh, w - fs * 1.5); });
      let out = c.toDataURL("image/jpeg", CFG.jpegQuality);
      try {
        const z = { "0th": {}, Exif: {}, GPS: {} };
        z["0th"][piexif.ImageIFD.ImageDescription] = ascii(`${cur.dossier.name} | CR piquetage | photo importee de la galerie`);
        z["0th"][piexif.ImageIFD.Artist] = ascii(author()); z["0th"][piexif.ImageIFD.Software] = "CR Piquetage (import galerie)";
        z.Exif[piexif.ExifIFD.DateTimeOriginal] = exifDT(taken); z["0th"][piexif.ImageIFD.DateTime] = exifDT(new Date());
        if (gps) { z.GPS[piexif.GPSIFD.GPSVersionID] = [2, 3, 0, 0]; z.GPS[piexif.GPSIFD.GPSLatitudeRef] = gps.lat >= 0 ? "N" : "S"; z.GPS[piexif.GPSIFD.GPSLatitude] = dms(gps.lat); z.GPS[piexif.GPSIFD.GPSLongitudeRef] = gps.lon >= 0 ? "E" : "W"; z.GPS[piexif.GPSIFD.GPSLongitude] = dms(gps.lon); }
        out = piexif.insert(piexif.dump(z), out);
      } catch (e) { console.warn(e); }
      const blob = dataURLtoBlob(out);
      const t = document.createElement("canvas"), tk = 480 / Math.max(w, h); t.width = Math.round(w * tk); t.height = Math.round(h * tk); t.getContext("2d").drawImage(c, 0, 0, t.width, t.height);
      const thumb = t.toDataURL("image/jpeg", .7); c.width = c.height = 0; t.width = t.height = 0; if (bmp.close) bmp.close();
      await savePhoto({ id: uid(), crId: cur.id, blob, thumb, takenAt: isoLocal(taken), lat: gps ? gps.lat : null, lon: gps ? gps.lon : null, acc: gps ? gps.acc : null, alt: gps && gps.alt != null ? gps.alt : null, w, h, note: "", source: "galerie", gpsSource: gps ? gps.src : null, dateSource: ex.date ? "exif" : "fichier", importedAt: isoLocal(new Date()) });
      n++;
    } catch (e) { console.warn("import", e); errs.push(`${f.name || "photo"} : ${e && e.message || e}`); }
  }
  await saveCur(); renderPhotos();
  if (errs.length) dialog(`<h3>${n} photo(s) ajoutée(s), ${errs.length} en échec</h3><p class="mut">Envoyez une capture de ce message au support :</p><p style="font-size:14px;overflow-wrap:anywhere">${errs.slice(0, 5).map(esc).join("<br>")}</p><p class="mut">${esc(navigator.userAgent)}</p><div class="acts"><button class="btn red" data-close>OK</button></div>`);
  else toast(`${n} photo(s) ajoutée(s)${noGps ? ` · ${noGps} sans position GPS` : ""}`, 4000);
}



/* ---------- zoom et flash de l'appareil photo ---------- */
let zoomCap = null, zoomVal = 1, digital = 1, torchCap = false, flashMode = "off", camReturn = "v-cr", zoomRaf = 0;
const vtrack = () => stream && stream.getVideoTracks()[0];
function camCaps() {
  const tr = vtrack(); let caps = {};
  try { caps = tr && tr.getCapabilities ? tr.getCapabilities() : {}; } catch {}
  zoomCap = caps.zoom && caps.zoom.max > caps.zoom.min ? { min: caps.zoom.min, max: Math.min(caps.zoom.max, 10) } : null;
  torchCap = !!caps.torch;
  try { zoomVal = zoomCap ? (tr.getSettings().zoom || zoomCap.min) : 1; } catch { zoomVal = 1; }
  digital = 1; $("#video").style.transform = ""; flashMode = "off"; updCamUi();
}
const zMin = () => zoomCap ? zoomCap.min : 1, zMax = () => zoomCap ? zoomCap.max : 4, zNow = () => zoomCap ? zoomVal : digital;
function setZoom(z) {
  z = Math.max(zMin(), Math.min(zMax(), z));
  if (zoomCap) { zoomVal = z; cancelAnimationFrame(zoomRaf); zoomRaf = requestAnimationFrame(() => { const tr = vtrack(); tr && tr.applyConstraints({ advanced: [{ zoom: z }] }).catch(() => {}); }); }
  else { digital = z; $("#video").style.transform = z > 1.01 ? `scale(${z})` : ""; }
  updCamUi();
}
async function setTorch(on) { const tr = vtrack(); if (!tr || !torchCap) return; try { await tr.applyConstraints({ advanced: [{ torch: on }] }); } catch {} }
function updCamUi() {
  $("#zlab").textContent = "×" + zNow().toFixed(1).replace(".0", "");
  document.querySelectorAll("#zchips [data-z]").forEach(b => b.classList.toggle("on", Math.abs(+b.dataset.z - zNow()) < 0.05));
  const f = $("#b-flash"); f.textContent = { off: "⚡ Flash : non", flash: "⚡ Flash : auto", on: "🔦 Lampe" }[flashMode]; f.classList.toggle("on", flashMode !== "off");
  $("#b-camplan").hidden = !viewerDoc;
}
async function cycleFlash() {
  if (!torchCap) return toast(/iPhone|iPad/.test(navigator.userAgent) ? "Sur iPhone, Safari ne permet pas d'utiliser le flash dans une appli web. Utilisez l'appareil photo de l'iPhone puis « Depuis la galerie »." : "Ce téléphone ne donne pas accès au flash à cette caméra.", 5000);
  flashMode = { off: "flash", flash: "on", on: "off" }[flashMode];
  await setTorch(flashMode === "on"); updCamUi();
}
let pinch0 = null;
function pinchStart(e) { if (e.touches.length === 2) { const [a, b] = e.touches; pinch0 = { d: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY), z: zNow() }; } }
function pinchMove(e) { if (pinch0 && e.touches.length === 2) { e.preventDefault(); const [a, b] = e.touches; setZoom(pinch0.z * Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY) / pinch0.d); } }
function pinchEnd(e) { if (e.touches.length < 2) pinch0 = null; }

/* ---------- visionneuse de plans dans l'appli ---------- */
let viewerDoc = null, pdfLib = null, vwT = 0;
const PDFJS = "https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/legacy/build/";
async function loadPdfJs() {
  if (pdfLib) return pdfLib;
  await new Promise((r, j) => { const s = document.createElement("script"); s.src = PDFJS + "pdf.min.js"; s.onload = r; s.onerror = () => j(new Error("lecteur PDF non chargé (réseau ?)")); document.head.appendChild(s); });
  const w = await (await fetch(PDFJS + "pdf.worker.min.js")).text();
  window.pdfjsLib.GlobalWorkerOptions.workerPort = new Worker(URL.createObjectURL(new Blob([w], { type: "text/javascript" })));
  return pdfLib = window.pdfjsLib;
}
const isPdf = n => /\.pdf$/i.test(n), isImg = n => /\.(jpe?g|png|gif|webp|heic|bmp)$/i.test(n);
async function openViewer(item) {
  if (viewerDoc && viewerDoc.id === item.id) return showViewer();
  if (!isPdf(item.name) && !isImg(item.name)) {
    return dialog(`<h3>${esc(item.name)}</h3><p>Ce type de fichier ne s'affiche pas dans l'appli. Il s'ouvre dans une autre application du téléphone (Word, Mail…).</p><div class="acts">${item.dl ? `<a class="btn red" href="${esc(item.dl)}" target="_blank" rel="noopener">Ouvrir</a>` : ""}${item.web ? `<a class="btn ghost" href="${esc(item.web)}" target="_blank" rel="noopener">Ouvrir dans SharePoint</a>` : ""}<button class="btn ghost" data-close>Fermer</button></div>`);
  }
  if (viewerDoc && viewerDoc.url) URL.revokeObjectURL(viewerDoc.url);
  viewerDoc = { ...item, zoom: 1, sx: 0, sy: 0 };
  $("#vw-title").textContent = item.name; $("#vw-ext").href = item.dl || item.web || "#";
  $("#vw-box").innerHTML = `<p class="vw-msg">Chargement de « ${esc(item.name)} »…</p>`;
  showViewer();
  try {
    const r = await fetch(item.dl); if (!r.ok) throw new Error("téléchargement impossible (" + r.status + ")");
    const buf = await r.arrayBuffer();
    if (isImg(item.name)) {
      viewerDoc.url = URL.createObjectURL(new Blob([buf]));
      $("#vw-box").innerHTML = `<div class="vw-pg"><img id="vw-img" src="${viewerDoc.url}" alt=""></div>`; viewerDoc.kind = "img";
    } else {
      const lib = await loadPdfJs(); viewerDoc.kind = "pdf";
      viewerDoc.pdf = await lib.getDocument({ data: buf }).promise;
      const n = Math.min(viewerDoc.pdf.numPages, 40);
      $("#vw-box").innerHTML = Array.from({ length: n }, (_, i) => `<div class="vw-pg" data-pg="${i + 1}"><canvas></canvas></div>`).join("") + (viewerDoc.pdf.numPages > n ? `<p class="vw-msg">Seules les ${n} premières pages sont affichées.</p>` : "");
      await renderPdf();
    }
    applyZoomCss();
  } catch (e) { $("#vw-box").innerHTML = `<p class="vw-msg">Impossible d'afficher le fichier : ${esc(e.message)}<br><a href="${esc(item.dl || item.web || "#")}" target="_blank" rel="noopener">L'ouvrir dans une autre appli</a></p>`; }
}
async function renderPdf() {
  const doc = viewerDoc; if (!doc || doc.kind !== "pdf") return;
  const boxW = $("#vw-box").clientWidth - 16, dpr = Math.min(window.devicePixelRatio || 1, 2);
  for (const el of document.querySelectorAll("#vw-box [data-pg]")) {
    if (viewerDoc !== doc) return;
    const page = await doc.pdf.getPage(+el.dataset.pg), v1 = page.getViewport({ scale: 1 });
    let sc = boxW / v1.width * doc.zoom * dpr; const maxArea = 14e6;
    if (v1.width * v1.height * sc * sc > maxArea) sc = Math.sqrt(maxArea / (v1.width * v1.height));
    const vp = page.getViewport({ scale: sc }), cv = document.createElement("canvas");
    cv.width = Math.floor(vp.width); cv.height = Math.floor(vp.height);
    el.style.aspectRatio = `${v1.width} / ${v1.height}`;
    await page.render({ canvasContext: cv.getContext("2d"), viewport: vp }).promise;
    const old = el.querySelector("canvas"); el.replaceChild(cv, old); old.width = old.height = 0;
  }
}
function applyZoomCss() {
  const boxW = $("#vw-box").clientWidth - 16, z = viewerDoc ? viewerDoc.zoom : 1;
  document.querySelectorAll("#vw-box .vw-pg").forEach(el => el.style.width = Math.round(boxW * z) + "px");
  $("#vw-z").textContent = Math.round(z * 100) + " %";
}
function setViewZoom(z, cx, cy) {
  if (!viewerDoc) return; const box = $("#vw-box"), old = viewerDoc.zoom; z = Math.max(1, Math.min(8, z)); if (Math.abs(z - old) < 0.001) return;
  const px = (box.scrollLeft + (cx ?? box.clientWidth / 2)) / old, py = (box.scrollTop + (cy ?? box.clientHeight / 2)) / old;
  viewerDoc.zoom = z; applyZoomCss();
  box.scrollLeft = px * z - (cx ?? box.clientWidth / 2); box.scrollTop = py * z - (cy ?? box.clientHeight / 2);
  clearTimeout(vwT); vwT = setTimeout(renderPdf, 350);
}
function showViewer() {
  view("v-view", true);
  if (viewerDoc) requestAnimationFrame(() => { const b = $("#vw-box"); b.scrollLeft = viewerDoc.sx; b.scrollTop = viewerDoc.sy; });
}
function leaveViewer() { if (viewerDoc) { const b = $("#vw-box"); viewerDoc.sx = b.scrollLeft; viewerDoc.sy = b.scrollTop; } }
let vPinch = null, lastTap = 0;

/* ---------- vidéos importées depuis la galerie ---------- */
const isVid = p => p.kind === "video";
const MAX_VIDEO = 300 * 1048576;
const fmtDur = s => s && isFinite(s) ? `${Math.floor(s / 60)} min ${pad(Math.round(s % 60))} s` : "";
function videoPoster(blob) {
  return withTimeout(new Promise((res, rej) => {
    const v = document.createElement("video"), u = URL.createObjectURL(blob);
    v.muted = true; v.playsInline = true; v.setAttribute("playsinline", ""); v.preload = "auto"; v.src = u;
    v.onloadedmetadata = () => { try { v.currentTime = Math.min(0.5, (v.duration || 1) / 2); } catch {} };
    v.onseeked = () => {
      try {
        const k = 480 / Math.max(v.videoWidth || 480, v.videoHeight || 270), c = document.createElement("canvas");
        c.width = Math.round((v.videoWidth || 480) * k); c.height = Math.round((v.videoHeight || 270) * k);
        c.getContext("2d").drawImage(v, 0, 0, c.width, c.height);
        res({ thumb: c.toDataURL("image/jpeg", .7), duration: v.duration, w: v.videoWidth, h: v.videoHeight });
      } catch (e) { res({ thumb: null, duration: v.duration }); }
      URL.revokeObjectURL(u);
    };
    v.onerror = () => { URL.revokeObjectURL(u); rej(new Error("vidéo illisible")); };
    v.load();
  }), 10000, "aperçu").catch(() => ({ thumb: null, duration: null }));
}
async function importVideos(files) {
  if (!files.length) return;
  toast(`Ajout de ${files.length} vidéo(s)…`, 8000);
  const here = await hereNow(); let n = 0; const errs = [];
  for (const f of files) {
    try {
      if (f.size > MAX_VIDEO) throw new Error(`trop lourde (${fmtSize(f.size)}, maximum ${fmtSize(MAX_VIDEO)}) : raccourcissez-la`);
      const meta = await videoPoster(f);
      const data = await f.arrayBuffer();
      const taken = f.lastModified ? new Date(f.lastModified) : new Date();
      const ext = (String(f.name).match(/\.([a-z0-9]{2,4})$/i) || [, /quicktime/.test(f.type) ? "mov" : "mp4"])[1].toLowerCase();
      await put("photos", { id: uid(), crId: cur.id, kind: "video", data, type: f.type || "video/mp4", ext, size: f.size, name: f.name || "video",
        thumb: meta.thumb, duration: meta.duration, takenAt: isoLocal(taken), dateSource: "fichier",
        lat: here ? here.lat : null, lon: here ? here.lon : null, acc: here ? here.acc : null, alt: here && here.alt != null ? here.alt : null,
        gpsSource: here ? "ajout" : null, source: "galerie", note: "", importedAt: isoLocal(new Date()) });
      n++;
    } catch (e) { errs.push(`${f.name || "vidéo"} : ${e && e.message || e}`); }
  }
  await saveCur(); renderPhotos();
  if (errs.length) dialog(`<h3>${n} vidéo(s) ajoutée(s), ${errs.length} en échec</h3><p style="font-size:14px;overflow-wrap:anywhere">${errs.slice(0, 5).map(esc).join("<br>")}</p><div class="acts"><button class="btn red" data-close>OK</button></div>`);
  else toast(`${n} vidéo(s) ajoutée(s)${here ? "" : " · sans position GPS"}`, 4000);
}

/* ---------- PDF du compte rendu ---------- */
const loadImg = src => new Promise((r, j) => { const i = new Image(); i.onload = () => r(i); i.onerror = j; i.src = src; });
async function buildPDF(cr, ps, vs = [], vNames = []) {
  const { jsPDF } = window.jspdf; const doc = new jsPDF({ unit: "mm", format: "a4" }); const W = 210, M = 14; let y = 0;
  const head = () => { doc.setFillColor(228, 0, 43); doc.rect(0, 0, W, 4, "F"); y = 16; };
  const txt = (s, size = 10, bold = false, color = [14, 14, 14]) => { doc.setFont("helvetica", bold ? "bold" : "normal"); doc.setFontSize(size); doc.setTextColor(...color); const ls = doc.splitTextToSize(String(s || "—"), W - 2 * M); ls.forEach(l => { if (y > 282) { doc.addPage(); head(); } doc.text(l, M, y); y += size * .45; }); y += 1.5; };
  head();
  txt("COMPTE RENDU DE PIQUETAGE", 9, true, [228, 0, 43]); y += 3; txt(cr.dossier.name, 18, true); y += 1;
  txt(`Piqueteur : ${cr.author}     Début : ${fmtDT(new Date(cr.createdAt))}     Envoi : ${fmtDT(new Date())}`, 9, false, [90, 90, 90]);
  txt(`Photos : ${ps.length}${vs.length ? `     Vidéos : ${vs.length}` : ""}`, 9, false, [90, 90, 90]); y += 3;
  if (cr.itv) { const v = cr.itv; txt("Intervention", 12, true); txt([`Rendez-vous : ${v.rdv}${v.date ? " le " + dayLabel(v.date) : ""}${v.code ? "   ·   " + v.code : ""}`, (v.suivi || v.piqueteur) && `Suivi du dossier : ${v.suivi || v.piqueteur}`, `Adresse : ${v.adresse}${v.lat != null ? ` (${v.lat}, ${v.lon})` : ""}`, v.client && `Client (planning) : ${fmtTel(v.client)}`, v.commentaire && `Consigne : ${v.commentaire}`].filter(Boolean).join("\n"), 10); y += 3; }
  txt("Commentaire détaillé", 12, true); txt(cr.comment || "Aucun commentaire.", 10); y += 3;
  txt("Contact client", 12, true);
  const c = cr.contact;
  txt(c.ok ? [c.nom && `Nom : ${c.nom}${c.qual ? " (" + c.qual + ")" : ""}`, c.tel && `Téléphone : ${c.tel}`, c.mail && `E-mail : ${c.mail}`, c.note && `Remarque : ${c.note}`].filter(Boolean).join("\n") || "Récupéré (détails non saisis)" : "Contact client non récupéré.", 10);
  if (vs.length) {
    y += 3; txt("Vidéos (fichiers à part dans le même dossier SharePoint)", 12, true);
    vs.forEach((v, i) => { txt(`Vidéo ${i + 1} · ${vNames[i] || v.name} · ${fmtDT(new Date(v.takenAt))} · ${fmtDur(v.duration)} · ${fmtSize(v.size)} · ${v.lat != null ? `GPS à l'ajout ${v.lat.toFixed(6)}, ${v.lon.toFixed(6)}` : "GPS non disponible"}`, 9, true); if (v.note) txt(v.note, 10); });
  }
  for (let i = 0; i < ps.length; i++) {
    const p = ps[i];
    if (i % 2 === 0) { doc.addPage(); head(); }
    const url = await withTimeout(new Promise((r, j) => { const f = new FileReader(); f.onload = () => r(f.result); f.onerror = () => j(new Error(`Photo ${i + 1} illisible : supprimez-la et ajoutez-la de nouveau`)); f.readAsDataURL(p.blob); }), 20000, `Photo ${i + 1} illisible : supprimez-la et ajoutez-la de nouveau`);
    const img = await loadImg(url); const cv = document.createElement("canvas"), k = Math.min(1, 1400 / Math.max(img.width, img.height));
    cv.width = Math.round(img.width * k); cv.height = Math.round(img.height * k); cv.getContext("2d").drawImage(img, 0, 0, cv.width, cv.height);
    const bw = W - 2 * M, bh = 100, r = Math.min(bw / cv.width, bh / cv.height), iw = cv.width * r, ih = cv.height * r;
    doc.addImage(cv.toDataURL("image/jpeg", .8), "JPEG", M + (bw - iw) / 2, y, iw, ih); y += ih + 5;
    txt(`Photo ${i + 1} · ${fmtDT(new Date(p.takenAt))} · ${p.lat != null ? `${p.lat.toFixed(6)}, ${p.lon.toFixed(6)}${p.acc ? ` (±${Math.round(p.acc)} m)` : ""}` : "GPS non disponible"}${p.source === "galerie" ? ` · importée de la galerie (${p.gpsSource === "photo" ? "GPS de la photo" : p.gpsSource === "ajout" ? "GPS au moment de l'ajout" : "sans GPS"})` : " · prise dans l'appli"}`, 9, true);
    if (p.note) txt(p.note, 10); y += 4;
  }
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) { doc.setPage(i); doc.setFontSize(8); doc.setTextColor(120); doc.text(`${cr.dossier.name} — page ${i}/${n}`, M, 292); }
  return doc.output("blob");
}


/* ---------- documents du dossier SharePoint ---------- */
let docStack = [];
const fmtSize = b => b == null ? "" : b < 1024 ? b + " o" : b < 1048576 ? Math.round(b / 1024) + " Ko" : (b / 1048576).toFixed(1) + " Mo";
const extOf = n => { const m = String(n).match(/\.([a-z0-9]{1,5})$/i); return m ? m[1].toUpperCase() : "FICHIER"; };
async function openDocs() {
  if (DEMO()) return toast("Mode démo : pas d'accès aux documents SharePoint");
  if (!account) return login();
  if (!navigator.onLine) return toast("Pas de réseau : les documents ne sont pas disponibles hors ligne", 3500);
  view("v-docs"); $("#docs-path").textContent = cur.dossier.name; $("#docs").innerHTML = `<li class="empty">Recherche du dossier…</li>`;
  try { await resolveDossier(cur, false); } catch (e) { $("#docs").innerHTML = `<li class="empty">${esc(e.message)}</li>`; return; }
  if (!cur.dossier.id) { $("#docs").innerHTML = `<li class="empty">Le dossier « ${esc(cur.dossier.name)} » n'existe pas encore dans SharePoint. Il sera créé dans « ${esc(rootFor(cur.dossier.name))} » au premier envoi de CR.</li>`; return; }
  await put("crs", cur);
  docStack = [{ id: cur.dossier.id, name: cur.dossier.name, driveId: cur.dossier.driveId || null }];
  listDocs();
}
async function listDocs() {
  const top = docStack[docStack.length - 1], D = top.driveId || await drive();
  $("#docs-path").innerHTML = docStack.map((x, i) => i < docStack.length - 1 ? `<button class="crumb" data-up="${i}">${esc(x.name)}</button>` : `<b>${esc(x.name)}</b>`).join(" / ");
  $("#docs").innerHTML = `<li class="empty">Chargement…</li>`;
  try {
    let url = `/drives/${D}/items/${top.id}/children?$top=200&$expand=thumbnails`, items = [];
    while (url) { const r = await graph(url); items.push(...r.value); url = r["@odata.nextLink"]; }
    items.sort((a, b) => (!!b.folder - !!a.folder) || a.name.localeCompare(b.name, "fr", { numeric: true }));
    $("#docs").innerHTML = items.length ? items.map(x => {
      const th = x.thumbnails && x.thumbnails[0] && x.thumbnails[0].small && x.thumbnails[0].small.url;
      const meta = `${x.lastModifiedDateTime ? fmtDate(new Date(x.lastModifiedDateTime)) : ""}${x.folder ? ` · ${x.folder.childCount} élément(s)` : x.size != null ? " · " + fmtSize(x.size) : ""}`;
      if (x.folder) return `<li class="doc" data-folder="${esc(x.id)}" data-name="${esc(x.name)}"><span class="ic fold"></span><span class="n">${esc(x.name)}<br><span class="mut">${esc(meta)}</span></span><span class="d">›</span></li>`;
      const dl = x["@microsoft.graph.downloadUrl"];
      return `<li class="doc file">${th ? `<img class="ic" src="${esc(th)}" alt="">` : `<span class="ic">${esc(extOf(x.name))}</span>`}<span class="n">${esc(x.name)}<br><span class="mut">${esc(meta)}</span></span>
        <span class="da">${dl ? `<button class="btn ghost" data-open="${esc(x.id)}" data-name="${esc(x.name)}" data-dl="${esc(dl)}" data-web="${esc(x.webUrl || "")}">Ouvrir</button>` : ""}${x.webUrl ? `<a class="lk" href="${esc(x.webUrl)}" target="_blank" rel="noopener">SharePoint</a>` : ""}</span></li>`;
    }).join("") : `<li class="empty">Ce dossier est vide.</li>`;
  } catch (e) { $("#docs").innerHTML = `<li class="empty">Impossible de lire le dossier : ${esc(e.message)}</li>`; }
}

/* ---------- envoi au dossier SharePoint ---------- */
let sending = false;
function check(cr, ps, vs = []) {
  const e = [];
  if (!ps.length && !vs.length) e.push("Ajoutez au moins une photo.");
  if (!cr.comment.trim()) e.push("Le commentaire détaillé est vide.");
  if (cr.contact.ok && !cr.contact.nom.trim() && !cr.contact.tel.trim()) e.push("Contact coché : indiquez au moins un nom ou un téléphone.");
  return e;
}
async function resolveDossier(cr, create = true) {
  if (cr.dossier.id) return;
  const link = cr.dossier.link || (cr.itv && cr.itv.dossierUrl);
  if (link && /sharepoint\.com|onedrive|1drv\.ms/i.test(link)) {
    try {
      const enc = "u!" + btoa(unescape(encodeURIComponent(link))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
      const x = await graph(`/shares/${enc}/driveItem?$select=id,name,folder,parentReference,webUrl`);
      cr.dossier.id = x.folder ? x.id : x.parentReference.id; cr.dossier.driveId = x.parentReference.driveId; cr.dossier.webUrl = x.webUrl; return;
    } catch (e) { console.warn("lien dossier", e); }
  }
  const ref = (cr.itv && cr.itv.ref) || cr.dossier.name;
  const hit = l => l.find(d => sameDossier(d.name, ref));
  let f = hit(dossiers);
  if (!f) { try { dossiers = await listDossiers(); await put("kv", { at: Date.now(), list: dossiers }, "dossiers"); } catch {} f = hit(dossiers); }
  if (f) { cr.dossier.id = f.id; cr.dossier.root = f.root; cr.dossier.folderName = f.name; cr.dossier.webUrl = cr.dossier.webUrl || f.webUrl; return; }
  if (!create) return;
  const where = rootFor(ref), D = await drive(), root = await graph(`/drives/${D}/root:/${encPath(where)}`);
  const nf = await childFolder(root.id, safeName(cr.dossier.name), "fail", D);
  cr.dossier.id = nf.id; cr.dossier.root = where; cr.dossier.folderName = nf.name; cr.dossier.created = true;
}
async function sendCR(cr, prog) {
  const ev = (await photosOf(cr.id)).sort((a, b) => a.takenAt.localeCompare(b.takenAt));
  const ps = ev.filter(p => !isVid(p)), vs = ev.filter(isVid);
  const ref = safeName(cr.dossier.name.split("·")[0]), d0 = new Date(cr.createdAt), base = `${ref}_${stamp(d0)}`;
  const steps = ps.length + vs.length + 3; let done = 0; const say = t => prog && prog(done / steps, t); const step = t => { done++; say(t); };
  if (DEMO()) { const pdf = await buildPDF(cr, ps, vs);
    for (const p of ev) { await sleep(250); step(); }
    cr.lastPdf = pdf; step(); step();
    cr.status = "envoye"; cr.sentAt = Date.now(); cr.remote = { demo: true }; await put("crs", cr); return pdf;
  }
  if (!cr.remote) {
    say("Recherche du dossier dans SharePoint…");
    await resolveDossier(cr); const D = cr.dossier.driveId || await drive();
    const sub = await childFolder(cr.dossier.id, CFG.crSubfolder, "fail", D);
    const f = await childFolder(sub.id, `${d0.getFullYear()}-${pad(d0.getMonth() + 1)}-${pad(d0.getDate())} ${pad(d0.getHours())}h${pad(d0.getMinutes())} - ${safeName(cr.author)}`, "rename", D);
    cr.remote = { id: f.id, webUrl: f.webUrl, driveId: D }; await put("crs", cr);
  }
  for (let i = 0; i < ps.length; i++) {
    const p = ps[i]; say(`Envoi de la photo ${i + 1} sur ${ps.length}…`);
    if (!cr.uploaded[p.id]) { const r = await uploadFile(cr.remote.id, `${ref}_P${pad(i + 1)}_${stamp(new Date(p.takenAt))}.jpg`, p.blob, null, cr.remote.driveId); cr.uploaded[p.id] = r && r.id; await put("crs", cr); }
    step();
  }
  const vNames = vs.map((v, i) => `${ref}_V${pad(i + 1)}_${stamp(new Date(v.takenAt))}.${v.ext || "mp4"}`);
  for (let i = 0; i < vs.length; i++) {
    const v = vs[i], lab = `Envoi de la vidéo ${i + 1} sur ${vs.length}`; say(lab + "…");
    if (!cr.uploaded[v.id]) { const r = await uploadFile(cr.remote.id, vNames[i], v.blob, f => say(`${lab} : ${Math.round(f * 100)} %`), cr.remote.driveId); cr.uploaded[v.id] = r && r.id; await put("crs", cr); }
    step();
  }
  say("Création du PDF…");
  const pdf = await buildPDF(cr, ps, vs, vNames); step("Envoi du PDF…");
  const data = { dossier: cr.dossier.name, intervention: cr.itv, piqueteur: cr.author, debut: cr.createdAt, envoi: isoLocal(new Date()), commentaire: cr.comment, contact_client: cr.contact,
    photos: ps.map((p, i) => ({ numero: i + 1, fichier: `${ref}_P${pad(i + 1)}_${stamp(new Date(p.takenAt))}.jpg`, horodatage: p.takenAt, latitude: p.lat, longitude: p.lon, precision_m: p.acc, altitude_m: p.alt, note: p.note, source: p.source || "appli", source_gps: p.gpsSource || (p.lat != null ? "appli" : null), source_date: p.dateSource || "appli" })),
    videos: vs.map((v, i) => ({ numero: i + 1, fichier: vNames[i], nom_origine: v.name, date_fichier: v.takenAt, duree_s: v.duration ? Math.round(v.duration) : null, taille_octets: v.size, latitude: v.lat, longitude: v.lon, source_gps: v.gpsSource, note: v.note })) };
  await uploadFile(cr.remote.id, `CR_${base}.json`, new Blob([JSON.stringify(data, null, 2)], { type: "application/json" }), null, cr.remote.driveId);
  await uploadFile(cr.remote.id, `CR_${base}.pdf`, pdf, null, cr.remote.driveId); step("Terminé");
  cr.status = "envoye"; cr.sentAt = Date.now(); cr.error = null; await put("crs", cr);
  return pdf;
}
async function sendFlow() {
  await saveCur();
  const all_ = await photosOf(cur.id), ps = all_.filter(p => !isVid(p)), errs = check(cur, ps, all_.filter(isVid));
  if (errs.length) return dialog(`<h3>Avant d'envoyer</h3>${errs.map(e => `<p>• ${esc(e)}</p>`).join("")}<div class="acts"><button class="btn red" data-close>Compléter</button>${ps.length ? `<button class="btn ghost" data-force>Envoyer quand même</button>` : ""}</div>`, a => a === "force" && doSend());
  doSend();
}
async function doSend() {
  if (!navigator.onLine && !DEMO()) { cur.status = "a_envoyer"; await put("crs", cur); toast("Pas de réseau : le CR partira automatiquement dès le retour du réseau.", 4000); return showCR(); }
  if (!account && !DEMO()) { cur.status = "a_envoyer"; await put("crs", cur); return login(); }
  dialog(`<h3>Envoi en cours…</h3><p class="mut">Gardez l'appli ouverte.</p><div class="prog"><i id="pg"></i></div><p id="pg-t" class="mut" style="margin-top:8px">Préparation…</p>`);
  sending = true;
  try {
    const pdf = await sendCR(cur, (f, t) => { const g = $("#pg"); if (g) g.style.width = Math.max(4, Math.round(f * 100)) + "%"; if (t && $("#pg-t")) $("#pg-t").textContent = t; });
    const u = URL.createObjectURL(pdf);
    dialog(`<h3>CR envoyé ✓</h3><p>${DEMO() ? "Mode démo : rien n'a été envoyé à SharePoint, mais le PDF est généré." : `Photos, PDF et données sont dans <b>${esc(cur.dossier.name)} / ${esc(CFG.crSubfolder)}</b>.`}</p><div class="acts"><a class="btn red" href="${u}" download="CR_${esc(safeName(cur.dossier.name))}.pdf" target="_blank">Voir le PDF</a>${cur.remote && cur.remote.webUrl ? `<a class="btn ghost" href="${esc(cur.remote.webUrl)}" target="_blank" rel="noopener">Ouvrir dans SharePoint</a>` : ""}<button class="btn ghost" data-close>Fermer</button></div>`);
  } catch (e) {
    cur.status = "erreur"; cur.error = e.message; await put("crs", cur);
    dialog(`<h3>Envoi échoué</h3><p>${esc(e.message)}</p><p class="mut">Le CR et les photos restent sur le téléphone. Vous pourrez le renvoyer depuis l'accueil.</p><div class="acts"><button class="btn red" data-close>OK</button></div>`);
  }
  sending = false; showCR();
}
async function sendQueue() {
  if (sending || !navigator.onLine || (!account && !DEMO())) return;
  const q = (await all("crs")).filter(c => c.status === "a_envoyer" || c.status === "erreur"); if (!q.length) return;
  sending = true; let ok = 0;
  for (const c of q) { try { await sendCR(c); ok++; } catch (e) { c.status = "erreur"; c.error = e.message; await put("crs", c); } }
  sending = false; if (ok) toast(`${ok} CR envoyé${ok > 1 ? "s" : ""} dans SharePoint`); renderHome();
}

/* ---------- fenêtres ---------- */
let dlgCb = null;
function dialog(html, cb) { dlgCb = cb || null; $("#dlg-card").innerHTML = html; $("#dlg").classList.add("on"); }
function closeDlg() { $("#dlg").classList.remove("on"); }
$("#dlg").addEventListener("click", e => {
  if (e.target.id === "dlg" && !sending) return closeDlg();
  const b = e.target.closest("[data-close],[data-force],[data-act]"); if (!b) return;
  const a = b.dataset.act || (b.hasAttribute("data-force") ? "force" : "close");
  closeDlg(); dlgCb && dlgCb(a, b);
});

/* ---------- navigation ---------- */
function view(id, keepScroll) {
  document.querySelectorAll(".view").forEach(v => v.classList.toggle("on", v.id === id));
  if (!keepScroll) scrollTo(0, 0);
  if (id === "v-home") renderHome();
}

/* ---------- réglages ---------- */
const FIELDS = [["tenantId", "ID du locataire (tenant)"], ["clientId", "ID d'application (client)"], ["spHost", "Hôte SharePoint"], ["sitePath", "Chemin du site"], ["library", "Bibliothèque"], ["rootFolders", "Dossiers des chantiers (séparés par ;)"], ["crSubfolder", "Sous-dossier des CR"]];
async function showSettings() {
  view("v-set");
  $("#set-form").innerHTML = FIELDS.map(([k, l]) => `<label for="s-${k}">${l}</label><input id="s-${k}" value="${esc(CFG[k])}" autocomplete="off" autocapitalize="off" spellcheck="false">`).join("");
  const ps = await all("photos"), sz = ps.reduce((s, p) => s + (p.data ? p.data.byteLength : p.blob ? p.blob.size : 0), 0);
  $("#storage").textContent = `${ps.length} photo(s) sur le téléphone, ${(sz / 1048576).toFixed(1)} Mo.`;
  $("#set-msg").textContent = DEMO() ? "Mode démo actif (ID d'application vide)." : "";
}

/* ---------- événements ---------- */
$("#b-settings").onclick = showSettings;
{ const T = { auto: ["◐", "automatique (comme le téléphone)"], light: ["☀", "clair"], dark: ["🌙", "sombre"] };
  let th = "auto"; try { th = localStorage.getItem("crp.theme") || "auto"; } catch {}
  const applyTheme = (say) => { const r = document.documentElement; if (th === "auto") delete r.dataset.theme; else r.dataset.theme = th;
    const b = $("#b-theme"); b.textContent = T[th][0]; b.setAttribute("aria-label", "Mode d'affichage : " + T[th][1]); if (say) toast("Mode " + T[th][1]); };
  applyTheme(false);
  $("#b-theme").onclick = () => { th = { auto: "light", light: "dark", dark: "auto" }[th]; try { localStorage.setItem("crp.theme", th); } catch {} applyTheme(true); }; }
$("#b-setback").onclick = () => view("v-home");
$("#b-login").onclick = login;
$("#b-logout").onclick = () => { if (pca && account) pca.logoutRedirect({ account }); };
$("#b-setsave").onclick = () => { const o = {}; FIELDS.forEach(([k]) => o[k] = $("#s-" + k).value.trim()); try { localStorage.setItem("crp.cfg", JSON.stringify(o)); } catch {} del("kv", "drive"); del("kv", "dossiers"); location.reload(); };
$("#b-setreset").onclick = () => { try { localStorage.removeItem("crp.cfg"); } catch {} del("kv", "drive"); del("kv", "dossiers"); location.reload(); };
$("#b-test").onclick = async () => { const m = $("#set-msg"); if (DEMO()) return m.textContent = "Mode démo : renseignez d'abord l'ID d'application."; m.textContent = "Test…"; try { driveId = null; await del("kv", "drive"); await drive(); const l = await listDossiers(); const per = {}; l.forEach(d => per[d.root] = (per[d.root] || 0) + 1); m.textContent = `Connexion OK : ${l.length} dossier(s) — ` + Object.entries(per).map(([k, v]) => `${k} : ${v}`).join(", "); } catch (e) { m.textContent = "Échec : " + e.message; } };
$("#b-purge").onclick = () => dialog(`<h3>Supprimer les CR envoyés ?</h3><p>Les CR marqués « Envoyé » et leurs photos seront effacés de ce téléphone. Ils restent dans SharePoint.</p><div class="acts"><button class="btn red" data-act="ok">Supprimer du téléphone</button><button class="btn ghost" data-close>Annuler</button></div>`, async a => {
  if (a !== "ok") return; for (const c of (await all("crs")).filter(c => c.status === "envoye")) { for (const p of await photosOf(c.id)) await del("photos", p.id); await del("crs", c.id); } showSettings(); toast("Nettoyé"); });
$("#q").addEventListener("input", renderDossiers);
$("#b-refresh").onclick = () => DEMO() ? toast("Mode démo") : (account ? loadDossiers(true).then(() => toast("Liste à jour")) : login());
$("#dossiers").addEventListener("click", e => { const li = e.target.closest("[data-d]"); if (li) openDossier(dossiers.find(d => d.id === li.dataset.d)); });
const openCrLi = async e => { const li = e.target.closest("[data-cr]"); if (!li) return; cur = await get("crs", li.dataset.cr); showCR(); };
$("#pending").addEventListener("click", openCrLi);
$("#b-sendall").onclick = sendQueue;
$("#day-chips").addEventListener("click", e => { const b = e.target.closest("[data-day]"); if (b) { dayShown = b.dataset.day; renderDay(); } });
$("#itv").addEventListener("click", e => { const b = e.target.closest("[data-itv]"); if (b) openIntervention(b.dataset.itv); });
$("#b-planref").onclick = () => DEMO() ? toast("Mode démo : planning d'exemple") : (account ? loadPlannings(true) : login());
$("#b-paste").onclick = () => dialog(`<h3>Coller le planning</h3><p class="mut">Ouvrez le mail « Planning des interventions », sélectionnez tout son contenu, copiez-le, puis collez-le ici.</p><div id="paste" contenteditable="true" style="min-height:140px;max-height:40dvh;overflow:auto;border:1.5px solid var(--line);border-radius:6px;padding:10px;font-size:14px"></div><div class="acts"><button class="btn red" data-act="ok">Importer</button><button class="btn ghost" data-close>Annuler</button></div>`, a => {
  if (a !== "ok") return; const p = parsePlanning(window.__paste || "");
  if (!p.items.length) return toast("Aucune intervention reconnue dans le texte collé", 4000);
  const save = d => { p.date = d; plannings[d] = { ...p, source: "collé" }; dayShown = d; savePlannings(); renderDay(); toast(`${p.items.length} interventions importées pour ${dayLabel(d).toLowerCase()}`, 3500); };
  if (p.date) return save(p.date);
  const tm = new Date(); tm.setDate(tm.getDate() + 1);
  setTimeout(() => dialog(`<h3>Pour quel jour ?</h3><p>La date du planning n'a pas été trouvée dans le texte collé.</p><div class="acts"><button class="btn red" data-act="${todayStr()}">Aujourd'hui · ${esc(dayLabel(todayStr()))}</button><button class="btn ghost" data-act="${ymd(tm)}">Demain · ${esc(dayLabel(ymd(tm)))}</button><button class="btn ghost" data-close>Annuler</button></div>`, d => { if (/^\d{4}-\d{2}-\d{2}$/.test(d)) save(d); }), 50); });
document.addEventListener("input", e => { if (e.target.id === "paste") window.__paste = e.target.innerHTML; });
$("#b-manual").onclick = () => { window.__mref = ""; dialog(`<h3>Dossier absent de la liste</h3><label for="m-ref">Référence du dossier</label><input id="m-ref" placeholder="ex : FI-2026-0450 · Commune · Rue"><p class="mut">S'il n'existe pas, il sera créé à l'envoi dans le dossier où sont rangées les références du même type.</p><div class="acts"><button class="btn red" data-act="ok">Commencer le CR</button><button class="btn ghost" data-close>Annuler</button></div>`, a => {
  if (a !== "ok") return; const n = (window.__mref || "").trim(); if (!n) return toast("Indiquez une référence");
  const ex = dossiers.find(d => ascii(d.name).toLowerCase() === ascii(n).toLowerCase()); openDossier(ex || { id: null, name: n }); }); };
document.addEventListener("input", e => { if (e.target.id === "m-ref") window.__mref = e.target.value; });

$("#b-back").onclick = async () => { await saveCur(); view("v-home"); };
$("#b-more").onclick = () => dialog(`<h3>${esc(cur.dossier.name)}</h3><div class="acts"><button class="btn ghost" data-act="pdf">Aperçu du PDF</button>${cur.status === "envoye" ? `<button class="btn ghost" data-act="again">Nouveau CR sur ce dossier</button>` : ""}<button class="btn ghost" data-act="del" style="color:var(--red)">Supprimer ce CR du téléphone</button><button class="btn ghost" data-close>Fermer</button></div>`, async a => {
  if (a === "pdf") { const ev = (await photosOf(cur.id)).sort((x, y) => x.takenAt.localeCompare(y.takenAt)); toast("Création du PDF…"); const u = URL.createObjectURL(await buildPDF(cur, ev.filter(p => !isVid(p)), ev.filter(isVid))); dialog(`<h3>PDF prêt</h3><div class="acts"><a class="btn red" href="${u}" target="_blank" download="CR_${esc(safeName(cur.dossier.name))}.pdf">Ouvrir le PDF</a><button class="btn ghost" data-close>Fermer</button></div>`); }
  if (a === "again") { cur = newCR(cur.dossier, cur.itv); await put("crs", cur); showCR(); }
  if (a === "del") dialog(`<h3>Supprimer ce CR ?</h3><p>Le CR et ses photos seront effacés de ce téléphone${cur.status === "envoye" ? " (la copie SharePoint reste)" : " et n'ont pas été envoyés : ils seront perdus"}.</p><div class="acts"><button class="btn red" data-act="yes">Supprimer</button><button class="btn ghost" data-close>Annuler</button></div>`, async b => {
    if (b !== "yes") return; for (const p of await photosOf(cur.id)) await del("photos", p.id); await del("crs", cur.id); cur = null; view("v-home"); });
});
$("#comment").addEventListener("input", e => { cur.comment = e.target.value; saveSoon(); });
$("#c-ok").addEventListener("change", e => { cur.contact.ok = e.target.checked;
  if (e.target.checked && cur.itv && cur.itv.client && !cur.contact.tel) { cur.contact.tel = fmtTel(cur.itv.client); $("#c-tel").value = cur.contact.tel; } $("#c-fields").hidden = !e.target.checked; saveSoon(); });
[["c-nom", "nom"], ["c-qual", "qual"], ["c-tel", "tel"], ["c-mail", "mail"], ["c-note", "note"]].forEach(([id, k]) => $("#" + id).addEventListener("input", e => { cur.contact[k] = e.target.value; saveSoon(); }));
$("#photos").addEventListener("click", async e => {
  if (e.target.closest("#b-shot")) return openCam();
  if (e.target.closest("#b-gal")) return $("#gal-in").click();
  const card = e.target.closest("[data-p]"); if (!card) return;
  if (e.target.hasAttribute("data-zoom")) { const p = await getPhoto(card.dataset.p); $("#zoom-img").src = URL.createObjectURL(p.blob); $("#zoom").classList.add("on"); }
  if (e.target.hasAttribute("data-del")) dialog(`<h3>Supprimer cette photo ?</h3><div class="acts"><button class="btn red" data-act="yes">Supprimer</button><button class="btn ghost" data-close>Annuler</button></div>`, async a => { if (a === "yes") { await del("photos", card.dataset.p); saveCur(); renderPhotos(); } });
});
let noteT = {};
$("#photos").addEventListener("input", e => {
  if (!e.target.hasAttribute("data-note")) return; const id = e.target.closest("[data-p]").dataset.p, v = e.target.value;
  clearTimeout(noteT[id]); noteT[id] = setTimeout(async () => { const p = await getPhoto(id); if (p) { p.note = v; await savePhoto(p); saveCur(); } }, 400);
});
$("#zoom").onclick = e => { const vEl = $("#zoom-vid"); if (e.target === vEl) return; vEl.pause(); if (vEl.src) URL.revokeObjectURL(vEl.src); vEl.removeAttribute("src"); vEl.hidden = true; $("#zoom-img").hidden = false; URL.revokeObjectURL($("#zoom-img").src); $("#zoom").classList.remove("on"); };
$("#b-shot2").onclick = openCam;
$("#b-docs").onclick = openDocs;
$("#b-docsback").onclick = () => { if (docStack.length > 1) { docStack.pop(); listDocs(); } else view("v-cr"); };
$("#docs").addEventListener("click", e => { const o = e.target.closest("[data-open]"); if (o) return openViewer({ id: o.dataset.open, name: o.dataset.name, dl: o.dataset.dl, web: o.dataset.web }); const li = e.target.closest("[data-folder]"); if (li) { docStack.push({ id: li.dataset.folder, name: li.dataset.name, driveId: docStack[0].driveId }); listDocs(); } });
$("#docs-path").addEventListener("click", e => { const b = e.target.closest("[data-up]"); if (b) { docStack = docStack.slice(0, +b.dataset.up + 1); listDocs(); } });
$("#gal-in").addEventListener("change", e => { const f = [...e.target.files]; e.target.value = ""; importFiles(f); });
$("#vid-in").addEventListener("change", e => { const f = [...e.target.files]; e.target.value = ""; importVideos(f); });
$("#videos").addEventListener("click", async e => {
  if (e.target.closest("#b-vid")) return $("#vid-in").click();
  const card = e.target.closest("[data-p]"); if (!card) return;
  if (e.target.closest("[data-play]")) { const v = await getPhoto(card.dataset.p); const el = $("#zoom-vid"); el.src = URL.createObjectURL(v.blob); el.hidden = false; $("#zoom-img").hidden = true; $("#zoom").classList.add("on"); el.play().catch(() => {}); }
  if (e.target.hasAttribute("data-del")) dialog(`<h3>Supprimer cette vidéo ?</h3><div class="acts"><button class="btn red" data-act="yes">Supprimer</button><button class="btn ghost" data-close>Annuler</button></div>`, async a => { if (a === "yes") { await del("photos", card.dataset.p); saveCur(); renderPhotos(); } });
});
$("#videos").addEventListener("input", e => {
  if (!e.target.hasAttribute("data-note")) return; const id = e.target.closest("[data-p]").dataset.p, v = e.target.value;
  clearTimeout(noteT[id]); noteT[id] = setTimeout(async () => { const p = await getPhoto(id); if (p) { p.note = v; await savePhoto(p); saveCur(); } }, 400);
});
$("#b-send").onclick = sendFlow;
$("#b-camclose").onclick = () => closeCam();
$("#b-camplan").onclick = () => { if (pending) retake(); closeCam("v-view"); };
$("#b-flash").onclick = cycleFlash;
$("#zchips").addEventListener("click", e => { const b = e.target.closest("[data-z]"); if (b) setZoom(+b.dataset.z); });
{ const cb = document.querySelector(".cam-box"); cb.addEventListener("touchstart", pinchStart, { passive: true }); cb.addEventListener("touchmove", pinchMove, { passive: false }); cb.addEventListener("touchend", pinchEnd); }
$("#vw-close").onclick = () => { leaveViewer(); view("v-docs"); };
$("#vw-cam").onclick = () => openCam("v-view");
$("#vw-plus").onclick = () => setViewZoom((viewerDoc ? viewerDoc.zoom : 1) * 1.5);
$("#vw-minus").onclick = () => setViewZoom((viewerDoc ? viewerDoc.zoom : 1) / 1.5);
{ const vb = $("#vw-box");
  vb.addEventListener("touchstart", e => { if (e.touches.length === 2) { const [a, b] = e.touches, r = vb.getBoundingClientRect(); vPinch = { d: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY), z: viewerDoc ? viewerDoc.zoom : 1, cx: (a.clientX + b.clientX) / 2 - r.left, cy: (a.clientY + b.clientY) / 2 - r.top }; }
    else if (e.touches.length === 1) { const t = Date.now(); if (t - lastTap < 300) { const r = vb.getBoundingClientRect(); setViewZoom(viewerDoc && viewerDoc.zoom > 1.5 ? 1 : 2.5, e.touches[0].clientX - r.left, e.touches[0].clientY - r.top); } lastTap = t; } }, { passive: true });
  vb.addEventListener("touchmove", e => { if (vPinch && e.touches.length === 2) { e.preventDefault(); const [a, b] = e.touches; setViewZoom(vPinch.z * Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY) / vPinch.d, vPinch.cx, vPinch.cy); } }, { passive: false });
  vb.addEventListener("touchend", e => { if (e.touches.length < 2) vPinch = null; });
  window.addEventListener("resize", () => { if (viewerDoc && $("#v-view").classList.contains("on")) { applyZoomCss(); clearTimeout(vwT); vwT = setTimeout(renderPdf, 400); } }); }
$("#b-shutter").onclick = capture;
$("#b-flip").onclick = () => { facing = facing === "environment" ? "user" : "environment"; startStream(); };
$("#b-keep").onclick = () => keep(false);
$("#b-keepdone").onclick = () => keep(true);
$("#b-retake").onclick = retake;
$("#r-note").addEventListener("keydown", e => { if (e.key === "Enter") keep(false); });
window.addEventListener("online", () => { renderHome(); sendQueue(); });
window.addEventListener("offline", renderHome);
document.addEventListener("visibilitychange", () => { if (!document.hidden) sendQueue(); });

/* ---------- démarrage ---------- */
(async () => {
  if ("serviceWorker" in navigator && location.protocol === "https:") navigator.serviceWorker.register("sw.js").catch(() => {});
  await initAuth();
  await renderHome();
  await loadDossiers();
  await loadPlannings();
  sendQueue();
})();
})();
