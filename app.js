"use strict";
/* CRM Assurance — données stockées dans le dossier d'application OneDrive de l'utilisateur
   (Apps/<nom de l'app>/crm-assurance.json). Connexion Microsoft (MFA géré par le compte Microsoft). */

const SCOPES = ["User.Read", "Files.ReadWrite.AppFolder"];
const GRAPH = "https://graph.microsoft.com/v1.0";
let FILE = null; // résolu au chargement via l'ID du dossier d'application
const TYPES = ["Auto", "Moto", "Flotte automobile", "Habitation", "PNO (propriétaire non occupant)", "Multirisque pro", "RC Pro", "Décennale", "Dommages-ouvrage", "Santé", "Mutuelle collective", "Prévoyance", "Prévoyance collective", "Assurance emprunteur", "Assurance vie", "Homme clé", "Cyber", "Autre"];
const COMPAGNIES = ["AXA", "Allianz", "Generali", "MMA", "MAAF", "Groupama", "Swiss Life", "Abeille Assurances", "AG2R La Mondiale", "Malakoff Humanis", "Harmonie Mutuelle", "April", "Alptis", "Apivia", "Hiscox", "Zurich", "QBE", "Solly Azar", "Néoliane", "SPVIE", "Netvox", "Cipres", "Entoria", "Leocare", "Wakam"];
const FREQ = { mensuelle: 1, trimestrielle: 3, semestrielle: 6, annuelle: 12 };
const IDLE_LOCK_MIN = 10; // verrouillage auto après 10 min d'inactivité

const S = { data: null, etag: null, account: null, view: "pointage", month: ym(new Date()), q: "", demo: !!window.CONFIG.demo };
const $ = s => document.querySelector(s);
const app = $("#app");

// ---------- utilitaires ----------
function ym(d) { return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0"); }
function addM(m, n) { const [y, mo] = m.split("-").map(Number); return ym(new Date(y, mo - 1 + n, 1)); }
function diffM(a, b) { const [y1, m1] = a.split("-").map(Number), [y2, m2] = b.split("-").map(Number); return (y2 - y1) * 12 + (m2 - m1); }
function mLabel(m) { const [y, mo] = m.split("-").map(Number); return new Date(y, mo - 1, 1).toLocaleDateString("fr-FR", { month: "long", year: "numeric" }); }
function eur(n) { return (Number(n) || 0).toLocaleString("fr-FR", { style: "currency", currency: "EUR" }); }
function esc(s) { return String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }
function nomClient(d) { return d.typeClient === "societe" ? d.societe : [d.nom, d.prenom].filter(Boolean).join(" "); }
function step(d) { return FREQ[d.frequence] || 1; }
// Montants saisis tels qu'ils figurent sur le bordereau (par échéance). Anciennes fiches : calcul prime × taux.
function hasEch(d) { return d.commEch !== undefined && d.commEch !== ""; }
function partCoc(d) { return d.coc ? (Number(d.part) || 0) / 100 : 1; }
function commission(d) { return hasEch(d) ? (Number(d.commEch) || 0) * partCoc(d) : (Number(d.prime) || 0) * (Number(d.taux) || 0) / 100 * step(d) / 12; }
function primeAn(d) { return hasEch(d) ? (Number(d.primeEch) || 0) * 12 / step(d) : (Number(d.prime) || 0); }
function isDue(d, m) {
  if (!d.dateEffet) return false;
  const k = diffM(d.dateEffet, m);
  if (k < 0) return false;
  if (d.dateFin && m > d.dateFin) return false;
  return k % step(d) === 0;
}
// Pointage : ancienne forme "AAAA-MM-JJ" ou { d: date, a: montant reçu, inc: mois du paiement qui l'inclut }
function pv(m, key) { return S.data.pointages[m] && S.data.pointages[m][key]; }
function payDate(v) { return typeof v === "string" ? v : v && v.d; }
function recv(x, m) { const v = pv(m, x.key); if (!v) return 0; return typeof v === "object" && v.a !== undefined && v.a !== "" ? Number(v.a) || 0 : x.amt; }
function isPaid(id, m) { return !!(S.data.pointages[m] && S.data.pointages[m][id]); }
function dueList(m) { return S.data.dossiers.filter(d => isDue(d, m)); }
// 1er mois au prorata (base 30 jours, comme les compagnies) si le contrat démarre en cours de mois
function prorata(d, m) {
  const j = Number(d.jourEffet) || 1;
  if (m !== d.dateEffet || j <= 1 || d.frequence !== "mensuelle") return 1;
  const [y, mo] = m.split("-").map(Number), dim = new Date(y, mo, 0).getDate();
  return Math.min(1, (dim - j + 1) / 30);
}
function echDefault(d, m) { return Math.round(commission(d) * prorata(d, m) * 100) / 100; }
function echAmt(d, m) { const a = d.ajust && d.ajust[m]; return a !== undefined && a !== "" ? Number(a) || 0 : echDefault(d, m); }
// Échéances d'un mois : commissions + frais de dossier (une fois, au mois de début du contrat)
function dues(m) {
  const out = dueList(m).map(d => ({ d, key: d.id, amt: echAmt(d, m), frais: false }));
  for (const d of S.data.dossiers) if (Number(d.frais) > 0 && d.dateEffet === m) out.push({ d, key: d.id + "#f", amt: Number(d.frais), frais: true });
  return out;
}
function retards() { // commissions échues non pointées (jusqu'au mois en cours, 24 mois max)
  const now = ym(new Date()), out = [];
  for (let i = 0; i <= 24; i++) {
    const m = addM(now, -i);
    for (const x of dues(m)) if (!isPaid(x.key, m)) out.push({ ...x, m });
  }
  return out;
}

// ---------- authentification Microsoft ----------
let msalApp = null;
async function init() {
  if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
  if (S.demo) { S.data = { version: 1, dossiers: [], pointages: {} }; seedCom(); return start(); }
  if (!window.CONFIG.clientId || window.CONFIG.clientId.startsWith("COLLER")) {
    app.innerHTML = `<div class="login"><div class="logo">LS</div><h1>Configuration</h1><p>Colle ton ID d'application Microsoft dans <b>config.js</b> (voir le guide d'installation).</p></div>`;
    return;
  }
  msalApp = new msal.PublicClientApplication({
    auth: { clientId: window.CONFIG.clientId, authority: window.CONFIG.authority, redirectUri: location.origin + location.pathname, navigateToLoginRequestUrl: false },
    cache: { cacheLocation: "localStorage", storeAuthStateInCookie: false }
  });
  try {
    const res = await msalApp.handleRedirectPromise();
    S.account = (res && res.account) || msalApp.getAllAccounts()[0] || null;
  } catch (e) { return showError(e); }
  if (!S.account) return loginScreen();
  try { await load(); start(); } catch (e) { showError(e); }
}
function loginScreen() {
  $("#nav").hidden = true;
  app.innerHTML = `<div class="login"><div class="logo">LS</div><h1>Commissions</h1><p>Ton portefeuille, en un coup d'œil.</p>
  <button class="msbtn" id="login"><span class="ms"><i style="background:#f25022"></i><i style="background:#7fba00"></i><i style="background:#00a4ef"></i><i style="background:#ffb900"></i></span>Continuer avec Microsoft</button>
  <div class="lock">🔒 Double authentification · Données dans ton OneDrive</div></div>`;
  $("#login").onclick = () => msalApp.loginRedirect({ scopes: SCOPES });
}
async function token() {
  try { return (await msalApp.acquireTokenSilent({ scopes: SCOPES, account: S.account })).accessToken; }
  catch (e) { await msalApp.acquireTokenRedirect({ scopes: SCOPES, account: S.account }); throw e; }
}
function logout() {
  if (S.demo) return location.reload();
  S.data = null; msalApp.logoutRedirect({ account: S.account, postLogoutRedirectUri: location.origin + location.pathname });
}

// ---------- stockage OneDrive ----------
async function graphErr(r, what) {
  let code = ""; try { const j = await r.json(); code = (j.error && (j.error.code + " : " + j.error.message)) || ""; } catch (e) {}
  return new Error(what + " (" + r.status + ") " + code);
}
async function ensureAppFolder(t) {
  // Crée/obtient le dossier d'application OneDrive (Applications/CRM Assurance)
  let r = await fetch(GRAPH + "/me/drive/special/approot", { headers: { Authorization: "Bearer " + t } });
  if (r.status === 404) {
    const d = await fetch(GRAPH + "/me/drive", { headers: { Authorization: "Bearer " + t } });
    if (!d.ok) throw new Error("Ton OneDrive n'est pas encore activé. Ouvre une fois onedrive.live.com avec ce compte, puis réessaie.");
    r = await fetch(GRAPH + "/me/drive/special/approot", { headers: { Authorization: "Bearer " + t } });
  }
  if (!r.ok) throw await graphErr(r, "Accès OneDrive impossible");
  const f = await r.json();
  FILE = GRAPH + "/me/drive/items/" + f.id + ":/crm-assurance.json:";
}
async function load() {
  const t = await token();
  await ensureAppFolder(t);
  const r = await fetch(FILE, { headers: { Authorization: "Bearer " + t } });
  if (r.status === 404) { S.data = { version: 1, dossiers: [], pointages: {} }; seedCom(); S.etag = null; save(); return; }
  if (!r.ok) throw await graphErr(r, "Lecture OneDrive impossible");
  const meta = await r.json();
  S.etag = meta.eTag;
  const c = await fetch(meta["@microsoft.graph.downloadUrl"]);
  S.data = await c.json();
  S.data.dossiers ||= []; S.data.pointages ||= {};
  if (seedCom()) save();
}
// Résumé lu par Power Automate pour le mail mensuel : pour chaque mois (en cours + 12 suivants),
// nombre de commissions échues non pointées (retards inclus). 0 => pas de mail.
function computeRappels() {
  const now = ym(new Date()), out = {};
  for (let k = 0; k <= 12; k++) {
    const M = addM(now, k), lst = [];
    for (let i = 0; i <= 24; i++) {
      const m = addM(M, -i);
      for (const x of dues(m)) if (!isPaid(x.key, m)) lst.push({ ...x, m });
    }
    out[M] = { nombre: lst.length, montant: Math.round(lst.reduce((s, r) => s + r.amt, 0) * 100) / 100,
      texte: lst.map(r => `• ${nomClient(r.d)} — ${r.d.typeAssurance} — ${eur(r.amt)}${r.frais ? " (frais de dossier)" : ""} (${mLabel(r.m)})`).join("\n") };
  }
  return out;
}
let saving = Promise.resolve();
function save() {
  S.data.rappels = computeRappels();
  if (S.demo) return Promise.resolve();
  saving = saving.then(async () => {
    const t = await token();
    const h = { Authorization: "Bearer " + t, "Content-Type": "application/json" };
    if (S.etag) h["If-Match"] = S.etag;
    const r = await fetch(FILE + "/content", { method: "PUT", headers: h, body: JSON.stringify(S.data) });
    if (r.status === 412) { alert("Les données ont été modifiées depuis un autre appareil. Rechargement."); await load(); render(); return; }
    if (!r.ok) { alert("⚠️ Enregistrement échoué. " + (await graphErr(r, "")).message); return; }
    S.etag = (await r.json()).eTag;
  }).catch(e => alert("⚠️ Enregistrement échoué : " + e.message));
  return saving;
}

// ---------- interface ----------
S.showPaid = false; S.showLate = false; S.more = false;
function initials(d) { const n = nomClient(d).replace(/^(SAS|SASU|SARL|EURL|SCI|SA)\s+/i, "").trim(); const p = n.split(/\s+/); return ((p[0] || "")[0] + (p[1] ? p[1][0] : (p[0] || "")[1] || "")).toUpperCase(); }
function userIni() { const n = S.demo ? "Sassi" : (S.account && (S.account.name || S.account.username)) || "?"; return n.slice(0, 1).toUpperCase(); }
function start() {
  $("#nav").hidden = false;
  document.querySelectorAll("nav button").forEach(b => b.onclick = () => b.dataset.v === "add" ? openForm() : (S.view = b.dataset.v, S.pointMode = false, render(), scrollTo(0, 0)));
  render();
  const cur = ym(new Date());
  if (!S.data.rappels || !S.data.rappels[addM(cur, 12)]) save();
}
function topBar(hello, title) {
  return `<div class="top"><div><div class="hello">${hello}</div><div class="title">${title}</div></div><button class="avatar" id="me">${esc(userIni())}</button></div>`;
}
function bindTop() { if (!$("#me")) return; $("#me").onclick = () => { if (confirm("Se déconnecter ?")) logout(); }; }
function render() {
  document.querySelectorAll("nav button[data-v]").forEach(b => b.classList.toggle("on", b.dataset.v === S.view || (b.dataset.v === "pointage" && (S.view === "retards" || S.view === "com"))));
  const n = retards().length, badge = $("#badge");
  badge.hidden = !n; badge.textContent = n;
  if ("setAppBadge" in navigator) (n ? navigator.setAppBadge(n) : navigator.clearAppBadge()).catch(() => {});
  S.view === "pointage" ? renderPointage() : S.view === "evol" ? renderEvol() : S.view === "retards" ? renderRetards() : S.view === "com" ? renderCom() : renderDossiers();
  bindTop();
}
function ring(p) {
  const r = 38, c = 2 * Math.PI * r, off = c * (1 - p);
  return `<svg class="ring" viewBox="0 0 92 92"><defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#f3dcb1"/><stop offset="1" stop-color="#d8b27a"/></linearGradient></defs>
  <circle cx="46" cy="46" r="${r}" fill="none" stroke="#ffffff14" stroke-width="8"/>
  <circle cx="46" cy="46" r="${r}" fill="none" stroke="url(#g)" stroke-width="8" stroke-linecap="round" stroke-dasharray="${c}" stroke-dashoffset="${off}" transform="rotate(-90 46 46)"/>
  <text x="46" y="52" text-anchor="middle" fill="#f3f1ec" font-size="18" font-weight="700">${Math.round(p * 100)}%</text></svg>`;
}
S.pointMode = false;
const IC = {
  plus: '<path d="M12 5v14M5 12h14"/>',
  check: '<path d="M4 12.5l5 5L20 6.5"/>',
  clock: '<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>',
  chart: '<path d="M5 20V12M12 20V5M19 20v-9"/>',
  folder: '<path d="M3.5 7.5a2 2 0 0 1 2-2h4l2 2h7a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2z"/>',
  search: '<circle cx="11" cy="11" r="6.5"/><path d="M16 16l4 4"/>',
  users: '<circle cx="9" cy="8" r="3.5"/><path d="M2.5 20c.8-3.6 3.4-5.5 6.5-5.5s5.7 1.9 6.5 5.5"/><path d="M16 4.8a3.3 3.3 0 0 1 0 6.4M18 14.8c1.9.7 3.1 2.4 3.5 5.2"/>'
};
function ico(k) { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${IC[k]}</svg>`; }
function fdate(iso) { return /^\d{4}-\d{2}-\d{2}$/.test(iso || "") ? iso.split("-").reverse().join("/") : ""; }
S.lastPay = null;
function payDialog(id, m) {
  const d = S.data.dossiers.find(x => x.id === id.split("#")[0]); if (!d) return; const isF = id.endsWith("#f");
  const cur = pv(m, id), exp = isF ? Number(d.frais) : echAmt(d, m);
  const val = payDate(cur) || S.lastPay || new Date().toISOString().slice(0, 10);
  const amt = cur && typeof cur === "object" && cur.a !== undefined ? cur.a : exp.toFixed(2);
  const next = []; if (!isF) for (let k = 1; k <= 12; k++) { const mm = addM(m, k); if (isDue(d, mm) && (!isPaid(id, mm) || (pv(mm, id).inc === m))) next.push(mm); }
  const covered = next.filter(mm => (pv(mm, id) || {}).inc === m);
  const body = $("#dlgBody"), dlg = $("#dlg");
  if (cur && cur.inc) {
    body.innerHTML = `<div class="grab"></div><div class="dh"><b>${esc(nomClient(d))}</b><button class="x" id="x">✕</button></div>
      <div style="color:var(--muted);margin-top:8px">L'échéance de ${mLabel(m)} est incluse dans le paiement du ${fdate(cur.d)} (pointé sur ${mLabel(cur.inc)}). Pour la modifier, ouvre l'échéance de ${mLabel(cur.inc)}.</div>
      <button class="btn" id="x2">OK</button>`;
    $("#x").onclick = $("#x2").onclick = () => dlg.close(); dlg.showModal(); return;
  }
  body.innerHTML = `<div class="grab"></div><div class="dh"><b>${esc(nomClient(d))}</b><button class="x" id="x">✕</button></div>
    <div style="color:var(--muted);margin-top:4px">${isF ? "Frais de dossier" : "Commission de " + mLabel(m) + (prorata(d, m) < 1 ? " (prorata)" : "")} · attendu <b style="color:var(--gold2)">${eur(exp)}</b></div>
    <div class="grid2"><div><label>Date sur le compte</label><input type="date" id="pdate" value="${val}"></div>
    <div><label>Montant reçu (€)</label><input type="number" inputmode="decimal" step="0.01" id="pamt" value="${esc(amt)}"></div></div>
    ${next.length ? `<label>Ce paiement couvre aussi</label><select id="pcov"><option value="">Uniquement ${mLabel(m)}</option>${next.map(mm => `<option value="${mm}" ${covered.length && covered[covered.length - 1] === mm ? "selected" : ""}>Jusqu'à ${mLabel(mm)} inclus</option>`).join("")}</select>
      <div style="color:var(--muted);font-size:12px;margin-top:6px">Ex. 1er paiement au prorata qui couvre plusieurs mois.</div>` : ""}
    <button class="btn" id="pok">${cur ? "Enregistrer" : "Valider le paiement"}</button>
    ${cur ? `<button class="btn ghost" id="pdel">Annuler ce pointage</button>` : ""}`;
  const clearCov = () => { for (const mm of covered) delete S.data.pointages[mm][id]; };
  $("#x").onclick = () => dlg.close();
  $("#pok").onclick = () => {
    const v = $("#pdate").value; if (!v) return alert("Choisis la date du paiement.");
    const a = $("#pamt").value.trim(); if (a === "" || isNaN(Number(a))) return alert("Saisis le montant reçu.");
    clearCov();
    S.data.pointages[m] ||= {}; S.data.pointages[m][id] = { d: v, a: a };
    const pc = $("#pcov"); if (pc && pc.value) for (const mm of next) { if (mm > pc.value) break; S.data.pointages[mm] ||= {}; S.data.pointages[mm][id] = { d: v, a: "0", inc: m }; }
    S.lastPay = v; if (navigator.vibrate) navigator.vibrate(15);
    dlg.close(); render(); save();
  };
  const del = $("#pdel"); if (del) del.onclick = () => { clearCov(); delete S.data.pointages[m][id]; dlg.close(); render(); save(); };
  dlg.showModal(); dlg.onclick = e => { if (e.target === dlg) dlg.close(); };
}
function bindTogs() {
  app.querySelectorAll("[data-tog]").forEach(b => b.onclick = e => { e.stopPropagation(); const [id, mm] = b.dataset.tog.split("|"); payDialog(id, mm); });
  app.querySelectorAll("[data-open]").forEach(r => r.onclick = () => { const d = S.data.dossiers.find(x => x.id === r.dataset.open); if (d) openForm(d); });
}
function backBar(sub, title) { return `<div class="top"><button class="back" id="bk">‹</button><div style="flex:1;margin-left:12px"><div class="hello">${sub}</div><div class="title">${title}</div></div></div>`; }
function renderHome() {
  const now = ym(new Date()), hr = new Date().getHours();
  const todo = dues(now).filter(x => !isPaid(x.key, now)).length;
  const late = retards().filter(r => r.m < now);
  const Y = new Date().getFullYear(); let ca = 0; for (let i = 1; i <= +now.slice(5); i++) ca += caMonth(Y + "-" + String(i).padStart(2, "0"));
  const actifs = S.data.dossiers.filter(d => actifAu(d, now) || d.dateEffet > now).length;
  const tiles = [
    ["new", "plus", "Nouveau dossier", "Ajouter un contrat", ""],
    ["point", "check", "Pointer le mois", todo ? `${todo} à vérifier` : "Tout est à jour", todo ? "warn" : "ok"],
    ["late", "clock", "Retards de paiement", late.length ? `${late.length} en retard` : "Aucun retard", late.length ? "red" : "ok"],
    ["ca", "chart", "Chiffre d'affaires", "Évolution et croissance", ""],
    ["com", "users", "Commerciaux", "Rémunérations du mois", ""],
    ["dos", "folder", "Mes dossiers", `${actifs} dossier${actifs > 1 ? "s" : ""} · recherche`, ""]
  ];
  let o = topBar(hr < 18 ? "Bonjour Sassi" : "Bonsoir Sassi", "Que veux-tu faire ?");
  o += `<div class="tiles">${tiles.map(([k, ic, t, sub, st]) => `<button class="tile${k === "new" ? " gold" : ""}" data-go="${k}"><span class="ti">${ico(ic)}</span><span class="tt">${t}</span><span class="ts ${st}">${sub}</span></button>`).join("")}</div>`;
  app.innerHTML = o;
  app.querySelectorAll("[data-go]").forEach(b => b.onclick = () => {
    const k = b.dataset.go; scrollTo(0, 0);
    if (k === "new") return openForm();
    if (k === "point") { S.pointMode = true; S.month = now; return render(); }
    if (k === "late") { S.view = "retards"; return render(); }
    if (k === "ca") { S.view = "evol"; return render(); }
    if (k === "com") { S.view = "com"; S.comId = null; return render(); }
    S.view = "dossiers"; S.fcom = "all"; render();
    if (k === "find") { const q = $("#q"); if (q) q.focus(); }
  });
}
function renderRetards() {
  const late = retards().filter(r => r.m < ym(new Date()));
  let o = backBar("Commissions échues non reçues", "Retards");
  if (!late.length) o += `<div class="empty">Aucun retard de paiement 🎉</div>`;
  else {
    o += `<div class="hero" style="padding:18px 22px"><div class="lab">Total en retard</div><div class="amt" style="color:var(--orange)">${eur(late.reduce((s, r) => s + r.amt, 0))}</div><div class="sub">${late.length} commission${late.length > 1 ? "s" : ""} · coche dès qu'elle apparaît sur un bordereau</div></div>`;
    let cur = "";
    for (const r of late) { if (r.m !== cur) { cur = r.m; o += `<div class="sec"><h3 style="text-transform:capitalize">${mLabel(r.m)}</h3><span></span></div>`; } o += item(r, r.m); }
  }
  app.innerHTML = o;
  $("#bk").onclick = () => { S.view = "pointage"; render(); };
  bindTogs();
}
function renderPointage() {
  if (!S.pointMode) return renderHome();
  const m = S.month, due = dues(m);
  const att = due.reduce((s, x) => s + (isPaid(x.key, m) ? recv(x, m) : x.amt), 0);
  const paidL = due.filter(x => isPaid(x.key, m)), todo = due.filter(x => !isPaid(x.key, m));
  const rec = paidL.reduce((s, x) => s + recv(x, m), 0);
  let o = backBar("Coche ce qui figure sur tes bordereaux", "Pointage");
  o += `<div class="hero"><div class="mn"><button id="pm">‹</button><b>${mLabel(m)}</b><button id="nm">›</button></div>
  <div class="ringwrap"><div style="flex:1"><div class="lab">Reçu</div><div class="amt">${eur(rec)}</div><div class="sub">sur ${eur(att)} attendus</div></div>${ring(att ? rec / att : 0)}</div></div>`;
  if (!due.length) o += `<div class="empty">Aucune commission attendue ce mois-ci.</div>`;
  if (todo.length) { o += `<div class="sec"><h3>À vérifier</h3><span>${eur(todo.reduce((s, x) => s + x.amt, 0))}</span></div>`; for (const x of todo) o += item(x, m); }
  if (paidL.length) {
    o += `<button class="link" id="sp">${S.showPaid ? "Masquer" : "Voir"} les reçues (${paidL.length})</button>`;
    if (S.showPaid) for (const x of paidL) o += item(x, m);
  }
  app.innerHTML = o;
  $("#bk").onclick = () => { S.pointMode = false; render(); };
  const sp = $("#sp"); if (sp) sp.onclick = () => { S.showPaid = !S.showPaid; render(); };
  $("#pm").onclick = () => { S.month = addM(S.month, -1); render(); };
  $("#nm").onclick = () => { S.month = addM(S.month, 1); render(); };
  bindTogs();
}
function item(x, m, showMonth) {
  const d = x.d, ok = isPaid(x.key, m);
  return `<div class="item" data-open="${d.id}" style="cursor:pointer"><div class="ini">${esc(initials(d))}</div><div class="mid"><div class="nm">${esc(nomClient(d))}</div>
  <div class="ty">${x.frais ? `<span style="color:var(--gold2)">Frais de dossier</span> · ` : ""}${esc(d.typeAssurance)}${d.compagnie ? " · " + esc(d.compagnie) : ""}${d.coc ? ` · <span style="color:var(--gold)">via ${esc(d.partenaire || "co-courtage")} (${esc(d.part)} %)</span>` : ""}${showMonth ? " · " + mLabel(m) : ""}${ok ? (pv(m, x.key).inc ? ` · <span style="color:var(--green)">inclus dans le paiement du ${fdate(payDate(pv(m, x.key)))}</span>` : ` · <span style="color:var(--green)">payé le ${fdate(payDate(pv(m, x.key)))}${Math.abs(recv(x, m) - x.amt) > 0.004 ? ` · reçu ${eur(recv(x, m))}` : ""}</span>`) : ""}</div></div>
  <div class="val">${eur(ok ? recv(x, m) : x.amt)}</div><button class="chk ${ok ? "on" : ""}" data-tog="${x.key}|${m}" aria-label="Reçue">✓</button></div>`;
}

// ---------- Évolution (CA = commissions générées, exercice civil) ----------
S.sel = null; S.year = new Date().getFullYear();
function caMonth(m) { return dues(m).reduce((s, x) => s + (isPaid(x.key, m) ? recv(x, m) : x.amt), 0); }
function actifAu(d, m) { return d.dateEffet && d.dateEffet <= m && (!d.dateFin || d.dateFin >= m); }
function recurrent(m) { return S.data.dossiers.filter(d => actifAu(d, m)).reduce((s, d) => s + commission(d) / step(d), 0); }
function pct(a, b) { if (!b) return null; return (a - b) / b * 100; }
function pctTxt(p) { if (p === null) return `<span style="color:var(--muted)">—</span>`; const up = p >= 0; return `<span style="color:${up ? "var(--green)" : "var(--red)"}">${up ? "▲ +" : "▼ "}${p.toFixed(0)} %</span>`; }
function renderEvol() {
  const now = ym(new Date()), Y = S.year;
  const months = []; for (let i = 1; i <= 12; i++) { const m = Y + "-" + String(i).padStart(2, "0"); months.push({ m, ca: caMonth(m), fut: m > now }); }
  const real = months.filter(x => !x.fut).reduce((s, x) => s + x.ca, 0);
  const proj = months.reduce((s, x) => s + x.ca, 0);
  const lastM = Y < +now.slice(0, 4) ? 12 : Y > +now.slice(0, 4) ? 0 : +now.slice(5);
  let prev = 0; for (let i = 1; i <= lastM; i++) prev += caMonth((Y - 1) + "-" + String(i).padStart(2, "0"));
  const enc = months.filter(x => !x.fut).reduce((s, x) => s + dues(x.m).filter(y => isPaid(y.key, x.m)).reduce((t, y) => t + recv(y, x.m), 0), 0);
  const rNow = recurrent(now), r12 = recurrent(addM(now, -12)), r6 = recurrent(addM(now, -6));
  const nouveaux = S.data.dossiers.filter(d => (d.dateEffet || "").startsWith(String(Y))).length;
  const sel = months.find(x => x.m === S.sel) || months.find(x => x.m === now) || months[11];
  const max = Math.max(1, ...months.map(x => x.ca));
  const W = 340, H = 190, top = 14, base = 160, bw = 18, gap = (W - 12 * bw) / 12;
  let bars = "";
  months.forEach((x, i) => {
    const xx = gap / 2 + i * (bw + gap), h = (x.ca / max) * (base - top), on = x.m === sel.m;
    const r = h > 0 ? (x.fut
      ? `<rect x="${xx + .75}" y="${base - h + .75}" width="${bw - 1.5}" height="${h - 1.5}" rx="5" fill="#d8b27a14" stroke="#d8b27a" stroke-opacity="${on ? .9 : .45}" stroke-dasharray="3 3"/>`
      : `<rect x="${xx}" y="${base - h}" width="${bw}" height="${h}" rx="5" fill="url(#gg)" opacity="${on ? 1 : .8}"/>`)
      : `<rect x="${xx}" y="${base - 2}" width="${bw}" height="2" rx="1" fill="#ffffff14"/>`;
    bars += `<g data-m="${x.m}" style="cursor:pointer"><rect x="${xx - gap / 2}" y="0" width="${bw + gap}" height="${H}" fill="transparent"/>${r}
      <text x="${xx + bw / 2}" y="${base + 18}" text-anchor="middle" font-size="10" fill="${on ? "#f3dcb1" : "#8a93a6"}">${"JFMAMJJASOND"[i]}</text></g>`;
  });
  let o = topBar("Exercice du 01/01 au 31/12", "Chiffre d'affaires");
  o += `<div class="hero"><div class="mn"><button id="py">‹</button><b>Exercice ${Y}</b><button id="ny">›</button></div>
    <div class="lab">CA réalisé${Y === +now.slice(0, 4) ? " à ce jour" : ""}</div><div class="amt">${eur(real)}</div>
    <div class="sub">${pctTxt(pct(real, prev))} <span style="margin-left:4px">vs ${Y - 1} sur la même période</span></div>
    <svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto;margin-top:14px;position:relative;z-index:1"><defs><linearGradient id="gg" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#f3dcb1"/><stop offset="1" stop-color="#b8915a"/></linearGradient></defs>${bars}</svg>
    <div class="legend"><span><i style="background:linear-gradient(#f3dcb1,#b8915a)"></i>Réalisé</span><span><i style="border:1px dashed #d8b27a;background:#d8b27a14"></i>Prévu</span></div></div>`;
  o += `<div class="sec"><h3 style="text-transform:capitalize">${mLabel(sel.m)}</h3><span>${sel.fut ? "prévision" : ""}</span></div>
    <div class="stats" style="margin-top:0"><div class="stat"><div class="sl">CA du mois</div><div class="sv" style="color:var(--gold2)">${eur(sel.ca)}</div></div>
    <div class="stat"><div class="sl">vs mois précédent</div><div class="sv" style="font-size:18px">${pctTxt(pct(sel.ca, caMonth(addM(sel.m, -1))))}</div></div></div>`;
  o += `<div class="sec"><h3>Croissance</h3><span></span></div>
    <div class="stats" style="margin-top:0"><div class="stat"><div class="sl">CA récurrent / mois</div><div class="sv">${eur(rNow)}</div><div class="sl" style="margin-top:4px">${pctTxt(pct(rNow, r6))} sur 6 mois</div></div>
    <div class="stat"><div class="sl">Sur 12 mois</div><div class="sv" style="font-size:18px;margin-top:8px">${pctTxt(pct(rNow, r12))}</div><div class="sl" style="margin-top:4px">${eur(r12)} → ${eur(rNow)}</div></div></div>
    <div class="stats"><div class="stat"><div class="sl">Projection ${Y}</div><div class="sv">${eur(proj)}</div></div>
    <div class="stat"><div class="sl">Nouveaux contrats ${Y}</div><div class="sv">${nouveaux}</div></div></div>
    <div class="stats"><div class="stat" style="grid-column:1/-1"><div class="row" style="display:flex;justify-content:space-between"><div><div class="sl">Encaissé (pointé) ${Y}</div><div class="sv">${eur(enc)}</div></div>
    <div style="text-align:right"><div class="sl">Reste à encaisser</div><div class="sv" style="color:${real - enc > 0.004 ? "var(--orange)" : "var(--green)"}">${eur(real - enc)}</div></div></div></div></div>`;
  app.innerHTML = o;
  app.querySelectorAll("[data-m]").forEach(g => g.onclick = () => { S.sel = g.dataset.m; renderEvol(); bindTop(); });
  $("#py").onclick = () => { S.year--; S.sel = null; renderEvol(); bindTop(); };
  $("#ny").onclick = () => { S.year++; S.sel = null; renderEvol(); bindTop(); };
}

// ---------- Commerciaux ----------
const MODES = { pct_comm: "% de ma commission reçue", pct_prime: "% de la prime", fixe: "Montant fixe par contrat" };
function seedCom() {
  if (S.data.commerciaux) return false;
  S.data.commerciaux = [{ id: "oren", nom: "OREN ELKAYAM", mode: "pct_comm", taux: "" }];
  for (const d of S.data.dossiers) if (!d.commercialId) d.commercialId = /oren/i.test(d.commercial || "") ? "oren" : "direct";
  return true;
}
function comName(id) { if (!id || id === "direct") return "Direct – LS Courtage"; const c = S.data.commerciaux.find(x => x.id === id); return c ? c.nom : "?"; }
function primeEchOf(d) { return hasEch(d) ? (Number(d.primeEch) || 0) : primeAn(d) * step(d) / 12; }
function firstPay(d) { let f = null; for (const m in S.data.pointages) { const v = payDate(S.data.pointages[m][d.id]); if (/^\d{4}-\d{2}-\d{2}$/.test(v || "") && (!f || v < f)) f = v; } return f; }
function remu(c, d, date, got, inc) {
  const t = Number(c.taux) || 0;
  if (c.mode === "pct_prime") return primeEchOf(d) * t / 100;
  if (c.mode === "fixe") return !inc && date === firstPay(d) ? t : 0;
  return got * t / 100;
}
function comLines(c, PM) { // commissions payées sur le compte au cours du mois PM
  const out = [];
  for (const m in S.data.pointages) for (const id in S.data.pointages[m]) {
    const v = S.data.pointages[m][id], dt = payDate(v); if (!(dt || "").startsWith(PM)) continue;
    if (id.includes("#")) continue; const d = S.data.dossiers.find(x => x.id === id); if (!d || (d.commercialId || "direct") !== c.id) continue;
    const got = recv({ key: id, amt: echAmt(d, m) }, m), inc = typeof v === "object" && v.inc;
    out.push({ d, m, date: dt, comm: got, inc, remu: remu(c, d, dt, got, inc) });
  }
  return out.sort((a, b) => a.date.localeCompare(b.date));
}
S.comId = null; S.payMonth = ym(new Date());
function renderCom() {
  if (S.comId) return renderComFiche();
  const PM = S.payMonth;
  let o = backBar("Rémunérations selon les dates de paiement", "Commerciaux");
  o += `<div class="hero" style="padding:16px 18px"><div class="mn" style="margin:0"><button id="pm">‹</button><b style="text-transform:none">Payé en ${mLabel(PM)}</b><button id="nm">›</button></div></div>`;
  for (const c of S.data.commerciaux) {
    const L = comLines(c, PM), tot = L.reduce((s, x) => s + x.remu, 0), nb = S.data.dossiers.filter(d => d.commercialId === c.id).length;
    o += `<div class="item" data-com="${c.id}"><div class="ini">${esc(c.nom.split(/\s+/).map(w => w[0]).join("").slice(0, 2))}</div><div class="mid"><div class="nm">${esc(c.nom)}</div>
      <div class="ty">${nb} dossier${nb > 1 ? "s" : ""} · ${c.taux === "" ? `<span style="color:var(--orange)">rémunération à définir</span>` : esc(c.mode === "fixe" ? eur(c.taux) + " par contrat" : c.taux + " " + MODES[c.mode])}</div></div>
      <div class="val">${eur(tot)}<div class="ty">${S.data.versements && S.data.versements[c.id + "|" + PM] ? `<span style="color:var(--green)">versé ✓</span>` : "à payer"}</div></div></div>`;
  }
  const nbD = S.data.dossiers.filter(d => (d.commercialId || "direct") === "direct").length;
  o += `<div class="item" style="opacity:.8"><div class="ini">LS</div><div class="mid"><div class="nm">Direct – LS Courtage</div><div class="ty">${nbD} dossier${nbD > 1 ? "s" : ""} · pas de rémunération</div></div></div>`;
  o += `<button class="link" id="addc">+ Nouveau commercial</button>`;
  app.innerHTML = o;
  $("#bk").onclick = () => { S.view = "pointage"; render(); };
  $("#pm").onclick = () => { S.payMonth = addM(PM, -1); render(); };
  $("#nm").onclick = () => { S.payMonth = addM(PM, 1); render(); };
  app.querySelectorAll("[data-com]").forEach(e => e.onclick = () => { S.comId = e.dataset.com; render(); scrollTo(0, 0); });
  $("#addc").onclick = () => { const n = prompt("Nom du commercial"); if (!n || !n.trim()) return; const c = { id: uid(), nom: n.trim().toUpperCase(), mode: "pct_comm", taux: "" }; S.data.commerciaux.push(c); S.comId = c.id; render(); save(); };
}
function renderComFiche() {
  const c = S.data.commerciaux.find(x => x.id === S.comId); if (!c) { S.comId = null; return renderCom(); }
  const PM = S.payMonth, L = comLines(c, PM), tot = L.reduce((s, x) => s + x.remu, 0);
  const nb = S.data.dossiers.filter(d => d.commercialId === c.id).length;
  S.data.versements ||= {}; const vk = c.id + "|" + PM, vr = S.data.versements[vk];
  let o = backBar("Fiche commercial", esc(c.nom));
  o += `<div class="stat" style="margin-bottom:12px"><div class="sl">Mode de rémunération</div>
    <select id="cmode" style="margin-top:8px">${Object.entries(MODES).map(([k, v]) => `<option value="${k}" ${c.mode === k ? "selected" : ""}>${v}</option>`).join("")}</select>
    <label id="clab">${c.mode === "fixe" ? "Montant par contrat (€)" : "Taux (%)"}</label><input id="ctaux" type="number" inputmode="decimal" step="0.01" value="${esc(c.taux)}" placeholder="${c.mode === "fixe" ? "Ex. 50" : "Ex. 30"}">
    <div class="sl" style="margin-top:10px">${c.mode === "fixe" ? "Versé une fois, au 1er paiement encaissé du contrat." : c.mode === "pct_prime" ? "Calculé sur la prime de chaque échéance encaissée." : "Calculé sur ta commission réellement encaissée (ta part en co-courtage)."}</div></div>`;
  o += `<div class="hero"><div class="mn"><button id="pm">‹</button><b style="text-transform:none">Payé en ${mLabel(PM)}</b><button id="nm">›</button></div>
    <div class="lab">À lui verser</div><div class="amt">${eur(tot)}</div><div class="sub">${L.length} commission${L.length > 1 ? "s" : ""} encaissée${L.length > 1 ? "s" : ""} ce mois-ci · ${nb} dossier${nb > 1 ? "s" : ""} apporté${nb > 1 ? "s" : ""}</div></div>
    ${vr ? `<div class="stat" style="margin-top:12px;border-color:#4ade9b44"><div class="sl">Versé au commercial</div><div class="sv" style="font-size:16px;color:var(--green)">Le ${fdate(vr.date)} · ${eur(vr.montant)}</div>
      ${Math.abs(tot - vr.montant) > 0.004 ? `<div class="sl" style="color:var(--orange);margin-top:6px">Le montant a changé depuis : reste ${eur(tot - vr.montant)} à régulariser</div>` : ""}
      <button class="link" id="ver" style="text-align:left;padding:8px 0 0">Modifier</button></div>`
    : `<button class="btn" id="ver" ${L.length ? "" : "disabled style=\"opacity:.4\""}>Marquer comme versé</button>`}
    <button class="btn sec2" id="exp">⬇ Extraction des dossiers (Excel)</button>`;
  if (!L.length) o += `<div class="empty">Aucune commission encaissée sur ses dossiers en ${mLabel(PM)}.</div>`;
  for (const x of L) o += `<div class="item"><div class="ini">${esc(initials(x.d))}</div><div class="mid"><div class="nm">${esc(nomClient(x.d))}</div>
    <div class="ty">Échéance ${mLabel(x.m)} · ${x.inc ? "incluse dans le paiement du " : "encaissé le "}${fdate(x.date)} · comm. ${eur(x.comm)}</div></div><div class="val">${eur(x.remu)}</div></div>`;
  if (nb) o += `<button class="link" id="seed">Voir ses ${nb} dossier${nb > 1 ? "s" : ""}</button>`;
  if (!nb) o += `<button class="btn ghost" id="delc">Supprimer ce commercial</button>`;
  app.innerHTML = o;
  $("#bk").onclick = () => { S.comId = null; render(); };
  $("#pm").onclick = () => { S.payMonth = addM(PM, -1); render(); };
  $("#nm").onclick = () => { S.payMonth = addM(PM, 1); render(); };
  $("#cmode").onchange = e => { c.mode = e.target.value; render(); save(); };
  $("#ctaux").onchange = e => { c.taux = e.target.value.trim(); render(); save(); };
  $("#ver").onclick = () => {
    if (!L.length) return;
    const body = $("#dlgBody"), dlg = $("#dlg");
    body.innerHTML = `<div class="grab"></div><div class="dh"><b>Versement à ${esc(c.nom)}</b><button class="x" id="x">✕</button></div>
      <div style="color:var(--muted);margin-top:4px">Commissions encaissées en ${mLabel(PM)} · <b style="color:var(--gold2)">${eur(tot)}</b></div>
      <label>Date à laquelle tu l'as payé</label><input type="date" id="vdate" value="${vr ? vr.date : new Date().toISOString().slice(0, 10)}">
      <button class="btn" id="vok">Enregistrer le versement</button>${vr ? `<button class="btn ghost" id="vdel">Annuler ce versement</button>` : ""}`;
    $("#x").onclick = () => dlg.close();
    $("#vok").onclick = () => { const v = $("#vdate").value; if (!v) return alert("Choisis la date du versement."); S.data.versements[vk] = { date: v, montant: Math.round(tot * 100) / 100 }; dlg.close(); render(); save(); };
    const vd = $("#vdel"); if (vd) vd.onclick = () => { delete S.data.versements[vk]; dlg.close(); render(); save(); };
    dlg.showModal(); dlg.onclick = e => { if (e.target === dlg) dlg.close(); };
  };
  $("#exp").onclick = () => {
    if (!L.length) return alert(`Aucune commission encaissée sur ses dossiers en ${mLabel(PM)}.`);
    const base = c.mode === "fixe" ? `${eur(Number(c.taux) || 0)} par contrat` : `${c.taux || 0} % ${c.mode === "pct_prime" ? "de la prime" : "de ma commission"}`;
    const n = v => (Number(v) || 0).toFixed(2).replace(".", ",");
    const rows = [[`Rémunération ${c.nom} — commissions encaissées en ${mLabel(PM)}`], [`Mode : ${MODES[c.mode]} (${base})`], [vr ? `Versé par LS Courtage le ${fdate(vr.date)}` : "Non encore versé"], [],
      ["Client", "Type d'assurance", "Compagnie", "N° contrat", "Échéance", "Payé par la compagnie le", "Prime TTC", "Ma commission", "Co-courtage", "Rémunération", "Versé au commercial le"],
      ...L.map(x => [nomClient(x.d), x.d.typeAssurance, x.d.compagnie, x.d.numeroContrat || "", mLabel(x.m), fdate(x.date), n(primeEchOf(x.d)), n(x.comm), x.d.coc ? `${x.d.partenaire || ""} (${x.d.part} %)` : "", n(x.remu), vr ? fdate(vr.date) : ""]),
      [], ["", "", "", "", "", "", "", "", "TOTAL", n(tot), vr ? fdate(vr.date) : ""]];
    const csv = "\ufeff" + rows.map(r => r.map(v => `"${String(v ?? "").replace(/"/g, '""')}"`).join(";")).join("\r\n");
    const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
    a.download = `remuneration-${c.nom.replace(/\s+/g, "-").toLowerCase()}-${PM}.csv`; a.click();
  };
  const sd = $("#seed"); if (sd) sd.onclick = () => { S.fcom = c.id; S.q = ""; S.comId = null; S.view = "dossiers"; render(); scrollTo(0, 0); };
  const dl = $("#delc"); if (dl) dl.onclick = () => { if (!confirm("Supprimer ce commercial ?")) return; S.data.commerciaux = S.data.commerciaux.filter(x => x.id !== c.id); S.comId = null; render(); save(); };
}
S.fcom = "all";
function renderDossiers() {
  const q = S.q.toLowerCase();
  const list = S.data.dossiers.filter(d => S.fcom === "all" || (d.commercialId || "direct") === S.fcom).filter(d => !q || [nomClient(d), d.typeAssurance, d.compagnie, d.numeroContrat, d.partenaire, comName(d.commercialId)].join(" ").toLowerCase().includes(q))
    .sort((a, b) => nomClient(a).localeCompare(nomClient(b)));
  const actifs = S.data.dossiers.filter(d => !d.dateFin || d.dateFin >= ym(new Date()));
  const totC = actifs.reduce((s, d) => s + commission(d) * 12 / step(d), 0);
  let o = topBar(`${actifs.length} actif${actifs.length > 1 ? "s" : ""} · ${eur(totC)} / an`, "Dossiers");
  if (S.data.dossiers.length) {
    o += `<input class="search" id="q" placeholder="Rechercher" value="${esc(S.q)}">`;
    const chips = [["all", "Tous"], ["direct", "Direct"], ...S.data.commerciaux.map(c => [c.id, c.nom])];
    o += `<div class="chips">${chips.map(([k, t]) => `<button class="chip ${S.fcom === k ? "on" : ""}" data-fc="${k}">${esc(t)} <span>${k === "all" ? S.data.dossiers.length : S.data.dossiers.filter(d => (d.commercialId || "direct") === k).length}</span></button>`).join("")}</div>`;
  }
  if (!list.length) o += `<div class="empty">${S.data.dossiers.length ? "Aucun résultat." : "Aucun dossier pour l'instant."}</div>`;
  for (const d of list) o += `<div class="item" data-edit="${d.id}" style="${d.dateFin && d.dateFin < ym(new Date()) ? "opacity:.45" : ""}"><div class="ini">${esc(initials(d))}</div>
    <div class="mid"><div class="nm">${esc(nomClient(d))}</div><div class="ty">${esc(d.typeAssurance)}${d.compagnie ? " · " + esc(d.compagnie) : ""}${d.coc ? ` · <span style="color:var(--gold)">co-courtage ${esc(d.part)} %</span>` : ""}${d.dateEffet > ym(new Date()) ? ` · <span style="color:var(--gold)">débute ${mLabel(d.dateEffet)}</span>` : ""}</div></div><div class="val">${eur(commission(d))}<div class="ty">/ ${{mensuelle:"mois",trimestrielle:"trim.",semestrielle:"sem.",annuelle:"an"}[d.frequence]}</div></div></div>`;
  if (S.data.dossiers.length) o += `<button class="link" id="csv">Exporter vers Excel</button>`;
  o += `<button class="link" id="imp" style="color:var(--muted)">Importer un fichier de dossiers</button><input type="file" id="impf" accept=".json,application/json" hidden>`;
  app.innerHTML = o;
  const qi = $("#q"); if (qi) qi.oninput = () => { S.q = qi.value; renderDossiers(); bindTop(); const n = $("#q"); n.focus(); n.setSelectionRange(n.value.length, n.value.length); };
  app.querySelectorAll("[data-edit]").forEach(c => c.onclick = () => openForm(S.data.dossiers.find(d => d.id === c.dataset.edit)));
  const csv = $("#csv"); if (csv) csv.onclick = exportCSV;
  app.querySelectorAll("[data-fc]").forEach(b => b.onclick = () => { S.fcom = b.dataset.fc; renderDossiers(); bindTop(); });
  $("#imp").onclick = () => $("#impf").click();
  $("#impf").onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    let j; try { j = JSON.parse(await f.text()); } catch (er) { return alert("Fichier illisible."); }
    if (!j || j.type !== "crm-import" || !Array.isArray(j.dossiers)) return alert("Ce n'est pas un fichier d'import du CRM.");
    const norm = x => (x || "").toString().trim().toUpperCase();
    let add = 0, upd = 0;
    for (const n of j.dossiers) {
      const ex = S.data.dossiers.find(d => (n.numeroContrat && norm(d.numeroContrat) === norm(n.numeroContrat)) || (norm(nomClient(d)) && norm(nomClient(d)) === norm(nomClient(n)) && norm(d.compagnie) === norm(n.compagnie)));
      if (ex) { const id = ex.id; Object.assign(ex, n, { id }); if (!j.patch) { if (!n.coc) { delete ex.partenaire; delete ex.part; } if (!n.frais) delete ex.frais; } upd++; }
      else if (!j.patch) { S.data.dossiers.push({ ...n }); add++; }
    }
    e.target.value = "";
    if (!confirm(`${add} dossier(s) à ajouter et ${upd} à mettre à jour. Valider l'import ?`)) { await load(); return render(); }
    render(); save(); alert("Import terminé ✅");
  };
}
function openForm(d) {
  const isNew = !d;
  d = d ? { ...d } : { id: uid(), typeClient: "particulier", nom: "", prenom: "", societe: "", typeAssurance: "Santé", compagnie: "", numeroContrat: "", primeEch: "", commEch: "", frequence: "mensuelle", dateEffet: ym(new Date()), jourEffet: 1, dateFin: "", notes: "" };
  if (!hasEch(d)) { d.primeEch = d.prime ? (primeAn(d) * step(d) / 12).toFixed(2) : ""; d.commEch = d.prime ? commission(d).toFixed(2) : ""; }
  let more = !isNew;
  const body = $("#dlgBody"), dlg = $("#dlg");
  const draw = () => {
    body.innerHTML = `<div class="grab"></div><div class="dh"><b>${isNew ? "Nouveau dossier" : esc(nomClient(d))}</b><button class="x" id="x">✕</button></div>
    <div class="seg" style="margin-top:12px"><button data-tc="particulier" class="${d.typeClient === "particulier" ? "on" : ""}">Particulier</button><button data-tc="societe" class="${d.typeClient === "societe" ? "on" : ""}">Société</button></div>
    ${d.typeClient === "societe"
      ? `<label>Société</label><input id="f_societe" value="${esc(d.societe)}" autocomplete="off" placeholder="Raison sociale">`
      : `<div class="grid2"><div><label>Nom</label><input id="f_nom" value="${esc(d.nom)}" autocomplete="off"></div><div><label>Prénom</label><input id="f_prenom" value="${esc(d.prenom)}" autocomplete="off"></div></div>`}
    <label>Assurance</label><select id="f_typeAssurance">${TYPES.map(t => `<option ${t === d.typeAssurance ? "selected" : ""}>${t}</option>`).join("")}</select>
    <label>Compagnie</label><input id="f_compagnie" value="${esc(d.compagnie)}" list="cielist" placeholder="Ex. AXA, Allianz…" autocomplete="off">
    <datalist id="cielist">${[...new Set([...S.data.dossiers.map(x => x.compagnie).filter(Boolean), ...COMPAGNIES])].map(c => `<option value="${esc(c)}">`).join("")}</datalist>
    <label>Apporteur</label><select id="f_commercialId"><option value="direct" ${(d.commercialId || "direct") === "direct" ? "selected" : ""}>Direct – LS Courtage</option>${S.data.commerciaux.map(c => `<option value="${c.id}" ${d.commercialId === c.id ? "selected" : ""}>${esc(c.nom)}</option>`).join("")}</select>
    <label>Date d'effet du contrat</label><input id="f_dateEffetJ" type="date" value="${d.dateEffet ? esc(d.dateEffet + "-" + String(Number(d.jourEffet) || 1).padStart(2, "0")) : ""}">
    <div class="grid2"><div><label id="lp">Prime TTC / mois</label><input id="f_primeEch" type="number" inputmode="decimal" step="0.01" value="${esc(d.primeEch)}" placeholder="0,00"></div>
    <div><label id="lc">Commission / mois</label><input id="f_commEch" type="number" inputmode="decimal" step="0.01" value="${esc(d.commEch)}" placeholder="0,00"></div></div>
    <label>Frais de dossier (€)</label><input id="f_frais" type="number" inputmode="decimal" step="0.01" value="${esc(d.frais || "")}" placeholder="Facultatif — payé une fois à la signature">
    <label class="swl"><input type="checkbox" id="cc" ${d.coc ? "checked" : ""}><span class="sw"></span>Co-courtage</label>
    <div id="ccbox" ${d.coc ? "" : "hidden"}><div class="grid2"><div><label>Société de co-courtage</label><input id="f_partenaire" value="${esc(d.partenaire || "")}" placeholder="Nom du cabinet partenaire" list="parlist" autocomplete="off"><datalist id="parlist">${[...new Set(S.data.dossiers.map(x => x.partenaire).filter(Boolean))].map(c => `<option value="${esc(c)}">`).join("")}</datalist></div>
    <div><label>Ma part %</label><input id="f_part" type="number" inputmode="decimal" step="0.01" value="${esc(d.part ?? 50)}"></div></div></div>
    <div id="opts" ${more ? "" : "hidden"}>
      <label>Versement de la commission</label><select id="f_frequence">${Object.keys(FREQ).map(f => `<option value="${f}" ${f === d.frequence ? "selected" : ""}>${f[0].toUpperCase() + f.slice(1)}</option>`).join("")}</select>
      <label>N° contrat</label><input id="f_numeroContrat" value="${esc(d.numeroContrat)}">
      <label>Résiliation</label><input id="f_dateFin" type="month" value="${esc(d.dateFin)}">
      <label>Notes</label><textarea id="f_notes" rows="2">${esc(d.notes)}</textarea>
    </div>
    ${more ? "" : `<button class="link" id="more" style="text-align:left">+ Plus d'options</button>`}
    ${isNew ? "" : (() => {
      const now = ym(new Date()), rows = [];
      if (d.dateEffet) for (let k = 0, mm = d.dateEffet; k < 36 && mm <= addM(now, 3); k++, mm = addM(mm, 1)) if (isDue(d, mm)) rows.push(mm);
      if (!rows.length) return "";
      return `<button class="link" id="ech" style="text-align:left">${S.showEch ? "− Masquer" : "+ Modifier"} les commissions mois par mois</button>
      <div id="echbox" ${S.showEch ? "" : "hidden"}>${rows.reverse().map(mm => { const v = pv(mm, d.id), adj = d.ajust && d.ajust[mm] !== undefined;
        const st = v ? (v.inc ? `<span style="color:var(--green)">inclus</span>` : `<span style="color:var(--green)">payé le ${fdate(payDate(v))}</span>`) : mm > now ? `<span>à venir</span>` : `<span style="color:var(--orange)">non reçu</span>`;
        return `<div class="erow"><div><div style="text-transform:capitalize;font-size:14px">${mLabel(mm)}</div><div class="ty">${st}${adj ? ` · <span style="color:var(--gold)">modifié</span>` : ""}</div></div>
          <input class="eamt" data-em="${mm}" type="number" inputmode="decimal" step="0.01" value="${adj ? esc(d.ajust[mm]) : ""}" placeholder="${echDefault(d, mm).toFixed(2)}"></div>`; }).join("")}
        <div class="ty" style="margin-top:6px">Laisse vide pour garder le montant calculé (en gris).</div></div>`; })()}
    <div class="calc" id="calc"></div>
    <button class="btn" id="ok">Enregistrer</button>${isNew ? "" : `<button class="btn ghost" id="del">Supprimer le dossier</button>`}`;
    const read = () => { body.querySelectorAll("[id^=f_]").forEach(i => d[i.id.slice(2)] = i.value.trim()); d.coc = $("#cc").checked;
      if (d.dateEffetJ) { d.dateEffet = d.dateEffetJ.slice(0, 7); d.jourEffet = Number(d.dateEffetJ.slice(8, 10)); } else d.dateEffet = ""; delete d.dateEffetJ; };
    const per = { mensuelle: "mois", trimestrielle: "trimestre", semestrielle: "semestre", annuelle: "an" };
    const upd = () => { read(); $("#lp").textContent = "Prime TTC / " + per[d.frequence]; $("#lc").textContent = (d.coc ? "Commission totale / " : "Commission / ") + per[d.frequence]; $("#ccbox").hidden = !d.coc;
      $("#calc").innerHTML = d.coc ? `Ta part <b>${eur(commission(d))}</b>par ${per[d.frequence]} · ${eur(commission(d) * 12 / step(d))} sur un an` : `Sur un an <b>${eur(commission(d) * 12 / step(d))}</b>de commission · ${eur(primeAn(d))} de prime`; };
    $("#cc").onchange = upd;
    body.querySelectorAll("input,select").forEach(i => i.oninput = upd); upd();
    body.querySelectorAll("[data-tc]").forEach(b => b.onclick = () => { read(); d.typeClient = b.dataset.tc; draw(); });
    const mo = $("#more"); if (mo) mo.onclick = () => { read(); more = true; draw(); };
    const eb = $("#ech"); if (eb) eb.onclick = () => { S.showEch = !S.showEch; $("#echbox").hidden = !S.showEch; eb.textContent = (S.showEch ? "− Masquer" : "+ Modifier") + " les commissions mois par mois"; };
    $("#x").onclick = () => dlg.close();
    $("#ok").onclick = () => {
      read();
      if (!(d.typeClient === "societe" ? d.societe : d.nom)) return alert("Renseigne le nom du client.");
      if (!d.compagnie) return alert("Renseigne la compagnie.");
      if (!(Number(d.primeEch) > 0)) return alert("Renseigne le montant de la prime.");
      if (!(Number(d.commEch) > 0)) return alert("Renseigne le montant de la commission.");
      if (d.coc && !(Number(d.part) > 0 && Number(d.part) <= 100)) return alert("Renseigne ta part (entre 1 et 100 %).");
      if (!d.coc) { delete d.partenaire; delete d.part; }
      if (!(Number(d.frais) > 0)) delete d.frais;
      const ins = body.querySelectorAll("[data-em]");
      if (ins.length) { d.ajust = { ...(d.ajust || {}) }; ins.forEach(i => { const v = i.value.trim(); if (v === "" || isNaN(Number(v))) delete d.ajust[i.dataset.em]; else d.ajust[i.dataset.em] = v; }); if (!Object.keys(d.ajust).length) delete d.ajust; }
      delete d.prime; delete d.taux;
      if (!d.dateEffet) return alert("Renseigne la date d'effet du contrat.");
      const i = S.data.dossiers.findIndex(x => x.id === d.id);
      i >= 0 ? (S.data.dossiers[i] = d) : S.data.dossiers.push(d);
      dlg.close(); render(); save();
    };
    const del = $("#del");
    if (del) del.onclick = () => {
      if (!confirm("Supprimer définitivement ce dossier ?")) return;
      S.data.dossiers = S.data.dossiers.filter(x => x.id !== d.id);
      for (const m in S.data.pointages) { delete S.data.pointages[m][d.id]; delete S.data.pointages[m][d.id + "#f"]; }
      dlg.close(); render(); save();
    };
  };
  draw(); dlg.showModal();
  dlg.onclick = e => { if (e.target === dlg) dlg.close(); };
}

function exportCSV() {
  const cols = ["Client", "Type client", "Type assurance", "Compagnie", "N° contrat", "Prime par échéance", "Prime annuelle", "Versement", "Ma commission par échéance", "Co-courtage", "Société de co-courtage", "Ma part %", "Apporteur", "Frais de dossier", "1ère commission", "Résiliation", "Notes"];
  const rows = S.data.dossiers.map(d => [nomClient(d), d.typeClient === "societe" ? "Société" : "Particulier", d.typeAssurance, d.compagnie, d.numeroContrat,
    (primeAn(d) * step(d) / 12).toFixed(2).replace(".", ","), primeAn(d).toFixed(2).replace(".", ","), d.frequence, commission(d).toFixed(2).replace(".", ","), d.coc ? "Oui" : "Non", d.partenaire || "", d.coc ? d.part : 100, comName(d.commercialId), String(d.frais || "").replace(".", ","), d.dateEffet, d.dateFin, d.notes]);
  const csv = "﻿" + [cols, ...rows].map(r => r.map(v => `"${String(v ?? "").replace(/"/g, '""')}"`).join(";")).join("\r\n");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
  a.download = "crm-assurance-" + ym(new Date()) + ".csv"; a.click();
}

function showError(e) {
  app.innerHTML = `<div class="login"><div class="logo">!</div><h1>Oups</h1><p>${esc(e.message || e)}</p><button class="msbtn" id="re">Réessayer</button></div>`;
  $("#re").onclick = () => location.reload();
}

// Verrouillage automatique après inactivité / mise en arrière-plan prolongée
function armIdleLock() {
  let last = Date.now();
  ["click", "keydown", "touchstart"].forEach(ev => document.addEventListener(ev, () => last = Date.now(), { passive: true }));
  const check = () => { if (Date.now() - last > IDLE_LOCK_MIN * 60000) logout(); };
  setInterval(check, 30000);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) check(); });
}

init();
