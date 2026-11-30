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
function isPaid(id, m) { return !!(S.data.pointages[m] && S.data.pointages[m][id]); }
function dueList(m) { return S.data.dossiers.filter(d => isDue(d, m)); }
function retards() { // commissions échues non pointées (jusqu'au mois en cours, 24 mois max)
  const now = ym(new Date()), out = [];
  for (let i = 0; i <= 24; i++) {
    const m = addM(now, -i);
    for (const d of dueList(m)) if (!isPaid(d.id, m)) out.push({ d, m });
  }
  return out;
}

// ---------- authentification Microsoft ----------
let msalApp = null;
async function init() {
  if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
  if (S.demo) { S.data = { version: 1, dossiers: [], pointages: {} }; return start(); }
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
  if (r.status === 404) { S.data = { version: 1, dossiers: [], pointages: {} }; S.etag = null; save(); return; }
  if (!r.ok) throw await graphErr(r, "Lecture OneDrive impossible");
  const meta = await r.json();
  S.etag = meta.eTag;
  const c = await fetch(meta["@microsoft.graph.downloadUrl"]);
  S.data = await c.json();
  S.data.dossiers ||= []; S.data.pointages ||= {};
}
// Résumé lu par Power Automate pour le mail mensuel : pour chaque mois (en cours + 12 suivants),
// nombre de commissions échues non pointées (retards inclus). 0 => pas de mail.
function computeRappels() {
  const now = ym(new Date()), out = {};
  for (let k = 0; k <= 12; k++) {
    const M = addM(now, k), lst = [];
    for (let i = 0; i <= 24; i++) {
      const m = addM(M, -i);
      for (const d of dueList(m)) if (!isPaid(d.id, m)) lst.push({ d, m });
    }
    out[M] = { nombre: lst.length, montant: Math.round(lst.reduce((s, r) => s + commission(r.d), 0) * 100) / 100,
      texte: lst.map(r => `• ${nomClient(r.d)} — ${r.d.typeAssurance} — ${eur(commission(r.d))} (${mLabel(r.m)})`).join("\n") };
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
  document.querySelectorAll("nav button[data-v]").forEach(b => b.classList.toggle("on", b.dataset.v === S.view || (b.dataset.v === "pointage" && S.view === "retards")));
  const n = retards().length, badge = $("#badge");
  badge.hidden = !n; badge.textContent = n;
  if ("setAppBadge" in navigator) (n ? navigator.setAppBadge(n) : navigator.clearAppBadge()).catch(() => {});
  S.view === "pointage" ? renderPointage() : S.view === "evol" ? renderEvol() : S.view === "retards" ? renderRetards() : renderDossiers();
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
  search: '<circle cx="11" cy="11" r="6.5"/><path d="M16 16l4 4"/>'
};
function ico(k) { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${IC[k]}</svg>`; }
function bindTogs() {
  app.querySelectorAll("[data-tog]").forEach(b => b.onclick = () => {
    const [id, mm] = b.dataset.tog.split("|");
    S.data.pointages[mm] ||= {};
    if (S.data.pointages[mm][id]) delete S.data.pointages[mm][id];
    else S.data.pointages[mm][id] = new Date().toISOString().slice(0, 10);
    if (navigator.vibrate) navigator.vibrate(15);
    b.classList.toggle("on"); setTimeout(() => { render(); save(); }, 250);
  });
}
function backBar(sub, title) { return `<div class="top"><button class="back" id="bk">‹</button><div style="flex:1;margin-left:12px"><div class="hello">${sub}</div><div class="title">${title}</div></div></div>`; }
function renderHome() {
  const now = ym(new Date()), hr = new Date().getHours();
  const todo = dueList(now).filter(d => !isPaid(d.id, now)).length;
  const late = retards().filter(r => r.m < now);
  const Y = new Date().getFullYear(); let ca = 0; for (let i = 1; i <= +now.slice(5); i++) ca += caMonth(Y + "-" + String(i).padStart(2, "0"));
  const actifs = S.data.dossiers.filter(d => actifAu(d, now) || d.dateEffet > now).length;
  const tiles = [
    ["new", "plus", "Nouveau dossier", "Ajouter un contrat", ""],
    ["point", "check", "Pointer le mois", todo ? `${todo} à vérifier` : "Tout est à jour", todo ? "warn" : "ok"],
    ["late", "clock", "Retards de paiement", late.length ? `${late.length} en retard` : "Aucun retard", late.length ? "red" : "ok"],
    ["ca", "chart", "Chiffre d'affaires", "Évolution et croissance", ""],
    ["dos", "folder", "Mes dossiers", `${actifs} dossier${actifs > 1 ? "s" : ""}`, ""],
    ["find", "search", "Rechercher", "Un client, une compagnie", ""]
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
    S.view = "dossiers"; render();
    if (k === "find") { const q = $("#q"); if (q) q.focus(); }
  });
}
function renderRetards() {
  const late = retards().filter(r => r.m < ym(new Date()));
  let o = backBar("Commissions échues non reçues", "Retards");
  if (!late.length) o += `<div class="empty">Aucun retard de paiement 🎉</div>`;
  else {
    o += `<div class="hero" style="padding:18px 22px"><div class="lab">Total en retard</div><div class="amt" style="color:var(--orange)">${eur(late.reduce((s, r) => s + commission(r.d), 0))}</div><div class="sub">${late.length} commission${late.length > 1 ? "s" : ""} · coche dès qu'elle apparaît sur un bordereau</div></div>`;
    let cur = "";
    for (const r of late) { if (r.m !== cur) { cur = r.m; o += `<div class="sec"><h3 style="text-transform:capitalize">${mLabel(r.m)}</h3><span></span></div>`; } o += item(r.d, r.m); }
  }
  app.innerHTML = o;
  $("#bk").onclick = () => { S.view = "pointage"; render(); };
  bindTogs();
}
function renderPointage() {
  if (!S.pointMode) return renderHome();
  const m = S.month, due = dueList(m);
  const att = due.reduce((s, d) => s + commission(d), 0);
  const paidL = due.filter(d => isPaid(d.id, m)), todo = due.filter(d => !isPaid(d.id, m));
  const rec = paidL.reduce((s, d) => s + commission(d), 0);
  let o = backBar("Coche ce qui figure sur tes bordereaux", "Pointage");
  o += `<div class="hero"><div class="mn"><button id="pm">‹</button><b>${mLabel(m)}</b><button id="nm">›</button></div>
  <div class="ringwrap"><div style="flex:1"><div class="lab">Reçu</div><div class="amt">${eur(rec)}</div><div class="sub">sur ${eur(att)} attendus</div></div>${ring(att ? rec / att : 0)}</div></div>`;
  if (!due.length) o += `<div class="empty">Aucune commission attendue ce mois-ci.</div>`;
  if (todo.length) { o += `<div class="sec"><h3>À vérifier</h3><span>${eur(att - rec)}</span></div>`; for (const d of todo) o += item(d, m); }
  if (paidL.length) {
    o += `<button class="link" id="sp">${S.showPaid ? "Masquer" : "Voir"} les reçues (${paidL.length})</button>`;
    if (S.showPaid) for (const d of paidL) o += item(d, m);
  }
  app.innerHTML = o;
  $("#bk").onclick = () => { S.pointMode = false; render(); };
  const sp = $("#sp"); if (sp) sp.onclick = () => { S.showPaid = !S.showPaid; render(); };
  $("#pm").onclick = () => { S.month = addM(S.month, -1); render(); };
  $("#nm").onclick = () => { S.month = addM(S.month, 1); render(); };
  bindTogs();
}
function item(d, m, showMonth) {
  const ok = isPaid(d.id, m);
  return `<div class="item"><div class="ini">${esc(initials(d))}</div><div class="mid"><div class="nm">${esc(nomClient(d))}</div>
  <div class="ty">${esc(d.typeAssurance)}${d.compagnie ? " · " + esc(d.compagnie) : ""}${d.coc ? ` · <span style="color:var(--gold)">via ${esc(d.partenaire || "co-courtage")} (${esc(d.part)} %)</span>` : ""}${showMonth ? " · " + mLabel(m) : ""}</div></div>
  <div class="val">${eur(commission(d))}</div><button class="chk ${ok ? "on" : ""}" data-tog="${d.id}|${m}" aria-label="Reçue">✓</button></div>`;
}

// ---------- Évolution (CA = commissions générées, exercice civil) ----------
S.sel = null; S.year = new Date().getFullYear();
function caMonth(m) { return dueList(m).reduce((s, d) => s + commission(d), 0); }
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
  const enc = months.filter(x => !x.fut).reduce((s, x) => s + dueList(x.m).filter(d => isPaid(d.id, x.m)).reduce((t, d) => t + commission(d), 0), 0);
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
function renderDossiers() {
  const q = S.q.toLowerCase();
  const list = S.data.dossiers.filter(d => !q || [nomClient(d), d.typeAssurance, d.compagnie, d.numeroContrat, d.partenaire].join(" ").toLowerCase().includes(q))
    .sort((a, b) => nomClient(a).localeCompare(nomClient(b)));
  const actifs = S.data.dossiers.filter(d => !d.dateFin || d.dateFin >= ym(new Date()));
  const totC = actifs.reduce((s, d) => s + commission(d) * 12 / step(d), 0);
  let o = topBar(`${actifs.length} actif${actifs.length > 1 ? "s" : ""} · ${eur(totC)} / an`, "Dossiers");
  if (S.data.dossiers.length) o += `<input class="search" id="q" placeholder="Rechercher" value="${esc(S.q)}">`;
  if (!list.length) o += `<div class="empty">${S.data.dossiers.length ? "Aucun résultat." : "Aucun dossier pour l'instant."}</div>`;
  for (const d of list) o += `<div class="item" data-edit="${d.id}" style="${d.dateFin && d.dateFin < ym(new Date()) ? "opacity:.45" : ""}"><div class="ini">${esc(initials(d))}</div>
    <div class="mid"><div class="nm">${esc(nomClient(d))}</div><div class="ty">${esc(d.typeAssurance)}${d.compagnie ? " · " + esc(d.compagnie) : ""}${d.coc ? ` · <span style="color:var(--gold)">co-courtage ${esc(d.part)} %</span>` : ""}${d.dateEffet > ym(new Date()) ? ` · <span style="color:var(--gold)">débute ${mLabel(d.dateEffet)}</span>` : ""}</div></div><div class="val">${eur(commission(d))}<div class="ty">/ ${{mensuelle:"mois",trimestrielle:"trim.",semestrielle:"sem.",annuelle:"an"}[d.frequence]}</div></div></div>`;
  if (S.data.dossiers.length) o += `<button class="link" id="csv">Exporter vers Excel</button>`;
  app.innerHTML = o;
  const qi = $("#q"); if (qi) qi.oninput = () => { S.q = qi.value; renderDossiers(); bindTop(); const n = $("#q"); n.focus(); n.setSelectionRange(n.value.length, n.value.length); };
  app.querySelectorAll("[data-edit]").forEach(c => c.onclick = () => openForm(S.data.dossiers.find(d => d.id === c.dataset.edit)));
  const csv = $("#csv"); if (csv) csv.onclick = exportCSV;
}
function openForm(d) {
  const isNew = !d;
  d = d ? { ...d } : { id: uid(), typeClient: "particulier", nom: "", prenom: "", societe: "", typeAssurance: "Santé", compagnie: "", numeroContrat: "", primeEch: "", commEch: "", frequence: "mensuelle", dateEffet: ym(new Date()), dateFin: "", notes: "" };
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
    <label>Début du contrat</label><input id="f_dateEffet" type="month" value="${esc(d.dateEffet)}">
    <div class="grid2"><div><label id="lp">Prime TTC / mois</label><input id="f_primeEch" type="number" inputmode="decimal" step="0.01" value="${esc(d.primeEch)}" placeholder="0,00"></div>
    <div><label id="lc">Commission / mois</label><input id="f_commEch" type="number" inputmode="decimal" step="0.01" value="${esc(d.commEch)}" placeholder="0,00"></div></div>
    <label class="swl"><input type="checkbox" id="cc" ${d.coc ? "checked" : ""}><span class="sw"></span>Co-courtage</label>
    <div id="ccbox" ${d.coc ? "" : "hidden"}><div class="grid2"><div><label>Courtier partenaire</label><input id="f_partenaire" value="${esc(d.partenaire || "")}" placeholder="Qui reçoit la commission"></div>
    <div><label>Ma part %</label><input id="f_part" type="number" inputmode="decimal" step="0.01" value="${esc(d.part ?? 50)}"></div></div></div>
    <div id="opts" ${more ? "" : "hidden"}>
      <label>Versement de la commission</label><select id="f_frequence">${Object.keys(FREQ).map(f => `<option value="${f}" ${f === d.frequence ? "selected" : ""}>${f[0].toUpperCase() + f.slice(1)}</option>`).join("")}</select>
      <label>N° contrat</label><input id="f_numeroContrat" value="${esc(d.numeroContrat)}">
      <label>Résiliation</label><input id="f_dateFin" type="month" value="${esc(d.dateFin)}">
      <label>Notes</label><textarea id="f_notes" rows="2">${esc(d.notes)}</textarea>
    </div>
    ${more ? "" : `<button class="link" id="more" style="text-align:left">+ Plus d'options</button>`}
    <div class="calc" id="calc"></div>
    <button class="btn" id="ok">Enregistrer</button>${isNew ? "" : `<button class="btn ghost" id="del">Supprimer le dossier</button>`}`;
    const read = () => { body.querySelectorAll("[id^=f_]").forEach(i => d[i.id.slice(2)] = i.value.trim()); d.coc = $("#cc").checked; };
    const per = { mensuelle: "mois", trimestrielle: "trimestre", semestrielle: "semestre", annuelle: "an" };
    const upd = () => { read(); $("#lp").textContent = "Prime TTC / " + per[d.frequence]; $("#lc").textContent = (d.coc ? "Commission totale / " : "Commission / ") + per[d.frequence]; $("#ccbox").hidden = !d.coc;
      $("#calc").innerHTML = d.coc ? `Ta part <b>${eur(commission(d))}</b>par ${per[d.frequence]} · ${eur(commission(d) * 12 / step(d))} sur un an` : `Sur un an <b>${eur(commission(d) * 12 / step(d))}</b>de commission · ${eur(primeAn(d))} de prime`; };
    $("#cc").onchange = upd;
    body.querySelectorAll("input,select").forEach(i => i.oninput = upd); upd();
    body.querySelectorAll("[data-tc]").forEach(b => b.onclick = () => { read(); d.typeClient = b.dataset.tc; draw(); });
    const mo = $("#more"); if (mo) mo.onclick = () => { read(); more = true; draw(); };
    $("#x").onclick = () => dlg.close();
    $("#ok").onclick = () => {
      read();
      if (!(d.typeClient === "societe" ? d.societe : d.nom)) return alert("Renseigne le nom du client.");
      if (!d.compagnie) return alert("Renseigne la compagnie.");
      if (!(Number(d.primeEch) > 0)) return alert("Renseigne le montant de la prime.");
      if (!(Number(d.commEch) > 0)) return alert("Renseigne le montant de la commission.");
      if (d.coc && !(Number(d.part) > 0 && Number(d.part) <= 100)) return alert("Renseigne ta part (entre 1 et 100 %).");
      if (!d.coc) { delete d.partenaire; delete d.part; }
      delete d.prime; delete d.taux;
      if (!d.dateEffet) return alert("Renseigne le mois de début du contrat.");
      const i = S.data.dossiers.findIndex(x => x.id === d.id);
      i >= 0 ? (S.data.dossiers[i] = d) : S.data.dossiers.push(d);
      dlg.close(); render(); save();
    };
    const del = $("#del");
    if (del) del.onclick = () => {
      if (!confirm("Supprimer définitivement ce dossier ?")) return;
      S.data.dossiers = S.data.dossiers.filter(x => x.id !== d.id);
      for (const m in S.data.pointages) delete S.data.pointages[m][d.id];
      dlg.close(); render(); save();
    };
  };
  draw(); dlg.showModal();
  dlg.onclick = e => { if (e.target === dlg) dlg.close(); };
}

function exportCSV() {
  const cols = ["Client", "Type client", "Type assurance", "Compagnie", "N° contrat", "Prime par échéance", "Prime annuelle", "Versement", "Ma commission par échéance", "Co-courtage", "Courtier partenaire", "Ma part %", "1ère commission", "Résiliation", "Notes"];
  const rows = S.data.dossiers.map(d => [nomClient(d), d.typeClient === "societe" ? "Société" : "Particulier", d.typeAssurance, d.compagnie, d.numeroContrat,
    (primeAn(d) * step(d) / 12).toFixed(2).replace(".", ","), primeAn(d).toFixed(2).replace(".", ","), d.frequence, commission(d).toFixed(2).replace(".", ","), d.coc ? "Oui" : "Non", d.partenaire || "", d.coc ? d.part : 100, d.dateEffet, d.dateFin, d.notes]);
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
