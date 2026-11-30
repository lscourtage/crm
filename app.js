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
function commission(d) { return hasEch(d) ? (Number(d.commEch) || 0) : (Number(d.prime) || 0) * (Number(d.taux) || 0) / 100 * step(d) / 12; }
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
  document.querySelectorAll("nav button[data-v]").forEach(b => b.classList.toggle("on", b.dataset.v === S.view));
  const n = retards().length, badge = $("#badge");
  badge.hidden = !n; badge.textContent = n;
  if ("setAppBadge" in navigator) (n ? navigator.setAppBadge(n) : navigator.clearAppBadge()).catch(() => {});
  S.view === "pointage" ? renderPointage() : renderDossiers();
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
function renderPointage() {
  const m = S.month, due = dueList(m);
  const att = due.reduce((s, d) => s + commission(d), 0);
  const paidL = due.filter(d => isPaid(d.id, m)), todo = due.filter(d => !isPaid(d.id, m));
  const rec = paidL.reduce((s, d) => s + commission(d), 0);
  const late = retards().filter(r => r.m < ym(new Date()));
  const hr = new Date().getHours();
  const hero = `<div class="hero"><div class="mn"><button id="pm">‹</button><b>${mLabel(m)}</b><button id="nm">›</button></div>
  <div class="ringwrap"><div style="flex:1"><div class="lab">Reçu</div><div class="amt">${eur(rec)}</div><div class="sub">sur ${eur(att)} attendus</div></div>${ring(att ? rec / att : 0)}</div></div>`;
  let o;
  if (!S.pointMode) {
    const actifs = S.data.dossiers.filter(d => !d.dateFin || d.dateFin >= ym(new Date()));
    const an = actifs.reduce((s, d) => s + commission(d) * 12 / step(d), 0);
    o = topBar(hr < 18 ? "Bonjour" : "Bonsoir", "Commissions") + hero;
    o += `<div class="stats"><div class="stat"><div class="sl">Dossiers actifs</div><div class="sv">${actifs.length}</div></div>
      <div class="stat"><div class="sl">Commissions / an</div><div class="sv">${eur(an)}</div></div></div>`;
    if (!S.data.dossiers.length) o += `<div class="empty">Ajoute ton premier dossier avec le bouton <b style="color:var(--gold)">+</b></div>`;
    else if (due.length || late.length) o += `<button class="btn" id="go">Faire le pointage</button>`;
    app.innerHTML = o;
    const go = $("#go"); if (go) go.onclick = () => { S.pointMode = true; render(); scrollTo(0, 0); };
  } else {
    o = `<div class="top"><button class="back" id="bk">‹</button><div style="flex:1;margin-left:12px"><div class="hello">Coche ce qui figure sur tes bordereaux</div><div class="title">Pointage</div></div></div>` + hero;
    if (!due.length && !late.length) o += `<div class="empty">Aucune commission attendue ce mois-ci.</div>`;
    if (todo.length) { o += `<div class="sec"><h3>À vérifier</h3><span>${eur(att - rec)}</span></div>`; for (const d of todo) o += item(d, m); }
    if (late.length) { o += `<div class="sec"><h3>Mois précédents</h3><span>${eur(late.reduce((s, r) => s + commission(r.d), 0))}</span></div>`; for (const r of late) o += item(r.d, r.m, true); }
    if (paidL.length) {
      o += `<button class="link" id="sp">${S.showPaid ? "Masquer" : "Voir"} les reçues (${paidL.length})</button>`;
      if (S.showPaid) for (const d of paidL) o += item(d, m);
    }
    app.innerHTML = o;
    $("#bk").onclick = () => { S.pointMode = false; render(); };
    const sp = $("#sp"); if (sp) sp.onclick = () => { S.showPaid = !S.showPaid; render(); };
    app.querySelectorAll("[data-tog]").forEach(b => b.onclick = () => {
      const [id, mm] = b.dataset.tog.split("|");
      S.data.pointages[mm] ||= {};
      if (S.data.pointages[mm][id]) delete S.data.pointages[mm][id];
      else S.data.pointages[mm][id] = new Date().toISOString().slice(0, 10);
      if (navigator.vibrate) navigator.vibrate(15);
      b.classList.toggle("on"); setTimeout(() => { render(); save(); }, 250);
    });
  }
  $("#pm").onclick = () => { S.month = addM(S.month, -1); render(); };
  $("#nm").onclick = () => { S.month = addM(S.month, 1); render(); };
}
function item(d, m, showMonth) {
  const ok = isPaid(d.id, m);
  return `<div class="item"><div class="ini">${esc(initials(d))}</div><div class="mid"><div class="nm">${esc(nomClient(d))}</div>
  <div class="ty">${esc(d.typeAssurance)}${d.compagnie ? " · " + esc(d.compagnie) : ""}${showMonth ? " · " + mLabel(m) : ""}</div></div>
  <div class="val">${eur(commission(d))}</div><button class="chk ${ok ? "on" : ""}" data-tog="${d.id}|${m}" aria-label="Reçue">✓</button></div>`;
}
function renderDossiers() {
  const q = S.q.toLowerCase();
  const list = S.data.dossiers.filter(d => !q || [nomClient(d), d.typeAssurance, d.compagnie, d.numeroContrat].join(" ").toLowerCase().includes(q))
    .sort((a, b) => nomClient(a).localeCompare(nomClient(b)));
  const actifs = S.data.dossiers.filter(d => !d.dateFin || d.dateFin >= ym(new Date()));
  const totC = actifs.reduce((s, d) => s + commission(d) * 12 / step(d), 0);
  let o = topBar(`${actifs.length} actif${actifs.length > 1 ? "s" : ""} · ${eur(totC)} / an`, "Dossiers");
  if (S.data.dossiers.length) o += `<input class="search" id="q" placeholder="Rechercher" value="${esc(S.q)}">`;
  if (!list.length) o += `<div class="empty">${S.data.dossiers.length ? "Aucun résultat." : "Aucun dossier pour l'instant."}</div>`;
  for (const d of list) o += `<div class="item" data-edit="${d.id}" style="${d.dateFin && d.dateFin < ym(new Date()) ? "opacity:.45" : ""}"><div class="ini">${esc(initials(d))}</div>
    <div class="mid"><div class="nm">${esc(nomClient(d))}</div><div class="ty">${esc(d.typeAssurance)}${d.compagnie ? " · " + esc(d.compagnie) : ""}</div></div><div class="val">${eur(commission(d))}<div class="ty">/ ${{mensuelle:"mois",trimestrielle:"trim.",semestrielle:"sem.",annuelle:"an"}[d.frequence]}</div></div></div>`;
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
    <div class="grid2"><div><label id="lp">Prime TTC / mois</label><input id="f_primeEch" type="number" inputmode="decimal" step="0.01" value="${esc(d.primeEch)}" placeholder="0,00"></div>
    <div><label id="lc">Commission / mois</label><input id="f_commEch" type="number" inputmode="decimal" step="0.01" value="${esc(d.commEch)}" placeholder="0,00"></div></div>
    <div id="opts" ${more ? "" : "hidden"}>
      <div class="grid2"><div><label>Versement</label><select id="f_frequence">${Object.keys(FREQ).map(f => `<option value="${f}" ${f === d.frequence ? "selected" : ""}>${f[0].toUpperCase() + f.slice(1)}</option>`).join("")}</select></div>
      <div><label>1ère commission</label><input id="f_dateEffet" type="month" value="${esc(d.dateEffet)}"></div></div>
      <label>N° contrat</label><input id="f_numeroContrat" value="${esc(d.numeroContrat)}">
      <label>Résiliation</label><input id="f_dateFin" type="month" value="${esc(d.dateFin)}">
      <label>Notes</label><textarea id="f_notes" rows="2">${esc(d.notes)}</textarea>
    </div>
    ${more ? "" : `<button class="link" id="more" style="text-align:left">+ Plus d'options</button>`}
    <div class="calc" id="calc"></div>
    <button class="btn" id="ok">Enregistrer</button>${isNew ? "" : `<button class="btn ghost" id="del">Supprimer le dossier</button>`}`;
    const read = () => body.querySelectorAll("[id^=f_]").forEach(i => d[i.id.slice(2)] = i.value.trim());
    const per = { mensuelle: "mois", trimestrielle: "trimestre", semestrielle: "semestre", annuelle: "an" };
    const upd = () => { read(); $("#lp").textContent = "Prime TTC / " + per[d.frequence]; $("#lc").textContent = "Commission / " + per[d.frequence];
      $("#calc").innerHTML = `Sur un an <b>${eur(commission(d) * 12 / step(d))}</b>de commission · ${eur(primeAn(d))} de prime`; };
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
      delete d.prime; delete d.taux;
      if (!d.dateEffet) d.dateEffet = ym(new Date());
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
  const cols = ["Client", "Type client", "Type assurance", "Compagnie", "N° contrat", "Prime par échéance", "Prime annuelle", "Versement", "Commission par échéance", "1ère commission", "Résiliation", "Notes"];
  const rows = S.data.dossiers.map(d => [nomClient(d), d.typeClient === "societe" ? "Société" : "Particulier", d.typeAssurance, d.compagnie, d.numeroContrat,
    (primeAn(d) * step(d) / 12).toFixed(2).replace(".", ","), primeAn(d).toFixed(2).replace(".", ","), d.frequence, commission(d).toFixed(2).replace(".", ","), d.dateEffet, d.dateFin, d.notes]);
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
