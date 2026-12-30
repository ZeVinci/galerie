/* Galerie photos — lit galerie.json et les photos directement dans OneDrive (Microsoft Graph). */
"use strict";
const CFG = window.GALERIE_CONFIG;
const GRAPH = "https://graph.microsoft.com/v1.0";
const MO = "janvier février mars avril mai juin juillet août septembre octobre novembre décembre".split(" ");
const MOC = "janv. févr. mars avril mai juin juil. août sept. oct. nov. déc.".split(" ");
const TAGS = ["Voyage", "Famille", "Amis", "Enfants", "Sport", "Travail"];
const $ = (s, r = document) => r.querySelector(s);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const sleep = ms => new Promise(r => setTimeout(r, ms));
let ETAPE = "démarrage", T0 = Date.now();
function etape(t) {
  ETAPE = t; console.log("[galerie]", ((Date.now() - T0) / 1000).toFixed(1) + " s", t);
  const m = document.getElementById("main"); if (!window.__galeriePrete && m) m.innerHTML = `<p class="center mut">${t}…<br><small>${((Date.now() - T0) / 1000).toFixed(0)} s</small></p>`;
}
function afficherErreur(msg) {
  const m = document.getElementById("main"); if (window.__galeriePrete || !m) return;
  m.innerHTML = `<div class="login"><h1>Oups</h1><p style="white-space:pre-wrap;text-align:left;font-size:14px">Étape : ${String(ETAPE).replace(/</g, "&lt;")}\n${String(msg).replace(/</g, "&lt;")}</p><p><button class="btn" onclick="location.reload()">Réessayer</button></p></div>`;
}
addEventListener("error", e => afficherErreur(e.message + (e.filename ? " (" + e.filename.split("/").pop() + ":" + e.lineno + ")" : "")));
addEventListener("unhandledrejection", e => afficherErreur(e.reason && e.reason.message || e.reason));
setInterval(() => { if (!window.__galeriePrete && /…/.test(document.getElementById("main").textContent)) etape(ETAPE); }, 1000);
function toast(t, ms = 2600) { const e = $("#toast"); e.textContent = t; e.hidden = false; clearTimeout(e._t); e._t = setTimeout(() => e.hidden = true, ms); }

/* ---------------- Invitation (lien envoyé par le propriétaire) ---------------- */
(() => {
  const m = location.hash.match(/^#\/invitation\/([A-Za-z0-9_-]+)/);
  if (!m) return;
  try {
    const inv = JSON.parse(decodeURIComponent(escape(atob(m[1].replace(/-/g, "+").replace(/_/g, "/")))));
    if (inv.d && inv.g && inv.i) { localStorage.setItem("galerie.invitation", JSON.stringify(inv)); localStorage.removeItem("galerie.source"); }
  } catch (e) { console.warn("invitation illisible", e); }
  history.replaceState(null, "", location.pathname + "#/");
})();

/* ---------------- Authentification ---------------- */
const Auth = window.GALERIE_AUTH || (() => {
  const redirectUri = new URL("./", location.href).href.split("#")[0];
  const pca = new msal.PublicClientApplication({
    auth: { clientId: CFG.clientId, authority: CFG.authority, redirectUri, navigateToLoginRequestUrl: false },
    cache: { cacheLocation: "localStorage" },
  });
  let ready = pca.initialize().then(() => pca.handleRedirectPromise()).then(r => { if (r && r.account) pca.setActiveAccount(r.account); });
  return {
    async compte() { await ready; const a = pca.getActiveAccount() || pca.getAllAccounts()[0]; if (a) pca.setActiveAccount(a); return a || null; },
    async connexion() { await ready; return pca.loginRedirect({ scopes: CFG.scopes, prompt: "select_account" }); },
    async deconnexion() { await ready; return pca.logoutRedirect({ postLogoutRedirectUri: redirectUri }); },
    async jeton(scopes = CFG.scopes) {
      await ready; const account = await this.compte();
      try {
        return (await Promise.race([pca.acquireTokenSilent({ scopes, account }),
          sleep(20000).then(() => { throw new Error("délai dépassé pour obtenir le jeton Microsoft"); })])).accessToken;
      }
      catch (e) { await pca.acquireTokenRedirect({ scopes, account }); throw e; }
    },
  };
})();

/* ---------------- Microsoft Graph ---------------- */
async function graph(path, opts = {}, essai = 0) {
  const t = await Auth.jeton(opts.scopes);
  const r = await fetch(path.startsWith("http") ? path : GRAPH + path, { ...opts, headers: { Authorization: "Bearer " + t, ...(opts.headers || {}) } });
  if ((r.status === 429 || r.status === 503 || r.status === 504) && essai < 4) {
    await sleep((+r.headers.get("Retry-After") || 2 ** essai) * 1000); return graph(path, opts, essai + 1);
  }
  return r;
}
const encChemin = p => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");
let S = null;     // source de la galerie : { d: drive, g: dossier de galerie.json, i: dossier des photos, proprio, de }

async function idDossier(chemin, special) {
  let r = await graph(`/me/drive/root:/${encChemin(chemin)}?$select=id,name,parentReference`);
  if (!r.ok && special) r = await graph(`/me/drive/special/${special.dossier}` + (special.reste ? `:/${encChemin(special.reste)}` : "") + `?$select=id,name,parentReference`);
  return r.ok ? r.json() : null;
}
async function trouverSource() {
  const inv = localStorage.getItem("galerie.invitation");
  if (inv) { const j = JSON.parse(inv); return { d: j.d, g: j.g, i: j.i, de: j.de || "", proprio: false }; }
  const c = localStorage.getItem("galerie.source");
  if (c) return JSON.parse(c);
  const drive = await (await graph("/me/drive?$select=id")).json();
  const ph = await idDossier(CFG.dossierPhotos, CFG.photosSpecial && { dossier: CFG.photosSpecial });
  if (!ph) throw new Error("Dossier des photos introuvable dans OneDrive (" + CFG.dossierPhotos + ")");
  const dossierGal = CFG.cheminGalerie.split("/").slice(0, -1).join("/");
  const ga = await idDossier(dossierGal, CFG.galerieSpecial && { dossier: CFG.galerieSpecial.dossier, reste: CFG.galerieSpecial.reste.split("/").slice(0, -1).join("/") });
  if (!ga) throw new Error("Dossier de la galerie introuvable dans OneDrive (" + dossierGal + ")\n\n" + await diagnostic());
  const src = { d: drive.id, g: ga.id, i: ph.id, docs: ga.parentReference && ga.parentReference.id, proprio: true };
  localStorage.setItem("galerie.source", JSON.stringify(src)); return src;
}
const surPhoto = rel => `/drives/${S.d}/items/${S.i}:/${encChemin(rel)}:`;

/* Lot de requêtes Graph ($batch, 20 par lot), avec reprise des 429. */
async function lot(reqs) {
  const out = new Map(); let todo = reqs;
  for (let essai = 0; todo.length && essai < 5; essai++) {
    const r = await graph("/$batch", { method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ requests: todo.map(q => ({ id: q.id, method: "GET", url: q.url })) }) });
    if (!r.ok) throw new Error("Graph $batch " + r.status);
    const j = await r.json(); const again = []; let wait = 0;
    for (const res of j.responses) {
      if (res.status === 429 || res.status === 503) { again.push(todo.find(q => q.id === res.id)); wait = Math.max(wait, +(res.headers || {})["Retry-After"] || 2); }
      else out.set(res.id, res);
    }
    todo = again; if (todo.length) await sleep(wait * 1000);
  }
  return out;
}

/* Vignettes : file d'attente regroupée par lots de 20, 4 lots en parallèle. */
const Vign = (() => {
  const cache = new Map(), attente = [], enCours = new Map(); let actifs = 0, prog = false;
  const TAILLES = { carte: "c600x450_crop", grille: "c400x400_crop", plein: "c1920x1920" };
  if (localStorage.getItem("galerie.taillesStd") === "1") { TAILLES.carte = TAILLES.grille = "large"; TAILLES.plein = "large"; }
  function demander(rel, taille) {
    const k = taille + "|" + rel;
    if (cache.has(k)) return Promise.resolve(cache.get(k));
    if (enCours.has(k)) return enCours.get(k);
    const p = new Promise(res => attente.push({ k, rel, taille, res }));
    enCours.set(k, p); planifier(); return p;
  }
  function planifier() { if (!prog) { prog = true; setTimeout(vider, 30); } }
  async function vider() {
    prog = false;
    while (attente.length && actifs < 4) {
      const paquet = attente.splice(0, 20); actifs++;
      traiter(paquet).finally(() => { actifs--; if (attente.length) planifier(); });
    }
  }
  async function traiter(paquet) {
    const reqs = paquet.map((x, i) => ({ id: String(i), url: `${surPhoto(x.rel)}/thumbnails/0/${TAILLES[x.taille]}` }));
    let res;
    try { res = await lot(reqs); } catch (e) { console.warn(e); res = new Map(); }
    const repli = [];
    paquet.forEach((x, i) => {
      const r = res.get(String(i));
      if (r && r.status === 200 && r.body && r.body.url) fini(x, r.body.url);
      else if (TAILLES[x.taille] !== "large") repli.push(x);
      else fini(x, null);
    });
    if (repli.length) {   // taille personnalisée refusée : on prend « large », et on s'en souvient
      if (repli.length === paquet.length && paquet.length >= 5) { localStorage.setItem("galerie.taillesStd", "1"); TAILLES.carte = TAILLES.grille = TAILLES.plein = "large"; }
      const r2 = await lot(repli.map((x, i) => ({ id: String(i), url: `${surPhoto(x.rel)}/thumbnails/0/large` }))).catch(() => new Map());
      repli.forEach((x, i) => { const r = r2.get(String(i)); fini(x, r && r.status === 200 ? r.body.url : null); });
    }
  }
  function fini(x, url) { cache.set(x.k, url); enCours.delete(x.k); x.res(url); }
  return { demander };
})();

async function lienOriginal(rel) {
  const r = await graph(surPhoto(rel).slice(0, -1));
  if (!r.ok) return null; const j = await r.json();
  return { telechargement: j["@microsoft.graph.downloadUrl"], web: j.webUrl };
}

/* Chargement des images à l'approche de l'écran. */
const obs = new IntersectionObserver(entries => {
  for (const en of entries) if (en.isIntersecting) {
    const el = en.target; obs.unobserve(el);
    Vign.demander(el.dataset.rel, el.dataset.t || "grille").then(u => { if (u) el.style.backgroundImage = `url("${u}")`; });
  }
}, { rootMargin: "600px" });
function img(el, rel, taille) { if (!rel) return el; el.dataset.rel = rel; el.dataset.t = taille; obs.observe(el); return el; }

/* ---------------- Données ---------------- */
let D = null, EV = [], PARID = new Map();

async function chargerGalerie(forcer) {
  etape("Recherche de galerie.json");
  const SEL = "?$select=id,eTag,size";
  const nom = CFG.cheminGalerie.split("/").pop();
  const r = await graph(`/drives/${S.d}/items/${S.g}:/${encChemin(nom)}` + SEL);
  if (!r.ok) {
    if (!S.proprio) throw new Error(`La galerie partagée${S.de ? " par " + S.de : ""} n'est pas accessible avec ce compte (erreur ${r.status}).\n\n` +
      "Vérifie que tu es connecté(e) avec le compte Microsoft qui a reçu l'invitation OneDrive. Si besoin, ouvre d'abord le lien de l'e-mail de partage OneDrive avec ce même compte, puis reviens ici.");
    localStorage.removeItem("galerie.source");
    throw new Error("galerie.json introuvable dans OneDrive (" + CFG.cheminGalerie + ")\n\n" + await diagnostic());
  }
  const meta = await r.json();
  const c = await caches.open("galerie-donnees");
  const cle = new Request("./__galerie.json");
  const enCache = await c.match(cle);
  if (enCache && !forcer && enCache.headers.get("x-etag") === meta.eTag) { etape("Lecture de la galerie en cache"); return enCache.json(); }
  etape("Obtention du lien de téléchargement");
  let url = meta["@microsoft.graph.downloadUrl"];
  if (!url) {   // OneDrive personnel : le lien n'est pas renvoyé avec $select, on relit l'élément complet
    const full = await graph(`/drives/${S.d}/items/${meta.id}`);
    if (full.ok) url = (await full.json())["@microsoft.graph.downloadUrl"];
  }
  etape("Téléchargement de galerie.json");
  const r2 = url ? await fetch(url) : await graph(`/drives/${S.d}/items/${meta.id}/content`);
  if (!r2.ok) throw new Error("Téléchargement de galerie.json impossible (" + r2.status + ")");
  let txt;
  if (r2.body && r2.body.getReader) {
    const rd = r2.body.getReader(), parts = []; let n = 0; const tot = meta.size || 0;
    for (;;) { const { done, value } = await rd.read(); if (done) break; parts.push(value); n += value.length;
      etape(`Téléchargement de galerie.json : ${(n / 1048576).toFixed(1)}${tot ? " / " + (tot / 1048576).toFixed(1) : ""} Mo`); }
    txt = new TextDecoder().decode(await new Blob(parts).arrayBuffer());
  } else txt = await r2.text();
  etape("Mise en cache");
  await c.put(cle, new Response(txt, { headers: { "Content-Type": "application/json", "x-etag": meta.eTag } }));
  return JSON.parse(txt);
}

async function diagnostic() {
  const l = [];
  try { const a = await Auth.compte(); l.push("Compte connecté : " + (a ? a.username : "?")); } catch (e) {}
  try {
    const d = await (await graph("/me/drive?$select=driveType,owner")).json();
    l.push("OneDrive : " + d.driveType + (d.owner && d.owner.user ? " de " + d.owner.user.displayName : ""));
    const r = await (await graph("/me/drive/root/children?$select=name,folder&$top=200")).json();
    l.push("À la racine : " + (r.value || []).filter(x => x.folder).map(x => x.name).join(", "));
    for (const n of ["Documents", "Images", "Pictures"]) {
      const c = await graph(`/me/drive/root:/${n}:/children?$select=name&$top=50`);
      if (c.ok) l.push(n + " : " + ((await c.json()).value || []).map(x => x.name).slice(0, 25).join(", "));
    }
  } catch (e) { l.push("Diagnostic impossible : " + e.message); }
  return l.join("\n");
}

function preparer(d) {
  D = d; EV = d.evenements; PARID = new Map();
  for (const e of EV) {
    PARID.set(e.id, e);
    e.m = e.medias.map(m => ({ rel: (d.dossiers[m[0]] ? d.dossiers[m[0]] + "/" : "") + m[1], d: m[2], v: m[3] === "v", f: !!m[4], gps: m[5] || null, ev: e }));
    e.cov = e.m[e.couverture] || e.m.find(x => !x.v) || e.m[0];
    e.txt = (e.titre + " " + e.etiquettes.join(" ")).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  }
}

/* ---------------- Formats ---------------- */
function dt(s) { const [y, m, d] = s.slice(0, 10).split("-").map(Number); return { y, m, d }; }
function periode(e) {
  if (!e.debut) return "";
  const a = dt(e.debut), b = dt(e.fin || e.debut);
  if (e.type === "quotidien") return `${MOC[a.m - 1]} – ${MOC[b.m - 1]} ${b.y}`;
  if (a.y === b.y && a.m === b.m && a.d === b.d) return `${a.d} ${MO[a.m - 1]} ${a.y}`;
  if (a.y === b.y && a.m === b.m) return `${a.d}–${b.d} ${MO[a.m - 1]} ${a.y}`;
  if (a.y === b.y) return `${a.d} ${MOC[a.m - 1]} – ${b.d} ${MOC[b.m - 1]} ${a.y}`;
  return `${a.d} ${MOC[a.m - 1]} ${a.y} – ${b.d} ${MOC[b.m - 1]} ${b.y}`;
}
const compte = e => e.photos + " photo" + (e.photos > 1 ? "s" : "") + (e.videos ? ` · ${e.videos} vidéo${e.videos > 1 ? "s" : ""}` : "");
const titreQ = e => e.titre.replace(/^Vie quotidienne\s*–\s*/i, "");

/* ---------------- État de l'interface ---------------- */
const ETAT = { tags: new Set(JSON.parse(localStorage.getItem("galerie.tags") || "[]")), q: "", recentsDabord: localStorage.getItem("galerie.ordre") !== "ancien", quotidien: localStorage.getItem("galerie.quotidien") !== "non" };
function filtres() {
  const f = $("#filters");
  f.innerHTML = TAGS.map(t => `<button class="chip${ETAT.tags.has(t) ? " on" : ""}" data-t="${t}" style="${ETAT.tags.has(t) ? `background:var(--${t})` : ""}">${t}</button>`).join("") +
    `<button class="chip${ETAT.quotidien ? " on" : ""}" data-x="q" style="${ETAT.quotidien ? "background:var(--Quotidien)" : ""}">Vie quotidienne</button>` +
    `<button class="chip" data-x="ordre">${ETAT.recentsDabord ? "↓ récents d'abord" : "↑ anciens d'abord"}</button>`;
  f.querySelectorAll("[data-t]").forEach(b => b.onclick = () => { const t = b.dataset.t; ETAT.tags.has(t) ? ETAT.tags.delete(t) : ETAT.tags.add(t); localStorage.setItem("galerie.tags", JSON.stringify([...ETAT.tags])); filtres(); route(); });
  f.querySelector('[data-x="q"]').onclick = () => { ETAT.quotidien = !ETAT.quotidien; localStorage.setItem("galerie.quotidien", ETAT.quotidien ? "oui" : "non"); filtres(); route(); };
  f.querySelector('[data-x="ordre"]').onclick = () => { ETAT.recentsDabord = !ETAT.recentsDabord; localStorage.setItem("galerie.ordre", ETAT.recentsDabord ? "recent" : "ancien"); filtres(); route(); };
}
function visible(e) {
  if (e.type === "archives") return !ETAT.tags.size && !ETAT.q;
  if (e.type === "quotidien") return ETAT.quotidien && !ETAT.q && (!ETAT.tags.size || ETAT.tags.has("Quotidien"));
  if (ETAT.tags.size && !e.etiquettes.some(t => ETAT.tags.has(t))) return false;
  if (ETAT.q && !ETAT.q.split(/\s+/).every(w => e.txt.includes(w))) return false;
  return true;
}
let tq; $("#q").addEventListener("input", ev => {
  clearTimeout(tq); tq = setTimeout(() => {
    ETAT.q = ev.target.value.trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    if (location.hash && location.hash !== "#/") location.hash = "#/"; else route();
  }, 200);
});

/* ---------------- Vues ---------------- */
function carte(e) {
  const a = document.createElement("a"); a.href = "#/e/" + encodeURIComponent(e.id);
  if (e.type === "quotidien") {
    a.className = "card q";
    const forts = e.m.filter(x => x.f && !x.v); const src = forts.length >= 6 ? forts : e.m.filter(x => !x.v);
    const pick = Array.from({ length: Math.min(6, src.length) }, (_, i) => src[Math.floor(i * (src.length - 1) / 5)] || src[i]);
    a.innerHTML = `<div class="bd"><div class="ti">Vie quotidienne</div><div class="dt">${esc(titreQ(e))} · ${compte(e)}</div></div><div class="mini"></div>`;
    pick.forEach(x => a.querySelector(".mini").appendChild(img(document.createElement("div"), x.rel, "grille")));
    return a;
  }
  a.className = "card";
  a.innerHTML = `<div class="img">${e.videos ? `<span class="vid">▶ ${e.videos}</span>` : ""}</div><div class="bd"><div class="ti">${esc(e.titre)}</div><div class="dt">${periode(e)} · ${compte(e)}</div>` +
    `<div class="dots">${e.etiquettes.filter(t => TAGS.includes(t)).map(t => `<span class="dot" title="${t}" style="background:var(--${t})"></span>`).join("")}</div></div>`;
  if (e.cov) img(a.querySelector(".img"), e.cov.rel, "carte");
  return a;
}

function vueAccueil() {
  const main = $("#main"); main.innerHTML = "";
  $("#filters").hidden = false; $("#years").hidden = false;
  const parAn = new Map();
  for (const e of EV) if (visible(e)) { const y = e.type === "archives" ? "Sans date" : e.annee; if (!parAn.has(y)) parAn.set(y, []); parAn.get(y).push(e); }
  let annees = [...parAn.keys()].filter(y => y !== "Sans date").sort((a, b) => ETAT.recentsDabord ? b - a : a - b);
  if (parAn.has("Sans date")) annees.push("Sans date");
  if (!ETAT.q && !ETAT.tags.size) bandeauJour(main);
  if (!annees.length) { main.insertAdjacentHTML("beforeend", `<p class="center mut">Aucun événement ne correspond.</p>`); $("#years").innerHTML = ""; return; }
  $("#years").innerHTML = annees.map(y => `<a href="#" data-y="${y}">${y}</a>`).join("");
  $("#years").querySelectorAll("a").forEach(a => a.onclick = ev => { ev.preventDefault(); document.getElementById("an-" + a.dataset.y).scrollIntoView({ behavior: "smooth" }); });
  for (const y of annees) {
    const l = parAn.get(y).sort((a, b) => (a.debut || "").localeCompare(b.debut || "") || (a.type === "quotidien") - (b.type === "quotidien"));
    const n = l.filter(e => e.type === "evenement").length;
    const sec = document.createElement("section"); sec.className = "year"; sec.id = "an-" + y;
    sec.innerHTML = `<h2>${y}<small>${n ? n + " événement" + (n > 1 ? "s" : "") : ""}</small></h2><div class="cards"></div>`;
    const g = sec.querySelector(".cards"); l.forEach(e => g.appendChild(carte(e)));
    main.appendChild(sec);
  }
  // année courante surlignée pendant le défilement
  const ys = new IntersectionObserver(en => en.forEach(x => { if (x.isIntersecting) { $("#years").querySelectorAll("a").forEach(a => a.classList.toggle("on", "an-" + a.dataset.y === x.target.id)); const on = $("#years a.on"); if (on) on.scrollIntoView({ inline: "nearest", block: "nearest" }); } }), { rootMargin: "-120px 0px -70% 0px" });
  main.querySelectorAll(".year").forEach(s => ys.observe(s));
  if (ETAT.scrollAccueil) { scrollTo(0, ETAT.scrollAccueil); ETAT.scrollAccueil = 0; }
}

function memeJour(ecart) {
  const now = new Date(); const out = [];
  for (const e of EV) for (const x of e.m) {
    if (!x.d || x.v) continue;
    const t = new Date(now.getFullYear(), +x.d.slice(5, 7) - 1, +x.d.slice(8, 10));
    if (Math.abs((t - new Date(now.getFullYear(), now.getMonth(), now.getDate())) / 864e5) <= ecart && +x.d.slice(0, 4) < now.getFullYear()) out.push(x);
  }
  return out;
}
function bandeauJour(main) {
  const l = memeJour(0); if (!l.length) return;
  const ans = [...new Set(l.map(x => x.d.slice(0, 4)))].sort();
  const b = document.createElement("a"); b.className = "banner"; b.href = "#/jour";
  b.innerHTML = `<div class="mini"></div><div><b>Ce jour-là</b><div class="mut">${l.length} photo${l.length > 1 ? "s prises" : " prise"} un ${new Date().getDate()} ${MO[new Date().getMonth()]} · ${ans.join(", ")}</div></div>`;
  const pick = ans.slice(-4).map(y => l.find(x => x.d.startsWith(y)));
  pick.forEach(x => b.querySelector(".mini").appendChild(img(document.createElement("div"), x.rel, "grille")));
  main.appendChild(b);
}

function grille(parent, liste) {
  const g = document.createElement("div"); g.className = "grid";
  liste.forEach((x, i) => {
    const t = document.createElement("div"); t.className = "th" + (x.v ? " v" : "") + (x.f && x.ev.type === "quotidien" ? " f" : "");
    t.onclick = () => ouvrirVisionneuse(liste, i); g.appendChild(img(t, x.rel, "grille"));
  });
  parent.appendChild(g);
}

function vueEvenement(id) {
  const e = PARID.get(id); const main = $("#main");
  $("#filters").hidden = true; $("#years").hidden = true;
  if (!e) { main.innerHTML = `<p class="center mut">Événement introuvable.</p>`; return; }
  main.innerHTML = `<div class="ehead"><button class="back">← Retour</button><div style="flex:1;min-width:200px"><h1>${esc(e.titre)}</h1><div class="dt">${periode(e)} · ${compte(e)}</div>` +
    `<div class="dots" style="gap:6px;margin-top:6px">${e.etiquettes.filter(t => TAGS.includes(t)).map(t => `<span class="chip on" style="background:var(--${t});cursor:default">${t}</span>`).join("")}</div></div></div>`;
  main.querySelector(".back").onclick = retour;
  if (e.type === "quotidien") {
    const nf = e.m.filter(x => x.f).length;
    let seulsForts = nf > 0 && ETAT.fortsSeuls !== false;
    const zone = document.createElement("div"); main.appendChild(zone);
    const dessiner = () => {
      zone.innerHTML = nf ? `<label class="tog"><input type="checkbox" ${seulsForts ? "checked" : ""}> Seulement les temps forts (${nf} photos)</label>` : "";
      const cb = zone.querySelector("input"); if (cb) cb.onchange = () => { seulsForts = cb.checked; ETAT.fortsSeuls = seulsForts; dessiner(); };
      const liste = seulsForts ? e.m.filter(x => x.f) : e.m; const parMois = new Map();
      for (const x of liste) { const k = (x.d || "").slice(0, 7); if (!parMois.has(k)) parMois.set(k, []); parMois.get(k).push(x); }
      for (const [k, l] of parMois) {
        zone.insertAdjacentHTML("beforeend", `<div class="sub"><b>${k ? MO[+k.slice(5) - 1] + " " + k.slice(0, 4) : "Sans date"}</b><span>${l.length}</span></div>`);
        grille(zone, l);
      }
    };
    dessiner();
  } else grille(main, e.m);
  scrollTo(0, 0);
}

function vueJour() {
  const main = $("#main"); $("#filters").hidden = true; $("#years").hidden = true;
  let ecart = 0, l = memeJour(0);
  if (!l.length) { ecart = 3; l = memeJour(3); }
  const now = new Date();
  main.innerHTML = `<div class="ehead"><button class="back">← Retour</button><div><h1>Ce jour-là</h1><div class="dt">${now.getDate()} ${MO[now.getMonth()]}${ecart ? " (± 3 jours)" : ""} — les années précédentes</div></div></div>`;
  main.querySelector(".back").onclick = retour;
  if (!l.length) { main.insertAdjacentHTML("beforeend", `<p class="center mut">Aucune photo autour de cette date.</p>`); return; }
  const parAn = new Map(); for (const x of l) { const y = x.d.slice(0, 4); if (!parAn.has(y)) parAn.set(y, []); parAn.get(y).push(x); }
  for (const y of [...parAn.keys()].sort().reverse()) {
    const xs = parAn.get(y); const evs = [...new Set(xs.map(x => x.ev))];
    main.insertAdjacentHTML("beforeend", `<div class="sub"><b>${y}</b><span class="yrs">il y a ${now.getFullYear() - y} an${now.getFullYear() - y > 1 ? "s" : ""}</span><span>· ${evs.map(e => `<a href="#/e/${encodeURIComponent(e.id)}"><u>${esc(e.type === "quotidien" ? "Vie quotidienne" : e.titre)}</u></a>`).join(", ")}</span></div>`);
    grille(main, xs);
  }
  scrollTo(0, 0);
}

let leafletCharge = null;
function chargerLeaflet() {
  if (!leafletCharge) leafletCharge = new Promise((res, rej) => {
    const l = document.createElement("link"); l.rel = "stylesheet"; l.href = "vendor/leaflet/leaflet.css"; document.head.appendChild(l);
    const s = document.createElement("script"); s.src = "vendor/leaflet/leaflet.js"; s.onload = res; s.onerror = rej; document.head.appendChild(s);
  });
  return leafletCharge;
}
async function vueCarte() {
  const main = $("#main"); $("#filters").hidden = false; $("#years").hidden = true;
  main.innerHTML = `<div class="ehead" style="margin-bottom:0"><button class="back">← Retour</button><h1 style="align-self:center">Carte</h1></div><div id="map"></div>`;
  main.querySelector(".back").onclick = retour;
  await chargerLeaflet();
  const map = L.map("map", { worldCopyJump: true });
  L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", { maxZoom: 18, attribution: "© OpenStreetMap" }).addTo(map);
  const pts = [], dejaVu = new Map();
  for (const e of EV) {
    if (e.type !== "evenement" || !e.gps || !visible(e)) continue;
    const tag = TAGS.find(t => e.etiquettes.includes(t)) || "Quotidien";
    const col = getComputedStyle(document.documentElement).getPropertyValue("--" + tag).trim() || "#e0a85a";
    const k = e.gps.join(","), n = dejaVu.get(k) || 0; dejaVu.set(k, n + 1);
    const pos = n ? [e.gps[0] + 0.12 * Math.sin(n * 2.1), e.gps[1] + 0.16 * Math.cos(n * 2.1)] : e.gps;   // écarte les points superposés
    const mk = L.circleMarker(pos, { radius: 7, color: "#111", weight: 1, fillColor: col, fillOpacity: .9 }).addTo(map);
    mk.bindPopup(() => {
      const d = document.createElement("a"); d.className = "pop"; d.href = "#/e/" + encodeURIComponent(e.id);
      d.innerHTML = `<div class="pi"></div><b>${esc(e.titre)}</b><span>${periode(e)}${e.gps_source === "titre" ? ` · ${esc(e.lieu)} (approx.)` : ""}</span>`;
      if (e.cov) Vign.demander(e.cov.rel, "carte").then(u => { if (u) d.querySelector(".pi").style.backgroundImage = `url("${u}")`; });
      return d;
    });
    pts.push(pos);
  }
  if (pts.length) map.fitBounds(pts, { padding: [30, 30] }); else map.setView([46.6, 2.4], 5);
  if (!pts.length) toast("Aucun événement géolocalisé avec ces filtres");
}

async function vueReglages() {
  const main = $("#main"); $("#filters").hidden = true; $("#years").hidden = true;
  const a = await Auth.compte();
  const nE = EV.filter(e => e.type === "evenement").length, nM = EV.reduce((s, e) => s + e.m.length, 0);
  main.innerHTML = `<div class="set"><div class="ehead"><button class="back">← Retour</button><h1>Réglages</h1></div><dl>
    <dt>Compte</dt><dd>${esc(a ? a.username : "—")}</dd>
    <dt>Galerie</dt><dd>${S.proprio ? "La tienne" : "Partagée avec toi" + (S.de ? " par " + esc(S.de) : "")}<br>${nE} événements · ${nM} photos et vidéos<br><span class="mut">générée le ${esc((D.genere || "").replace("T", " à "))}</span></dd></dl>
    <p style="display:flex;gap:10px;flex-wrap:wrap;margin-top:22px">
      ${S.proprio ? `<a class="btn" href="#/admin">Gérer les accès</a>` : ""}
      <button class="btn sec" id="recharger">Recharger la galerie</button>
      ${S.proprio ? "" : `<button class="btn sec" id="quitter">Quitter cette galerie</button>`}
      <button class="btn sec" id="deco">Se déconnecter</button></p></div>`;
  main.querySelector(".back").onclick = retour;
  $("#recharger").onclick = async () => { localStorage.removeItem("galerie.source"); toast("Rechargement…"); await demarrer(true); location.hash = "#/"; };
  $("#deco").onclick = () => { localStorage.removeItem("galerie.source"); Auth.deconnexion(); };
  const q = $("#quitter"); if (q) q.onclick = () => { if (confirm("Ne plus afficher cette galerie sur cet appareil ?")) { localStorage.removeItem("galerie.invitation"); location.hash = "#/"; location.reload(); } };
}

/* ---------------- Administration des accès (propriétaire) ---------------- */
const gA = (path, opts = {}) => graph(path, { ...opts, scopes: CFG.scopesAdmin });
const json = (method, body) => ({ method, headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
async function lireAcces() {
  const nom = CFG.cheminAcces.split("/").pop(), dossier = CFG.cheminAcces.split("/").slice(0, -1).join("/");
  const r = await gA(`/me/drive/root:/${encChemin(CFG.cheminAcces)}`);
  if (r.status === 404) return { invites: [] };
  if (!r.ok) throw new Error("Lecture de " + CFG.cheminAcces + " impossible (" + r.status + ")");
  const it = await r.json();
  const t = await fetch(it["@microsoft.graph.downloadUrl"]);
  return t.ok ? t.json() : { invites: [] };
}
async function ecrireAcces(data) {
  const r = await gA(`/me/drive/root:/${encChemin(CFG.cheminAcces)}:/content`, { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify(data, null, 1) });
  if (!r.ok) throw new Error("Écriture de " + CFG.cheminAcces + " impossible (" + r.status + ")");
}
function lienInvitation(de) {
  const b = btoa(unescape(encodeURIComponent(JSON.stringify({ d: S.d, g: S.g, i: S.i, de })))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  return (CFG.urlPublique || new URL("./", location.href).href) + "#/invitation/" + b;
}
async function partager(email, message) {
  for (const id of [S.g, S.i]) {
    const r = await gA(`/drives/${S.d}/items/${id}/invite`, json("POST", { recipients: [{ email }], message, requireSignIn: true, sendInvitation: true, roles: ["read"] }));
    if (!r.ok) { const t = await r.text(); throw new Error("Partage OneDrive refusé (" + r.status + ") : " + t.slice(0, 300)); }
  }
}
async function retirerPartage(email) {
  let n = 0; const e = email.toLowerCase();
  for (const id of [S.g, S.i]) {
    const r = await gA(`/drives/${S.d}/items/${id}/permissions`); if (!r.ok) continue;
    for (const p of (await r.json()).value || []) {
      if (p.inheritedFrom || (p.roles || []).includes("owner")) continue;
      if (JSON.stringify(p).toLowerCase().includes(e)) { const d = await gA(`/drives/${S.d}/items/${id}/permissions/${p.id}`, { method: "DELETE" }); if (d.ok || d.status === 204) n++; }
    }
  }
  return n;
}
async function vueAdmin() {
  const main = $("#main"); $("#filters").hidden = true; $("#years").hidden = true;
  if (!S.proprio) { main.innerHTML = `<p class="center mut">Réservé au propriétaire de la galerie.</p>`; return; }
  main.innerHTML = `<div class="set"><div class="ehead"><button class="back">← Retour</button><h1>Accès à la galerie</h1></div><p class="center mut">Chargement…</p></div>`;
  main.querySelector(".back").onclick = retour;
  const moi = await Auth.compte();
  let acces;
  try { acces = await lireAcces(); } catch (e) { main.querySelector(".set p").textContent = e.message; return; }
  const box = main.querySelector(".set");
  const dessiner = () => {
    box.innerHTML = `<div class="ehead"><button class="back">← Retour</button><h1>Accès à la galerie</h1></div>
      <p class="mut">Chaque invité se connecte avec <b>son</b> compte Microsoft. Les dossiers sont partagés en lecture seule par OneDrive : c'est lui qui garantit les droits.</p>
      <table class="acc"><thead><tr><th>Nom</th><th>Compte Microsoft</th><th>Droits</th><th></th></tr></thead><tbody>
      ${acces.invites.length ? acces.invites.map((x, k) => `<tr><td>${esc(x.nom)}</td><td>${esc(x.email)}</td><td>${x.droits && x.droits.tout ? "Tout voir" : esc((x.droits.etiquettes || []).join(", "))}</td>
        <td style="white-space:nowrap"><button class="btn sec petit" data-lien="${k}">Lien</button> <button class="btn sec petit" data-ret="${k}">Retirer</button></td></tr>`).join("")
        : `<tr><td colspan="4" class="mut">Aucun invité pour l'instant.</td></tr>`}</tbody></table>
      <h2 style="margin-top:26px">Inviter quelqu'un</h2>
      <div class="form"><label>Nom<input id="anom" placeholder="Prénom"></label>
        <label>Adresse du compte Microsoft<input id="amail" type="email" placeholder="prenom@outlook.fr"></label>
        <label>Droits<select id="adroits"><option value="tout">Tout voir</option><option disabled>Par étiquettes (bientôt)</option></select></label>
        <label>Message (facultatif, joint à l'e-mail de OneDrive)<input id="amsg" placeholder="Voici nos photos !"></label>
        <button class="btn" id="ainv">Inviter</button></div><div id="ares"></div>`;
    box.querySelector(".back").onclick = retour;
    box.querySelectorAll("[data-lien]").forEach(b => b.onclick = () => montrerLien(acces.invites[+b.dataset.lien]));
    box.querySelectorAll("[data-ret]").forEach(b => b.onclick = async () => {
      const x = acces.invites[+b.dataset.ret];
      if (!confirm(`Retirer l'accès de ${x.nom} (${x.email}) ? Les partages OneDrive seront supprimés.`)) return;
      b.disabled = true;
      try { const n = await retirerPartage(x.email); acces.invites.splice(+b.dataset.ret, 1); await ecrireAcces(acces); dessiner(); toast(`Accès retiré (${n} partage${n > 1 ? "s" : ""} supprimé${n > 1 ? "s" : ""})`); }
      catch (e) { b.disabled = false; toast(e.message, 6000); }
    });
    $("#ainv").onclick = async () => {
      const nom = $("#anom").value.trim(), email = $("#amail").value.trim().toLowerCase(), msg = $("#amsg").value.trim();
      if (!nom || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return toast("Indique un nom et une adresse e-mail valide");
      if (acces.invites.some(x => x.email === email)) return toast("Cette personne est déjà invitée");
      const b = $("#ainv"); b.disabled = true; b.textContent = "Partage en cours…";
      try {
        await partager(email, msg || "Je te partage nos photos de famille.");
        const x = { nom, email, droits: { tout: true }, depuis: new Date().toISOString().slice(0, 10) };
        acces.invites.push(x); await ecrireAcces(acces); dessiner(); montrerLien(x);
      } catch (e) { b.disabled = false; b.textContent = "Inviter"; toast(e.message, 8000); }
    };
  };
  const montrerLien = x => {
    const l = lienInvitation(moi && moi.name ? moi.name.split(" ")[0] : "");
    const corps = `Bonjour ${x.nom},\n\nVoici le lien vers nos photos : ${l}\n\nConnecte-toi avec ton compte Microsoft (${x.email}). La première fois, Microsoft te demandera d'autoriser l'application « Galerie photos » à lire les fichiers partagés avec toi.`;
    $("#ares").innerHTML = `<div class="lien"><b>Lien personnel pour ${esc(x.nom)}</b><p class="mut">OneDrive lui a envoyé un e-mail de partage. Envoie-lui aussi ce lien : c'est lui qui ouvre la galerie.</p>
      <input readonly value="${esc(l)}"><p style="display:flex;gap:8px;flex-wrap:wrap"><button class="btn sec" id="cop">Copier le lien</button>
      <a class="btn sec" href="mailto:${encodeURIComponent(x.email)}?subject=${encodeURIComponent("Nos photos")}&body=${encodeURIComponent(corps)}">Envoyer par e-mail</a></p></div>`;
    $("#cop").onclick = async () => { try { await navigator.clipboard.writeText(l); toast("Lien copié"); } catch (e) { $("#ares input").select(); } };
    $("#ares").scrollIntoView({ behavior: "smooth" });
  };
  dessiner();
}

/* ---------------- Visionneuse ---------------- */
const V = { liste: [], i: 0 };
function ouvrirVisionneuse(liste, i) { V.liste = liste; V.i = i; $("#viewer").hidden = false; document.body.style.overflow = "hidden"; history.pushState({ v: 1 }, ""); montrer(); }
function fermerVisionneuse(depuisHistorique) {
  if ($("#viewer").hidden) return;
  $("#viewer").hidden = true; document.body.style.overflow = ""; $("#vstage").innerHTML = "";
  if (!depuisHistorique) history.back();
}
async function montrer() {
  const x = V.liste[V.i]; const st = $("#vstage"); const n = V.i;
  $("#vinfo").textContent = `${V.i + 1} / ${V.liste.length}` + (x.d ? " · " + periode({ debut: x.d, fin: x.d }) : "");
  const o = $("#vorig"); o.removeAttribute("href"); o.textContent = "Original";
  st.innerHTML = "";
  if (x.v) {
    st.innerHTML = `<p class="mut">Chargement de la vidéo…</p>`;
    const l = await lienOriginal(x.rel); if (n !== V.i) return;
    if (!l) { st.innerHTML = `<p class="mut">Vidéo introuvable</p>`; return; }
    o.href = l.web || l.telechargement;
    const v = document.createElement("video"); v.controls = true; v.autoplay = true; v.playsInline = true; v.src = l.telechargement;
    v.onerror = () => { st.innerHTML = `<p class="center">Ce format de vidéo ne se lit pas dans le navigateur.<br><a class="btn" href="${l.telechargement}">Télécharger</a></p>`; };
    st.innerHTML = ""; st.appendChild(v);
  } else {
    const im = document.createElement("img"); st.appendChild(im);
    Vign.demander(x.rel, "grille").then(u => { if (n === V.i && u && !im.src) im.src = u; });
    Vign.demander(x.rel, "plein").then(u => { if (n === V.i && u) im.src = u; });
    lienOriginal(x.rel).then(l => { if (n === V.i && l) o.href = l.web || l.telechargement; });
    [V.i + 1, V.i - 1].forEach(j => { const y = V.liste[j]; if (y && !y.v) Vign.demander(y.rel, "plein").then(u => { if (u) new Image().src = u; }); });
  }
}
function pas(d) { const j = V.i + d; if (j < 0 || j >= V.liste.length) return; V.i = j; montrer(); }
$("#vprev").onclick = () => pas(-1); $("#vnext").onclick = () => pas(1); $("#vclose").onclick = () => fermerVisionneuse();
document.addEventListener("keydown", ev => {
  if ($("#viewer").hidden) return;
  if (ev.key === "ArrowRight") pas(1); else if (ev.key === "ArrowLeft") pas(-1); else if (ev.key === "Escape") fermerVisionneuse();
});
(() => {
  let x0 = null, y0 = null;
  const st = $("#vstage");
  st.addEventListener("touchstart", e => { if (e.touches.length === 1) { x0 = e.touches[0].clientX; y0 = e.touches[0].clientY; } }, { passive: true });
  st.addEventListener("touchend", e => {
    if (x0 === null) return; const dx = e.changedTouches[0].clientX - x0, dy = e.changedTouches[0].clientY - y0; x0 = null;
    if (Math.abs(dx) > 50 && Math.abs(dx) > Math.abs(dy)) pas(dx < 0 ? 1 : -1); else if (dy > 90 && Math.abs(dy) > Math.abs(dx)) fermerVisionneuse();
  });
})();
addEventListener("popstate", () => fermerVisionneuse(true));

/* ---------------- Routage ---------------- */
let navInterne = 0;
function retour() { if (navInterne > 0) history.back(); else location.hash = "#/"; }
let derniereRoute = "";
function route() {
  if (!D) return;
  const h = location.hash || "#/";
  document.querySelectorAll(".hnav a").forEach(a => a.classList.toggle("on", a.getAttribute("href") === h));
  if (derniereRoute === "#/" && h !== "#/") ETAT.scrollAccueil = scrollY;
  derniereRoute = h;
  if (h.startsWith("#/e/")) return vueEvenement(decodeURIComponent(h.slice(4)));
  if (h === "#/jour") return vueJour();
  if (h === "#/carte") return vueCarte();
  if (h === "#/reglages") return vueReglages();
  if (h === "#/admin") return vueAdmin();
  return vueAccueil();
}
addEventListener("hashchange", () => { navInterne++; route(); });

/* ---------------- Démarrage ---------------- */
function ecranConnexion() {
  $("#filters").hidden = true; $("#years").hidden = true;
  $("#main").innerHTML = `<div class="login"><h1>Nos photos</h1><p class="mut">Connecte-toi avec le compte Microsoft qui contient la photothèque. Les photos restent dans OneDrive : cette page ne fait que les lire.</p><p><button class="btn" id="cx">Se connecter avec Microsoft</button></p></div>`;
  $("#cx").onclick = () => Auth.connexion();
}
async function demarrer(forcer) {
  window.__galeriePrete = false; T0 = Date.now();
  etape("Connexion à Microsoft");
  const a = await Auth.compte();
  if (!a) return ecranConnexion();
  try {
    etape("Recherche de la galerie");
    S = await trouverSource();
    const g = await chargerGalerie(forcer);
    etape("Préparation de " + g.evenements.length + " événements");
    await sleep(0);
    preparer(g);
    window.__galeriePrete = true;
    filtres(); route();
  } catch (e) {
    console.error(e);
    $("#main").innerHTML = `<div class="login"><h1>Oups</h1><p style="white-space:pre-wrap;text-align:left;font-size:14px">${esc(e.message || e)}</p><p><button class="btn" onclick="location.reload()">Réessayer</button> <button class="btn sec" id="deco2">Changer de compte</button></p></div>`;
    $("#deco2").onclick = () => { localStorage.removeItem("galerie.source"); Auth.deconnexion(); };
  }
}
if ("serviceWorker" in navigator && location.protocol === "https:") navigator.serviceWorker.register("sw.js");
demarrer();
