/* Archív STKDN – portál nad SharePointom školy.
   Prihlásenie: Microsoft Entra (MSAL, školské účty + MFA).
   Údaje: Microsoft Graph s delegovanými oprávneniami – každý vidí iba to,
   k čomu má prístup v SharePointe. Stránka nič neukladá okrem prihlasovacieho
   tokenu v sessionStorage (zmaže sa po zatvorení prehliadača). */
(() => {
"use strict";
const C = window.CONFIG, P = window.PLAN;
const $ = id => document.getElementById(id);
const YEAR = new Date().getFullYear();
const ss = {get: k => { try { return sessionStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { v == null ? sessionStorage.removeItem(k) : sessionStorage.setItem(k, v); } catch {} }};
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const norm = s => String(s ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
const fmtD = d => d ? new Date(d).toLocaleDateString("sk-SK", {day:"numeric", month:"numeric", year:"numeric"}) : "";
const encPath = p => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");
const decPath = p => p.split("/").filter(Boolean).map(s => { try { return decodeURIComponent(s); } catch { return s; } }).join("/");
const kb = n => n == null ? "" : n < 1024*1024 ? Math.max(1, Math.round(n/1024)) + " kB" : (n/1048576).toFixed(1).replace(".", ",") + " MB";
const ago = d => { const t = (Date.now() - new Date(d)) / 864e5; return t < 1 ? "dnes" : t < 2 ? "včera" : t < 7 ? `pred ${Math.floor(t)} dňami` : fmtD(d); };
const plural = (n, a, b, c) => `${n} ${n === 1 ? a : n >= 2 && n <= 4 ? b : c}`;

/* ---------- názvy priečinkov podľa registratúrneho plánu ---------- */
const SPECIAL = {"00_Na-spracovanie": "Na spracovanie", "00_Registraturny-dennik-export": "Registratúrny denník (export)"};
function info(name) {
  if (SPECIAL[name]) return {code: "•", title: SPECIAL[name]};
  const m = /^([A-Z]{1,2}\d{0,2})_(.+)$/.exec(name);
  if (m) {
    const c = m[1];
    if (P.codes[c]) return {code: c, title: P.codes[c].t, plan: P.codes[c]};
    if (P.sections[c]) return {code: c, title: P.sections[c], section: true};
  }
  return {code: "", title: name.replace(/[_-]+/g, " ")};
}

/* ---------- zdroj údajov: Microsoft Graph ---------- */
function liveSource(pca, account) {
  const G = "https://graph.microsoft.com/v1.0";
  let site, libs, colMap = {};
  async function token() {
    try { return (await pca.acquireTokenSilent({scopes: C.scopes, account})).accessToken; }
    catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) { await pca.acquireTokenRedirect({scopes: C.scopes, account}); }
      throw e;
    }
  }
  async function graph(url, opt = {}) {
    const r = await fetch(url.startsWith("http") ? url : G + url, {
      method: opt.method || "GET",
      headers: {Authorization: "Bearer " + await token(), "Content-Type": "application/json", ...(opt.headers || {})},
      body: opt.body ? JSON.stringify(opt.body) : undefined
    });
    if (!r.ok) { const e = new Error("Graph " + r.status); e.status = r.status; try { e.detail = (await r.json()).error?.message; } catch {} throw e; }
    return r.json();
  }
  async function all(url, opt, max = 2000) {
    let out = [], next = url;
    while (next && out.length < max) { const j = await graph(next, opt); out = out.concat(j.value || []); next = j["@odata.nextLink"]; }
    return out;
  }
  function fieldsOf(lib, f) {
    const m = colMap[lib] || {};
    const g = k => m[k] ? f?.[m[k]] : undefined;
    return {cs: g("cs"), dat: g("dat"), osoba: g("osoba"), rok: g("rok"), orig: g("orig")};
  }
  function libOfUrl(u) {
    const d = decodeURIComponent(u || "");
    for (const l of libs) { const b = decodeURIComponent(l.webUrl); if (d.startsWith(b + "/")) return {lib: l.name, rel: d.slice(b.length + 1)}; }
    return null;
  }
  function parentOfUrl(u) { const x = libOfUrl(u); if (!x) return null; const parts = x.rel.split("/"); parts.pop(); return {lib: x.lib, path: parts.join("/")}; }
  const toItem = (lib, it) => ({
    id: it.id, driveId: it.parentReference?.driveId, name: it.name, folder: !!it.folder,
    childCount: it.folder?.childCount, size: it.size, modified: it.lastModifiedDateTime,
    by: it.lastModifiedBy?.user?.displayName, webUrl: it.webUrl, f: fieldsOf(lib, it.listItem?.fields)
  });
  return {
    demo: false,
    async init() {
      const me = await graph("/me?$select=displayName,userPrincipalName");
      site = await graph(`/sites/${C.siteHost}:${C.sitePath}?$select=id,webUrl,displayName`);
      const drives = await all(`/sites/${site.id}/drives?$select=id,name,webUrl`);
      libs = C.libraries.map(n => drives.find(d => d.name === n)).filter(Boolean);
      await Promise.all(libs.map(async l => {
        try {
          const list = await graph(`/drives/${l.id}/list?$select=id`); l.listId = list.id;
          const cols = await all(`/sites/${site.id}/lists/${list.id}/columns?$select=name,displayName`);
          const m = {};
          for (const c of cols) {
            const d = norm(c.displayName);
            if (!m.cs && d.includes("spis")) m.cs = c.name;
            else if (!m.rok && d.includes("vyrad")) m.rok = c.name;
            else if (!m.orig && d.includes("origin")) m.orig = c.name;
            else if (!m.osoba && (d.includes("osoba") || d.includes("ziak") || d.includes("zamestnan"))) m.osoba = c.name;
            else if (!m.dat && d.startsWith("datum")) m.dat = c.name;
          }
          colMap[l.name] = m;
        } catch { colMap[l.name] = {}; }
      }));
      return {name: me.displayName, upn: me.userPrincipalName};
    },
    libs: () => libs.map(l => ({name: l.name, webUrl: l.webUrl})),
    async children(lib, path) {
      const l = libs.find(x => x.name === lib); if (!l) throw Object.assign(new Error("nolib"), {status: 404});
      const base = path ? `/drives/${l.id}/root:/${encPath(path)}:/children` : `/drives/${l.id}/root/children`;
      const items = await all(base + "?$top=500&$expand=listItem($expand=fields)");
      return items.map(it => toItem(lib, it));
    },
    async folderUrl(lib, path) {
      const l = libs.find(x => x.name === lib);
      if (!path) return l?.webUrl;
      try { return (await graph(`/drives/${l.id}/root:/${encPath(path)}?$select=webUrl`)).webUrl; } catch { return l?.webUrl; }
    },
    async search(q, opts = {}) {
      const body = {requests: [{entityTypes: ["driveItem"], query: {queryString: `${q} path:"${site.webUrl}"`}, from: 0, size: opts.size || 40}]};
      if (opts.sort) body.requests[0].sortProperties = [{name: "LastModifiedTime", isDescending: true}];
      let j;
      try { j = await graph("/search/query", {method: "POST", body}); }
      catch (e) { if (!opts.sort) throw e; delete body.requests[0].sortProperties; j = await graph("/search/query", {method: "POST", body}); }
      const hits = (j.value?.[0]?.hitsContainers || []).flatMap(h => h.hits || []);
      console.info("[archiv] hľadanie:", hits.length, "výsledkov");
      return hits.map(h => {
        const r = h.resource, p = parentOfUrl(r.webUrl), l = libs.find(x => x.id === r.parentReference?.driveId);
        return {id: r.id, driveId: r.parentReference?.driveId, name: r.name, folder: !!r.folder, webUrl: r.webUrl, modified: r.lastModifiedDateTime,
                snippet: h.summary || "", lib: p?.lib || l?.name, path: p?.path || ""};
      }).filter(x => x.lib);
    },
    async recent(n) {
      let r = [];
      try { r = (await this.search("IsDocument:true", {sort: true, size: 25})).filter(x => !x.folder); } catch {}
      if (!r.length) {  // index vyhľadávania ešte nemusí byť hotový – čítame priamo zo zoznamov
        for (const l of libs) {
          if (!l.listId) continue;
          const items = await all(`/sites/${site.id}/lists/${l.listId}/items?$expand=fields($select=FileLeafRef,FSObjType),driveItem($select=id,name,webUrl,lastModifiedDateTime,parentReference)&$top=500`, {}, 3000);
          for (const i of items) {
            if (String(i.fields?.FSObjType) !== "0" || !i.driveItem) continue;
            const p = parentOfUrl(i.driveItem.webUrl);
            r.push({id: i.driveItem.id, driveId: i.driveItem.parentReference?.driveId, name: i.driveItem.name, webUrl: i.driveItem.webUrl,
                    modified: i.driveItem.lastModifiedDateTime, lib: l.name, path: p?.path || ""});
          }
        }
      }
      return r.sort((a, b) => new Date(b.modified) - new Date(a.modified)).slice(0, n);
    },
    async discard(year) {
      const out = [];
      for (const l of libs) {
        const m = colMap[l.name]; if (!m?.rok || !l.listId) continue;
        const sel = `$expand=fields($select=FileRef,FileLeafRef,${m.rok}${m.cs ? "," + m.cs : ""}),driveItem($select=id,webUrl,parentReference)&$top=500`;
        let items;
        try { items = await all(`/sites/${site.id}/lists/${l.listId}/items?${sel}&$filter=fields/${m.rok} le ${year}`, {headers: {Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly"}}); }
        catch { items = (await all(`/sites/${site.id}/lists/${l.listId}/items?${sel}`, {}, 5000)).filter(i => Number(i.fields?.[m.rok]) && Number(i.fields[m.rok]) <= year); }
        for (const i of items) {
          const p = parentOfUrl(i.driveItem?.webUrl);
          out.push({id: i.driveItem?.id, driveId: i.driveItem?.parentReference?.driveId, name: i.fields?.FileLeafRef, webUrl: i.driveItem?.webUrl,
                    rok: i.fields?.[m.rok], cs: m.cs ? i.fields?.[m.cs] : "", lib: l.name, path: p?.path || ""});
        }
      }
      return out.sort((a, b) => a.rok - b.rok || String(a.name).localeCompare(b.name, "sk"));
    },
    async download(it) {
      const j = await graph(`/drives/${it.driveId}/items/${it.id}?$select=id,@microsoft.graph.downloadUrl`);
      return j["@microsoft.graph.downloadUrl"];
    },
    async signOut() { await pca.logoutRedirect({account, postLogoutRedirectUri: location.href.split("#")[0]}); }
  };
}

/* ---------- zdroj údajov: ukážka (bez prihlásenia, vymyslené údaje) ---------- */
function demoSource() {
  const D = window.DEMO, now = Date.now();
  const files = Object.entries(D.files).flatMap(([lib, arr]) => arr.map((f, i) => ({
    id: lib + i, lib, path: f.path, name: f.name, folder: false, size: 90000 + i * 37000, modified: new Date(now - f.ago * 864e5 - 3600e3).toISOString(),
    by: "Ukážkový používateľ", webUrl: "#", f: {cs: f.cs, dat: f.dat, osoba: f.osoba, rok: f.rok, orig: f.orig}
  })));
  const parent = p => p.split("/").slice(0, -1).join("/");
  const kids = (lib, path) => [
    ...D.libs[lib].filter(p => parent(p) === path).map(p => ({id: p, name: p.split("/").pop(), folder: true, webUrl: "#",
      childCount: D.libs[lib].filter(q => parent(q) === p).length + files.filter(f => f.lib === lib && f.path === p).length})),
    ...files.filter(f => f.lib === lib && f.path === path)
  ];
  return {
    demo: true,
    async init() { return {name: "Ukážka", upn: ""}; },
    libs: () => Object.keys(D.libs).map(name => ({name, webUrl: "#"})),
    async children(lib, path) { if (!D.libs[lib]) throw Object.assign(new Error("nolib"), {status: 404}); return kids(lib, path); },
    async folderUrl() { return "#"; },
    async search(q) {
      const n = norm(q).trim();
      return [
        ...files.filter(f => norm(f.name + " " + f.f.cs + " " + f.f.osoba).includes(n)),
        ...Object.entries(D.libs).flatMap(([lib, ps]) => ps.filter(p => norm(info(p.split("/").pop()).title).includes(n))
          .map(p => ({id: p, lib, path: parent(p), name: p.split("/").pop(), folder: true, webUrl: "#"})))
      ].map(x => ({...x, snippet: ""}));
    },
    async recent(n) { return [...files].sort((a, b) => new Date(b.modified) - new Date(a.modified)).slice(0, n); },
    async discard(y) { return files.filter(f => f.f.rok <= y).map(f => ({...f, rok: f.f.rok, cs: f.f.cs})); },
    async download() { return null; },
    async signOut() { ss.set("stkdnDemo", null); location.hash = ""; location.reload(); }
  };
}

/* ---------- zobrazenie ---------- */
let S = null;
const view = $("view");
const route = (lib, path) => "#/k/" + encodeURIComponent(lib) + (path ? "/" + encPath(path) : "");
function crumbs(parts) {
  $("crumbs").innerHTML = [`<a href="#/">Archív STKDN</a>`, ...parts.map(([t, h]) => h ? `<a href="${esc(h)}">${esc(t)}</a>` : `<span>${esc(t)}</span>`)].join("<i>›</i>");
}
const loading = t => { view.innerHTML = `<div class="state">${esc(t || "Načítavam…")}</div>`; };
function fail(e) {
  const msg = e?.status === 403 ? "K tejto časti archívu nemáte oprávnenie." : e?.status === 404 ? "Priečinok sa nenašiel (mohol byť premenovaný alebo presunutý)." : "Nepodarilo sa načítať údaje. Skúste obnoviť stránku.";
  view.innerHTML = `<div class="state err">${esc(msg)}</div>`;
  if (e) console.error(e);
}
function openLink(it, cls = "") {
  const href = S.demo ? "#" : it.webUrl;
  return `<a class="${cls}" href="${esc(href)}" ${S.demo ? 'data-demo="1"' : 'target="_blank" rel="noopener noreferrer"'}>`;
}
function rowLine(it, right, hot) {
  const where = it.path != null ? [it.lib, ...it.path.split("/").filter(Boolean).map(s => info(s).code || info(s).title)].join(" › ") : "";
  return `${openLink(it, "nx" + (hot ? " hot" : "")).replace("<a ", "<a title=\"" + esc(it.name) + "\" ")}<b>${esc(it.name)}</b><em>${esc(right)}</em><small>${esc(where)}</small></a>`;
}

async function home() {
  crumbs([]);
  const libs = S.libs();
  view.innerHTML = `<div class="top">
    <section class="box"><h2><span>Nedávno pridané a upravené</span></h2><div id="rec"><div class="empty">Načítavam…</div></div></section>
    <section class="box"><h2><span>Na vyradenie v roku ${YEAR}</span><small><a href="#/vyradenie">celý zoznam</a></small></h2><div id="vyr"><div class="empty">Načítavam…</div></div></section>
  </div><div id="secs"></div>`;
  S.recent(8).then(r => { $("rec").innerHTML = r.length ? r.map(it => rowLine(it, ago(it.modified))).join("") : `<div class="empty">Zatiaľ žiadne dokumenty.</div>`; })
   .catch(() => { $("rec").innerHTML = `<div class="empty">Zoznam sa nepodarilo načítať.</div>`; });
  S.discard(YEAR).then(r => {
    $("vyr").innerHTML = r.length ? r.slice(0, 8).map(it => rowLine(it, "vyradiť " + it.rok, true)).join("") + (r.length > 8 ? `<a class="nx" href="#/vyradenie"><b>… a ďalšie (${r.length - 8})</b></a>` : "")
      : `<div class="empty">V roku ${YEAR} nie je čo vyradiť.</div>`;
  }).catch(() => { $("vyr").innerHTML = `<div class="empty">Zoznam sa nepodarilo načítať.</div>`; });
  const secs = $("secs");
  for (const l of libs) {
    const box = document.createElement("div");
    const conf = norm(l.name).includes("dover");
    box.innerHTML = `<h3 class="sec"><span>${esc(l.name)}${conf ? " – osobné údaje" : ""}</span><small>${S.demo ? "" : `<a href="${esc(l.webUrl)}" target="_blank" rel="noopener noreferrer">otvoriť v SharePointe</a>`}</small></h3><div class="tiles"><div class="empty">Načítavam…</div></div>`;
    secs.appendChild(box);
    S.children(l.name, "").then(items => {
      const f = items.filter(i => i.folder).sort((a, b) => a.name.localeCompare(b.name, "sk"));
      box.querySelector(".tiles").innerHTML = f.map(i => {
        const n = info(i.name);
        return `<a class="tile${conf ? " conf" : ""}" href="${route(l.name, i.name)}"><span class="code">${esc(n.code || "•")}</span><b>${esc(n.title)}</b><small>${i.childCount != null ? plural(i.childCount, "položka", "položky", "položiek") : ""}</small></a>`;
      }).join("") || `<div class="empty">Knižnica je prázdna.</div>`;
    }).catch(e => { box.querySelector(".tiles").innerHTML = `<div class="empty">${e.status === 403 ? "Bez oprávnenia." : "Nepodarilo sa načítať."}</div>`; });
  }
}

async function folder(lib, path) {
  const parts = path.split("/").filter(Boolean);
  crumbs([[lib, parts.length ? route(lib, "") : null], ...parts.map((p, i) => [info(p).code ? `${info(p).code} ${info(p).title}` : info(p).title, i < parts.length - 1 ? route(lib, parts.slice(0, i + 1).join("/")) : null])]);
  loading();
  let items;
  try { items = await S.children(lib, path); } catch (e) { return fail(e); }
  const name = parts.length ? parts[parts.length - 1] : lib, n = parts.length ? info(name) : {title: lib};
  const meta = [];
  if (n.code && n.code !== "•") meta.push(`<span class="k c">značka ${esc(n.code)}</span>`);
  if (n.plan) {
    if (n.plan.a) meta.push(`<span class="k a">A – archívna hodnota</span>`);
    meta.push(`<span class="k">lehota uloženia ${esc(n.plan.l)} r.</span>`);
    if (n.plan.p) meta.push(`<span class="k d">${esc(n.plan.p)}</span>`);
  }
  const folders = items.filter(i => i.folder).sort((a, b) => a.name.localeCompare(b.name, "sk"));
  const docs = items.filter(i => !i.folder).sort((a, b) => String(b.f?.dat || b.modified).localeCompare(String(a.f?.dat || a.modified)));
  const url = await S.folderUrl(lib, path);
  view.innerHTML = `<div class="fh"><h2>${esc(n.title)}</h2><div class="meta">${meta.join("")}</div><span class="grow"></span>${S.demo ? "" : `<a class="btn ghost sm" href="${esc(url)}" target="_blank" rel="noopener noreferrer">Pridať / upraviť v SharePointe</a>`}</div>
  ${items.length ? `<table><thead><tr>${docs.length ? "<th>Názov</th><th>Číslo spisu</th><th>Dátum</th><th>Osoba</th><th>Vyradiť v r.</th><th>Originál</th><th></th>" : "<th colspan=\"7\">Priečinky</th>"}</tr></thead><tbody>
  ${folders.map(i => { const x = info(i.name); return `<tr class="fold"><td class="nm" colspan="6"><a href="${route(lib, (path ? path + "/" : "") + i.name)}"><span class="ic">▸</span>${esc(x.code && x.code !== "•" ? x.code + " · " + x.title : x.title)}</a><small>${i.childCount != null ? plural(i.childCount, "položka", "položky", "položiek") : ""}</small></td><td></td></tr>`; }).join("")}
  ${docs.map(i => { const f = i.f || {}, hot = f.rok && Number(f.rok) <= YEAR; return `<tr class="${hot ? "hot" : ""}">
    <td class="nm">${openLink(i)}<span class="ic">${esc((i.name.split(".").pop() || "").slice(0, 4).toUpperCase())}</span>${esc(i.name)}</a><small>${esc(kb(i.size))}${i.modified ? " · upravené " + esc(fmtD(i.modified)) : ""}${i.by ? " · " + esc(i.by) : ""}</small></td>
    <td class="num" data-l="Číslo spisu">${esc(f.cs || "")}</td><td class="num" data-l="Dátum">${esc(f.dat ? fmtD(f.dat) : "")}</td><td data-l="Osoba">${esc(f.osoba || "")}</td>
    <td class="num" data-l="Vyradiť v r.">${esc(f.rok || "")}${hot ? ' <span class="k y">na vyradenie</span>' : ""}</td><td data-l="Originál">${esc(f.orig || "")}</td>
    <td class="ac"><button class="btn ghost sm" type="button" data-dl="${esc(i.id)}">Stiahnuť</button></td></tr>`; }).join("")}
  </tbody></table>` : `<div class="state">Priečinok je zatiaľ prázdny.</div>`}`;
  view.querySelectorAll("[data-dl]").forEach(b => b.addEventListener("click", () => download(docs.find(d => d.id === b.dataset.dl))));
}

async function search(q) {
  $("q").value = q;
  crumbs([["Hľadanie: " + q, null]]);
  loading("Hľadám…");
  let r;
  try { r = await S.search(q); } catch (e) { return fail(e); }
  const snip = s => esc(s).replace(/&lt;c0&gt;/g, "<mark class=\"hl\">").replace(/&lt;\/c0&gt;/g, "</mark>").replace(/&lt;ddd\/&gt;/g, " … ");
  view.innerHTML = `<div class="fh"><h2>Výsledky hľadania</h2><div class="meta"><span class="k">${plural(r.length, "výsledok", "výsledky", "výsledkov")}</span></div></div>
  ${r.length ? `<table><thead><tr><th>Názov</th><th>Kde je uložený</th><th>Upravené</th></tr></thead><tbody>${r.map(i => {
    const where = [i.lib, ...(i.path || "").split("/").filter(Boolean).map(s => info(s).code || info(s).title)].join(" › ");
    const link = i.folder ? `<a href="${route(i.lib, (i.path ? i.path + "/" : "") + i.name)}"><span class="ic">▸</span>` : openLink(i) + `<span class="ic">${esc((i.name.split(".").pop() || "").slice(0, 4).toUpperCase())}</span>`;
    return `<tr${i.folder ? ' class="fold"' : ""}><td class="nm">${link}${esc(i.folder ? info(i.name).title : i.name)}</a>${i.snippet ? `<small>${snip(i.snippet)}</small>` : ""}</td>
      <td data-l="Kde"><a href="${route(i.lib, i.path || "")}">${esc(where)}</a></td><td class="num" data-l="Upravené">${esc(i.modified ? fmtD(i.modified) : "")}</td></tr>`;
  }).join("")}</tbody></table>` : `<div class="state">Nič sa nenašlo. Skúste iné slovo alebo číslo spisu. Nové dokumenty sa do hľadania dostanú zvyčajne do 15 minút.</div>`}`;
}

async function discardPage() {
  crumbs([["Na vyradenie", null]]);
  loading();
  let r;
  try { r = await S.discard(YEAR); } catch (e) { return fail(e); }
  view.innerHTML = `<div class="fh"><h2>Na vyradenie v roku ${YEAR}</h2><div class="meta"><span class="k y">${plural(r.length, "dokument", "dokumenty", "dokumentov")}</span></div></div>
  <p class="lead">Dokumenty, ktorým uplynula lehota uloženia. Pred zničením treba vyraďovacie konanie a súhlas Štátneho archívu v Trnave (značka VO). Dokumenty so znakom A sa nezničia – odovzdajú sa archívu.</p>
  ${r.length ? `<table><thead><tr><th>Názov</th><th>Číslo spisu</th><th>Vyradiť v r.</th><th>Kde je uložený</th></tr></thead><tbody>${r.map(i => {
    const where = [i.lib, ...(i.path || "").split("/").filter(Boolean).map(s => info(s).code || info(s).title)].join(" › ");
    return `<tr><td class="nm">${openLink(i)}${esc(i.name)}</a></td><td class="num" data-l="Číslo spisu">${esc(i.cs || "")}</td><td class="num" data-l="Vyradiť v r.">${esc(i.rok)}</td><td data-l="Kde"><a href="${route(i.lib, i.path)}">${esc(where)}</a></td></tr>`;
  }).join("")}</tbody></table>` : `<div class="state">V roku ${YEAR} nie je čo vyradiť.</div>`}`;
}

async function download(it) {
  if (!it) return;
  if (S.demo) return note("V ukážke sa súbory nesťahujú – po prihlásení sa stiahne skutočný dokument.");
  try { const u = await S.download(it); if (u) location.href = u; } catch (e) { note("Súbor sa nepodarilo stiahnuť."); console.error(e); }
}
function note(t) {
  let n = $("note"); if (!n) { n = document.createElement("div"); n.id = "note"; n.setAttribute("role", "status");
    document.body.appendChild(n); }
  n.textContent = t; n.hidden = false; clearTimeout(n._t); n._t = setTimeout(() => n.hidden = true, 3500);
}

function router() {
  if (!S) return;
  const h = location.hash.replace(/^#\/?/, "");
  window.scrollTo(0, 0);
  if (h.startsWith("k/")) { const [lib, ...rest] = h.slice(2).split("/"); return folder(decodeURIComponent(lib), decPath(rest.join("/"))); }
  if (h.startsWith("hladat/")) return search(decodeURIComponent(h.slice(7)));
  if (h === "vyradenie") return discardPage();
  return home();
}

async function enter(src) {
  S = src;
  $("gate").hidden = true; $("app").hidden = false;
  loading("Pripájam sa k archívu…");
  try {
    const me = await S.init();
    $("whoName").textContent = me.name + (me.upn ? " · " + me.upn : "");
    $("who").hidden = false; $("demoTag").hidden = !S.demo;
  } catch (e) { return fail(e); }
  router();
}

/* ---------- štart a prihlásenie ---------- */
async function loadDemo() {
  if (!window.DEMO) await new Promise((ok, ko) => { const s = document.createElement("script"); s.src = "demo.js"; s.onload = ok; s.onerror = ko; document.head.appendChild(s); });
  ss.set("stkdnDemo", "1");
  enter(demoSource());
}
async function start() {
  $("sf").addEventListener("submit", e => { e.preventDefault(); const q = $("q").value.trim(); if (q) location.hash = "#/hladat/" + encodeURIComponent(q); });
  $("out").addEventListener("click", () => S?.signOut());
  $("tryDemo").addEventListener("click", loadDemo);
  document.addEventListener("click", e => { const a = e.target.closest("a[data-demo]"); if (a) { e.preventDefault(); note("V ukážke sa dokumenty neotvárajú – po prihlásení sa otvoria v prehliadači."); } });
  window.addEventListener("hashchange", router);

  let pca = null;
  if (C.clientId) {
    pca = new msal.PublicClientApplication({
      auth: {clientId: C.clientId, authority: "https://login.microsoftonline.com/" + (C.tenantId || "organizations"), redirectUri: new URL("redirect.html", location.href).href},
      cache: {cacheLocation: "sessionStorage"}
    });
    try {
      await pca.initialize();
      const res = await pca.handleRedirectPromise();
      const acc = res?.account || pca.getAllAccounts()[0];
      if (acc) { pca.setActiveAccount(acc); ss.set("stkdnDemo", null); return enter(liveSource(pca, acc)); }
    } catch (e) { $("err").textContent = "Prihlásenie sa nepodarilo. Skúste to znova."; $("err").hidden = false; console.error(e); }
  }
  if (ss.get("stkdnDemo")) return loadDemo();
  $("gate").hidden = false;
  $("signin").addEventListener("click", () => {
    if (!pca) { $("err").textContent = "Prihlásenie začne fungovať po registrácii aplikácie v Microsoft Entra. Zatiaľ si pozrite ukážku."; $("err").hidden = false; return; }
    pca.loginRedirect({scopes: C.scopes, prompt: "select_account", redirectStartPage: location.href});
  });
}
start();
})();
