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
const SPECIAL = {"00_Na-spracovanie": "Na spracovanie", "00_Registraturny-dennik-export": "Registratúrny denník (export)", "00_Tlaciva-a-vzory": "Tlačivá a vzory",
  "00_Pravidla-archivu": "Pravidlá archívu", "01_Zapisnice": "Zápisnice"};
const TITLES = {"Pedagogicka-rada": "Pedagogická rada", "Umelecka-rada": "Umelecká rada", "Rada-skoly": "Rada školy", "Rodicovske-zdruzenie": "Rodičovské združenie",
  "Predmetova-komisia": "Predmetová komisia", "Predmetove-komisie": "Predmetové komisie", "Metodicke-zdruzenie": "Metodické združenie", "Metodicke-zdruzenia": "Metodické združenia",
  "Porady-riaditela": "Porady riaditeľa", "Na-zverejnenie-anonymizovane": "Na zverejnenie (anonymizované)", "Pre-zakonnych-zastupcov": "Pre zákonných zástupcov",
  "Pre-triednych-ucitelov": "Pre triednych učiteľov", "Pre-zamestnancov": "Pre zamestnancov"};
function info(name) {
  if (SPECIAL[name]) return {code: "•", title: SPECIAL[name]};
  if (TITLES[name]) return {code: "", title: TITLES[name]};
  const m = /^([A-Z]{1,2}\d{0,2})_(.+)$/.exec(name);
  if (m) {
    const c = m[1];
    if (P.codes[c]) return {code: c, title: P.codes[c].t, plan: P.codes[c]};
    if (P.sections[c]) return {code: c, title: P.sections[c], section: true};
  }
  return {code: "", title: name.replace(/[_-]+/g, " ")};
}

/* obrázky hlavných priečinkov (Lucide, licencia ISC – lucide.dev) */
const ICONS = {
  "00_Na-spracovanie": '<polyline points="22 12 16 12 14 15 10 15 8 12 2 12"/><path d="M5.45 5.11 2 12v6a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2v-6l-3.45-6.89A2 2 0 0 0 16.76 4H7.24a2 2 0 0 0-1.79 1.11"/>',
  "00_Pravidla-archivu": '<path d="M12 3v18"/><path d="m19 8 3 8a5 5 0 0 1-6 0zV7"/><path d="M3 7h1a17 17 0 0 0 8-2 17 17 0 0 0 8 2h1"/><path d="m5 8 3 8a5 5 0 0 1-6 0zV7"/><path d="M7 21h10"/>',
  "00_Tlaciva-a-vzory": '<rect width="8" height="4" x="8" y="2" rx="1" ry="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="M12 11h4"/><path d="M12 16h4"/><path d="M8 11h.01"/><path d="M8 16h.01"/>',
  "00_Registraturny-dennik-export": '<path d="M13.4 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-7.4"/><path d="M2 6h4"/><path d="M2 10h4"/><path d="M2 14h4"/><path d="M2 18h4"/><path d="M21.378 5.626a1 1 0 1 0-3.004-3.004l-5.01 5.012a2 2 0 0 0-.506.854l-.837 2.87a.5.5 0 0 0 .62.62l2.87-.837a2 2 0 0 0 .854-.506z"/>',
  "01_Zapisnice": '<path d="M14.364 13.634a2 2 0 0 0-.506.854l-.837 2.87a.5.5 0 0 0 .62.62l2.87-.837a2 2 0 0 0 .854-.506l4.013-4.009a1 1 0 0 0-3.004-3.004z"/><path d="M14.487 7.858A1 1 0 0 1 14 7V2"/><path d="M20 19.645V20a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l2.516 2.516"/><path d="M8 18h1"/>',
  "A": '<path d="M12 12h.01"/><path d="M16 6V4a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v2"/><path d="M22 13a18.15 18.15 0 0 1-20 0"/><rect width="20" height="14" x="2" y="6" rx="2"/>',
  "C": '<path d="M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z"/><path d="m9 12 2 2 4-4"/>',
  "E": '<path d="M11 6a13 13 0 0 0 8.4-2.8A1 1 0 0 1 21 4v12a1 1 0 0 1-1.6.8A13 13 0 0 0 11 14H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2z"/><path d="M6 14a12 12 0 0 0 2.4 7.2 2 2 0 0 0 3.2-2.4A8 8 0 0 1 10 14"/><path d="M8 6v8"/>',
  "G": '<path d="M13.744 17.736a6 6 0 1 1-7.48-7.48"/><path d="M15 6h1v4"/><path d="m6.134 14.768.866-.5 2 3.464"/><circle cx="16" cy="8" r="6"/>',
  "L": '<path d="M10 12h4"/><path d="M10 8h4"/><path d="M14 21v-3a2 2 0 0 0-4 0v3"/><path d="M6 10H4a2 2 0 0 0-2 2v7a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V9a2 2 0 0 0-2-2h-2"/><path d="M6 21V5a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v16"/>',
  "P": '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><path d="M16 3.128a4 4 0 0 1 0 7.744"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><circle cx="9" cy="7" r="4"/>',
  "S": '<path d="M21.42 10.922a1 1 0 0 0-.019-1.838L12.83 5.18a2 2 0 0 0-1.66 0L2.6 9.08a1 1 0 0 0 0 1.832l8.57 3.908a2 2 0 0 0 1.66 0z"/><path d="M22 10v6"/><path d="M6 12.5V16a6 3 0 0 0 12 0v-3.5"/>',
  "T": '<path d="M3 2v7c0 1.1.9 2 2 2h4a2 2 0 0 0 2-2V2"/><path d="M7 2v20"/><path d="M21 15V2a5 5 0 0 0-5 5v6c0 1.1.9 2 2 2zm0 0v7"/>',
  "V": '<path d="M15 2h-4a2 2 0 0 0-2 2v11a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V8"/><path d="M16.706 2.706A2.4 2.4 0 0 0 15 2v5a1 1 0 0 0 1 1h5a2.4 2.4 0 0 0-.706-1.706z"/><path d="M5 7a2 2 0 0 0-2 2v11a2 2 0 0 0 2 2h8a2 2 0 0 0 1.732-1"/>',
  "Y": '<rect width="20" height="14" x="2" y="3" rx="2"/><line x1="8" x2="16" y1="21" y2="21"/><line x1="12" x2="12" y1="17" y2="21"/>',
  "Z": '<path d="M4 10a4 4 0 0 1 4-4h8a4 4 0 0 1 4 4v10a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2z"/><path d="M8 10h8"/><path d="M8 18h8"/><path d="M8 22v-6a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v6"/><path d="M9 6V4a2 2 0 0 1 2-2h2a2 2 0 0 1 2 2v2"/>',
  "predpisy": '<path d="M10 2v7.751a.25.25 0 0 0 .407.195l2.28-1.834a.5.5 0 0 1 .627 0l2.28 1.834A.25.25 0 0 0 16 9.751V2"/><path d="M4 19.5v-15A2.5 2.5 0 0 1 6.5 2H19a1 1 0 0 1 1 1v18a1 1 0 0 1-1 1H6.5a1 1 0 0 1 0-5H20"/>',
  "inspekcia": '<rect width="8" height="4" x="8" y="2" rx="1" ry="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="m9 14 2 2 4-4"/>'
};
const svg = p => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${p}</svg>`;
const secIcon = (name, n) => { const p = ICONS[name] || (n.section && ICONS[n.code]); return p ? svg(p) : ""; };

/* ---------- stĺpce v SharePointe (interné názvy) a predpony archívneho čísla ---------- */
const WORK = "_Pracovne-Word";  // skrytý priečinok s Word verziami podpísaných PDF (portál ho nezobrazuje)
const COLS = {sig: "Podpis", signer: "Podpisal", cs: "CisloSpisu", rok: "RokVyradenia", orig: "OriginalUlozeny", osoba: "Osoba", dat: "DatumDokumentu",
              arch: "ArchivneCislo", edu: "CisloEduPage", pred: "CisloPredpisu", lehota: "LehotaUlozenia", reg: "ZaevidovatEduPage", insp: "Inspekcia"};
const KEEP = "NEMAZAŤ – odovzdané inšpekcii";  // text v stĺpci Inspekcia; vidno ho aj priamo v SharePointe
const KEEP_REC = "NEMAZAŤ – zoznam odovzdaných dokumentov";
const PREFIX = {"Archív": "ARCH", "Dôverné": "DOV"};
const INS = {lib: "Archív", path: "A_Agenda-riadenia/AJ_Spravy-Statnej-skolskej-inspekcie-a-stat", rec: "_odovzdane.json"};  // každá inšpekcia = podpriečinok; rec = zoznam odkazov na odovzdané dokumenty (portál ho skrýva)

async function inChunks(list, n, fn) { const out = []; for (let k = 0; k < list.length; k += n) out.push(...await Promise.all(list.slice(k, k + n).map(fn))); return out; }
const same = (a, b) => { if (a.byteLength !== b.byteLength) return false; const x = new Uint8Array(a), y = new Uint8Array(b); return x.every((v, k) => v === y[k]); };

/* ---------- zdroj údajov: Microsoft Graph ---------- */
function liveSource(pca, account) {
  const G = "https://graph.microsoft.com/v1.0";
  let site, libs, colMap = {}, numCache = null;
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
    return {cs: g("cs"), dat: g("dat"), osoba: g("osoba"), rok: g("rok"), orig: g("orig"), sig: g("sig"), signer: g("signer"),
            arch: g("arch"), edu: g("edu"), pred: g("pred"), lehota: g("lehota"), reg: g("reg"), insp: g("insp")};
  }
  function libOfUrl(u) {
    const d = decodeURIComponent(u || "");
    for (const l of libs) { const b = decodeURIComponent(l.webUrl); if (d.startsWith(b + "/")) return {lib: l.name, rel: d.slice(b.length + 1)}; }
    return null;
  }
  function parentOfRef(ref, u) {  // FileRef = cesta na serveri, spoľahlivejšia než webUrl z položiek zoznamu
    const d = String(ref || "");
    for (const l of libs) { const b = decodeURIComponent(new URL(l.webUrl).pathname); if (d.startsWith(b + "/")) { const parts = d.slice(b.length + 1).split("/"); parts.pop(); return {lib: l.name, path: parts.join("/")}; } }
    return parentOfUrl(u);
  }
  function parentOfUrl(u) { const x = libOfUrl(u); if (!x) return null; const parts = x.rel.split("/"); parts.pop(); return {lib: x.lib, path: parts.join("/")}; }
  const toItem = (lib, it) => ({
    id: it.id, driveId: it.parentReference?.driveId, parentId: it.parentReference?.id, lib, name: it.name, folder: !!it.folder,
    childCount: it.folder?.childCount, size: it.size, modified: it.lastModifiedDateTime,
    by: it.lastModifiedBy?.user?.displayName, webUrl: it.webUrl, hash: it.file?.hashes?.quickXorHash, f: fieldsOf(lib, it.listItem?.fields)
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
          for (const [k, n] of Object.entries(COLS)) if (cols.some(c => c.name === n)) m[k] = n;
          for (const c of cols) {
            if (Object.values(m).includes(c.name)) continue;
            const d = norm(c.displayName);
            if (!m.arch && d.startsWith("archivne")) { m.arch = c.name; continue; }
            if (!m.edu && d.includes("edupage")) { m.edu = c.name; continue; }
            if (!m.pred && d.includes("predpis")) { m.pred = c.name; continue; }
            if (!m.lehota && (d.includes("lehota") || d.includes("znak hodnoty"))) { m.lehota = c.name; continue; }
            if (!m.sig && d === "podpis") m.sig = c.name;
            else if (!m.signer && d.startsWith("podpisal")) m.signer = c.name;
            else if (!m.cs && d.includes("spis")) m.cs = c.name;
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
    /* veľkosť priečinka SharePoint dopočítava až po čase, preto sa pri veľkosti 0 pozrie aj dovnútra */
    async hasFile(driveId, id) {
      const kids = await all(`/drives/${driveId}/items/${id}/children?$top=500&$select=id,size,folder`);
      if (kids.some(i => !i.folder || i.size > 0)) return true;
      for (const k of kids) if (k.folder.childCount && await this.hasFile(driveId, k.id)) return true;
      return false;
    },
    async markEmpty(lib, items) {
      const l = libs.find(x => x.name === lib);
      await Promise.all(items.filter(i => i.folder && i.size === 0).map(async i => { try { i.empty = !i.childCount || !await this.hasFile(l.id, i.id); } catch (e) { console.error(e); i.empty = false; } }));
      return items;
    },
    async children(lib, path) {
      const l = libs.find(x => x.name === lib); if (!l) throw Object.assign(new Error("nolib"), {status: 404});
      const base = path ? `/drives/${l.id}/root:/${encPath(path)}:/children` : `/drives/${l.id}/root/children`;
      const items = await all(base + "?$top=500&$expand=listItem($expand=fields)");
      return this.markEmpty(lib, items.filter(it => !it.name.startsWith("_")).map(it => toItem(lib, it)));  // "_Pracovne-Word" = skryté pracovné kópie
    },
    async dirs(lib, path) {  // iba podpriečinky, bez stĺpcov (rýchle načítanie stromu)
      const l = libs.find(x => x.name === lib);
      const base = path ? `/drives/${l.id}/root:/${encPath(path)}:/children` : `/drives/${l.id}/root/children`;
      return this.markEmpty(lib, (await all(base + "?$top=500&$select=id,name,size,folder")).filter(i => i.folder && !i.name.startsWith("_")).map(i => ({id: i.id, name: i.name, folder: true, size: i.size, childCount: i.folder.childCount})));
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
      }).filter(x => x.lib && !String(x.path).startsWith(WORK) && x.name !== INS.rec);
    },
    async recent(n) {
      let r = [];
      try { r = (await this.search("IsDocument:true", {sort: true, size: 25})).filter(x => !x.folder); } catch {}
      if (!r.length) {  // index vyhľadávania ešte nemusí byť hotový – čítame priamo zo zoznamov
        for (const l of libs) {
          if (!l.listId) continue;
          const items = await all(`/sites/${site.id}/lists/${l.listId}/items?$expand=fields($select=FileLeafRef,FileRef,FSObjType),driveItem($select=id,name,webUrl,lastModifiedDateTime,parentReference)&$top=500`, {}, 3000);
          for (const i of items) {
            if (String(i.fields?.FSObjType) !== "0" || !i.driveItem) continue;
            const p = parentOfRef(i.fields?.FileRef, i.driveItem.webUrl);
            r.push({id: i.driveItem.id, driveId: i.driveItem.parentReference?.driveId, name: i.driveItem.name, webUrl: i.driveItem.webUrl,
                    modified: i.driveItem.lastModifiedDateTime, lib: l.name, path: p?.path || ""});
            if (r[r.length - 1].path.startsWith(WORK) || i.driveItem.name === INS.rec) r.pop();
          }
        }
      }
      return r.sort((a, b) => new Date(b.modified) - new Date(a.modified)).slice(0, n);
    },
    async discard(year) {
      const out = [];
      for (const l of libs) {
        const m = colMap[l.name]; if (!m?.rok || !l.listId) continue;
        const sel = `$expand=fields($select=FileRef,FileLeafRef,${m.rok}${m.cs ? "," + m.cs : ""}${m.insp ? "," + m.insp : ""}),driveItem($select=id,webUrl,parentReference)&$top=500`;
        let items;
        try { items = await all(`/sites/${site.id}/lists/${l.listId}/items?${sel}&$filter=fields/${m.rok} le ${year}`, {headers: {Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly"}}); }
        catch { items = (await all(`/sites/${site.id}/lists/${l.listId}/items?${sel}`, {}, 5000)).filter(i => Number(i.fields?.[m.rok]) && Number(i.fields[m.rok]) <= year); }
        for (const i of items) {
          const p = parentOfRef(i.fields?.FileRef, i.driveItem?.webUrl);
          out.push({id: i.driveItem?.id, driveId: i.driveItem?.parentReference?.driveId, name: i.fields?.FileLeafRef, webUrl: i.driveItem?.webUrl,
                    rok: i.fields?.[m.rok], cs: m.cs ? i.fields?.[m.cs] : "", f: {insp: m.insp ? i.fields?.[m.insp] : ""}, lib: l.name, path: p?.path || ""});
        }
      }
      return out.sort((a, b) => a.rok - b.rok || String(a.name).localeCompare(b.name, "sk"));
    },
    async download(it) {
      // pozor: "$select=@microsoft.graph.downloadUrl" Graph ignoruje – správne je content.downloadUrl
      const j = await graph(`/drives/${it.driveId}/items/${it.id}?$select=id,content.downloadUrl`);
      const u = j["@microsoft.graph.downloadUrl"]; if (!u) throw new Error("no downloadUrl");
      return u;
    },
    async editUrl(it) {  // úprava v programe Word/Excel/PowerPoint pre web
      const j = await graph(`/drives/${it.driveId}/items/${it.id}?$select=webUrl,sharepointIds`);
      const uid = j.sharepointIds?.listItemUniqueId;
      return {file: j.webUrl, web: uid ? `${site.webUrl}/_layouts/15/Doc.aspx?sourcedoc=${encodeURIComponent("{" + uid + "}")}&action=edit` : j.webUrl + "?web=1"};
    },
    async preview(it) {  // zobrazenie priamo v portáli – bez samostatného prihlásenia do SharePointu
      const j = await graph(`/drives/${it.driveId}/items/${it.id}/preview`, {method: "POST", body: {}});
      return j.getUrl ? j.getUrl + (j.getUrl.includes("?") ? "&" : "?") + "nb=true" : null;
    },
    async getBlob(it) {
      const u = await this.download(it);
      const r = await fetch(u); if (!r.ok) throw new Error("download " + r.status);
      return r.blob();
    },
    async assignArch(lib, driveId, itemId) {
      const m = colMap[lib] || {}, pre = PREFIX[lib]; if (!m.arch || !pre) return null;
      const li = await graph(`/drives/${driveId}/items/${itemId}/listItem?$select=id&$expand=fields($select=${m.arch})`);
      if (li.fields?.[m.arch]) return li.fields[m.arch];
      const v = pre + "-" + String(li.id).padStart(4, "0");
      await graph(`/drives/${driveId}/items/${itemId}/listItem/fields`, {method: "PATCH", body: {[m.arch]: v}});
      return v;
    },
    async predpisy() {
      const rows = await this.rows(), best = new Map();
      const key = p => { const m = /^(\d+)\/(\d{4})/.exec(String(p)); return m ? [Number(m[2]), Number(m[1])] : [0, 0]; };
      for (const r of rows) {
        const p = String(r.f.pred || "").trim(); if (!p || /príloha/i.test(p)) continue;
        const cur = best.get(p), score = x => (/\.pdf$/i.test(x.name) ? 2 : 0) + (/sken|verzia z webu|na podpis|návrh/i.test(x.name) ? -3 : 0);
        if (!cur || score(r) > score(cur)) best.set(p, r);
      }
      return [...best.values()].sort((a, b) => { const x = key(a.f.pred), y = key(b.f.pred); return y[0] - x[0] || x[1] - y[1]; });
    },
    async findNumbers(q) {
      const s = norm(q).replace(/\s+/g, ""); if (!/\d/.test(s)) return [];
      return (await this.rows()).filter(r => r.key.includes(s));
    },
    async rows() {
      if (!numCache || Date.now() - numCache.t > 120000) {
        const rows = [];
        for (const l of libs) {
          const m = colMap[l.name]; if (!l.listId || !m) continue;
          const fl = ["FileLeafRef", "FileRef", "FSObjType", m.arch, m.cs, m.edu, m.pred, m.insp].filter(Boolean).join(",");
          const items = await all(`/sites/${site.id}/lists/${l.listId}/items?$expand=fields($select=${fl}),driveItem($select=id,name,webUrl,lastModifiedDateTime,parentReference)&$top=500`, {}, 5000);
          for (const i of items) {
            if (String(i.fields?.FSObjType) !== "0" || !i.driveItem || i.driveItem.name === INS.rec) continue;
            const p = parentOfRef(i.fields?.FileRef, i.driveItem.webUrl), f = fieldsOf(l.name, i.fields);
            rows.push({id: i.driveItem.id, driveId: i.driveItem.parentReference?.driveId, name: i.driveItem.name, webUrl: i.driveItem.webUrl,
                       modified: i.driveItem.lastModifiedDateTime, lib: l.name, path: p?.path || "", f,
                       key: [f.arch, f.cs, f.edu, f.pred].filter(Boolean).map(x => norm(String(x)).replace(/\s+/g, "")).join("|")});
          }
        }
        numCache = {t: Date.now(), rows};
      }
      return numCache.rows;
    },
    async upload(lib, path, filename, blob, keep = false) {  // keep = existujúci súbor s rovnakým názvom sa neprepíše (chyba 409)
      const l = libs.find(x => x.name === lib);
      const p = (path ? encPath(path) + "/" : "") + encodeURIComponent(filename);
      const r = await fetch(`${G}/drives/${l.id}/root:/${p}:/content${keep ? "?@microsoft.graph.conflictBehavior=fail" : ""}`, {method: "PUT", headers: {Authorization: "Bearer " + await token(), "Content-Type": blob.type || "application/octet-stream"}, body: blob});
      if (!r.ok) { const e = new Error("upload " + r.status); e.status = r.status; throw e; }
      const up = await r.json(); numCache = null;
      try { up.arch = await this.assignArch(lib, up.parentReference?.driveId || l.id, up.id); } catch (e) { console.error("[archiv] archívne číslo", e); }
      return up;
    },
    async sibling(it, ext) {  // rovnomenný súbor s inou príponou v tom istom priečinku (napr. Word k PDF)
      const base = it.name.replace(/\.[^.]+$/, "");
      let path = null; try { path = await this.parentPath(it); } catch {}
      for (const e of [].concat(ext)) {
        const tries = [`/drives/${it.driveId}/items/${it.parentId}:/${encodeURIComponent(base + "." + e)}`];
        if (path !== null) tries.push(`/drives/${it.driveId}/root:/${encPath([WORK, path, base + "." + e].filter(Boolean).join("/"))}`);
        for (const t of tries) {
          try { const j = await graph(t + "?$select=id,name,parentReference");
            if (j?.id) return {id: j.id, name: j.name, driveId: j.parentReference?.driveId || it.driveId, parentId: j.parentReference?.id, lib: it.lib, f: {}}; } catch {}
        }
      }
      return null;
    },
    async putWork(it, file) {  // uloží Word ako skrytú pracovnú kópiu k PDF (bez archívneho čísla)
      const path = await this.parentPath(it), base = it.name.replace(/\.[^.]+$/, ""), ext = (file.name.split(".").pop() || "docx").toLowerCase();
      const p = encPath([WORK, path, base + "." + ext].filter(Boolean).join("/"));
      const r = await fetch(`${G}/drives/${it.driveId}/root:/${p}:/content`, {method: "PUT", headers: {Authorization: "Bearer " + await token(), "Content-Type": file.type || "application/octet-stream"}, body: file});
      if (!r.ok) throw new Error("upload " + r.status); const j = await r.json();
      return {id: j.id, name: j.name, driveId: j.parentReference?.driveId || it.driveId, parentId: j.parentReference?.id, lib: it.lib, f: {}};
    },
    async pdfOf(it) {  // Word → PDF (prevod robí Microsoft 365)
      const r = await fetch(`${G}/drives/${it.driveId}/items/${it.id}/content?format=pdf`, {headers: {Authorization: "Bearer " + await token()}});
      if (!r.ok) throw new Error("pdf " + r.status); return r.blob();
    },
    async parentPath(it) {
      const j = await graph(`/drives/${it.driveId}/items/${it.id}?$select=parentReference`);
      return decodeURIComponent(String(j.parentReference?.path || "").replace(/^.*?root:\/?/, ""));
    },
    async curVersion(it) { const j = await graph(`/drives/${it.driveId}/items/${it.id}/versions?$select=id`); return j.value?.[0]?.id; },
    async restoreVersion(it, ver) { await graph(`/drives/${it.driveId}/items/${it.id}/versions/${encodeURIComponent(ver)}/restoreVersion`, {method: "POST"}); },
    async putContent(it, blob) {
      const r = await fetch(`${G}/drives/${it.driveId}/items/${it.id}/content`, {method: "PUT", headers: {Authorization: "Bearer " + await token(), "Content-Type": blob.type || "application/octet-stream"}, body: blob});
      if (!r.ok) { const e = new Error("upload " + r.status); e.status = r.status; throw e; } return r.json();
    },
    async replace(it, file) {  // nový obsah, ten istý dokument; Word si nesie vlastné údaje, preto sa stĺpce vrátia na pôvodné
      const names = Object.values(colMap[it.lib] || {}), read = async () => (await graph(`/drives/${it.driveId}/items/${it.id}/listItem?$select=id&$expand=fields`)).fields || {};
      const old = await read(); await this.putContent(it, file); numCache = null;
      const now = await read(), back = {};
      for (const n of names) if ((old[n] ?? null) !== (now[n] ?? null)) back[n] = old[n] ?? null;
      if (Object.keys(back).length) await graph(`/drives/${it.driveId}/items/${it.id}/listItem/fields`, {method: "PATCH", body: back});
    },
    async setFields(lib, driveId, itemId, vals) {
      const m = colMap[lib] || {}, body = {};
      for (const [k, v] of Object.entries(vals)) if (m[k]) body[m[k]] = v;
      if (!Object.keys(body).length) throw new Error("Stĺpce Podpis/Podpísal v knižnici chýbajú.");
      return graph(`/drives/${driveId}/items/${itemId}/listItem/fields`, {method: "PATCH", body});
    },
    /* inšpekcie: v priečinku AJ má každá svoj podpriečinok; odovzdané dokumenty sú len odkazy (id + verzia), nie kópie */
    async insRead(id) {
      const l = libs.find(x => x.name === INS.lib);
      let j; try { j = await graph(`/drives/${l.id}/root:/${encPath(`${INS.path}/${id}/${INS.rec}`)}?$select=id,content.downloadUrl`); }
      catch (e) { if (e.status === 404) return {v: 1, given: []}; throw e; }
      const r = await fetch(j["@microsoft.graph.downloadUrl"], {cache: "no-store"}); if (!r.ok) throw new Error("download " + r.status);
      return r.json();
    },
    async insWrite(id, rec) {
      const l = libs.find(x => x.name === INS.lib);
      const r = await fetch(`${G}/drives/${l.id}/root:/${encPath(`${INS.path}/${id}/${INS.rec}`)}:/content`, {method: "PUT", headers: {Authorization: "Bearer " + await token(), "Content-Type": "application/json"}, body: JSON.stringify(rec, null, 1)});
      if (!r.ok) throw new Error("upload " + r.status);
      if (r.status === 201) await this.insMark({lib: INS.lib, driveId: l.id, id: (await r.json()).id}, true, KEEP_REC);
    },
    async inspections() {
      const dirs = (await this.children(INS.lib, INS.path)).filter(i => i.folder).sort((a, b) => b.name.localeCompare(a.name, "sk"));
      return Promise.all(dirs.map(async d => {
        const [files, rec] = await Promise.all([this.children(INS.lib, INS.path + "/" + d.name), this.insRead(d.name)]);
        return {id: d.name, title: d.name, got: files.filter(i => !i.folder && !rec.given.some(g => g.id === i.id)), given: rec.given};
      }));
    },
    async inspection(id) {
      const [files, rec] = await Promise.all([this.children(INS.lib, INS.path + "/" + id), this.insRead(id)]);
      let fixed = false;
      const given = await inChunks(rec.given, 8, async g => {
        let it = null;
        const get = async (d, i) => graph(`/drives/${d}/items/${i}?$expand=listItem($expand=fields)`);
        try { it = await get(g.driveId, g.id); }
        catch (e) {
          if (e.status !== 404 && e.status !== 403) throw e;
          const r = g.arch && (await this.rows()).find(x => x.f.arch === g.arch);  // dokument presunutý do inej knižnice – nájde sa podľa archívneho čísla
          if (r) try { it = await get(r.driveId, r.id); } catch {}
        }
        if (!it) return {...g, doc: null};
        const doc = toItem(g.lib, it), p = parentOfUrl(it.webUrl);
        const ref = decodeURIComponent(String(it.parentReference?.path || "").replace(/^.*?root:\/?/, ""));
        doc.lib = libs.find(l => l.id === it.parentReference?.driveId)?.name || p?.lib || g.lib; doc.path = ref;
        const last = g.sent[g.sent.length - 1], equal = !last || (last.hash && last.hash === doc.hash);
        if (last && !doc.f.insp && await this.insMark(doc, true)) {  // výstraha sa stratí, keď sa Word nahradí iným súborom – doplniť
          doc.f.insp = KEEP;
          if (equal) { const h = (await graph(`/drives/${it.parentReference.driveId}/items/${it.id}?$select=id,file`)).file?.hashes?.quickXorHash; if (h !== last.hash) { last.hash = h; fixed = true; } }
        }
        return {...g, doc, changed: equal ? null : true};
      });
      if (fixed) await this.insWrite(id, rec).catch(e => console.error("[archiv] zoznam", e));
      return {id, title: id, got: files.filter(i => !i.folder && !rec.given.some(g => g.id === i.id)), given};
    },
    async insAdd(id, items, date) {  // zapíše, ktorá verzia platila v deň odovzdania; bez dátumu = pripravené, zatiaľ neodovzdané
      const add = await inChunks(items, 4, async it => {
        if (!date) return {driveId: it.driveId, id: it.id, lib: it.lib, arch: it.f?.arch || "", name: it.lib === "Dôverné" ? "" : it.name, sent: []};
        const [cur, vs] = await Promise.all([graph(`/drives/${it.driveId}/items/${it.id}?$expand=listItem($expand=fields)`), all(`/drives/${it.driveId}/items/${it.id}/versions`)]);
        const doc = toItem(it.lib, cur), end = new Date(date + "T23:59:59");
        const v = vs.find(x => new Date(x.lastModifiedDateTime) <= end);
        if (!v) return {name: it.name, none: true};  // v ten deň dokument v archíve ešte nebol
        const equal = v.id === vs[0].id || same(await (await this.versionBlob(doc, v.id)).arrayBuffer(), await (await this.getBlob(doc)).arrayBuffer());
        let hash = doc.hash;
        if (await this.insMark(it, true)) hash = (await graph(`/drives/${it.driveId}/items/${it.id}?$select=id,file`)).file?.hashes?.quickXorHash;  // zápis stĺpca môže pri Worde zmeniť obsah súboru
        if (!equal) hash = "";
        return {driveId: it.driveId, id: it.id, lib: it.lib, arch: doc.f.arch || "", name: it.lib === "Dôverné" ? "" : doc.name, sent: [{date, ver: v.id, hash}]};
      });
      const rec = await this.insRead(id), ok = add.filter(a => !a.none);
      for (const a of ok) {
        const g = rec.given.find(x => x.id === a.id && x.driveId === a.driveId);
        if (!g) rec.given.push(a);
        else if (a.sent.length) { g.sent = [...g.sent.filter(x => x.date !== date), a.sent[0]].sort((x, y) => x.date.localeCompare(y.date)); g.name = a.name; }
      }
      if (ok.length) await this.insWrite(id, rec);
      return {ok: ok.length, none: add.filter(a => a.none).map(a => a.name)};
    },
    async insDate(id, items, from, to) {  // list nahraný do archívu až po odoslaní: verzia je dnešná, dátum skutočný
      const rec = await this.insRead(id);
      for (const g of rec.given) if (items.some(x => x.id === g.id)) for (const s of g.sent) if (s.date === from) s.date = to;
      await this.insWrite(id, rec);
    },
    async insRemove(id, g) {
      const rec = await this.insRead(id); rec.given = rec.given.filter(x => !(x.id === g.id && x.driveId === g.driveId));
      await this.insWrite(id, rec);
      if (!(await this.inspections()).some(i => i.given.some(x => x.id === g.id && x.driveId === g.driveId && x.sent.length))) await this.insMark(g.doc || g, false);
    },
    async insMark(it, on, text = KEEP) {  // výstraha pred vymazaním: stĺpec „Inšpekcia“ v knižnici
      if (!colMap[it.lib]?.insp) return false;
      try { await this.setFields(it.lib, it.driveId, it.id, {insp: on ? text : null}); return true; }
      catch (e) { console.error("[archiv] výstraha", it.id, e); return false; }  // napr. dokument je práve otvorený vo Worde
    },
    async versionBlob(it, ver) {
      if (await this.curVersion(it) === ver) return this.getBlob(it);  // obsah aktuálnej verzie Graph cez /versions nevydáva
      const r = await fetch(`${G}/drives/${it.driveId}/items/${it.id}/versions/${encodeURIComponent(ver)}/content`, {headers: {Authorization: "Bearer " + await token()}});
      if (!r.ok) throw new Error("version " + r.status); return r.blob();
    },
    async pending() {
      const out = [];
      for (const l of libs) {
        const m = colMap[l.name]; if (!m?.sig || !l.listId) continue;
        const sel = `$expand=fields($select=FileLeafRef,FileRef,${m.sig}),driveItem($select=id,webUrl,parentReference)&$top=500`;
        let items;
        try { items = await all(`/sites/${site.id}/lists/${l.listId}/items?${sel}&$filter=fields/${m.sig} eq 'Čaká na podpis'`, {headers: {Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly"}}); }
        catch { items = (await all(`/sites/${site.id}/lists/${l.listId}/items?${sel}`, {}, 5000)).filter(i => i.fields?.[m.sig] === "Čaká na podpis"); }
        for (const i of items) {
          const p = parentOfRef(i.fields?.FileRef, i.driveItem?.webUrl);
          out.push({id: i.driveItem?.id, driveId: i.driveItem?.parentReference?.driveId, name: i.fields?.FileLeafRef, webUrl: i.driveItem?.webUrl, lib: l.name, path: p?.path || ""});
        }
      }
      return out;
    },
    /* odhlásenie len z portálu na tomto zariadení; konto Microsoft zostane prihlásené, ďalší vstup je na jedno kliknutie */
    async signOut() { await pca.logoutRedirect({account, postLogoutRedirectUri: location.href.split("#")[0], onRedirectNavigate: () => false}); location.reload(); }
  };
}

/* ---------- zdroj údajov: ukážka (bez prihlásenia, vymyslené údaje) ---------- */
function demoSource() {
  const D = window.DEMO, now = Date.now();
  const files = Object.entries(D.files).flatMap(([lib, arr]) => arr.map((f, i) => ({
    id: lib + i, lib, path: f.path, name: f.name, folder: false, size: 90000 + i * 37000, modified: new Date(now - f.ago * 864e5 - 3600e3).toISOString(),
    by: "Ukážkový používateľ", webUrl: "#", f: {cs: f.cs, dat: f.dat, osoba: f.osoba, rok: f.rok, orig: f.orig, sig: f.sig, signer: f.signer}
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
    async dirs(lib, path) { return kids(lib, path).filter(i => i.folder); },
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
    async inspections() { return D.inspections || []; },
    async inspection(id) { return (D.inspections || []).find(x => x.id === id); },
    async pending() { return files.filter(f => f.f.sig === "Čaká na podpis"); },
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
const REG = new Map();  // dokumenty na stránke, aby ich prehliadač v portáli vedel otvoriť
function openLink(it, cls = "") {
  // ?web=1 → SharePoint otvorí dokument v prehliadači (Word/Excel/PowerPoint pre web, prehliadač PDF) namiesto stiahnutia
  const u = it.webUrl || "", href = S.demo ? "#" : it.folder || !u ? u : /[?&]web=1/.test(u) ? u : u + (u.includes("?") ? "&" : "?") + "web=1";
  const v = !S.demo && !it.folder && it.id && it.driveId; if (v) REG.set(it.id, it);
  return `<a class="${cls}" href="${esc(href)}" ${S.demo ? 'data-demo="1"' : 'target="_blank" rel="noopener noreferrer"'}${v ? ` data-view="${esc(it.id)}"` : ""}>`;
}
function rowLine(it, right, hot) {
  const where = it.path != null ? [it.lib, ...it.path.split("/").filter(Boolean).map(s => info(s).code || info(s).title)].join(" › ") : "";
  return `${openLink(it, "nx" + (hot ? " hot" : "")).replace("<a ", "<a title=\"" + esc(it.name) + "\" ")}<b>${esc(it.name)}</b><em>${esc(right)}</em><small>${esc(where)}</small></a>`;
}

/* ---------- úvodná stránka ---------- */
const KEY = {
  skvp: {lib: "Archív", path: "S_Vychovno-vzdelavaci-proces/SD1_Skolsky-vzdelavaci-program-ucebne-plany", title: "Školský vzdelávací program (ŠkVP)", main: /školský vzdelávací program stkdn/i},
  tp: {lib: "Archív", path: "S_Vychovno-vzdelavaci-proces/SD2_Ucebne-osnovy"},
  por: {lib: "Archív", path: "S_Vychovno-vzdelavaci-proces/SN_Skolsky-poriadok", title: "Vnútorný školský poriadok", main: /školský poriadok/i}
};
const yearOf = items => items.filter(i => i.folder && /^\d{4}-\d{4}$/.test(i.name)).map(i => i.name).sort().pop();
const prilNo = n => { const m = /príloha č\.\s*(\d+)/i.exec(n); return m ? Number(m[1]) : null; };
const cap = s => s ? s[0].toLocaleUpperCase("sk") + s.slice(1) : s;
function keyLink(it, label, right = "", cls = "") {
  label = cap(label || it.name.replace(/\.[^.]+$/, ""));
  return `${openLink(it, "kl" + (cls ? " " + cls : ""))}<span class="ic">${esc((it.name.split(".").pop() || "").slice(0, 4).toUpperCase())}</span><b>${esc(label || it.name.replace(/\.[^.]+$/, ""))}</b>${right ? `<em>${esc(right)}</em>` : ""}</a>`;
}
async function keyBox(id, k, extra) {
  const el = $(id);
  try {
    const yr = yearOf(await S.children(k.lib, k.path));
    const path = yr ? k.path + "/" + yr : k.path;
    const docs = (await S.children(k.lib, path)).filter(i => !i.folder);
    const main = docs.filter(d => k.main.test(d.name) && prilNo(d.name) == null);
    const pril = docs.filter(d => prilNo(d.name) != null).sort((a, b) => prilNo(a.name) - prilNo(b.name));
    const rest = docs.filter(d => !main.includes(d) && !pril.includes(d)).sort((a, b) => a.name.localeCompare(b.name, "sk"));
    el.querySelector(".kb").innerHTML =
      (main.length ? main.map(d => keyLink(d, k.title.replace(/ \(.*\)$/, "") + (yr ? " " + yr.replace("-", "/") : ""), "", "main")).join("") : "") +
      (pril.length ? `<h4>Prílohy</h4>` + pril.map(d => { const ds = d.name.replace(/^.*príloha č\.\s*\d+\s*/i, "").replace(/\.[^.]+$/, "").replace(/^[–-]\s*/, "").replace(/^\((.*)\)$/, "$1"); return keyLink(d, "Príloha č. " + prilNo(d.name) + (ds ? " – " + ds : "")); }).join("") : "") +
      (rest.length ? `<h4>Súvisiace dokumenty</h4>` + rest.map(d => keyLink(d, d.name.replace(/^Školský vzdelávací program\s*[–-]\s*/i, "").replace(/\.[^.]+$/, ""))).join("") : "") +
      (extra ? await extra() : "") +
      (!docs.length && !extra ? `<div class="empty">Zatiaľ prázdne.</div>` : "");
    el.querySelector("h2 small").innerHTML = `<a href="${route(k.lib, path)}">otvoriť priečinok</a>`;
    el.querySelector(".kb").insertAdjacentHTML("beforeend", `<a class="fopen" href="${route(k.lib, path)}">Otvoriť celý priečinok ›</a>`);
    el.querySelector(".sub").textContent = (yr ? "šk. rok " + yr.replace("-", "/") + " · " : "") + plural(docs.length, "dokument", "dokumenty", "dokumentov") + (pril.length ? " · " + plural(pril.length, "príloha", "prílohy", "príloh") : "");
  } catch (e) { el.querySelector(".kb").innerHTML = `<div class="empty">${e.status === 403 ? "Bez oprávnenia." : "Nepodarilo sa načítať."}</div>`; el.querySelector(".sub").textContent = ""; }
}
async function tpLink() {
  const k = KEY.tp, yr = yearOf(await S.children(k.lib, k.path)); if (!yr) return "";
  const inYear = await S.children(k.lib, k.path + "/" + yr);
  const tp = inYear.find(i => i.folder && /tematick/i.test(i.name)); if (!tp) return "";
  return `<h4>Tematické výchovno-vzdelávacie plány</h4><a class="kl fold" href="${route(k.lib, k.path + "/" + yr + "/" + tp.name)}"><span class="ic">▸</span><b>${esc(tp.name)}</b><em>${tp.childCount != null ? plural(tp.childCount, "priečinok", "priečinky", "priečinkov") : ""}</em></a>`;
}
const ZAP = "01_Zapisnice", ORDER = ["Pedagogicka-rada", "Umelecka-rada", "Rada-skoly", "Porady-riaditela", "Predmetova-komisia", "Predmetove-komisie", "Metodicke-zdruzenia", "Rodicovske-zdruzenie"];
async function zapBox() {
  const el = $("kZap");
  try {
    const kids = (await S.children("Archív", ZAP)).filter(i => i.folder);
    const zv = kids.find(i => /zverejn|anonym/i.test(i.name));
    const org = kids.filter(i => i !== zv).sort((a, b) => ((ORDER.indexOf(a.name) + 1) || 99) - ((ORDER.indexOf(b.name) + 1) || 99) || a.name.localeCompare(b.name, "sk"));
    const yrs = n => n != null ? plural(n, "šk. rok", "šk. roky", "šk. rokov") : "";
    let conf = "";
    if (S.libs().some(l => l.name === "Dôverné")) {
      try { const d = (await S.children("Dôverné", ZAP)).filter(i => i.folder);
        if (d.length) conf = `<h4>Dôverné – s osobnými údajmi</h4>` + d.map(f => `<a class="kl fold" href="${route("Dôverné", ZAP + "/" + f.name)}"><span class="ic">▸</span><b>${esc(info(f.name).title)}</b><em>${yrs(f.childCount)}</em></a>`).join("");
      } catch {}
    }
    el.querySelector(".kb").innerHTML = org.map(f => `<a class="kl fold" href="${route("Archív", ZAP + "/" + f.name)}"><span class="ic">▸</span><b>${esc(info(f.name).title)}</b><em>${yrs(f.childCount)}</em></a>`).join("") + conf +
      `<h4>Na zverejnenie – bez osobných údajov</h4>` +
      (zv ? `<a class="kl fold" href="${route("Archív", ZAP + "/" + zv.name)}"><span class="ic">▸</span><b>Anonymizované zápisnice</b><em>${zv.childCount ? plural(zv.childCount, "položka", "položky", "položiek") : "zatiaľ prázdne"}</em></a>`
          : `<span class="kl off"><span class="ic">–</span><b>Anonymizované zápisnice</b><em>pripravuje sa</em></span>`);
    el.querySelector("h2 small").innerHTML = `<a href="${route("Archív", ZAP)}">otvoriť priečinok</a>`;
    el.querySelector(".kb").insertAdjacentHTML("beforeend", `<a class="fopen" href="${route("Archív", ZAP)}">Otvoriť celý priečinok ›</a>`);
    el.querySelector(".sub").textContent = org.map(f => info(f.name).title).slice(0, 3).join(" · ") + (org.length > 3 ? " a ďalšie" : "");
  } catch (e) { el.querySelector(".sub").textContent = ""; el.querySelector(".kb").innerHTML = `<div class="empty">${e.status === 404 ? "Priečinok Zápisnice zatiaľ neexistuje." : e.status === 403 ? "Bez oprávnenia." : "Nepodarilo sa načítať."}</div>`; }
}
async function home() {
  crumbs([]);
  const libs = S.libs();
  view.innerHTML = `<h3 class="sec"><span>Najpoužívanejšie priečinky</span></h3>
  <div class="keys folds">
    <details class="box key fcard" id="kSkvp"><summary><span class="fi"></span><h2><span>${esc(KEY.skvp.title)}</span><small></small></h2><span class="sub">Načítavam…</span></summary><div class="kb"><div class="empty">Načítavam…</div></div></details>
    <details class="box key fcard" id="kPor"><summary><span class="fi"></span><h2><span>${esc(KEY.por.title)}</span><small></small></h2><span class="sub">Načítavam…</span></summary><div class="kb"><div class="empty">Načítavam…</div></div></details>
    <details class="box key fcard" id="kZap"><summary><span class="fi"></span><h2><span>Zápisnice</span><small></small></h2><span class="sub">Načítavam…</span></summary><div class="kb"><div class="empty">Načítavam…</div></div></details>
  </div>
  <div id="secs"></div>
  <h3 class="sec"><span>Predpisy a inšpekcia</span></h3>
  <div class="duo">
    <a class="sq" id="kPred" href="#/predpisy"><span class="code">${svg(ICONS.predpisy)}</span><b>Smernice a predpisy</b><small>Načítavam…</small></a>
    <a class="sq ins" id="kIns" href="#/inspekcia" hidden><span class="code">${svg(ICONS.inspekcia)}</span><b>Inšpekcia</b><small></small></a>
  </div>
  <div class="bottom">
    <section class="box recent"><h2><span>Nedávno pridané a upravené</span></h2><div id="rec"><div class="empty">Načítavam…</div></div></section>
    <section class="box"><h2><span>Na vyradenie v roku ${YEAR}</span><small><a href="#/vyradenie">celý zoznam</a></small></h2><div id="vyr"><div class="empty">Načítavam…</div></div></section>
  </div>`;
  S.pending().then(r => {
    $("pendA").classList.toggle("has", !!r.length);
    $("pendN").textContent = r.length ? plural(r.length, "dokument", "dokumenty", "dokumentov") : "nič nečaká";
  }).catch(() => { $("pendN").textContent = "zoznam dokumentov"; });
  if (S.libs().some(l => l.name === "Archív")) {
    keyBox("kSkvp", KEY.skvp, tpLink);
    keyBox("kPor", KEY.por);
    zapBox();
  }
  (S.predpisy ? S.predpisy() : Promise.resolve([])).then(r => {
    $("kPred").querySelector("small").textContent = r.length ? `${plural(r.length, "platný", "platné", "platných")} · ďalšie voľné číslo ${nextPred(r).next}` : "zatiaľ žiadne";
  }).catch(() => { $("kPred").querySelector("small").textContent = "zoznam predpisov"; });
  if (S.inspections) S.inspections().then(r => {
    const l = r[0];
    $("kIns").querySelector("small").textContent = !l ? "zatiaľ žiadna" : `${insTitle(l)} · odovzdané ${plural(insSent(l).length, "dokument", "dokumenty", "dokumentov")}`;
    $("kIns").hidden = false;
  }).catch(e => console.error(e));
  S.recent(12).then(r => { $("rec").innerHTML = r.length ? r.map(it => rowLine(it, ago(it.modified))).join("") : `<div class="empty">Zatiaľ žiadne dokumenty.</div>`; })
   .catch(() => { $("rec").innerHTML = `<div class="empty">Zoznam sa nepodarilo načítať.</div>`; });
  S.discard(YEAR).then(r => {
    $("vyr").innerHTML = r.length ? r.slice(0, 8).map(it => rowLine(it, "vyradiť " + it.rok, true)).join("") + (r.length > 8 ? `<a class="nx" href="#/vyradenie"><b>… a ďalšie (${r.length - 8})</b></a>` : "")
      : `<div class="empty">V roku ${YEAR} nie je čo vyradiť.</div>`;
  }).catch(() => { $("vyr").innerHTML = `<div class="empty">Zoznam sa nepodarilo načítať.</div>`; });
  const secs = $("secs");
  for (const l of libs) {
    const box = document.createElement("div");
    const conf = norm(l.name).includes("dover");
    box.innerHTML = `<h3 class="sec tg3"><span>${conf ? "Dôverné – osobné údaje" : "Celý archív podľa registratúrneho plánu"}</span><small>${S.demo ? "" : `<a href="${esc(l.webUrl)}" target="_blank" rel="noopener noreferrer">otvoriť v SharePointe</a>`}</small><span class="swh"></span></h3><div class="tiles"><div class="empty">Načítavam…</div></div>`;
    secs.appendChild(box);
    S.children(l.name, "").then(items => {
      const f = items.filter(i => i.folder).sort((a, b) => a.name.localeCompare(b.name, "sk"));
      box.querySelector(".tiles").innerHTML = f.map(i => {
        const n = info(i.name), em = isEmptyDir(i);
        return `<a class="tile${conf ? " conf" : ""}${em ? " isempty" : ""}" href="${route(l.name, i.name)}"><span class="code">${secIcon(i.name, n) || esc(n.code || "•")}</span><b>${esc(n.title)}</b><small>${n.section ? `<span title="Značka podľa registratúrneho plánu">${esc(n.code)}</span> · ` : ""}${em ? "prázdny" : i.childCount != null ? plural(i.childCount, "položka", "položky", "položiek") : ""}</small></a>`;
      }).join("") || `<div class="empty">Knižnica je prázdna.</div>`;
      bindAll(box, box.querySelector(".swh"), l.name, f.filter(isEmptyDir).length);
    }).catch(e => { box.querySelector(".tiles").innerHTML = `<div class="empty">${e.status === 403 ? "Bez oprávnenia." : "Nepodarilo sa načítať."}</div>`; });
  }
}

/* prázdne priečinky plánu sa nezobrazujú, kým v nich nie je dokument (pozri markEmpty) */
const KEEP_EMPTY = ["00_Na-spracovanie"];
const isEmptyDir = i => i.folder && i.empty && !KEEP_EMPTY.includes(i.name);
/* voľba pri nadpise: iba priečinky s dokumentmi / aj prázdne (pamätá si ju prehliadač, pre každú knižnicu zvlášť) */
const allKey = lib => "stkdnVsetky-" + norm(lib);
const showAll = lib => { try { return localStorage.getItem(allKey(lib)) === "1"; } catch { return false; } };
function bindAll(root, slot, lib, n) {  // root dostane triedu .all, slot prepínač
  root.classList.remove("all"); if (!n) return;
  let on = showAll(lib);
  slot.innerHTML = `<span class="swl">Zobraziť priečinky:</span><span class="sw" role="group" aria-label="Zobraziť priečinky" title="Prázdny priečinok sa po prvom dokumente zobrazí medzi priečinkami s dokumentmi."><button type="button" data-a="0">Len s dokumentmi</button><button type="button" data-a="1">Aj prázdne</button></span>`;
  const set = () => { root.classList.toggle("all", on); slot.querySelectorAll("button").forEach(b => b.setAttribute("aria-pressed", String((b.dataset.a === "1") === on))); };
  slot.querySelectorAll("button").forEach(b => b.addEventListener("click", () => { on = b.dataset.a === "1"; try { localStorage.setItem(allKey(lib), on ? "1" : "0"); } catch {} set(); }));
  set();
}
/* čísla predpisov: posledné a ďalšie voľné */
function nextPred(r) {
  const pn = d => { const m = /^(\d+)\/(\d{4})$/.exec(String(d.f.pred || "").trim()); return m ? [Number(m[2]), Number(m[1])] : [0, 0]; };
  const last = [...r].sort((a, b) => pn(b)[0] - pn(a)[0] || pn(b)[1] - pn(a)[1])[0], y = last ? pn(last)[0] || YEAR : YEAR;
  return {last, next: Math.max(0, ...r.filter(d => pn(d)[0] === y).map(d => pn(d)[1])) + 1 + "/" + y};
}
async function predpisyPage() {
  crumbs([["Smernice a predpisy", null]]);
  loading();
  let r; try { r = S.predpisy ? await S.predpisy() : []; } catch (e) { return fail(e); }
  const {last, next} = nextPred(r);
  view.innerHTML = `<div class="fh"><h2>Smernice a predpisy</h2><span class="grow"></span><a class="btn ghost sm" href="${route("Archív", "A_Agenda-riadenia/AC_Interne-riadiace-akty")}">Otvoriť priečinok AC</a></div>
  ${last ? `<p class="lead">Naposledy pridaný <b>${esc(last.f.pred)}</b> ${esc(last.name.replace(/\.[^.]+$/, ""))}. Ďalšie voľné číslo je <b>${esc(next)}</b>.</p>` : ""}
  ${r.length ? `<div class="box key"><div class="kb cols">${r.map(d => keyLink(d, d.name.replace(/\.[^.]+$/, "").replace(/\s*[–-]\s*sken$/i, ""), d.f.pred)).join("")}</div></div>` : `<div class="state">Zatiaľ žiadne predpisy s číslom.</div>`}`;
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
  const dirs = items.filter(i => i.folder).sort((a, b) => a.name.localeCompare(b.name, "sk"));
  const docs = items.filter(i => !i.folder).sort((a, b) => String(b.f?.dat || b.modified).localeCompare(String(a.f?.dat || a.modified)));
  const url = await S.folderUrl(lib, path);
  const hid = docs.length || dirs.some(i => !isEmptyDir(i)) ? dirs.filter(isEmptyDir) : [];  // ak sú prázdne všetky, ukážu sa
  const folders = dirs;
  view.innerHTML = `<div class="fh"><h2>${esc(n.title)}</h2><div class="meta">${meta.join("")}</div><span class="swh"></span><span class="grow"></span>${parts.length ? `<label class="regchk" title="Dokument sa nasledujúci pracovný deň ráno zaeviduje v registratúrnom denníku EduPage a doplní sa Číslo v EduPage."><input type="checkbox" id="upReg"> zaevidovať v EduPage</label><button class="btn sm" type="button" id="upNew">Nahrať dokument</button>` : ""}${S.demo ? "" : `<a class="btn ghost sm" href="${esc(url)}" target="_blank" rel="noopener noreferrer">Otvoriť v SharePointe</a>`}</div>
  ${items.length ? `<table class="selt"><thead><tr>${docs.length ? `<th class="ck"><input type="checkbox" id="selAll" title="Označiť všetky dokumenty v priečinku" aria-label="Označiť všetky"></th>` : ""}${docs.length ? "<th>Názov</th><th>Číslo</th><th>Značka a školský rok</th><th>Dátum</th><th>Osoba</th><th>Vyradiť v r.</th><th>Originál</th><th></th>" : "<th colspan=\"8\">Priečinky</th>"}</tr></thead><tbody>
  ${folders.map(i => { const x = info(i.name); return `<tr class="fold${hid.includes(i) ? " isempty" : ""}">${docs.length ? '<td class="ck"></td>' : ""}<td class="nm" colspan="7"><a href="${route(lib, (path ? path + "/" : "") + i.name)}"><span class="ic">▸</span>${esc(x.code && x.code !== "•" ? x.code + " · " + x.title : x.title)}</a><small>${hid.includes(i) ? "prázdny" : i.childCount != null ? plural(i.childCount, "položka", "položky", "položiek") : ""}</small></td><td></td></tr>`; }).join("")}
  ${docs.map(i => { const f = i.f || {}, hot = f.rok && Number(f.rok) <= YEAR; return `<tr class="${hot ? "hot" : ""}">${ckCell(i)}
    <td class="nm">${openLink(i)}<span class="ic">${esc((i.name.split(".").pop() || "").slice(0, 4).toUpperCase())}</span>${esc(i.name)}</a>${sigBadge(f)}${keepBadge(f)}<small>${esc(kb(i.size))}${i.modified ? " · upravené " + esc(fmtD(i.modified)) : ""}${i.by ? " · " + esc(i.by) : ""}</small>${extra(f)}</td>
    <td class="num" data-l="Číslo">${numCell(f)}</td><td class="num" data-l="Značka a školský rok">${esc(f.cs || "")}</td><td class="num" data-l="Dátum">${esc(f.dat ? fmtD(f.dat) : "")}</td><td data-l="Osoba">${esc(f.osoba || "")}</td>
    <td class="num" data-l="Vyradiť v r.">${esc(f.rok || "")}${hot ? ' <span class="k y">na vyradenie</span>' : ""}</td><td data-l="Originál">${esc(f.orig || "")}</td>
    <td class="ac">${actions(i)}</td></tr>`; }).join("")}
  </tbody></table>` : `<div class="state">Priečinok je zatiaľ prázdny.</div>`}`;
  bindAll(view, view.querySelector(".fh .swh"), lib, hid.length);
  const byId = id => docs.find(d => d.id === id);
  view.querySelectorAll("[data-dl]").forEach(b => b.addEventListener("click", () => download(byId(b.dataset.dl))));
  view.querySelectorAll("[data-sign]").forEach(b => b.addEventListener("click", () => signDoc(byId(b.dataset.sign), path, b)));
  view.querySelectorAll("[data-upsig]").forEach(b => b.addEventListener("click", () => pickFiles(false, fs => uploadSigned(byId(b.dataset.upsig), path, fs[0]))));
  view.querySelectorAll("[data-mark]").forEach(b => b.addEventListener("click", () => markPending(byId(b.dataset.mark), b.dataset.v === "1")));
  bindSel(docs);
  $("upNew")?.addEventListener("click", () => { const reg = !!$("upReg")?.checked; pickFiles(true, fs => uploadNew(lib, path, fs, reg)); });
}

/* ---------- podpisovanie KEP (Autogram) a nahrávanie ---------- */
const AG = "http://localhost:37200";
/* hlavné číslo: STKDN/… z EduPage, ak ho dokument má; inak archívne číslo ARCH-/DOV- */
function numCell(f) {
  if (f.edu) return `<b title="Číslo v EduPage (registratúrny denník)">${esc(f.edu)}</b>${f.arch ? `<small class="sub" title="Archívne číslo">${esc(f.arch)}</small>` : ""}`;
  return `<b title="Archívne číslo">${esc(f.arch || "")}</b>`;
}
function extra(f) {
  const x = [f.reg && !f.edu && `<span class="k y">čaká na zaevidovanie v EduPage</span>`, f.edu && f.arch && `Archívne číslo: <b>${esc(f.arch)}</b>`, f.pred && `Číslo predpisu: <b>${esc(f.pred)}</b>`, f.lehota && `Znak hodnoty a lehota: <b>${esc(f.lehota)}</b>`].filter(Boolean);
  return x.length ? `<small class="xm">${x.join(" · ")}</small>` : "";
}
const keepBadge = f => f?.insp ? ` <span class="k keep" title="Túto verziu dostala inšpekcia. Ak sa dokument vymaže, stratí sa aj odovzdaná verzia.">⚠ ${esc(f.insp)}</span>` : "";
function sigBadge(f) {
  if (f.sig === "Podpísané KEP") return ` <span class="k ok">✓ Podpísané KEP${f.signer ? " – " + esc(f.signer) : ""}</span>`;
  if (f.sig === "Čaká na podpis") return ` <span class="k y">čaká na podpis</span>`;
  return "";
}
function actions(i) {
  const f = i.f || {}, id = esc(i.id), signed = f.sig === "Podpísané KEP";
  return `<div class="acts">${signed ? "" : `<button class="btn sm" type="button" data-sign="${id}">Podpísať</button>`}
    <button class="btn ghost sm" type="button" data-dl="${id}">Stiahnuť</button>
    ${signed ? "" : `<button class="out sm" type="button" data-upsig="${id}">nahrať podpísaný</button>
    <button class="out sm" type="button" data-mark="${id}" data-v="${f.sig === "Čaká na podpis" ? "0" : "1"}">${f.sig === "Čaká na podpis" ? "zrušiť „na podpis“" : "označiť na podpis"}</button>`}</div>`;
}
function pickFiles(multi, cb) {
  const inp = document.createElement("input"); inp.type = "file"; inp.multiple = multi; inp.hidden = true;
  inp.addEventListener("change", () => { if (inp.files.length) cb([...inp.files]); inp.remove(); });
  document.body.appendChild(inp); inp.click();
}
const cnOf = dn => (/CN=([^,]+)/.exec(dn || "") || [])[1] || "";
const b64of = blob => new Promise((ok, ko) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(",")[1]); r.onerror = ko; r.readAsDataURL(blob); });
const blobOf = (b64, type) => { const bin = atob(b64), a = new Uint8Array(bin.length); for (let k = 0; k < bin.length; k++) a[k] = bin.charCodeAt(k); return new Blob([a], {type}); };
async function agUp(ms = 1500) {
  try { const c = new AbortController(); setTimeout(() => c.abort(), ms); const r = await fetch(AG + "/info", {signal: c.signal}); return r.ok; } catch { return false; }
}
async function ensureAutogram() {
  if (await agUp()) return true;
  note("Spúšťam program Autogram…");
  const fr = document.createElement("iframe"); fr.hidden = true; fr.src = "autogram://go"; document.body.appendChild(fr); setTimeout(() => fr.remove(), 3000);
  for (let k = 0; k < 12; k++) { await new Promise(r => setTimeout(r, 1000)); if (await agUp(800)) return true; }
  $("agHelp").showModal();
  return false;
}
async function signFromWord(src, pdf, btn) {  // Word → PDF → KEP (PAdES), nahradí PDF novou verziou
  btn.disabled = true;
  try {
    if (!await ensureAutogram()) return false;
    note("Prevádzam Word do PDF…");
    const blob = await S.pdfOf(src);
    note("Podpíšte dokument v okne Autogramu (občiansky preukaz + BOK)…");
    const r = await fetch(AG + "/sign", {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify({
      document: {filename: pdf.name, content: await b64of(blob)}, parameters: {level: "PAdES_BASELINE_B"}, payloadMimeType: "application/pdf;base64"})});
    if (r.status === 204) { note("Podpisovanie bolo zrušené."); return false; }
    if (!r.ok) { let m = ""; try { m = (await r.json()).message || ""; } catch {} throw new Error("Autogram " + r.status + " " + m); }
    const j = await r.json();
    note("Ukladám podpísané PDF…");
    await S.putContent(pdf, blobOf(j.content, "application/pdf"));
    await S.setFields(pdf.lib, pdf.driveId, pdf.id, {sig: "Podpísané KEP", signer: cnOf(j.signedBy)});
    note("✓ PDF je podpísané a uložené ako nová verzia."); return true;
  } catch (e) { console.error(e); note("Podpisovanie sa nepodarilo: " + (e.message || e)); return false; }
  finally { btn.disabled = false; }
}
async function signDoc(it, path, btn) {
  if (!it) return;
  if (S.demo) return note("V ukážke sa nepodpisuje – po prihlásení sa dokument podpíše cez Autogram a občiansky preukaz.");
  btn.disabled = true;
  try {
    if (!await ensureAutogram()) return;
    note("Sťahujem dokument na podpis…");
    const blob = await S.getBlob(it), isPdf = /\.pdf$/i.test(it.name);
    note("Podpíšte dokument v okne Autogramu (občiansky preukaz + BOK)…");
    const r = await fetch(AG + "/sign", {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify({
      document: {filename: it.name, content: await b64of(blob)},
      parameters: isPdf ? {level: "PAdES_BASELINE_B"} : {level: "XAdES_BASELINE_B", container: "ASiC_E"},
      payloadMimeType: (isPdf ? "application/pdf" : (blob.type || "application/octet-stream")) + ";base64"})});
    if (r.status === 204) return note("Podpisovanie bolo zrušené.");
    if (!r.ok) { let m = ""; try { m = (await r.json()).message || ""; } catch {} throw new Error("Autogram " + r.status + " " + m); }
    const j = await r.json();
    const name = isPdf ? it.name : it.name.replace(/\.[^.]+$/, "") + ".asice";
    note("Ukladám podpísaný dokument do archívu…");
    const up = await S.upload(it.lib, path, name, blobOf(j.content, j.mimeType || (isPdf ? "application/pdf" : "application/vnd.etsi.asic-e+zip")));
    await S.setFields(it.lib, up.parentReference.driveId, up.id, {sig: "Podpísané KEP", signer: cnOf(j.signedBy)});
    if (!isPdf) await S.setFields(it.lib, it.driveId, it.id, {sig: null}).catch(() => {});
    note("✓ Dokument je podpísaný a uložený.");
    router(); return true;
  } catch (e) { console.error(e); note("Podpisovanie sa nepodarilo: " + (e.message || e)); }
  finally { btn.disabled = false; }
}
async function uploadSigned(it, path, file) {
  if (!it || !file) return;
  if (S.demo) return note("V ukážke sa nenahráva.");
  try {
    const bothPdf = /\.pdf$/i.test(it.name) && /\.pdf$/i.test(file.name);
    note("Nahrávam podpísaný dokument…");
    const up = await S.upload(it.lib, path, bothPdf ? it.name : file.name, file);
    await S.setFields(it.lib, up.parentReference.driveId, up.id, {sig: "Podpísané KEP"});
    if (up.id !== it.id) await S.setFields(it.lib, it.driveId, it.id, {sig: null}).catch(() => {});
    note("✓ Podpísaný dokument je uložený."); router(); return true;
  } catch (e) { console.error(e); note("Nahrávanie sa nepodarilo."); }
}
async function uploadNew(lib, path, files, reg = false) {
  if (S.demo) return note("V ukážke sa nenahráva.");
  try {
    const nums = [];
    for (const [k, f] of files.entries()) { note(`Nahrávam ${k + 1}/${files.length}: ${f.name}`); const up = await S.upload(lib, path, f.name, f); if (up?.arch) nums.push(up.arch);
      if (reg && up?.id) await S.setFields(lib, up.parentReference?.driveId, up.id, {reg: true}).catch(e => console.error("[archiv] zaevidovať", e)); }
    note((nums.length ? `✓ Nahrané. Archívne číslo: ${nums.join(", ")}` : "✓ Nahrané.") + (reg ? " Zaeviduje sa v EduPage nasledujúci pracovný deň ráno." : "")); router();
  } catch (e) { console.error(e); note(e.status === 403 ? "Do tohto priečinka nemáte právo nahrávať." : "Nahrávanie sa nepodarilo."); }
}
/* ---------- Nový dokument: súbor → ľuboľný priečinok plánu (aj skrytý) → rok ---------- */
const ORGAN = {"Pedagogicka-rada": "AE2", "Umelecka-rada": "AE1", "Porady-riaditela": "AE1", "Rodicovske-zdruzenie": "AE3", "Predmetova-komisia": "AE5", "Predmetove-komisie": "AE5", "Metodicke-zdruzenie": "AE6", "Metodicke-zdruzenia": "AE6", "Rada-skoly": "AD"};
async function saveTargets() {  // [{lib, path, code, title, group, years, empty}]
  const byName = (a, b) => a.name.localeCompare(b.name, "sk", {numeric: true}), out = [];
  const roots = (await Promise.all(S.libs().map(async l => (await S.dirs(l.name, "")).sort(byName).map(d => ({lib: l.name, d}))))).flat();
  const parts = await inChunks(roots, 6, async ({lib, d}) => {
    const n = info(d.name), conf = norm(lib).includes("dover") ? "Dôverné · " : "";
    const kids = d.name.startsWith("00_") && d.name !== "00_Tlaciva-a-vzory" ? [] : (await S.dirs(lib, d.name)).sort(byName);
    if (!kids.length) return n.section ? [] : [{lib, path: d.name, code: "", title: n.title, group: conf + "Ostatné", empty: isEmptyDir(d)}];
    const list = [];
    for (const k of kids) {
      const x = info(k.name), path = d.name + "/" + k.name, t = {lib, path, code: x.code || ORGAN[k.name] || "", title: x.title, group: conf + (n.section ? `${n.code} – ${n.title}` : n.title), years: d.name !== "00_Tlaciva-a-vzory", empty: isEmptyDir(k)};
      if (lib === INS.lib && path === INS.path) for (const i of (await S.dirs(lib, path)).sort(byName).reverse()) list.push({...t, path: path + "/" + i.name, title: "Inšpekcia: " + i.name, years: false, empty: false});
      else list.push(t);
    }
    return list;
  });
  return out.concat(...parts);
}
const schoolYear = (d = new Date()) => { const y = d.getFullYear() - (d.getMonth() < 8 ? 1 : 0); return `${y}-${y + 1}`; };
function saveDialog() {
  const d = document.createElement("dialog"); d.className = "pick ins save";
  d.innerHTML = `<form method="dialog" novalidate><h2>Nový dokument</h2>
    <p class="tip">Len pre dokument, ktorý v archíve ešte nie je. Ak tam už je, nájdite ho cez hľadanie, otvorte ho a zvoľte <b>Nahradiť</b>.</p>
    <div class="lab">1. Súbor</div><input name="f" type="file" multiple hidden><div class="fpick"><button class="btn ghost sm" type="button" data-pick>Vybrať súbor</button><span data-fn>nie je vybraný žiadny súbor</span></div>
    <label>2. Kam ho uložiť <input name="q" type="search" placeholder="Hľadať priečinok, napr. zmluvy alebo GZ1" autocomplete="off"></label>
    <div class="tlist" role="radiogroup" aria-label="Priečinok"><div class="empty">Načítavam priečinky…</div></div>
    <p class="small" data-to hidden></p>
    <label data-y hidden>3. Rok <select name="y"></select></label>
    <label class="regchk"><input name="r" type="checkbox"> zaevidovať v EduPage</label>
    <p class="err" role="alert" hidden></p>
    <div class="row"><button class="btn sm" type="submit" disabled>Uložiť</button><button class="btn ghost sm" type="button" data-no>Zrušiť</button></div></form>`;
  const q = s => d.querySelector(s), list = q(".tlist"), ok = q("[type=submit]"), err = t => { q(".err").textContent = t || ""; q(".err").hidden = !t; };
  let T = [], sel = null, busy = false, seq = 0, ready = false;
  const check = () => { ok.disabled = busy || !ready || !q("[name=f]").files.length; };
  const draw = () => {
    const w = norm(q("[name=q]").value).trim().split(/\s+/).filter(Boolean); let g = "";
    list.innerHTML = T.map((t, i) => {
      if (!w.every(x => norm(`${t.code} ${t.title} ${t.group}`).includes(x))) return "";
      const head = t.group !== g ? `<div class="tg">${esc(g = t.group)}</div>` : "";
      return `${head}<label class="ti"><input type="radio" name="t" value="${i}"${sel === t ? " checked" : ""}><span class="hc">${esc(t.code || "–")}</span><span>${esc(t.title)}</span>${t.empty ? "<em>prázdny</em>" : ""}</label>`;
    }).join("") || `<div class="empty">Žiadny priečinok sa nenašiel.</div>`;
  };
  list.addEventListener("change", async e => {
    if (e.target.name !== "t") return;
    const my = ++seq; sel = T[e.target.value]; err(); ready = !sel.years; q("[data-y]").hidden = !sel.years; check();
    q("[data-to]").hidden = false; q("[data-to]").innerHTML = `Uloží sa do: <b>${esc([sel.lib, [sel.code, sel.title].filter(Boolean).join(" ")].join(" › "))}</b>`;
    if (!sel.years) return;
    q("[name=y]").innerHTML = "";
    let have = []; try { have = (await S.dirs(sel.lib, sel.path)).map(i => i.name).filter(n => /^\d{4}(-\d{4})?$/.test(n)); } catch (x) { console.error(x); }
    if (my !== seq) return;
    const cal = have.length ? have.every(n => n.length === 4) : /^G[AU]/.test(sel.code);  // účtovníctvo sa vedie podľa kalendárnych rokov
    const now = cal ? String(YEAR) : schoolYear(), y0 = Number(now.slice(0, 4)), opts = new Set(have);
    for (let y = y0 + 1; y >= 1995; y--) opts.add(cal ? String(y) : `${y}-${y + 1}`);
    q("[name=y]").innerHTML = [...opts].sort().reverse().map(o => `<option${o === now ? " selected" : ""}>${o}</option>`).join("");
    ready = true; check();
  });
  q("[name=q]").addEventListener("input", draw);
  q("[name=q]").addEventListener("keydown", e => { if (e.key === "Enter") e.preventDefault(); });
  const showFiles = () => { const f = [...q("[name=f]").files]; q("[data-fn]").textContent = !f.length ? "nie je vybraný žiadny súbor" : f.length === 1 ? f[0].name : `${plural(f.length, "súbor", "súbory", "súborov")}: ${f.map(x => x.name).join(", ")}`; };
  q("[data-pick]").addEventListener("click", () => q("[name=f]").click());
  q("[name=f]").addEventListener("change", () => { err(); showFiles(); check(); });
  q("[data-no]").addEventListener("click", () => d.close());
  d.addEventListener("cancel", e => { if (busy) e.preventDefault(); });
  d.addEventListener("close", () => { const n = $("note"); if (n && d.contains(n)) document.body.appendChild(n); d.remove(); });
  q("form").addEventListener("submit", async e => {
    e.preventDefault(); if (ok.disabled) return;
    if (S.demo) return note("V ukážke sa nenahráva.");
    const t = sel, y = t.years ? q("[name=y]").value : "", path = t.path + (y ? "/" + y : ""), reg = q("[name=r]").checked, files = [...q("[name=f]").files], nums = [], dup = [], bad = [];
    busy = true; check(); q("[data-no]").disabled = true; err();
    for (const [k, f] of files.entries()) {
      ok.textContent = files.length > 1 ? `Ukladám ${k + 1}/${files.length}…` : "Ukladám…";
      try {
        const up = await S.upload(t.lib, path, f.name, f, true); nums.push(up.arch || f.name);
        const vals = {...(t.code && y ? {cs: `${t.code}/${y}`} : {}), ...(reg ? {reg: true} : {})};
        if (Object.keys(vals).length) await S.setFields(t.lib, up.parentReference?.driveId, up.id, vals).catch(x => { console.error("[archiv] stĺpce", x); bad.push(`${f.name} (uložený, ale bez značky${reg ? " a bez označenia pre EduPage" : ""})`); });
      } catch (x) { console.error(x); x.status === 409 ? dup.push(f.name) : bad.push(f.name + (x.status === 403 ? " (nemáte právo)" : "")); }
    }
    busy = false; ok.textContent = "Uložiť"; q("[data-no]").disabled = false;
    const go = route(t.lib, path), open = () => { if (location.hash === go) router(); else location.hash = go; };
    if (!dup.length && !bad.length) { d.close(); note(`✓ Uložené: ${nums.join(", ")}.` + (reg ? " V EduPage sa zaeviduje nasledujúci pracovný deň ráno." : "")); return open(); }
    err([nums.length ? `Uložené: ${nums.join(", ")}.` : "", dup.length ? `V priečinku už je súbor s rovnakým názvom, neprepísal sa: ${dup.join(", ")}. Ak ide o novšiu verziu, otvorte ten dokument v archíve a zvoľte „Nahradiť“. Ak je to iný dokument, premenujte ho a skúste znova.` : "", bad.length ? `Skontrolujte: ${bad.join(", ")}.` : ""].filter(Boolean).join(" "));
    q("[name=f]").value = ""; showFiles(); check();
  });
  document.body.appendChild(d); d.showModal();
  saveTargets().then(r => { T = r; draw(); }).catch(e => { console.error(e); list.innerHTML = `<div class="empty">Priečinky sa nepodarilo načítať.</div>`; });
}
async function markPending(it, on) {
  if (!it) return;
  if (S.demo) return note("V ukážke sa neukladá.");
  try { await S.setFields(it.lib, it.driveId, it.id, {sig: on ? "Čaká na podpis" : null}); router(); }
  catch (e) { console.error(e); note("Nepodarilo sa uložiť."); }
}
async function pendingPage() {
  crumbs([["Čaká na podpis", null]]);
  loading();
  let r;
  try { r = await S.pending(); } catch (e) { return fail(e); }
  view.innerHTML = `<div class="fh"><h2>Čaká na podpis</h2><div class="meta"><span class="k y">${plural(r.length, "dokument", "dokumenty", "dokumentov")}</span></div></div>
  <p class="lead">Dokumenty označené na podpis. Otvorte priečinok a kliknite na „Podpísať“ – podpis sa urobí občianskym preukazom (eID) cez program Autogram.</p>
  ${r.length ? `<table><thead><tr><th>Názov</th><th>Kde je uložený</th></tr></thead><tbody>${r.map(i => {
    const where = [i.lib, ...(i.path || "").split("/").filter(Boolean).map(s => info(s).code || info(s).title)].join(" › ");
    return `<tr class="hot"><td class="nm">${openLink(i)}${esc(i.name)}</a></td><td data-l="Kde"><a href="${route(i.lib, i.path)}">${esc(where)}</a></td></tr>`;
  }).join("")}</tbody></table>` : `<div class="state">Nič nečaká na podpis.</div>`}`;
}

async function search(q) {
  $("q").value = q;
  crumbs([["Hľadanie: " + q, null]]);
  loading("Hľadám…");
  let r;
  try {
    const [s, n] = await Promise.all([S.search(q).catch(e => { if (!S.findNumbers) throw e; console.error(e); return []; }), S.findNumbers ? S.findNumbers(q).catch(() => []) : []]);
    const seen = new Set(n.map(x => x.id)); r = [...n, ...s.filter(x => !seen.has(x.id))];
  } catch (e) { return fail(e); }
  const snip = s => esc(s).replace(/&lt;c0&gt;/g, "<mark class=\"hl\">").replace(/&lt;\/c0&gt;/g, "</mark>").replace(/&lt;ddd\/&gt;/g, " … ");
  view.innerHTML = `<div class="fh"><h2>Výsledky hľadania</h2><div class="meta"><span class="k">${plural(r.length, "výsledok", "výsledky", "výsledkov")}</span></div></div>
  ${r.length ? `<table class="selt"><thead><tr><th class="ck"><input type="checkbox" id="selAll" title="Označiť všetky nájdené dokumenty" aria-label="Označiť všetky"></th><th>Názov</th><th>Kde je uložený</th><th>Upravené</th></tr></thead><tbody>${r.map(i => {
    const where = [i.lib, ...(i.path || "").split("/").filter(Boolean).map(s => info(s).code || info(s).title)].join(" › ");
    const link = i.folder ? `<a href="${route(i.lib, (i.path ? i.path + "/" : "") + i.name)}"><span class="ic">▸</span>` : openLink(i) + `<span class="ic">${esc((i.name.split(".").pop() || "").slice(0, 4).toUpperCase())}</span>`;
    return `<tr${i.folder ? ' class="fold"' : ""}>${i.folder ? '<td class="ck"></td>' : ckCell(i)}<td class="nm">${link}${esc(i.folder ? info(i.name).title : i.name)}</a>${i.f?.edu || i.f?.arch ? ` <span class="k c">${esc(i.f.edu || i.f.arch)}</span>` : ""}${keepBadge(i.f)}${i.f ? extra(i.f) : ""}${i.snippet ? `<small>${snip(i.snippet)}</small>` : ""}</td>
      <td data-l="Kde"><a href="${route(i.lib, i.path || "")}">${esc(where)}</a></td><td class="num" data-l="Upravené">${esc(i.modified ? fmtD(i.modified) : "")}</td></tr>`;
  }).join("")}</tbody></table>` : `<div class="state">Nič sa nenašlo. Skúste iné slovo alebo číslo (napr. ARCH-0425, STKDN/1/2026, 11/2026). Nové dokumenty sa do hľadania dostanú zvyčajne do 15 minút.</div>`}`;
  bindSel(r.filter(i => !i.folder));
}

/* ---------- inšpekcia: čo poslala inšpekcia (súbory) a čo sme odovzdali (odkazy, nie kópie) ---------- */
// given[]: {doc: aktuálny dokument v jeho priečinku, sent: [{date, ver}]} – jeden dokument = jeden riadok, aj keď sa odovzdal viackrát
const insLast = g => g.sent[g.sent.length - 1];
const insSent = i => i.given.filter(g => g.sent.length);
const insTitle = i => i.title.replace(/^\d{4}-\d{2} /, "");
/* Natívne polia prehliadača (súbor, dátum, hlásenia o povinnom poli) sú v jazyku počítača – portál má vlastné, vždy po slovensky. */
const MONTHS = ["január", "február", "marec", "apríl", "máj", "jún", "júl", "august", "september", "október", "november", "december"];
function dateField(name, value = "", {month = false, req = false} = {}) {  // hodnota: RRRR-MM-DD alebo RRRR-MM
  const [y, m, d] = value.split("-").map(Number), opt = (v, t, on) => `<option value="${v}"${on ? " selected" : ""}>${t}</option>`, two = n => String(n).padStart(2, "0");
  const range = (n, f) => Array.from({length: n}, (_, i) => f(i)).join(""), y1 = Math.max(YEAR + (month ? 1 : 0), y || 0);
  return `<span class="dsel" data-date="${month ? "m" : "d"}"${req ? " data-req" : ""}><input type="hidden" name="${name}" value="${esc(value)}">
    ${month ? "" : `<select data-p="d" aria-label="Deň">${opt("", "deň", !d)}${range(31, i => opt(two(i + 1), i + 1 + ".", d === i + 1))}</select>`}
    <select data-p="m" aria-label="Mesiac">${opt("", "mesiac", !m)}${range(12, i => opt(two(i + 1), MONTHS[i], m === i + 1))}</select>
    <select data-p="y" aria-label="Rok">${opt("", "rok", !y)}${range(y1 - 2009, i => opt(y1 - i, y1 - i, y === y1 - i))}</select></span>`;
}
document.addEventListener("change", e => {
  const b = e.target.closest?.(".dsel"); if (!b) return;
  const v = p => b.querySelector(`[data-p=${p}]`)?.value || "";
  b.querySelector("input").value = (b.dataset.date === "m" ? [v("y"), v("m")] : [v("y"), v("m"), v("d")]).every(Boolean) ? (b.dataset.date === "m" ? `${v("y")}-${v("m")}` : `${v("y")}-${v("m")}-${v("d")}`) : "";
});
function formError(root) {  // vráti text chyby alebo ""
  const seen = el => !el.closest("[hidden]");
  if ([...root.querySelectorAll("input[data-need]")].some(i => seen(i) && !i.value.trim())) return "Doplňte názov.";
  for (const b of root.querySelectorAll(".dsel")) {
    if (!seen(b)) continue;
    const v = b.querySelector("input").value, part = [...b.querySelectorAll("select")].some(x => x.value);
    if (!v) { if (part || b.dataset.req != null) return b.dataset.date === "m" ? "Vyberte mesiac a rok." : "Vyberte deň, mesiac a rok."; continue; }
    if (b.dataset.date === "m") continue;
    const [y, m, d] = v.split("-").map(Number), t = new Date(y, m - 1, d);
    if (t.getMonth() !== m - 1) return "Taký dátum neexistuje.";
    if (v > today()) return "Dátum nemôže byť v budúcnosti.";
  }
  return "";
}
function ask(html, onOk) {  // malé okno; onOk vráti false, ak sa má okno nechať otvorené
  const d = document.createElement("dialog"); d.className = "pick ins";
  d.innerHTML = `<form method="dialog" novalidate>${html}<p class="err" role="alert" hidden></p><div class="row"><button class="btn sm" type="submit">Uložiť</button><button class="btn ghost sm" type="button" data-no>Zrušiť</button></div></form>`;
  d.querySelector("[data-no]").addEventListener("click", () => d.close());
  d.querySelector("form").addEventListener("submit", async e => {
    e.preventDefault(); const er = formError(d), b = d.querySelector("[type=submit]");
    d.querySelector(".err").textContent = er; d.querySelector(".err").hidden = !er; if (er) return;
    b.disabled = true;
    try { if (await onOk(d) !== false) d.close(); } catch (x) { console.error(x); note("Nepodarilo sa uložiť."); } finally { b.disabled = false; }
  });
  d.addEventListener("close", () => { const n = $("note"); if (n && d.contains(n)) document.body.appendChild(n); d.remove(); });  // hlásenie ostane viditeľné aj po zatvorení okna
  document.body.appendChild(d); d.showModal();
}
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`; };
const insNew = `<label>Názov <input name="n" maxlength="60" placeholder="napr. Školská inšpekcia" data-need></label><label>Mesiac kontroly ${dateField("m", today().slice(0, 7), {month: true, req: true})}</label>`;
const insId = d => { const n = d.querySelector("[name=n]").value.replace(/["*:<>?\/\\|#%]/g, " ").replace(/\s+/g, " ").replace(/^[\s_.~]+|[\s.]+$/g, ""), m = d.querySelector("[name=m]").value; return n && /^\d{4}-\d{2}$/.test(m) ? `${m} ${n}` : ""; };
async function insCreate(d) {
  const id = insId(d); if (!id) { note("Doplňte názov a mesiac."); return ""; }
  if (!(await S.inspections()).some(i => i.id === id)) await S.insWrite(id, {v: 1, given: []});
  return id;
}
async function handOver() {  // vybrané dokumenty → zoznam odovzdaných inšpekcii
  const items = [...SEL.values()]; if (!items.length) return;
  if (S.demo) return note("V ukážke sa neukladá.");
  let list; try { list = await S.inspections(); } catch (e) { console.error(e); return note("Zoznam inšpekcií sa nepodarilo načítať."); }
  ask(`<p><b>Odovzdané inšpekcii: ${esc(plural(items.length, "dokument", "dokumenty", "dokumentov"))}</b></p>
    <label>Inšpekcia <select name="i">${list.map(i => `<option value="${esc(i.id)}">${esc(i.title)}</option>`).join("")}<option value="">+ nová inšpekcia</option></select></label>
    <div data-new${list.length ? " hidden" : ""}>${insNew}</div>
    <label>Dátum odovzdania ${dateField("d", today(), {req: true})}</label>
    <p class="small">Dokumenty sa nekopírujú. Uloží sa len odkaz a verzia, ktorá platila v tento deň.</p>`, async d => {
    const id = d.querySelector("[name=i]").value || await insCreate(d); if (!id) return false;
    note("Ukladám…");
    const r = await S.insAdd(id, items, d.querySelector("[name=d]").value);
    if (r.none.length) note(`Nepridané – v ten deň ešte neboli v archíve: ${r.none.join(", ")}`); else note("✓ Uložené v zozname odovzdaných.");
    if (r.ok) { SEL.clear(); selBar(); const h = "#/inspekcia/" + encodeURIComponent(id); if (location.hash === h) router(); else location.hash = h; }
  });
  const dl = document.querySelector("dialog.ins"); dl.querySelector("[name=i]").addEventListener("change", e => { dl.querySelector("[data-new]").hidden = !!e.target.value; });
}
async function inspectionsPage() {
  crumbs([["Inšpekcia", null]]);
  loading();
  let r;
  try { r = await S.inspections(); } catch (e) { return fail(e); }
  view.innerHTML = `<div class="fh"><h2>Inšpekcia</h2><span class="grow"></span><button class="btn sm" type="button" id="insNew">Nová inšpekcia</button></div>
  ${r.length ? `<div class="inslist">${r.map(i => `<a class="box inscard" href="#/inspekcia/${encodeURIComponent(i.id)}"><b>${esc(insTitle(i))}</b><small>${esc(i.id.slice(0, 7).split("-").reverse().join("/"))}</small>
      <span class="insn"><span><b>${i.got.length}</b> od inšpekcie</span><span><b>${insSent(i).length}</b> odovzdané</span></span></a>`).join("")}</div>` : `<div class="state">Zatiaľ žiadna inšpekcia.</div>`}`;
  $("insNew").addEventListener("click", () => S.demo ? note("V ukážke sa neukladá.") : ask(`<p><b>Nová inšpekcia</b></p>${insNew}`, async d => { const id = await insCreate(d); if (!id) return false; location.hash = "#/inspekcia/" + encodeURIComponent(id); }));
}
async function inspectionPage(id) {
  crumbs([["Inšpekcia", "#/inspekcia"], [id, null]]);
  loading();
  let i;
  try { i = await S.inspection(id); } catch (e) { return fail(e); }
  if (!i) return fail({status: 404});
  crumbs([["Inšpekcia", "#/inspekcia"], [insTitle(i), null]]);
  const icon = n => `<span class="ic">${esc((n.split(".").pop() || "").slice(0, 4).toUpperCase())}</span>`;
  const z = i.given.filter(g => g.doc && g.changed).length;
  const where = d => [d.lib, ...(d.path || "").split("/").filter(Boolean).map(s => { const n = info(s); return /^[A-Z]/.test(n.code) ? n.code : /^\d{4}-\d{4}$/.test(s) ? s.replace("-", "/") : /^\d{4}-\d{2} /.test(s) ? s.slice(8) : n.title; })].join(" › ");
  view.innerHTML = `<div class="fh"><h2>${esc(insTitle(i))}</h2></div>
  <h3 class="sec"><span>1. Od inšpekcie</span><small>správy, protokoly a listy, ktoré nám poslali</small></h3>
  ${i.got.length ? `<table><thead><tr><th>Dokument</th><th>Dátum</th><th></th></tr></thead><tbody>${i.got.map(d => `<tr><td class="nm">${openLink(d)}${icon(d.name)}${esc(d.name)}</a></td><td class="num" data-l="Dátum">${esc(fmtD(d.f.dat || d.modified))}</td><td><div class="acts"><button class="btn ghost sm" type="button" data-dl="${esc(d.id)}">Stiahnuť</button></div></td></tr>`).join("")}</tbody></table>` : `<div class="state">Zatiaľ nič.</div>`}
  <div class="insdl"><button class="btn sm" type="button" id="insUp">Nahrať dokument od inšpekcie</button></div>
  <h3 class="sec"><span>2. Odovzdané inšpekcii</span><small>zoznam odkazov – dokumenty ostávajú vo svojich priečinkoch</small></h3>
  ${i.given.length ? `<p class="inswarn"><b>⚠ Odovzdané dokumenty nemažte z archívu.</b> Spolu s dokumentom by sa stratila aj verzia, ktorú dostala inšpekcia.</p>` : ""}
  ${z ? `<p class="lead">Po odovzdaní sa ${z === 1 ? "zmenil 1 dokument" : z < 5 ? `zmenili ${z} dokumenty` : `zmenilo ${z} dokumentov`}. Názov otvorí vždy aktuálny dokument, vedľa nájdete presne tú verziu, ktorú dostala inšpekcia.</p>` : ""}
  ${i.given.length ? `<table class="instab"><thead><tr><th>Dokument (aktuálny)</th><th>Odovzdané</th><th>Stav dnes</th><th></th></tr></thead><tbody>${i.given.map((g, n) => `<tr><td class="nm">${g.doc ? `${openLink(g.doc)}${icon(g.doc.name)}${esc(g.doc.name)}</a><small><a href="${route(g.doc.lib, g.doc.path)}">${esc(where(g.doc))}</a></small>` : `${esc(g.name || "dôverný dokument")}${g.arch ? `<small>${esc(g.arch)}</small>` : ""}`}</td>
    <td class="num" data-l="Odovzdané">${g.sent.map(s => esc(fmtD(s.date))).join("<br>") || "–"}</td>
    <td data-l="Stav dnes">${!g.doc ? `<span class="k d">nedostupný – vymazaný alebo bez oprávnenia</span>` : !g.sent.length ? `<span class="k">pripravené, zatiaľ neodovzdané</span>` : g.changed ? `<span class="k y">odvtedy zmenené</span>` : `<span class="k ok">✓ bez zmeny</span>`}</td>
    <td><div class="acts">${g.doc && g.changed ? `<button class="btn ghost sm" type="button" data-ver="${n}">Odovzdaná verzia</button>` : ""}${g.doc && (g.changed || !g.sent.length) ? `<button class="btn ghost sm" type="button" data-sent="${n}">${g.sent.length ? "Odovzdané znova" : "Označiť ako odovzdané"}</button>` : ""}<button class="out sm" type="button" data-rm="${n}" title="Odstráni len odkaz zo zoznamu, dokument ostane v archíve">odobrať</button></div></td></tr>`).join("")}</tbody></table>
  <div class="insdl"><button class="btn sm" type="button" data-own>Nahrať náš list inšpekcii</button><button class="btn ghost sm" type="button" data-zip="now">Stiahnuť aktuálne (ZIP)</button><button class="btn ghost sm" type="button" data-zip="sent">Stiahnuť tak, ako boli odovzdané (ZIP)</button></div>`
    : `<div class="state">Zatiaľ nič. V priečinku alebo vo výsledkoch hľadania označte dokumenty a dole stlačte „Odovzdané inšpekcii“.</div><div class="insdl"><button class="btn sm" type="button" data-own>Nahrať náš list inšpekcii</button></div>`}`;
  const on = (sel, fn) => view.querySelectorAll(sel).forEach(b => b.addEventListener("click", () => S.demo ? note("V ukážke sa súbory nesťahujú ani neukladajú.") : fn(b)));
  const sentName = g => g.doc.name.replace(/(\.[^.]*)?$/, ` (odovzdané ${insLast(g).date})$1`);
  on("#insUp", () => pickFiles(true, fs => uploadNew(INS.lib, INS.path + "/" + id, fs)));
  const askDate = (title, save, req) => ask(`<p><b>${esc(title)}</b></p><label>Dátum odovzdania ${dateField("d", req ? today() : "", {req: !!req})}</label>${req ? "" : `<p class="small">Ak ešte nie je odovzdaný, nechajte dátum prázdny.</p>`}`, async d => {
    const r = await save(d.querySelector("[name=d]").value);
    if (r?.none?.length) { note(`V ten deň ešte neboli v archíve: ${r.none.join(", ")}`); return false; }
    note("✓ Uložené."); router();
  });
  on("[data-own]", () => pickFiles(true, fs => {
    const up = [];  // nahrané raz, aj keď sa uloženie zopakuje s iným dátumom
    askDate("Náš list inšpekcii: " + fs.map(f => f.name).join(", "), async date => {
      while (up.length < fs.length) { const f = fs[up.length]; note(`Nahrávam: ${f.name}`); const u = await S.upload(INS.lib, INS.path + "/" + id, f.name, f); up.push({id: u.id, driveId: u.parentReference?.driveId, lib: INS.lib, name: u.name, f: {arch: u.arch}}); }
      return S.insAdd(id, up, date && date < today() ? today() : date).then(r => date && date < today() ? S.insDate(id, up, today(), date).then(() => r) : r);
    });
  }));
  on("[data-sent]", b => { const g = i.given[b.dataset.sent]; askDate("Odovzdané: " + g.doc.name, date => S.insAdd(id, [g.doc], date), true); });
  on("[data-dl]", b => download(i.got.find(d => d.id === b.dataset.dl), true));
  on("[data-ver]", async b => { const g = i.given[b.dataset.ver]; note("Sťahujem…"); try { saveBlob(await S.versionBlob(g.doc, insLast(g).ver), sentName(g)); } catch (e) { console.error(e); note("Odovzdaná verzia sa už v histórii súboru nenašla."); } });
  on("[data-rm]", b => { const g = i.given[b.dataset.rm]; ask(`<p><b>Odobrať zo zoznamu odovzdaných?</b></p><p class="small">${esc(g.doc?.name || g.name || g.arch)} – dokument ostane v archíve, zmizne len odkaz a záznam o odovzdaní.</p>`, async () => { await S.insRemove(id, g); router(); }); });
  on("[data-zip]", b => {
    const sent = b.dataset.zip === "sent", gs = i.given.filter(g => g.doc && (!sent || g.sent.length)); if (!gs.length) return note("Zatiaľ nič nebolo odovzdané.");
    zipItems(gs.map(g => ({...g.doc, name: sent ? sentName(g) : g.doc.name, src: g})), b, `Inspekcia-${id.slice(0, 7)}-${sent ? "odovzdane" : "aktualne"}`, it => sent ? S.versionBlob(it.src.doc, insLast(it.src).ver) : S.getBlob(it));
  });
}

async function discardPage() {
  crumbs([["Na vyradenie", null]]);
  loading();
  let r;
  try { r = await S.discard(YEAR); } catch (e) { return fail(e); }
  view.innerHTML = `<div class="fh"><h2>Na vyradenie v roku ${YEAR}</h2><div class="meta"><span class="k y">${plural(r.length, "dokument", "dokumenty", "dokumentov")}</span></div></div>
  <p class="lead">Dokumenty, ktorým uplynula lehota uloženia. Pred zničením treba vyraďovacie konanie a súhlas Štátneho archívu v Trnave (značka VO). Dokumenty so znakom A sa nezničia – odovzdajú sa archívu.</p>
  ${r.length ? `<table><thead><tr><th>Názov</th><th>Značka a školský rok</th><th>Vyradiť v r.</th><th>Kde je uložený</th></tr></thead><tbody>${r.map(i => {
    const where = [i.lib, ...(i.path || "").split("/").filter(Boolean).map(s => info(s).code || info(s).title)].join(" › ");
    return `<tr><td class="nm">${openLink(i)}${esc(i.name)}</a>${keepBadge(i.f)}</td><td class="num" data-l="Značka a školský rok">${esc(i.cs || "")}</td><td class="num" data-l="Vyradiť v r.">${esc(i.rok)}</td><td data-l="Kde"><a href="${route(i.lib, i.path)}">${esc(where)}</a></td></tr>`;
  }).join("")}</tbody></table>` : `<div class="state">V roku ${YEAR} nie je čo vyradiť.</div>`}`;
}

function pickFormat(name) {  // malé okno „Čo chcete stiahnuť?“
  return new Promise(res => {
    const d = document.createElement("dialog"); d.className = "pick";
    d.innerHTML = `<p><b>Čo chcete stiahnuť?</b></p><p class="small">${esc(name.replace(/\.pdf$/i, ""))}</p>
      <div class="row"><button class="btn sm" type="button" data-f="pdf">PDF na tlač</button><button class="btn sm" type="button" data-f="xlsx">Excel na úpravu</button><button class="btn ghost sm" type="button" data-f="">Zrušiť</button></div>`;
    let v = ""; d.querySelectorAll("[data-f]").forEach(b => b.addEventListener("click", () => { v = b.dataset.f; d.close(); }));
    d.addEventListener("close", () => { d.remove(); res(v); });
    ([...document.querySelectorAll("dialog[open]")].pop() || document.body).appendChild(d); d.showModal();
  });
}
async function download(it, plain) {
  if (!it) return;
  if (S.demo) return note("V ukážke sa súbory nesťahujú – po prihlásení sa stiahne skutočný dokument.");
  if (!plain && /\.pdf$/i.test(it.name) && it.parentId) {  // tematický plán: vybrať PDF alebo Excel
    let xl = viewing?.it === it ? viewing.xl : null;
    if (!xl) { try { if (/Tematick/i.test(await S.parentPath(it))) xl = await S.sibling(it, ["xlsx", "xls"]); } catch {} }
    if (xl) { const c = await pickFormat(it.name); if (!c) return; return download(c === "xlsx" ? xl : it, true); }
  }
  note("Sťahujem…");
  try {
    const b = URL.createObjectURL(await S.getBlob(it)), a = document.createElement("a");
    a.href = b; a.download = it.name || "dokument"; a.rel = "noopener"; a.style.display = "none";
    ([...document.querySelectorAll("dialog[open]")].pop() || document.body).appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(b), 60000); note("✓ Stiahnuté: " + (it.name || ""));
  } catch (e) { console.error(e); note("Súbor sa nepodarilo stiahnuť."); }
}
/* ---------- výber viacerých súborov a stiahnutie jedným ZIP ---------- */
// Výber ostáva aj pri prechode do iného priečinka alebo hľadania (napr. tematické plány z viacerých ročníkov),
// kým ho nezrušíte alebo nezatvoríte stránku.
const SEL = new Map();
const ckCell = i => `<td class="ck"><input type="checkbox" data-sel="${esc(i.id)}"${SEL.has(i.id) ? " checked" : ""} aria-label="Označiť ${esc(i.name)}"></td>`;
function bindSel(list) {
  const byId = new Map(list.map(i => [i.id, i])), boxes = [...view.querySelectorAll("[data-sel]")], all = $("selAll");
  const sync = () => { if (all) { const n = boxes.filter(b => b.checked).length; all.checked = !!boxes.length && n === boxes.length; all.indeterminate = n > 0 && n < boxes.length; } selBar(); };
  boxes.forEach(b => b.addEventListener("change", () => { const it = byId.get(b.dataset.sel); if (b.checked && it) SEL.set(it.id, it); else SEL.delete(b.dataset.sel); b.closest("tr")?.classList.toggle("sel", b.checked); sync(); }));
  boxes.forEach(b => b.closest("tr")?.classList.toggle("sel", b.checked));
  all?.addEventListener("change", () => { boxes.forEach(b => { b.checked = all.checked; const it = byId.get(b.dataset.sel); if (all.checked && it) SEL.set(it.id, it); else SEL.delete(b.dataset.sel); b.closest("tr")?.classList.toggle("sel", b.checked); }); sync(); });
  sync();
}
function selBar() {
  let bar = $("selbar");
  if (!bar) {
    bar = document.createElement("div"); bar.id = "selbar"; bar.setAttribute("role", "region"); bar.setAttribute("aria-label", "Vybrané súbory");
    bar.innerHTML = `<span id="selN"></span><button class="btn sm" type="button" id="selDl">Stiahnuť</button><button class="btn ghost sm" type="button" id="selIns">Odovzdané inšpekcii</button><button class="btn ghost sm" type="button" id="selClr">Zrušiť výber</button>`;
    document.body.appendChild(bar);
    $("selDl").addEventListener("click", downloadZip);
    $("selIns").addEventListener("click", handOver);
    $("selClr").addEventListener("click", () => { SEL.clear(); view.querySelectorAll("[data-sel]").forEach(b => { b.checked = false; b.closest("tr")?.classList.remove("sel"); }); const a = $("selAll"); if (a) { a.checked = false; a.indeterminate = false; } selBar(); });
  }
  const n = SEL.size, sz = [...SEL.values()].reduce((t, i) => t + (i.size || 0), 0);
  bar.hidden = !n; document.body.classList.toggle("hassel", !!n);
  $("selN").innerHTML = `Vybrané: <b>${esc(plural(n, "súbor", "súbory", "súborov"))}</b>${sz ? ` <small>(${esc(kb(sz))})</small>` : ""}`;
  $("selDl").textContent = n > 1 ? "Stiahnuť ako ZIP" : "Stiahnuť";
}
async function downloadZip() {
  const items = [...SEL.values()]; if (!items.length) return;
  if (items.length === 1) return download(items[0], true);
  if (S.demo) return note("V ukážke sa súbory nesťahujú – po prihlásení sa stiahne skutočný ZIP.");
  await zipItems(items, $("selDl"), "Archiv-STKDN"); selBar();
}
function saveBlob(blob, name) {
  const u = URL.createObjectURL(blob), a = document.createElement("a");
  a.href = u; a.download = name; a.rel = "noopener"; a.style.display = "none";
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 120000);
}
async function zipItems(items, btn, prefix, blobOfItem = it => S.getBlob(it)) {
  const label = btn.textContent; btn.disabled = true;
  const files = [], used = new Set(), failed = [];
  try {
    for (let k = 0; k < items.length; k++) {
      const it = items[k]; btn.textContent = `Sťahujem ${k + 1} / ${items.length}…`;
      let name = String(it.name || "dokument").replace(/[\\/:*?"<>|]/g, "_");
      if (used.has(name.toLowerCase())) { const m = /^(.*?)(\.[^.]*)?$/.exec(name); let c = 2; while (used.has(`${m[1]} (${c})${m[2] || ""}`.toLowerCase())) c++; name = `${m[1]} (${c})${m[2] || ""}`; }
      try { files.push({name, data: new Uint8Array(await (await blobOfItem(it)).arrayBuffer()), date: it.modified ? new Date(it.modified) : new Date()}); used.add(name.toLowerCase()); }
      catch (e) { console.error(e); failed.push(it.name); }
    }
    if (!files.length) throw new Error("nothing downloaded");
    const d = new Date(), stamp = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
    saveBlob(makeZip(files), `${prefix}-${stamp}.zip`);
    note(failed.length ? `ZIP stiahnutý, ale ${plural(failed.length, "súbor sa nepodarilo", "súbory sa nepodarilo", "súborov sa nepodarilo")} pridať: ${failed.join(", ")}` : `✓ Stiahnuté v ZIP: ${plural(files.length, "súbor", "súbory", "súborov")}`);
  } catch (e) { console.error(e); note("Súbory sa nepodarilo stiahnuť."); }
  finally { btn.disabled = false; btn.textContent = label; }
}
// jednoduchý ZIP bez kompresie (PDF a Office sú už skomprimované); názvy v UTF-8, aby ostala diakritika
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
function makeZip(files) {
  const enc = new TextEncoder(), parts = [], cen = []; let off = 0;
  for (const f of files) {
    const nm = enc.encode(f.name), crc = crc32(f.data), d = f.date;
    const time = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1), date = ((Math.max(1980, d.getFullYear()) - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
    h.setUint16(10, time, true); h.setUint16(12, date, true); h.setUint32(14, crc, true); h.setUint32(18, f.data.length, true); h.setUint32(22, f.data.length, true);
    h.setUint16(26, nm.length, true); h.setUint16(28, 0, true);
    parts.push(h, nm, f.data);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true);
    c.setUint16(12, time, true); c.setUint16(14, date, true); c.setUint32(16, crc, true); c.setUint32(20, f.data.length, true); c.setUint32(24, f.data.length, true);
    c.setUint16(28, nm.length, true); c.setUint32(42, off, true);
    cen.push(c, nm); off += 30 + nm.length + f.data.length;
  }
  const csz = cen.reduce((t, x) => t + x.byteLength, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, csz, true); e.setUint32(16, off, true);
  return new Blob([...parts, ...cen, e], {type: "application/zip"});
}
/* ---------- prehliadač dokumentov v portáli ---------- */
let viewing = null, ME = "";
// Kto smie upravovať dokumenty už podpísané KEP (po potvrdení; podpis tým stráca platnosť).
const SIGNED_EDITORS = ["abdullova@stkdn.sk", "valeria.zilova@stkdn.sk", "dusan.nebyla@stkdn.sk"];
const isOffice = n => /\.(docx?|xlsx?|pptx?)$/i.test(n);
const isSigned = it => /podpísan/i.test(it?.f?.sig || "");
function confirmUnsign(it, src) {
  return new Promise(ok => {
    const d = document.createElement("dialog"); d.id = "unsign";
    const pdf = !isOffice(it.name);
    d.innerHTML = `<form method="dialog"><h3>Upraviť podpísaný dokument?</h3>
      <p><b>${esc(it.name)}</b> je podpísaný kvalifikovaným elektronickým podpisom${it.f?.signer ? " (" + esc(it.f.signer) + ")" : ""}.</p>
      ${pdf ? `<ul><li>Upravuje sa ${src ? `pracovná verzia vo Worde` : `pracovná verzia vo Worde – najprv ju jednorazovo nahráte (PDF otvorte vo Worde a uložte ako .docx)`}.</li>
      <li>Podpísané PDF <b>ostáva platné</b>, kým novú verziu nepodpíšete.</li>
      <li>Po podpise nové PDF <b>nahradí</b> staré – v archíve zostane jeden dokument, staré PDF ostane len v histórii verzií.</li>
      <li>Kým nepodpíšete, portál nedovolí odísť.</li></ul>`
      : `<ul><li>Po zmene <b>podpis prestane platiť</b>.</li>
      <li>Dokument sa vráti do stavu <b>„Čaká na podpis“</b> a treba ho podpísať znova.</li>
      <li>Podpísaná verzia ostáva uložená v histórii verzií SharePointu.</li></ul>`}
      <label class="chk"><input type="checkbox" id="uOk"> Rozumiem, upravený dokument treba znova podpísať.</label>
      <div class="row"><button class="btn ghost sm" value="no">Zrušiť</button><button class="btn sm" value="yes" id="uGo" disabled>Pokračovať</button></div></form>`;
    document.body.appendChild(d);
    d.querySelector("#uOk").addEventListener("change", e => d.querySelector("#uGo").disabled = !e.target.checked);
    d.addEventListener("close", () => { const v = d.returnValue === "yes"; d.remove(); ok(v); });
    d.showModal();
  });
}
/* Upravený podpísaný dokument treba znova podpísať – okno sa nedá zavrieť inak. */
const RS = "stkdn-resign";
const resignGet = () => { try { return JSON.parse(localStorage.getItem(RS) || "null"); } catch { return null; } };
async function resignStart(it, src) {
  const p = {id: it.id, driveId: it.driveId, parentId: it.parentId, lib: it.lib, name: it.name, signer: it.f?.signer || "", ver: null, by: ME,
             src: src ? {id: src.id, name: src.name, driveId: src.driveId, lib: src.lib} : null};
  try { p.ver = await S.curVersion(it); } catch (e) { console.error(e); }
  if (src) try { p.srcVer = await S.curVersion(src); } catch (e) { console.error(e); }
  localStorage.setItem(RS, JSON.stringify(p));
}
addEventListener("beforeunload", e => { if (resignGet()) { e.preventDefault(); e.returnValue = ""; } });
function openEditor(it) {  // volať priamo z kliknutia (inak prehliadač zablokuje nové okno); všade Word/Excel pre web
  const w = window.open("", "_blank");
  S.editUrl(it).then(u => {
    if (w) w.location.href = u.web; else location.href = u.web;
  }).catch(e => { if (w) w.close(); note("Dokument sa nepodarilo otvoriť na úpravu."); console.error(e); });
}
function mustSign() {
  const p = resignGet(); if (!p || (p.by && ME && p.by !== ME)) return;
  if ($("resign")) return;
  const it = {id: p.id, driveId: p.driveId, parentId: p.parentId, lib: p.lib, name: p.name, f: {}};
  const src = p.src ? {...p.src, f: {}} : null, pdf = !isOffice(p.name);
  const d = document.createElement("dialog"); d.id = "resign";
  d.innerHTML = pdf ? `<h3>Úprava podpísaného PDF</h3>
    <p><b>${esc(p.name)}</b> – pôvodné podpísané PDF ostáva platné, kým novú verziu nepodpíšete. Po podpise ho nové PDF nahradí.</p>
    <p>Toto okno sa zatvorí až po podpise, alebo keď úpravu zrušíte.</p>
    <div class="col">${src ? `<button class="btn" type="button" id="rEdit">1. Otvoriť Word na úpravu</button>
      <button class="btn" type="button" id="rSign">2. Podpísať KEP – Word sa prevedie do PDF a nahradí staré</button>`
      : `<button class="btn" type="button" id="rWord">1. Nahrať Word verziu tohto dokumentu (.docx)</button>`}
    <button class="btn ghost" type="button" id="rUp">Nahrať už podpísané PDF</button>
    <button class="btn ghost" type="button" id="rBack">Zrušiť úpravu (ostane pôvodné podpísané PDF)</button></div>
    <p class="small">${src ? "Word ukladá zmeny automaticky – pred podpisom zatvorte okno s Wordom." : "Word verziu získate tak, že PDF otvoríte vo Worde (Súbor › Otvoriť) a uložíte ako .docx. Stačí to raz, potom sa dokument upravuje už len cez portál."}</p>`
  : `<h3>Dokument bol upravený – podpíšte ho</h3>
    <p><b>${esc(p.name)}</b> bol podpísaný a teraz ste ho otvorili na úpravu. Pôvodný podpis už neplatí.</p>
    <p>Toto okno sa zatvorí až vtedy, keď dokument znova podpíšete alebo vrátite pôvodnú podpísanú verziu.</p>
    <div class="col"><button class="btn" type="button" id="rEdit">1. Otvoriť dokument na úpravu</button>
    <button class="btn" type="button" id="rSign">2. Podpísať KEP (Autogram)</button>
    <button class="btn ghost" type="button" id="rUp">Nahrať podpísaný súbor</button>
    ${p.ver ? `<button class="btn ghost" type="button" id="rBack">Vrátiť pôvodnú podpísanú verziu</button>` : ""}</div>
    <p class="small">Úpravy vo Worde/Exceli sa ukladajú automaticky – pred podpisom zatvorte okno s dokumentom.</p>`;
  document.body.appendChild(d);
  d.addEventListener("cancel", e => e.preventDefault());  // Esc nezatvorí
  const done = () => { localStorage.removeItem(RS); d.close(); d.remove(); router(); };
  let path = null; const getPath = async () => path ??= await S.parentPath(it);
  d.querySelector("#rEdit")?.addEventListener("click", () => openEditor(src || it));
  d.querySelector("#rWord")?.addEventListener("click", () => pickFiles(false, async fs => {
    if (!/\.docx?$/i.test(fs[0].name)) return note("Vyberte súbor Word (.docx).");
    try { note("Ukladám Word verziu…"); const w = await S.putWork(it, fs[0]);
      p.src = {id: w.id, name: w.name, driveId: w.driveId, lib: w.lib}; p.srcVer = null; localStorage.setItem(RS, JSON.stringify(p));
      d.close(); d.remove(); mustSign(); note("✓ Word verzia je uložená – môžete ju upraviť."); }
    catch (x) { console.error(x); note("Word verziu sa nepodarilo uložiť."); }
  }));
  d.querySelector("#rSign")?.addEventListener("click", async e => { const btn = e.currentTarget; try { if (src ? await signFromWord(src, it, btn) : await signDoc(it, await getPath(), btn)) done(); } catch (x) { console.error(x); note("Podpisovanie sa nepodarilo."); } });
  d.querySelector("#rUp").addEventListener("click", () => pickFiles(false, async fs => { try { if (await uploadSigned(it, await getPath(), fs[0])) done(); } catch (x) { console.error(x); } }));
  d.querySelector("#rBack")?.addEventListener("click", async e => {
    const btn = e.currentTarget; btn.disabled = true;
    try {
      if (pdf) { if (src && p.srcVer) await S.restoreVersion(src, p.srcVer).catch(x => console.warn(x)); note("Úprava zrušená – platí pôvodné podpísané PDF."); }
      else { await S.restoreVersion(it, p.ver); await S.setFields(it.lib, it.driveId, it.id, {sig: "Podpísané KEP", signer: p.signer || null}); note("✓ Vrátená pôvodná podpísaná verzia."); }
      done();
    } catch (x) { console.error(x); note("Pôvodnú verziu sa nepodarilo vrátiť."); btn.disabled = false; }
  });
  d.showModal();
}
async function unsign(it) {
  await S.setFields(it.lib, it.driveId, it.id, {sig: "Čaká na podpis", signer: null});
  if (it.f) { it.f.sig = "Čaká na podpis"; it.f.signer = null; }
}
function viewer() {
  let d = $("viewer"); if (d) return d;
  d = document.createElement("dialog"); d.id = "viewer";
  d.innerHTML = `<div class="vh"><b id="vName"></b><span class="grow"></span><button class="btn sm" type="button" id="vEd" hidden>Upraviť</button><button class="btn ghost sm" type="button" id="vPdf" hidden>Aktualizovať PDF z Wordu</button><button class="btn ghost sm" type="button" id="vRep" title="Nahrať novšiu verziu tohto dokumentu zo súboru">Nahradiť</button><button class="btn ghost sm" type="button" id="vDl">Stiahnuť</button><button class="btn ghost sm" type="button" id="vNew">Otvoriť v novom okne</button><button class="btn sm" type="button" id="vX">Zavrieť</button></div><div class="vb"><div class="state" id="vSt">Otváram dokument…</div><iframe id="vF" title="Dokument" hidden></iframe></div>`;
  document.body.appendChild(d);
  const close = () => { d.close(); };
  d.addEventListener("close", () => { const f = $("vF"); f.src = "about:blank"; f.hidden = true; if (viewing?.blob) URL.revokeObjectURL(viewing.blob); viewing = null; });
  $("vX").addEventListener("click", close);
  $("vDl").addEventListener("click", () => viewing && download(viewing.it));
  $("vPdf").addEventListener("click", async e => {
    if (!viewing?.src) return; const it = viewing.it, btn = e.currentTarget; btn.disabled = true;
    try { note("Prevádzam Word do PDF…"); await S.putContent(it, await S.pdfOf(viewing.src)); note("✓ PDF je aktualizované podľa Wordu."); viewDoc(it); }
    catch (x) { console.error(x); note("PDF sa nepodarilo aktualizovať."); } finally { btn.disabled = false; }
  });
  $("vEd").addEventListener("click", async () => {
    if (!viewing) return; const it = viewing.it, ext = (it.name.split(".").pop() || "").toLowerCase();
    if (viewing.xl) { openEditor(viewing.xl); return note("PDF tematického plánu sa tvorí z EduPage – Excel slúži na úpravy a import."); }
    if (isSigned(it)) {
      if (S.demo) return note("V ukážke sa neukladá.");
      const src = isOffice(it.name) ? null : (viewing.src ?? await S.sibling(it, ["docx", "doc"]).catch(() => null));
      if (!await confirmUnsign(it, src)) return;
      try { await resignStart(it, src); if (isOffice(it.name)) await unsign(it); } catch (e) { console.error(e); localStorage.removeItem(RS); return note("Nepodarilo sa zrušiť stav podpisu."); }
      d.close(); mustSign(); return;
    }
    if (!isOffice(it.name) && viewing.src) { openEditor(viewing.src); $("vPdf").hidden = false; return note("Po úprave Wordu stlačte „Aktualizovať PDF“."); }
    openEditor(it);
  });
  $("vRep").addEventListener("click", () => {
    if (!viewing) return; const it = viewing.it;
    if (isSigned(it)) return note(SIGNED_EDITORS.includes(ME) ? "Dokument je podpísaný – použite „Upraviť podpísaný…“." : "Dokument je podpísaný, zmeniť ho môže len vedenie školy.");
    pickFiles(false, fs => replaceDoc(it, fs[0]));
  });
  $("vNew").addEventListener("click", async () => {
    if (!viewing) return; const it = viewing.it;
    const w = window.open("", "_blank");
    try { const b = viewing.blob || URL.createObjectURL(await S.getBlob(it)); viewing.blob = b; if (w) w.location.href = b; else location.href = b; }
    catch (e) { if (w) w.close(); note("Dokument sa nepodarilo otvoriť."); console.error(e); }
  });
  return d;
}
const extOf = n => (/\.([^.]+)$/.exec(n || "")?.[1] || "").toLowerCase().replace("jpeg", "jpg");
/* Nahradiť: nová verzia toho istého dokumentu – názov, číslo aj údaje ostanú, stará verzia je v histórii */
function replaceDoc(it, file) {
  if (extOf(file.name) !== extOf(it.name)) return note(`Vyberte súbor rovnakého typu (.${extOf(it.name)}).`);
  const d = document.createElement("dialog"); d.className = "pick ins save";
  d.innerHTML = `<form method="dialog"><h2>Nahradiť dokument?</h2><p class="tip">V archíve: <b>${esc(it.name)}</b><br>Nový súbor: <b>${esc(file.name)}</b></p>
    <p class="small">Názov a číslo dokumentu ostanú rovnaké. Stará verzia zostane v histórii.</p><p class="err" role="alert" hidden></p>
    <div class="row"><button class="btn sm" type="submit">Nahradiť</button><button class="btn ghost sm" type="button" data-no>Zrušiť</button></div></form>`;
  const ok = d.querySelector("[type=submit]"), no = d.querySelector("[data-no]"), er = d.querySelector(".err");
  no.addEventListener("click", () => d.close());
  d.addEventListener("cancel", e => { if (ok.disabled) e.preventDefault(); });
  d.addEventListener("close", () => { const n = $("note"); if (n && d.contains(n)) document.body.appendChild(n); d.remove(); });
  d.querySelector("form").addEventListener("submit", async e => {
    e.preventDefault(); if (ok.disabled) return;
    if (S.demo) return note("V ukážke sa nenahráva.");
    ok.disabled = no.disabled = true; ok.textContent = "Nahrádzam…"; er.hidden = true;
    try { await S.replace(it, file); d.close(); note("✓ Dokument je nahradený novou verziou."); if (viewing?.it === it) viewDoc(it); router(); }
    catch (x) { console.error(x); ok.disabled = no.disabled = false; ok.textContent = "Nahradiť"; er.hidden = false;
      er.textContent = x.status === 423 ? "Dokument má práve niekto otvorený. Zatvorte ho a skúste o chvíľu znova." : x.status === 403 ? "Tento dokument nemáte právo meniť." : "Dokument sa nepodarilo nahradiť."; }
  });
  document.body.appendChild(d); d.showModal();
}
async function viewDoc(it) {
  if (!it) return;
  const d = viewer(), f = $("vF"), st = $("vSt");
  viewing = {it}; $("vName").textContent = it.name;
  $("vEd").hidden = isSigned(it) ? !SIGNED_EDITORS.includes(ME) : !isOffice(it.name);
  $("vEd").textContent = isSigned(it) ? "Upraviť podpísaný…" : "Upraviť"; $("vPdf").hidden = true;
  if (/\.pdf$/i.test(it.name) && !S.demo && it.parentId) S.sibling(it, ["docx", "doc"]).then(async src => {
    if (viewing?.it !== it) return;
    if (src) { viewing.src = src; if (!isSigned(it)) { $("vEd").hidden = false; $("vEd").textContent = "Upraviť (Word)"; } return; }
    const xl = await S.sibling(it, ["xlsx", "xls"]).catch(() => null);  // tematické plány: Excel na úpravu je v skrytom priečinku
    if (viewing?.it !== it || !xl) return; viewing.xl = xl;
    $("vEd").hidden = false; $("vEd").textContent = "Upraviť (Excel)";
  }).catch(() => {});
  st.textContent = "Otváram dokument…"; st.hidden = false; f.hidden = true;
  if (!d.open) d.showModal();
  f.onload = () => { if (f.src && f.src !== "about:blank") { st.hidden = true; f.hidden = false; } };
  const isPdf = /\.pdf$/i.test(it.name);
  try {
    const u = await S.preview(it); if (!u) throw new Error("no preview");
    if (viewing?.it !== it) return;
    f.src = u;
  } catch (e) {
    console.error(e);
    try {
      if (!isPdf) throw e;
      const b = URL.createObjectURL(new Blob([await S.getBlob(it)], {type: "application/pdf"}));
      if (viewing?.it !== it) return URL.revokeObjectURL(b);
      viewing.blob = b; f.src = b;
    } catch (e2) { st.textContent = "Dokument sa nepodarilo zobraziť. Skúste „Stiahnuť“."; return; }
  }
  setTimeout(() => { if (viewing?.it === it) { st.hidden = true; f.hidden = false; } }, 4000);
}
function note(t) {
  let n = $("note"); if (!n) { n = document.createElement("div"); n.id = "note"; n.setAttribute("role", "status");
    document.body.appendChild(n); }
  const host = [...document.querySelectorAll("dialog[open]")].pop() || document.body; if (n.parentNode !== host) host.appendChild(n);
  n.textContent = t; n.hidden = false; clearTimeout(n._t); n._t = setTimeout(() => n.hidden = true, 3500);
}

function router() {
  if (!S) return;
  const h = location.hash.replace(/^#\/?/, "");
  window.scrollTo(0, 0);
  view.classList.remove("all"); document.body.classList.toggle("home", !/^(k\/|hladat\/|inspekcia|predpisy$|vyradenie$|na-podpis$)/.test(h));
  if (h.startsWith("k/")) { const [lib, ...rest] = h.slice(2).split("/"); return folder(decodeURIComponent(lib), decPath(rest.join("/"))); }
  if (h.startsWith("hladat/")) return search(decodeURIComponent(h.slice(7)));
  if (S.inspections && h === "inspekcia") return inspectionsPage();
  if (S.inspections && h.startsWith("inspekcia/")) return inspectionPage(decodeURIComponent(h.slice(10)));
  if (h === "predpisy") return predpisyPage();
  if (h === "vyradenie") return discardPage();
  if (h === "na-podpis") return pendingPage();
  return home();
}

async function enter(src) {
  S = src;
  document.body.classList.add("signed");
  $("gate").hidden = true; $("app").hidden = false;
  loading("Pripájam sa k archívu…");
  try {
    const me = await S.init(); ME = (me.upn || "").toLowerCase();
    setTimeout(mustSign, 1500);
    $("saveDoc").onclick = () => saveDialog();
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
  document.addEventListener("click", e => { const v = e.target.closest("a[data-view]"); if (v && S && !S.demo && !e.metaKey && !e.ctrlKey) { e.preventDefault(); viewDoc(REG.get(v.dataset.view)); } });
  document.addEventListener("click", e => { const a = e.target.closest("a[data-demo]"); if (a) { e.preventDefault(); note("V ukážke sa dokumenty neotvárajú – po prihlásení sa otvoria v prehliadači."); } });
  window.addEventListener("hashchange", router);

  let pca = null;
  const ls = {get: k => { try { return localStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { v == null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch {} }};
  const HINT = "stkdnLoginHint";
  const go = acc => { pca.setActiveAccount(acc); if (acc.username) ls.set(HINT, acc.username); ss.set("stkdnDemo", null); return enter(liveSource(pca, acc)); };
  if (C.clientId) {
    pca = new msal.PublicClientApplication({
      auth: {clientId: C.clientId, authority: "https://login.microsoftonline.com/" + (C.tenantId || "organizations"), redirectUri: new URL("redirect.html", location.href).href},
      /* localStorage: prihlásenie platí vo všetkých kartách a po zatvorení prehliadača (ak si používateľ zvolil „Zostať prihlásený“) */
      cache: {cacheLocation: "localStorage"}
    });
    try {
      await pca.initialize();
      const res = await pca.handleRedirectPromise();
      const accs = pca.getAllAccounts(); const hint = ls.get(HINT);
      const acc = res?.account || accs.find(a => a.username === hint) || accs[0];
      if (acc) return go(acc);
    } catch (e) { $("err").textContent = "Prihlásenie sa nepodarilo. Skúste to znova."; $("err").hidden = false; console.error(e); }
  }
  if (!C.clientId) return loadDemo(); /* ukážka iba bez nastaveného clientId (lokálny vývoj) */
  $("gate").hidden = false;
  const hint = ls.get(HINT);
  if (hint && $("signin")) $("signin").title = "Prihlásiť ako " + hint;
  /* tiché prihlásenie podľa posledného konta na pozadí (v Safari môže zlyhať – potom stačí jedno kliknutie) */
  if (pca && hint && !ss.get("stkdnSilentTried")) {
    ss.set("stkdnSilentTried", "1");
    pca.ssoSilent({scopes: C.scopes, loginHint: hint}).then(r => { if (r?.account && !S) { $("gate").hidden = true; go(r.account); } })
      .catch(e => console.info("ssoSilent:", e?.errorCode || e));
  }
  $("signin").addEventListener("click", () => {
    if (!pca) { $("err").textContent = "Prihlásenie začne fungovať po registrácii aplikácie v Microsoft Entra. Zatiaľ si pozrite ukážku."; $("err").hidden = false; return; }
    /* známe konto → bez výberu konta (Microsoft ho rovno prihlási); inak výber konta */
    const h = ls.get(HINT);
    pca.loginRedirect(h ? {scopes: C.scopes, loginHint: h, redirectStartPage: location.href}
                        : {scopes: C.scopes, prompt: "select_account", redirectStartPage: location.href});
  });
}
start();
})();
