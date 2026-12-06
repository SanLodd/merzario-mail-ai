/* Merzario Mail AI – Outlook taakvenster (v1)
   Generieke add-in: bepaalt de mailbox van de geopende mail, kiest het bijbehorende
   profiel uit config.js en leest de AI-analyse uit de SharePoint-log van die mailbox
   op basis van het internetMessageId. Eerste profiel: "airfreight". */

const CFG = window.APP_CONFIG;
const SCOPES = ["Sites.Read.All"];
let pca = null;
let siteId = null;

// Tabs per profiel
const PROFILES = {
  airfreight: {
    tabs: [
      { id: "analyse", icon: "🧠", label: "Analyse" },
      { id: "extracties", icon: "🔎", label: "Extracties" },
      { id: "cw", icon: "✈️", label: "CW" },
      { id: "acties", icon: "⚡", label: "Acties" },
      { id: "links", icon: "🔗", label: "Links" }
    ],
    defaultTab: "analyse"
  }
};

const state = {
  mailbox: "",
  box: null,        // config van de mailbox
  profile: null,    // PROFILES[...]
  tab: null,
  row: null,        // SharePoint-item (nieuwste)
  count: 0,
  ai: null,         // geparste AiJson
  rr: null,         // geparste RateRequestJson
  cw: [],           // geparste CwFieldsJson
  notFound: false
};

// ---------- Start ----------
Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Outlook) {
    show(`<div class="state">Deze invoegtoepassing werkt alleen in Outlook.</div>`);
    return;
  }
  document.getElementById("refresh").onclick = () => loadCurrentItem();
  try {
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => loadCurrentItem());
  } catch (e) { /* oudere clients */ }
  try {
    pca = await msal.createNestablePublicClientApplication({
      auth: {
        clientId: CFG.clientId,
        authority: `https://login.microsoftonline.com/${CFG.tenantId}`,
        redirectUri: window.location.origin + window.location.pathname
      },
      cache: { cacheLocation: "localStorage" }
    });
  } catch (e) {
    showError("MSAL kon niet starten", e);
    return;
  }
  loadCurrentItem();
});

// ---------- Mailbox bepalen ----------
// Gedeelde/gedelegeerde map: eigenaar van de map. Anders: het ingelogde account.
function getMailboxAddress() {
  return new Promise((resolve) => {
    const item = Office.context.mailbox.item;
    const fallback = () => resolve(((Office.context.mailbox.userProfile || {}).emailAddress || "").toLowerCase());
    try {
      if (item && typeof item.getSharedPropertiesAsync === "function") {
        item.getSharedPropertiesAsync((r) => {
          if (r.status === Office.AsyncResultStatus.Succeeded && r.value && r.value.owner) {
            resolve(String(r.value.owner).toLowerCase());
          } else {
            fallback();
          }
        });
        return;
      }
    } catch (e) { /* geen gedeelde map */ }
    fallback();
  });
}

// ---------- Token & Graph ----------
async function getToken() {
  const req = { scopes: SCOPES };
  try {
    const r = await pca.acquireTokenSilent(req);
    return r.accessToken;
  } catch (silentErr) {
    console.log("Stil token mislukt, popup proberen:", silentErr);
    const r = await pca.acquireTokenPopup(req);
    return r.accessToken;
  }
}

async function graph(path) {
  const token = await getToken();
  const res = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
      Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly"
    }
  });
  if (!res.ok) {
    const txt = await res.text();
    throw new Error(`Graph ${res.status}: ${txt.substring(0, 500)}`);
  }
  return res.json();
}

async function getSiteId() {
  if (siteId) return siteId;
  const s = await graph(`/sites/${CFG.spHost}:${CFG.spSitePath}?$select=id`);
  siteId = s.id;
  return siteId;
}

// ---------- Data laden ----------
async function loadCurrentItem() {
  Object.assign(state, { row: null, count: 0, ai: null, rr: null, cw: [], notFound: false });
  const item = Office.context.mailbox.item;
  hideTabs();
  if (!item) { show(`<div class="state">Selecteer een e-mail.</div>`); return; }

  state.mailbox = await getMailboxAddress();
  state.box = (CFG.mailboxes || {})[state.mailbox] || null;
  if (!state.box) {
    state.profile = null;
    document.getElementById("title").textContent = "Merzario Mail AI";
    show(`<div class="state">Deze mailbox is niet ingesteld voor Merzario Mail AI.<br><br><span class="muted">Mailbox: ${esc(state.mailbox || "onbekend")}</span></div>`);
    return;
  }
  state.profile = PROFILES[state.box.profile];
  if (!state.profile) { show(`<div class="state error">Onbekend profiel "${esc(state.box.profile)}" in config.js.</div>`); return; }
  document.getElementById("title").textContent = state.box.title || "Merzario Mail AI";
  if (!state.tab) state.tab = loadPref("tab_" + state.box.profile, state.profile.defaultTab);

  const mid = item.internetMessageId;
  if (!mid) { show(`<div class="state">Geen internetMessageId beschikbaar voor dit item (bijvoorbeeld een concept).</div>`); return; }

  show(`<div class="state">AI-analyse ophalen…</div>`);
  try {
    const sid = await getSiteId();
    const list = encodeURIComponent(state.box.spListName);
    const filter = encodeURIComponent(`fields/InternetMessageId eq '${mid.replace(/'/g, "''")}'`);
    const data = await graph(`/sites/${sid}/lists/${list}/items?$expand=fields&$filter=${filter}&$top=20`);
    const rows = (data.value || []).sort((a, b) => new Date(b.createdDateTime) - new Date(a.createdDateTime));
    state.count = rows.length;
    if (rows.length) {
      state.row = rows[0];
      state.ai = parseJson(get("AiJson"), null);
      state.rr = parseJson(get("RateRequestJson"), null);
      state.cw = parseJson(get("CwFieldsJson"), []) || [];
    } else {
      state.notFound = true;
    }
    buildTabs();
    setTab(state.tab);
  } catch (e) {
    showError("Ophalen mislukt", e);
  }
}

// ---------- Veldhulpen ----------
function F() { return (state.row && state.row.fields) || {}; }
function get(name) {
  const f = F();
  if (f[name] !== undefined) return f[name];
  const k = Object.keys(f).find((x) => x.toLowerCase() === name.toLowerCase());
  return k ? f[k] : undefined;
}
function txt(v) { return v === undefined || v === null ? "" : typeof v === "object" ? (v.Url || v.url || JSON.stringify(v)) : String(v); }
function isTrue(v) { const s = String(v).toLowerCase(); return v === true || s === "true" || s === "ja" || s === "yes"; }
function list(col) { return txt(get(col)).split(",").map((s) => s.trim()).filter(Boolean); }
function parseJson(v, dflt) {
  const s = txt(v).trim();
  if (!s || s === "null") return dflt;
  try { return JSON.parse(s); } catch (e) { return dflt; }
}
function cwValue(label) {
  const f = (state.cw || []).find((x) => x && x.label === label);
  return f ? txt(f.waarde) : "";
}

// ---------- Tabs ----------
function buildTabs() {
  const nav = document.getElementById("tabs");
  nav.innerHTML = state.profile.tabs.map((t) => `<button data-tab="${t.id}"><span class="ic">${t.icon}</span>${esc(t.label)}</button>`).join("");
  nav.querySelectorAll("button").forEach((b) => { b.onclick = () => setTab(b.getAttribute("data-tab")); });
  const btn = nav.querySelector('[data-tab="acties"]');
  if (btn && state.row && isTrue(get("ActionRequired"))) btn.insertAdjacentHTML("beforeend", `<span class="dot"></span>`);
  nav.classList.remove("hidden");
}
function hideTabs() { document.getElementById("tabs").classList.add("hidden"); }

function setTab(tab) {
  if (!state.profile) return;
  const ids = state.profile.tabs.map((t) => t.id);
  if (!ids.includes(tab)) tab = state.profile.defaultTab;
  state.tab = tab; savePref("tab_" + state.box.profile, tab);
  document.querySelectorAll("#tabs button").forEach((b) => b.classList.toggle("active", b.getAttribute("data-tab") === tab));
  render();
}

function render() {
  const subj = (Office.context.mailbox.item && Office.context.mailbox.item.subject) || txt(get("Title"));
  let html = subj ? `<div class="subject">${esc(subj)}</div>` : "";
  const notFoundMsg = `<div class="state">Geen AI-analyse gevonden voor deze mail.<br><br><span class="muted">De flow heeft deze mail (nog) niet verwerkt, of de mail is binnengekomen voordat de flow actief was.</span></div>`;

  switch (state.tab) {
    case "analyse":    html += state.notFound ? notFoundMsg : renderAnalyse(); break;
    case "extracties": html += state.notFound ? notFoundMsg : renderExtracties(); break;
    case "cw":         html += state.notFound ? notFoundMsg : renderCW(); break;
    case "acties":     html += renderActies(); break;
    case "links":      html += renderLinks(); break;
  }
  show(html);
  bindCopy();
  bindButtons();
}

// ---------- Tab: Analyse ----------
function renderAnalyse() {
  const intent = txt(get("Intent"));
  const dir = txt(get("Direction")).toLowerCase();
  const rate = isTrue(get("RateRequest"));
  const actionReq = isTrue(get("ActionRequired"));

  let h = `<section><div class="badges">`;
  if (dir === "export") h += `<span class="badge b-export">Export</span>`;
  else if (dir === "import") h += `<span class="badge b-import">Import</span>`;
  else h += `<span class="badge">Richting onbekend</span>`;
  if (rate) h += `<span class="badge b-rate">Rate request</span>`;
  if (intent) h += `<span class="badge">${esc(intent.replace(/_/g, " "))}</span>`;
  h += actionReq ? `<span class="badge b-action">Actie vereist</span>` : `<span class="badge">Geen actie</span>`;
  h += `</div></section>`;

  const action = txt(get("Action"));
  if (action) h += `<section><h2>Voorgestelde actie</h2><div class="action ${actionReq ? "" : "none"}">${esc(action)}</div></section>`;
  const summary = txt(get("Summary"));
  if (summary) h += `<section><h2>Samenvatting</h2><div class="summary">${esc(summary)}</div></section>`;

  // Klant
  const cust = txt(get("Customer"));
  if (cust) {
    const src = txt(get("CustomerSource"));
    const code = txt(get("CustomerCode"));
    h += `<section><h2>Klant</h2>${kv([
      ["Naam", cust],
      ["Bron", src === "CargoWise" ? "CargoWise (controlling customer)" : src === "AI" ? "AI (uit de mail)" : src],
      ["CW-code", code]
    ].filter((r) => r[1]))}</section>`;
  }

  // Classificatie
  const dirAi = txt(get("DirectionAi"));
  const dirCw = txt(get("DirectionCw"));
  const cwSrc = txt(get("CwSource"));
  const rows = [
    ["Richting (definitief)", cap(dir) || "Onbekend"],
    ["Richting AI", cap(dirAi)],
    ["Richting CargoWise", dirCw ? `${cap(dirCw)}${cwSrc ? " – " + cwSrc : ""}` : ""],
    ["Rate request", rate ? "Ja" : "Nee"],
    ["Confidence", fmtPct(get("Confidence"))],
    ["Categorieën", txt(get("Categories"))]
  ].filter((r) => r[1]);
  h += `<section><h2>Classificatie</h2>${kv(rows)}</section>`;

  const dirReason = txt(get("DirectionReasoning"));
  const rateReason = txt(get("RateRequestReasoning"));
  if (dirReason || rateReason) {
    h += `<section><h2>Redenering</h2>`;
    if (dirReason) h += `<p class="reason"><b>Richting:</b> ${esc(dirReason)}</p>`;
    if (rateReason) h += `<p class="reason"><b>Rate request:</b> ${esc(rateReason)}</p>`;
    h += `</section>`;
  }

  h += `<section><h2>Mail</h2>${kv([
    ["Afzender", txt(get("Sender"))],
    ["Ontvangen", fmtDate(txt(get("Received")))],
    ["PDF's geanalyseerd", txt(get("PdfCount"))]
  ].filter((r) => r[1]))}</section>`;

  const runLink = txt(get("RunLink"));
  h += `<section><h2>Links</h2><div class="links">`;
  if (state.row.webUrl) h += a(state.row.webUrl, "Open in SharePoint");
  if (runLink) h += a(runLink, "Open flow-run");
  h += `</div></section>`;
  if (state.count > 1) h += `<p class="muted">Let op: ${state.count} logregels gevonden; de nieuwste wordt getoond.</p>`;
  h += `<section><details><summary>Alle velden (debug)</summary><table>${renderAllFields(F())}</table></details></section>`;
  return h;
}

// ---------- Tab: Extracties ----------
const RR_FIELDS = [
  ["origin", "Herkomst"], ["origin_unloco", "Herkomst UNLOCO", "chip"],
  ["destination", "Bestemming"], ["destination_unloco", "Bestemming UNLOCO", "chip"],
  ["pickup_location", "Ophaaladres"], ["delivery_location", "Afleveradres"],
  ["incoterm", "Incoterm"], ["commodity", "Goederen"],
  ["pieces", "Colli"], ["package_type", "Verpakking"],
  ["gross_weight_kg", "Bruto gewicht (kg)", "num"], ["volume_cbm", "Volume (m³)", "num"],
  ["dimensions", "Afmetingen"],
  ["dangerous_goods", "Gevaarlijke stoffen", "bool"], ["dg_details", "DG-details"],
  ["temperature_controlled", "Temperatuurgevoelig", "bool"],
  ["ready_date", "Gereed", "date"], ["required_delivery_date", "Gewenste levering", "date"],
  ["service_level", "Service level"], ["quote_deadline", "Offerte nodig vóór"],
  ["notes", "Opmerkingen"]
];

function renderExtracties() {
  let h = "";
  const refs = [
    ["Shipment", "ShipmentNumbers"], ["Consol", "ConsolNumbers"], ["MAWB", "MawbNumbers"],
    ["HAWB", "HawbNumbers"], ["Carrier booking", "CarrierRefs"], ["Klantref.", "CustomerRefs"], ["Overig", "OtherRefs"]
  ];
  let r = "";
  for (const [label, col] of refs) {
    const vals = list(col);
    if (!vals.length) continue;
    r += `<tr><td class="k">${label}</td><td><div class="chips">${vals.map(chip).join("")}</div></td></tr>`;
  }
  h += `<section><h2>Referenties</h2>${r ? `<table>${r}</table>` : `<div class="muted">Geen referenties gevonden.</div>`}</section>`;

  const rate = isTrue(get("RateRequest"));
  const rr = state.rr;
  const hasRr = rr && typeof rr === "object" && Object.values(rr).some((v) => v !== null && v !== "");
  if (rate || hasRr) {
    if (!hasRr) {
      h += `<section><h2>Rate request</h2><div class="muted">Gemarkeerd als rate request, maar er zijn geen details geëxtraheerd.</div></section>`;
    } else {
      let rows = "";
      for (const [key, label, type] of RR_FIELDS) {
        const v = rr[key];
        if (v === null || v === undefined || v === "") continue;
        let cell;
        if (type === "chip") cell = chip(String(v));
        else if (type === "bool") cell = esc(v ? "Ja" : "Nee");
        else if (type === "num") cell = esc(fmtNum(v));
        else if (type === "date") cell = esc(fmtDay(v));
        else cell = esc(String(v));
        rows += `<tr><td class="k">${label}</td><td>${cell}</td></tr>`;
      }
      const cw = chargeable(rr.gross_weight_kg, rr.volume_cbm);
      if (cw) rows += `<tr><td class="k">Chargeable (indicatief, 1:6)</td><td>${esc(fmtNum(cw))} kg</td></tr>`;
      h += `<section><h2>Rate request <button class="btn" data-btn="copyrr">Kopieer als tekst</button></h2><table>${rows}</table></section>`;
    }
  }
  return h;
}

function chargeable(kg, cbm) {
  const w = Number(kg), v = Number(cbm);
  if (!isFinite(w) || !isFinite(v) || !w || !v) return null;
  return Math.max(w, Math.round(v * 166.67 * 10) / 10);
}

function rateRequestText() {
  const rr = state.rr || {};
  const lines = [];
  for (const [key, label, type] of RR_FIELDS) {
    const v = rr[key];
    if (v === null || v === undefined || v === "") continue;
    const s = type === "bool" ? (v ? "Ja" : "Nee") : type === "num" ? fmtNum(v) : type === "date" ? fmtDay(v) : String(v);
    lines.push(`${label}: ${s}`);
  }
  const cw = chargeable(rr.gross_weight_kg, rr.volume_cbm);
  if (cw) lines.push(`Chargeable (indicatief, 1:6): ${fmtNum(cw)} kg`);
  const cust = txt(get("Customer"));
  if (cust) lines.unshift(`Klant: ${cust}`);
  return lines.join("\n");
}

// ---------- Tab: CargoWise ----------
function renderCW() {
  const fields = (state.cw || []).filter((x) => x && txt(x.waarde) !== "");
  const src = txt(get("CwSource"));
  const shp = txt(get("CwShipment"));
  if (!fields.length) {
    return `<div class="state">Geen CargoWise-gegevens voor deze mail.<br><br><span class="muted">${src ? esc(src) : "Er is geen bestaand shipment-, consol- of MAWB-nummer gevonden."}</span></div>`;
  }
  let h = `<section>${kv([["Opgehaald via", src], ["Shipment", shp]].filter((r) => r[1]))}</section>`;
  const copyLabels = new Set(["Shipmentnummer", "HAWB", "Consolnummer", "MAWB", "Controlling customer code"]);
  const sections = [];
  for (const f of fields) {
    let s = sections.find((x) => x.name === f.sectie);
    if (!s) { s = { name: f.sectie, rows: [] }; sections.push(s); }
    s.rows.push(f);
  }
  for (const s of sections) {
    const rows = s.rows.map((f) => {
      const v = fmtCw(txt(f.waarde));
      const cell = copyLabels.has(f.label) ? chip(v) : esc(v);
      return `<tr><td class="k">${esc(f.label)}</td><td>${cell}</td></tr>`;
    }).join("");
    h += `<section><h2>${esc(s.name)}</h2><table>${rows}</table></section>`;
  }
  const recv = fmtDate(txt(get("Received")));
  h += `<p class="muted">Momentopname bij binnenkomst van de mail${recv ? " (" + esc(recv) + ")" : ""}.</p>`;
  if (CFG.cargowiseUrl && shp) h += `<div class="links">${a(fill(CFG.cargowiseUrl, { shipment: shp }), "Open in CargoWise")}</div>`;
  return h;
}

// ---------- Tab: Acties ----------
function renderActies() {
  const actionReq = state.row && isTrue(get("ActionRequired"));
  const action = state.row ? txt(get("Action")) : "";
  const rate = state.row && isTrue(get("RateRequest"));
  let h = "";
  if (action) h += `<section><h2>Voorgestelde actie</h2><div class="action ${actionReq ? "" : "none"}">${esc(action)}</div></section>`;
  h += `<section><h2>Acties</h2>
    <button class="actionbtn" disabled><span class="ic">📎</span><span>Opslaan in eDocs<small>Binnenkort</small></span></button>
    <button class="actionbtn" disabled><span class="ic">💶</span><span>One-off quote aanmaken<small>${rate ? "Binnenkort – op basis van de rate request" : "Binnenkort – alleen bij een rate request"}</small></span></button>
    <button class="actionbtn" disabled><span class="ic">⚠️</span><span>Exception aanmaken<small>Binnenkort</small></span></button>
    <button class="actionbtn" disabled><span class="ic">✏️</span><span>Shipment bijwerken<small>Binnenkort</small></span></button>
  </section>`;
  return h;
}

// ---------- Tab: Links ----------
function renderLinks() {
  const L = CFG.links || {};
  let h = "";

  // AWB's: CargoWise-MAWB + AI-referenties, genormaliseerd naar 11 cijfers
  const awbs = uniq([cwValue("MAWB"), ...list("MawbNumbers")].map((x) => String(x).replace(/[^0-9]/g, "")).filter((x) => x.length === 11));
  if (awbs.length && (L.awb || []).length) {
    h += `<section><h2>Air waybill</h2>`;
    for (const awb of awbs) {
      const vals = { awb, prefix: awb.substring(0, 3), serial: awb.substring(3) };
      h += `<div class="linkrow"><div class="ref">${chip(vals.prefix + "-" + vals.serial)}</div><div class="links">${L.awb.map((t) => a(fill(t.url, vals), t.label)).join("")}</div></div>`;
    }
    h += `</section>`;
  }

  // Vluchten uit CargoWise
  const flights = uniq([cwValue("Eerste vlucht"), cwValue("Laatste vlucht"), cwValue("Vlucht")].map((x) => x.replace(/\s/g, "").toUpperCase()));
  if (flights.length && (L.flight || []).length) {
    h += `<section><h2>Vluchten</h2>`;
    for (const fl of flights) {
      h += `<div class="linkrow"><div class="ref">${chip(fl)}</div><div class="links">${L.flight.map((t) => a(fill(t.url, { flight: fl.toLowerCase() }), t.label)).join("")}</div></div>`;
    }
    h += `</section>`;
  }

  // Shipment
  const sms = uniq([txt(get("CwShipment")), ...list("ShipmentNumbers")]);
  if (sms.length && (L.shipment || []).length) {
    h += `<section><h2>Shipment</h2>`;
    for (const s of sms) h += `<div class="linkrow"><div class="ref">${chip(s)}</div><div class="links">${L.shipment.map((t) => a(fill(t.url, { shipment: s }), t.label)).join("")}</div></div>`;
    h += `</section>`;
  }

  if (!h) h = `<div class="state">Geen referenties gevonden om links voor te maken.</div>`;
  return h;
}

// ---------- Hulpfuncties ----------
const SYSTEM_FIELDS = new Set(["@odata.etag","ContentType","Modified","Created","AuthorLookupId","EditorLookupId","_UIVersionString","Attachments","Edit","LinkTitleNoMenu","LinkTitle","ItemChildCount","FolderChildCount","_ComplianceFlags","_ComplianceTag","_ComplianceTagWrittenTime","_ComplianceTagUserId","AppAuthorLookupId","AppEditorLookupId","id","_ColorTag","ContentTypeId","DocIcon"]);

function renderAllFields(f) {
  return Object.keys(f).filter((k) => !SYSTEM_FIELDS.has(k)).sort().map((k) => {
    const v = f[k];
    const s = typeof v === "object" ? JSON.stringify(v) : String(v);
    return `<tr><td class="k">${esc(k)}</td><td style="word-break:break-word">${esc(s.length > 400 ? s.substring(0, 400) + "…" : s)}</td></tr>`;
  }).join("");
}

function kv(rows) { return `<table>${rows.map((r) => `<tr><td class="k">${esc(r[0])}</td><td>${esc(String(r[1]))}</td></tr>`).join("")}</table>`; }
function chip(s) { return `<span class="chip" data-copy="${esc(s)}" title="Klik om te kopiëren">${esc(s)}</span>`; }
function a(url, label) { return `<a href="${esc(url)}" data-url="${esc(url)}" target="_blank" rel="noopener">${esc(label)}</a>`; }
function fill(tpl, vals) { return tpl.replace(/\{(\w+)\}/g, (m, k) => encodeURIComponent(vals[k] || "")); }
function uniq(arr) { return [...new Set(arr.map((s) => String(s).trim()).filter(Boolean))]; }
function cap(s) {
  s = String(s || "").toLowerCase();
  const map = { export: "Export", import: "Import", unknown: "Onbekend", crosstrade: "Cross trade" };
  return map[s] || (s ? s.charAt(0).toUpperCase() + s.slice(1) : "");
}

function bindCopy() {
  document.querySelectorAll("[data-copy]").forEach((el) => { el.onclick = () => copy(el.getAttribute("data-copy")); });
  document.querySelectorAll("a[data-url]").forEach((el) => {
    el.onclick = (ev) => {
      try {
        if (Office.context.ui && Office.context.ui.openBrowserWindow) {
          ev.preventDefault();
          Office.context.ui.openBrowserWindow(el.getAttribute("data-url"));
        }
      } catch (e) { /* val terug op gewone link */ }
    };
  });
}

function bindButtons() {
  document.querySelectorAll("[data-btn]").forEach((el) => {
    el.onclick = () => {
      if (el.getAttribute("data-btn") === "copyrr") copy(rateRequestText(), "Rate request gekopieerd");
    };
  });
}

function show(html) { document.getElementById("content").innerHTML = html; }

function showError(title, e) {
  console.error(title, e);
  show(`<div class="state error"><b>${esc(title)}</b>\n${esc(e && e.message ? e.message : String(e))}</div>`);
}

function esc(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function fmtDate(v) {
  if (!v) return "";
  const d = new Date(v);
  return isNaN(d) ? v : d.toLocaleString("nl-NL", { dateStyle: "short", timeStyle: "short" });
}
function fmtDay(v) {
  const s = String(v);
  if (!/^\d{4}-\d{2}-\d{2}/.test(s)) return s;
  const d = new Date(s.substring(0, 10) + "T00:00:00");
  return isNaN(d) ? s : d.toLocaleDateString("nl-NL", { weekday: "short", day: "numeric", month: "short", year: "numeric" });
}
function fmtNum(v) {
  const n = Number(v);
  return isFinite(n) && String(v).trim() !== "" ? n.toLocaleString("nl-NL", { maximumFractionDigits: 3 }) : String(v);
}
function fmtPct(v) {
  const n = Number(v);
  if (v === null || v === undefined || v === "" || !isFinite(n)) return "";
  return Math.round(n <= 1 ? n * 100 : n) + "%";
}
// CargoWise-waarden: datums (ISO) en getallen leesbaar maken
function fmtCw(v) {
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(v)) return fmtDate(v);
  if (/^-?\d+(\.\d+)?$/.test(v) && !/^0\d/.test(v)) return fmtNum(v);
  return v;
}

function copy(text, msg) {
  const ta = document.createElement("textarea");
  ta.value = text; document.body.appendChild(ta); ta.select();
  try { document.execCommand("copy"); } catch (e) {}
  document.body.removeChild(ta);
  const t = document.getElementById("toast");
  t.textContent = msg || `Gekopieerd: ${text}`; t.style.display = "block";
  setTimeout(() => (t.style.display = "none"), 1500);
}

function loadPref(k, d) { try { return localStorage.getItem("mmai_" + k) || d; } catch (e) { return d; } }
function savePref(k, v) { try { localStorage.setItem("mmai_" + k, v); } catch (e) {} }
