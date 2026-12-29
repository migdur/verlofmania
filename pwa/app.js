// Verlofmania PWA: profielen in localStorage, dagen uit een Excel per profiel, voorstellen uit plan.js.
// Met een Google-koppeling (drive.js) komen Excels en plannen uit de gedeelde Drive-map, zodat alle toestellen gelijk lopen.
import {
  MONTHS, STATUSES, STRATEGIES, WEEKDAYS, add, blockedDays, buildYear, day, decodeJoint, decodePlan, encodeJoint, encodePlan,
  jointFile, key, label, length, mergePlans, overlapGroups, pair, picks, planFile, SORTS, planIcs, profileKey, ratio, readWorkbook, readProfile, writeWorkbook, KINDS, requestDays, requestText, slug, toggleDay,
  sortRows, strategy, weekday, withCosts,
} from "./plan.js";
import * as drive from "./drive.js";
import { icon } from "./icons.js";

const STORE = "verlofmania";
// vandaag in de tijdzone van het toestel (sv-SE geeft JJJJ-MM-DD); ?vandaag=2027-05-12 in het adres om te testen
const TODAY = new URLSearchParams(location.search).get("vandaag") || new Date().toLocaleDateString("sv-SE");
const $ = (id) => document.getElementById(id);

// {current, profiles: {id: {name, key, data, warnings, plan: [{start, end, cost, status, dest}], updated, seen, source: {id, modified}}},
//  joint: {samen-A-B-2027.json: {names, year, plan: [{start, end, status: {A: .., B: ..}, dest}], updated, seen}}}
// updated = tijdstip van de laatste planwijziging, seen = versie in Drive bij de vorige synchronisatie
let store = load();
let kind = "bridges", selected = null, year = null, syncing = false, partnerId = null;
// per toestel: feestdagen per land en jaar, bestemming per strategie, de landenlijst en de ingelezen agenda per jaar (niet naar Drive)
const SCHOOL = "verlofmania-schoolvakanties", HOLIDAYS = "verlofmania-feestdagen", DESTS = "verlofmania-bestemmingen", COUNTRIES = "verlofmania-landen", AGENDA = "verlofmania-agenda";
const local = (k, fallback) => {
  try {
    return JSON.parse(localStorage.getItem(k)) || fallback;
  } catch {
    return fallback;
  }
};
const keep = (k, v) => {
  try {
    localStorage.setItem(k, JSON.stringify(v));
  } catch {} // privévenster: dan alleen tot de app sluit
};
let holidays = local(HOLIDAYS, {}), dests = local(DESTS, {}), countries = local(COUNTRIES, []), agenda = local(AGENDA, {});
let school = local(SCHOOL, {}), quiet = local("verlofmania-zonder-schoolvakanties", false);
let samen = local("verlofmania-samen", false), picked = [], pickMonth = null; // de dagen en de getoonde maand van Zelf plannen
const loading = new Set();
let sort = (() => {
  try {
    return localStorage.getItem("verlofmania-sorteren") || "";
  } catch {
    return "";
  }
})();

function load() {
  try {
    const s = JSON.parse(localStorage.getItem(STORE));
    return s ? { joint: {}, ...s } : { current: null, profiles: {}, joint: {} };
  } catch {
    return { current: null, profiles: {}, joint: {} };
  }
}

function save() {
  localStorage.setItem(STORE, JSON.stringify(store));
}

const profile = () => store.profiles[store.current];

function toast(text) {
  const t = $("toast");
  t.textContent = text;
  t.hidden = false;
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => (t.hidden = true), 3500);
}

function confirmDialog(text, ok = "Ja", no = "Nee") {
  $("confirm-text").textContent = text;
  const [yes, cancel] = $("confirm").querySelectorAll("button");
  [yes.textContent, cancel.textContent, cancel.hidden] = [ok, no, !no];
  $("confirm").showModal();
  return new Promise((resolve) => $("confirm").addEventListener("close", () => resolve($("confirm").returnValue === "yes"), { once: true }));
}

// ---- Excel inladen (uit een bestand of uit Drive)

async function workbook(buffer) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  return readWorkbook(wb);
}

function upsert({ data, warnings }, fallbackName) {
  // Zelfde Naam en Jaar = zelfde profiel: een nieuwe versie van de Excel houdt het plan
  const k = profileKey(data);
  let id = Object.keys(store.profiles).find((i) => (store.profiles[i].key ?? profileKey(store.profiles[i].data)) === k);
  if (!id) {
    id = crypto.randomUUID();
    store.profiles[id] = { name: data.name || fallbackName, plan: [], updated: null };
  }
  Object.assign(store.profiles[id], { key: k, data, warnings });
  store.current ??= id;
  return id;
}

async function importFile(file) {
  let result;
  try {
    result = await workbook(await file.arrayBuffer());
  } catch {
    return toast("Dit bestand kan ik niet lezen. Is het een .xlsx-bestand?");
  }
  if (result.errors.length) return showErrors(result.errors);
  store.current = upsert(result, file.name.replace(/\.xlsx$/i, ""));
  save();
  toast(`${profile().name}: ${result.data.year} ingeladen`);
  render();
  if (drive.connected()) sync(false);
}

function showErrors(errors) {
  confirmDialog("", "OK", "");
  $("confirm-text").innerHTML = "<b>De Excel bevat fouten, er is niets ingeladen:</b><br>" + errors.map(escape).join("<br>");
}

const escape = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);

function pickFile() {
  $("file").value = "";
  $("file").click();
}

// ---- de Excel van een profiel bewerken en terug in Drive zetten

let editing = null; // het profiel in het bewerkvenster

async function driveExcel(p) {
  // De Excel van dit profiel zoals hij nu in Drive staat
  if (!p.source) throw new Error("alleen een Excel uit de Drive-map kan je hier bewerken");
  if (!drive.connected()) await drive.signIn();
  const f = (await drive.list()).find((x) => x.id === p.source.id);
  if (!f) throw new Error("deze Excel staat niet meer in de Drive-map");
  if (drive.isSheet(f)) throw new Error("dit is een Google Sheet, bewerk het in Google Sheets");
  return f;
}

const dayRow = (d = {}) => `<div class="e-day">
  <input type="date" value="${d.from || ""}" aria-label="Van"><input type="date" value="${d.to && d.to !== d.from ? d.to : ""}" aria-label="Tot">
  <select aria-label="Soort">${KINDS.map((k) => `<option${k === d.kind ? " selected" : ""}>${k}</option>`).join("")}</select>
  <input value="${escape(d.name || "")}" placeholder="Omschrijving" aria-label="Omschrijving">
  <button type="button" class="e-del" aria-label="Rij verwijderen">${icon("x")}</button></div>`;

function fillEdit({ budget, workdays, days }) {
  $("e-budget").value = budget;
  $("e-workdays").value = workdays.map((d) => WEEKDAYS[d]).join(" ");
  $("e-days").innerHTML = days.map(dayRow).join("");
  $("e-errors").hidden = true;
}

function editErrors(errors) {
  $("e-errors").innerHTML = errors.map(escape).join("<br>");
  $("e-errors").hidden = false;
  $("e-errors").scrollIntoView({ block: "nearest" });
}

async function openEdit() {
  const p = profile();
  try {
    const f = await driveExcel(p);
    if (f.modifiedTime !== p.source.modified) await sync(false); // eerst de nieuwste versie
    editing = p;
    fillEdit(p.data);
    $("edit").showModal();
  } catch (e) {
    toast(`Bewerken lukt niet: ${e.message}`);
  }
}

async function saveEdit() {
  const p = editing;
  const rows = [...$("e-days").children].map((r) => [...r.querySelectorAll("input, select")].map((e) => e.value))
    .filter(([from, , , desc]) => from || desc).map(([from, to, k, desc], i) => [i + 2, from, to, k, desc]);
  const fields = { naam: p.data.name, jaar: String(p.data.year), vakantiedagen: $("e-budget").value, werkdagen: $("e-workdays").value };
  const result = readProfile(fields, rows); // dezelfde controles als bij het inladen
  if (result.errors.length) return editErrors(result.errors);
  $("e-save").disabled = true;
  try {
    const f = await driveExcel(p);
    if (f.modifiedTime !== p.source.modified) {
      // niet overschrijven wat iemand anders intussen aanpaste
      await sync(false);
      fillEdit(p.data);
      return editErrors(["De Excel werd intussen elders gewijzigd en is opnieuw ingeladen. Doe je wijziging opnieuw."]);
    }
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await drive.download(f));
    writeWorkbook(wb, result.data);
    const { modifiedTime } = await drive.replace(f.id, await wb.xlsx.writeBuffer());
    Object.assign(p, { data: result.data, warnings: result.warnings, source: { id: f.id, modified: modifiedTime } });
    save();
    $("edit").close();
    toast("Excel bewaard in Drive");
    render();
  } catch (e) {
    editErrors([`Opslaan mislukt: ${e.message}`]);
  } finally {
    $("e-save").disabled = false;
  }
}

$("e-add").addEventListener("click", () => {
  $("e-days").insertAdjacentHTML("beforeend", dayRow());
  $("e-days").lastElementChild.querySelector("input").focus();
});
$("e-days").addEventListener("click", (e) => e.target.closest(".e-del")?.parentElement.remove());
$("e-save").addEventListener("click", saveEdit);

// ---- synchroniseren met de Drive-map

async function sync(interactive) {
  if (!drive.enabled() || syncing) return;
  syncing = true;
  renderSync();
  try {
    if (!drive.connected()) {
      if (!interactive) return;
      await drive.signIn();
    }
    let files = await drive.list();
    const problems = [];
    for (const f of files.filter(drive.isExcel)) {
      const known = Object.values(store.profiles).find((p) => p.source?.id === f.id);
      if (known?.source.modified === f.modifiedTime) continue;
      let result;
      try {
        result = await workbook(await drive.download(f));
      } catch {
        result = { errors: ["geen leesbaar .xlsx-bestand"] };
      }
      if (result.errors.length) {
        problems.push(`${f.name}: ${result.errors[0]}`);
        continue;
      }
      store.profiles[upsert(result, f.name.replace(/\.xlsx$/i, ""))].source = { id: f.id, modified: f.modifiedTime };
    }
    for (const t of targets()) await syncFile(files, ...t);
    if (migrate()) { // de nieuwe versies van daarnet zijn nu de basis
      files = await drive.list();
      for (const t of targets()) await syncFile(files, ...t);
    }
    save();
    if (problems.length) showErrors(problems);
    else if (interactive) toast("Gesynchroniseerd met Google Drive");
  } catch (e) {
    toast(`Synchroniseren mislukt: ${e.message}`);
  } finally {
    syncing = false;
    render();
  }
}

function targets() {
  // [bestandsnaam, plan, encode, decode]: het plan van elk profiel en het gezamenlijke plan van elk koppel met hetzelfde jaar
  for (const [p, q] of allPairs()) jointOf(p, q);
  return [
    ...Object.values(store.profiles).map((p) => [planFile(p.data), p, (plan) => encodePlan(p.data, plan), decodePlan]),
    ...Object.entries(store.joint).map(([name, J]) => [name, J, (plan) => encodeJoint(J.names, J.year, plan), decodeJoint]),
  ];
}

async function syncFile(files, name, obj, encode, decode) {
  // Alleen één kant gewijzigd sinds de vorige synchronisatie: die wint. Allebei: samenvoegen, zodat niemands nieuwe periodes verdwijnen.
  const remote = files.find((f) => f.name === name);
  // van vóór 'seen': zoals vroeger wint de nieuwste kant
  if (obj.seen === undefined) obj.seen = remote && (!obj.updated || remote.modifiedTime > obj.updated) ? obj.updated : remote?.modifiedTime ?? null;
  const mine = !!obj.updated && obj.updated !== obj.seen, theirs = !!remote && remote.modifiedTime !== obj.seen;
  if (theirs) {
    const plan = decode(new TextDecoder().decode(await drive.download(remote)));
    if (!plan) return;
    obj.seen = remote.modifiedTime;
    if (!mine) {
      [obj.plan, obj.updated] = [plan, remote.modifiedTime];
      return;
    }
    obj.plan = mergePlans(obj.plan, plan);
    obj.updated = new Date().toISOString();
    toast("Samengevoegd met een wijziging van een ander toestel: kijk het plan even na");
  }
  if (mine || (!remote && obj.updated)) obj.updated = obj.seen = (await drive.upload(name, encode(obj.plan), obj.updated, remote?.id)).modifiedTime;
}

function changed(...objs) {
  // Elke planwijziging: tijdstip zetten (alleen bij de gewijzigde plannen), bewaren en kort daarna naar Drive
  for (const x of objs) x.updated = new Date().toISOString();
  save();
  render();
  clearTimeout(changed.timer);
  if (drive.connected()) changed.timer = setTimeout(() => sync(false), 1500);
}

// ---- samen: koppels van profielen met hetzelfde jaar en hun gezamenlijke plan

const who = (p) => slug(p.data.name || p.name); // sleutel van iemands status in het gezamenlijke plan

function allPairs() {
  const ps = Object.values(store.profiles);
  return ps.flatMap((p, i) => ps.slice(i + 1).filter((q) => q.data.year === p.data.year).map((q) => [p, q]));
}

function jointOf(p, q) {
  return (store.joint[jointFile(p.data, q.data)] ??= { names: [p.name, q.name], year: p.data.year, plan: [], updated: null });
}

function migrate() {
  // Vroeger zette 'Beiden plannen' een periode in twee losse plannen. Overlappende periodes van een koppel worden één gezamenlijke
  // periode over alle dagen van beide (met de dagen die iemand er later bij nam).
  const touched = new Set();
  for (const [p, q] of allPairs()) {
    const J = jointOf(p, q);
    for (const g of overlapGroups(p.plan, q.plan)) {
      const all = [...g.a, ...g.b];
      if (!J.plan.some((x) => overlaps(x, g))) {
        J.plan.push({ start: g.start, end: g.end, status: { [who(p)]: g.a[0].status || STATUSES[0], [who(q)]: g.b[0].status || STATUSES[0] },
          ...(all.some((w) => w.adjusted || w.start !== g.start || w.end !== g.end) ? { adjusted: true } : {}),
          ...(all.find((w) => w.dest) ? { dest: all.find((w) => w.dest).dest } : {}) });
      }
      p.plan = p.plan.filter((w) => !g.a.includes(w));
      q.plan = q.plan.filter((w) => !g.b.includes(w));
      touched.add(p).add(q).add(J);
    }
  }
  for (const x of touched) x.updated = new Date().toISOString();
  return touched.size;
}

const years = new WeakMap(), pairs = new WeakMap(), rowsCache = new WeakMap();
const yearOf = (data) => years.get(data) ?? years.set(data, buildYear(data)).get(data);

function pairOf(p, q) {
  // gecachet per combinatie van de twee Excels
  const a = yearOf(p.data), b = yearOf(q.data), m = pairs.get(a) ?? pairs.set(a, new WeakMap()).get(a);
  return m.get(b) ?? m.set(b, pair(a, b)).get(b);
}

function partners(p) {
  // de andere profielen met hetzelfde jaar: daarmee kan je samen vrij nemen
  return Object.keys(store.profiles).filter((id) => store.profiles[id] !== p && store.profiles[id].data.year === p.data.year);
}

function partner(p) {
  const ids = partners(p);
  if (!ids.includes(partnerId)) partnerId = ids[0] ?? null;
  return partnerId && store.profiles[partnerId];
}

// Vaste stip per persoon, ongeacht welk profiel open staat: in een koppel krijgt de eerste naam in het alfabet de roze stip links
// (ask2), de andere de donkere rechts (ask). Zonder partner: donker.
const dot = (x, y) => (y && who(x) < who(y) ? "ask2" : "ask");
const mate = (p) => (samen && partner(p)) || null; // de partner als de modus Samen aan staat
const view = (p) => (mate(p) ? pairOf(p, mate(p)) : yearOf(p.data)); // het jaar waarop voorstellen en berekeningen draaien

function joint(p, q) {
  // de periodes van het gezamenlijke plan van p en q, met costs = [p, q] uit hun eigen Excel
  const J = store.joint[jointFile(p.data, q.data)], v = pairOf(p, q);
  return (J?.plan || []).map((item) => ({ ...withCosts(v, item), adjusted: item.adjusted, dest: item.dest, item, owner: J, q }));
}

function entries(p) {
  // Alles wat p aanvraagt: de eigen periodes en zijn deel van de gezamenlijke (als hij daarvoor iets moet aanvragen)
  const own = p.plan.map((item) => ({ ...item, item, owner: p }));
  const shared = partners(p).flatMap((id) => joint(p, store.profiles[id]))
    .map((e) => ({ ...e, cost: e.costs[0], status: e.item.status[who(p)] || STATUSES[0] }));
  return [...own, ...shared.filter((e) => e.cost)];
}

const byStart = (a, b) => (a.start < b.start ? -1 : 1);
const overlaps = (a, b) => a.start <= b.end && b.start <= a.end;
// de planperiode met dezelfde dagen als w, in het plan dat nu getoond wordt (Samen: het gezamenlijke)
const entryFor = (p, w) => w && (mate(p) ? joint(p, mate(p)) : entries(p)).find((e) => e.start === w.start && e.end === w.end);

function suggestions(p) {
  const v = view(p);
  if (kind === "mine") return (mate(p) ? joint(p, mate(p)) : entries(p)).sort(byStart);
  if (kind === "custom") return picks(v, picked);
  const c = rowsCache.get(v) ?? rowsCache.set(v, {}).get(v);
  if (!quiet) return (c[kind] ??= strategy(v, kind));
  // zonder schoolvakanties: die periodes vallen weg vóór de strategie rekent, zodat ook een jaarplan eromheen plant
  const avoid = busy(dests[kind], v.year), id = `${kind}|${dests[kind] || ""}|${avoid.length}`; // nieuwe sleutel zodra de vakanties binnen zijn
  return (c[id] ??= strategy({ ...v, windows: v.windows.filter((w) => !avoid.some((h) => h.from <= w.end && h.to >= w.start)) }, kind));
}

// ---- tekenen

function render() {
  const p = profile();
  $("profile").innerHTML = Object.entries(store.profiles)
    .map(([id, q]) => `<option value="${id}" ${id === store.current ? "selected" : ""}>${escape(q.name)}</option>`).join("");
  $("profile").hidden = !p;
  document.querySelectorAll(".pname").forEach((e) => (e.textContent = p ? p.name : ""));
  document.querySelectorAll("[data-needs-profile]").forEach((e) => (e.hidden = !p));
  document.querySelectorAll("[data-needs-drive]").forEach((e) => (e.hidden = !drive.enabled()));
  renderSync();
  $("empty").hidden = !!p;
  $("main").hidden = $("status").hidden = !p;
  if (!p) return;
  year = yearOf(p.data);
  const q = mate(p);
  renderSummary(p);
  // eerst wat je zelf plant, daarna de voorstellen van de app
  const own = ([k]) => k === "custom" || k === "mine";
  const chip = ([k, t]) => `<button data-kind="${k}" aria-pressed="${k === kind}"${own([k]) ? ' class="own"' : ""}>${k === "mine" && q ? "Ons plan" : t}</button>`;
  $("chips").innerHTML = STRATEGIES.filter(own).reverse().map(chip).join("") + '<span class="sep">Voorstellen</span>'
    + STRATEGIES.filter((s) => !own(s)).map(chip).join("");
  $("hint").textContent = STRATEGIES.find(([k]) => k === kind)[2] + (q ? ` Samen met ${q.name}: dagen waarop jullie allebei vrij zijn, en wat elk moet aanvragen.` : "")
    + (quiet && kind !== "mine" && kind !== "custom" ? ` Zonder periodes in de schoolvakanties${dests[kind] && dests[kind] !== "BE" ? ` van Vlaanderen en ${countryName(dests[kind])}` : ""}.` : "");
  $("clear").textContent = q ? "Ons plan wissen" : "Mijn plan wissen";
  renderBar(p);
  $("ask-me").textContent = q ? `${p.name} vraagt aan` : "aanvragen";
  $("ask-me").previousElementSibling.className = `sel ${dot(p, partner(p))}`;
  $("ask-partner").textContent = q ? `${q.name} vraagt aan` : "";
  if (q) $("ask-partner").previousElementSibling.className = `sel ${dot(q, p)}`;
  $("ask-partner").parentElement.hidden = !q;
  renderList(p);
  $("calendar").innerHTML = MONTHS.map((_, m) => month(m, p, kind === "custom" ? rows() : undefined)).join("");
  $("warnings").innerHTML = (p.warnings || []).map((w) => `<p>${escape(w)}</p>`).join("");
}

function renderBar(p) {
  const others = partners(p), q = partner(p);
  $("samen").hidden = !q;
  $("samen").setAttribute("aria-pressed", String(!!mate(p)));
  $("samen").innerHTML = q ? `${icon("users")} Samen met ${escape(q.name)}` : "";
  $("partner").hidden = !mate(p) || others.length < 2;
  $("partner").innerHTML = others.map((id) => `<option value="${id}" ${id === partnerId ? "selected" : ""}>${escape(store.profiles[id].name)}</option>`).join("");
  $("dest-bar").hidden = kind === "mine"; // in het plan heeft elke periode haar eigen bestemming
  $("quiet-bar").hidden = kind === "mine" || kind === "custom";
  $("quiet").checked = quiet;
  $("dest").innerHTML = destOptions(dests[kind] || "");
  // in Zelf plannen hoort de bestemming bij wat je plant (onder de kalender), elders bij de filters
  if (kind === "custom") $("custom").append($("dest-bar"));
  else $("filters").prepend($("dest-bar"));
  // stip op Filter zodra er iets anders dan de standaard aan staat
  $("filter-dot").hidden = !((kind !== "mine" && kind !== "custom" && dests[kind]) || (quiet && kind !== "mine" && kind !== "custom") || sort !== SORTS[0][0]);
  $("custom").hidden = kind !== "custom";
  if (kind === "custom") {
    pickMonth ??= picked.length ? +picked[0].slice(5, 7) - 1 : TODAY.startsWith(year.year) ? +TODAY.slice(5, 7) - 1 : 0;
    $("pick-month").textContent = MONTHS[pickMonth];
    $("pick-cal").innerHTML = month(pickMonth, p, rows());
    $("pick-clear").hidden = !picked.length;
  }
}

function renderSync() {
  const b = $("sync");
  b.classList.toggle("busy", syncing);
  b.title = syncing ? "Bezig met synchroniseren…" : drive.connected() ? "Gekoppeld met Google Drive: tik om nu te synchroniseren"
    : "Synchroniseren met Google Drive";
  b.classList.toggle("on", drive.connected());
}

function renderSummary(p) {
  const tally = (x) => {
    const e = entries(x), used = e.reduce((s, w) => s + w.cost, 0);
    return { used, left: yearOf(x.data).available - used, free: e.reduce((s, w) => s + length(w), 0) };
  };
  const mine = tally(p), q = mate(p), imposed = year.budget - year.available, theirs = q && tally(q);
  $("s-left").textContent = mine.left;
  $("s-label").textContent = `dag${mine.left === 1 ? "" : "en"} vrij te kiezen`;
  $("s-more").textContent = `${year.budget} vakantiedagen in ${year.year}, waarvan ${imposed} opgelegd · ${mine.used} gepland`
    + (q ? ` · ${q.name}: nog ${theirs.left} vrij te kiezen` : "");
  if (q) {
    $("status").textContent = `Ons plan · ${p.name}: ${mine.used} verlofdagen, nog ${mine.left} · ${q.name}: ${theirs.used}, nog ${theirs.left}`;
    $("status").classList.toggle("over", mine.left < 0 || theirs.left < 0);
  } else {
    $("status").textContent = `Mijn plan: ${mine.used} verlofdagen voor ${mine.free} dagen vrij · nog ${mine.left} over`;
    $("status").classList.toggle("over", mine.left < 0);
  }
}

// ---- bestemming (Nager.Date) en agenda: extra regels op de kaarten

const names = new Map();
const countryName = (cc) => {
  if (!names.has(cc)) {
    try {
      names.set(cc, new Intl.DisplayNames(["nl"], { type: "region" }).of(cc));
    } catch {
      names.set(cc, cc);
    }
  }
  return names.get(cc);
};

const destOptions = (cc) => `<option value="">Geen bestemming</option>` + [...new Set([...countries, ...(cc ? [cc] : [])])]
  .map((c) => [c, countryName(c)]).sort((a, b) => a[1].localeCompare(b[1], "nl"))
  .map(([c, n]) => `<option value="${c}" ${c === cc ? "selected" : ""}>${escape(n)}</option>`).join("");

function destHolidays(cc, y) {
  // De feestdagen van een land in dat jaar; de eerste keer opgehaald en daarna bewaard (ook offline)
  if (!cc) return [];
  const id = `${cc}-${y}`;
  if (!holidays[cc]?.[y] && !loading.has(id)) {
    loading.add(id);
    fetch(`https://date.nager.at/api/v3/PublicHolidays/${y}/${cc}`)
      .then((r) => (r.ok ? r.json() : Promise.reject()))
      .then((list) => {
        (holidays[cc] ??= {})[y] = list.map((h) => ({ date: h.date, name: h.localName === h.name ? h.name : `${h.localName} (${h.name})`, regional: !h.global }));
        keep(HOLIDAYS, holidays);
        render();
      })
      .catch(() => toast(`Feestdagen van ${countryName(cc)} ophalen lukt niet (offline?)`))
      .finally(() => loading.delete(id));
  }
  return holidays[cc]?.[y] || [];
}

// ---- schoolvakanties (OpenHolidays): drukte en hogere prijzen, hier en op de bestemming

const SCHOOL_COUNTRIES = ["AD", "AL", "AT", "BE", "BG", "BR", "BY", "CH", "CZ", "DE", "EE", "ES", "FR", "HR", "HU", "IE", "IT", "LI", "LT", "LU",
  "LV", "MC", "MD", "MT", "MX", "NL", "PL", "PT", "RO", "RS", "SE", "SI", "SK", "SM", "VA", "ZA"]; // wat openholidaysapi.org/Countries kent
const HOME = "BE-NL"; // shortcut: de schoolvakanties van Vlaanderen; een instelling maken als iemand van een andere gemeenschap de app gebruikt

function schoolHolidays(cc, y) {
  // De schoolvakanties van een land dat jaar: [{from, to, name, nationwide, groups}], de eerste keer opgehaald en daarna bewaard
  if (!SCHOOL_COUNTRIES.includes(cc)) return [];
  const id = `school-${cc}-${y}`;
  if (!school[cc]?.[y] && !loading.has(id)) {
    loading.add(id);
    fetch(`https://openholidaysapi.org/SchoolHolidays?countryIsoCode=${cc}&validFrom=${y}-01-01&validTo=${y}-12-31`, { headers: { accept: "application/json" } })
      .then((r) => (r.ok ? r.json() : Promise.reject()))
      .then((list) => {
        const text = (names) => (names.find((n) => n.language === "NL") || names.find((n) => n.language === "EN") || names[0])?.text || "schoolvakantie";
        (school[cc] ??= {})[y] = list.map((h) => ({ from: h.startDate, to: h.endDate, name: text(h.name), nationwide: !!h.nationwide,
          groups: [...(h.groups || []), ...(h.subdivisions || [])].map((g) => g.code) }));
        keep(SCHOOL, school);
        render();
      })
      .catch(() => toast(`Schoolvakanties van ${countryName(cc)} ophalen lukt niet (offline?)`))
      .finally(() => loading.delete(id));
  }
  return school[cc]?.[y] || [];
}

const homeSchool = (y) => schoolHolidays("BE", y).filter((h) => h.nationwide || h.groups.includes(HOME));
// wat 'Zonder schoolvakanties' vermijdt: de Vlaamse, en die van het hele bestemmingsland (regionale zouden bv. in Duitsland de hele zomer schrappen)
const busy = (cc, y) => [...homeSchool(y), ...(cc && cc !== "BE" ? schoolHolidays(cc, y).filter((h) => h.nationwide) : [])];
const range = (h) => (h.from === h.to ? day(h.from) : `${day(h.from)} – ${day(h.to)}`);

function extraLines(w, cc) {
  const lines = [], during = (h) => h.from <= w.end && h.to >= w.start;
  const home = homeSchool(year.year).filter(during);
  if (home.length) lines.push(["backpack", `<b>Schoolvakantie:</b> ${home.map((h) => `${escape(h.name)} (${range(h)})`).join(", ")}`]);
  if (cc && cc !== "BE") {
    // per naam één keer; '(regio)' als die vakantie maar in een deel van het land valt
    const there = new Map();
    for (const h of schoolHolidays(cc, year.year).filter(during)) there.set(h.name, there.get(h.name) || h.nationwide);
    if (there.size) {
      const names = [...there].map(([n, all]) => `${escape(n)}${all ? "" : " (regio)"}`);
      lines.push(["backpack", `<b>Schoolvakantie ${escape(countryName(cc))}:</b> ${names.slice(0, 3).join(", ")}${names.length > 3 ? ` +${names.length - 3} meer` : ""}`]);
    }
  }
  const hol = destHolidays(cc, year.year).filter((h) => h.date >= w.start && h.date <= w.end);
  if (hol.length) {
    lines.push(["globe", `<b>${escape(countryName(cc))}:</b> ${hol.map((h) => `${day(h.date)} ${escape(h.name)}${h.regional ? " (regio)" : ""}`).join(", ")}`]);
  }
  const ev = (agenda[year.year]?.events || []).filter((e) => e.from <= w.end && e.to >= w.start)
    .sort((a, b) => (a.from < b.from ? -1 : a.from > b.from ? 1 : 0));
  if (ev.length) {
    const shown = ev.slice(0, 3).map((e) => `${day(e.from)} ${escape(e.title)}`).join(", ");
    lines.push(["calendar", `<b>Agenda:</b> ${shown}${ev.length > 3 ? ` +${ev.length - 3} meer` : ""}`]);
  }
  return lines; // [icoon, html]
}

async function readAgenda() {
  if (!profile()) return;
  try {
    const events = await drive.calendarEvents(year.year);
    agenda[year.year] = { fetched: new Date().toISOString(), events };
    keep(AGENDA, agenda);
    toast(`${events.length} afspraken uit je agenda ingelezen (blijven op dit toestel)`);
    render();
  } catch (e) {
    toast(`Agenda inlezen mislukt: ${e.message}`);
  }
}

function exportIcs() {
  const p = profile(), plan = entries(p);
  if (!plan.length) return toast("Je plan is nog leeg");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([planIcs(year, p.name, plan)], { type: "text/calendar" }));
  a.download = `verlof-${p.key ?? profileKey(p.data)}.ics`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  toast("Agendabestand gedownload: open het om je plan in je agenda te zetten");
}

// ---- de lijst

function renderList(p) {
  const v = view(p), rows = sortRows(suggestions(p), sort);
  let html = rows.map((w) => card(p, v, w)).join("");
  if (kind.startsWith("plan") && rows.length) html += total(p, v, rows);
  if (!rows.length) {
    html = `<p class="hint">${kind === "mine" ? "Nog niets gekozen. Tik bij een voorstel op '+ Plan'."
      : kind !== "custom" ? "Geen voorstellen." : !picked.length ? "Tik hierboven in de kalender je dagen aan."
      : v.people ? "Op die dagen zijn jullie allebei al vrij: geen verlof nodig." : "Op die dagen ben je al vrij: geen verlof nodig."}</p>`;
  }
  $("list").innerHTML = html;
}

function card(p, v, w) {
  // Dicht: wanneer, hoeveel en het rendement, plus iconen voor wat er nog speelt. Open (tik): de details en de kalender.
  const k = key(w), e = entryFor(p, w), q = v.people && mate(p);
  const people = q ? [[p, v.people[0], w.costs[0]], [q, v.people[1], w.costs[1]]] : [[p, year, w.cost]];
  const blocked = blockedDays(v, w), cc = e ? e.dest || "" : dests[kind] || "";
  const labels = [...new Set(people.flatMap(([, y]) => label(y, w).split(", ")).filter(Boolean))].join(", ");
  // rendement per persoon: dagen vrij ÷ eigen verlofdagen
  const shown = (r) => `<span class="ratio ${r >= 2 ? "good" : ""}">×${r.toFixed(1).replace(".", ",")}</span>`;
  const asks = people.map(([x, y, n]) => `<div class="request"><b>${q ? escape(x.name) : "Aanvragen"}:</b> ${!q ? "" : n
    ? `${n} verlofdag${n > 1 ? "en" : ""} · ${shown(length(w) / n)} · ` : ""}${n ? requestText(requestDays(y, w)) : "niets, al vrij"}</div>`).join("");
  const open = k === selected, extra = extraLines(w, cc);
  const marks = [...new Set([...(blocked.length ? ["triangle-alert"] : []), ...extra.map(([i]) => i)])];
  const cost = q ? people.map(([x, , n]) => `${escape(x.name)} ${n}`).join(" · ") : !w.cost ? "geen verlofdag nodig" : `${w.cost} verlofdag${w.cost === 1 ? "" : "en"} ${shown(ratio(w))}`;
  return `<article class="card ${e ? "in-plan" : ""} ${open ? "selected" : ""}" data-key="${k}">
    <div class="when">${day(w.start)} → ${day(w.end)}</div>
    <button class="toggle" data-toggle="${k}">${icon(e ? "check" : "plus")}${e ? "In plan" : "Plan"}</button>
    <div class="sum">${length(w)} dag${length(w) === 1 ? "" : "en"} ${q ? "samen " : ""}vrij · ${cost}${marks.length ? `<span class="marks">${marks.map(icon).join("")}</span>` : ""}</div>
    ${!open ? "" : `<div class="details">${asks}
    ${blocked.length ? `<div class="warn">${icon("triangle-alert")} Bevat een geblokkeerde dag: ${requestText(blocked)}</div>` : ""}
    ${labels ? `<div class="names">${escape(labels)}</div>` : ""}${extra.map(([i, html]) => `<div class="extra">${icon(i)} ${html}</div>`).join("")}
    ${e && (e.adjusted || (e.q && !q)) ? `<div class="tags">${e.adjusted ? `<span class="tag">aangepast</span>` : ""}${e.q && !q ? `<span class="tag">samen met ${escape(e.q.name)}</span>` : ""}</div>` : ""}
    ${e && kind === "mine" ? `<label class="dest">${icon("globe")} Bestemming <select data-dest="${k}">${destOptions(cc)}</select></label>
      <p class="tip">Tik een dag in de kalender om hem toe te voegen of weg te halen.</p>` : ""}
    <div class="mini calendar${e && kind === "mine" ? " tappable" : ""}">${months(w).map((m) => month(m, p, [w])).join("")}</div>
    ${q ? `<div class="legend mini-legend">${[[p, q], [q, p]].map(([x, y]) => `<span><i class="sel ${dot(x, y)}"></i>${escape(x.name)} vraagt aan</span>`).join("")}</div>` : ""}</div>`}
  </article>`;
}

function total(p, v, rows) {
  const sum = (f) => rows.reduce((s, w) => s + f(w), 0);
  const q = v.people && mate(p);
  const costs = q ? [[p, sum((w) => w.costs[0])], [q, sum((w) => w.costs[1])]] : [[p, sum((w) => w.cost)]];
  const text = costs.map(([x, n]) => `<span class="${n > yearOf(x.data).available ? "over" : ""}">${q ? `${escape(x.name)} ` : ""}${n}</span>`).join(" + ");
  return `<div class="total"><span>Totaal: ${sum(length)} dagen ${q ? "samen " : ""}vrij voor ${text} verlofdagen</span>
    <button data-act="adopt">Neem dit plan over</button></div>`;
}

const months = (w) => [...new Set([+w.start.slice(5, 7) - 1, +w.end.slice(5, 7) - 1])];

function month(m, p, current = rows().filter((w) => key(w) === selected)) {
  // current: de getoonde periodes (de geselecteerde kaart, of in Zelf plannen alle gekozen blokken)
  const plan = entries(p), planned = new Set(plan.flatMap((w) => span(w)));
  const shown = new Set(current.flatMap(span));
  // stipje in de dagen die je moet aanvragen, van de getoonde periode en van je plan
  const events = new Map();
  for (const e of agenda[year.year]?.events || []) for (let s = e.from; s <= e.to; s = add(s, 1)) events.set(s, [...(events.get(s) || []), e.title]);
  const ask = new Set([...current.flatMap((w) => requestDays(year, w)), ...plan.flatMap((w) => requestDays(year, w))]);
  // Samen: ook de dagen die de partner moet aanvragen, van de getoonde periode en van het gezamenlijke plan
  const q = mate(p), qy = q && yearOf(q.data);
  const theirs = new Set(q ? [...current.flatMap((w) => requestDays(qy, w)), ...joint(p, q).flatMap((w) => requestDays(qy, w))] : []);
  const first = `${year.year}-${String(m + 1).padStart(2, "0")}-01`;
  let cells = WEEKDAYS.map((d) => `<span class="wd">${d}</span>`).join("") + "<span></span>".repeat(weekday(first));
  for (let s = first; s.slice(5, 7) === first.slice(5, 7); s = add(s, 1)) {
    const cls = shown.has(s) ? "sel" : planned.has(s) ? "plan" : year.free.has(s) ? "free" : year.imposed.has(s) ? "imposed"
      : !year.workdays.includes(weekday(s)) ? "off" : "";
    const title = year.free.get(s) || year.imposed.get(s) || (year.blocked.has(s) ? `geblokkeerd: ${year.blocked.get(s)}` : "");
    const askers = q ? [ask.has(s) && p.name, theirs.has(s) && q.name].filter(Boolean) : [];
    const tip = [askers.length ? `aanvragen: ${askers.join(", ")}` : ask.has(s) ? "aanvragen" : title, ...(events.get(s) || [])].filter(Boolean).join(" · ");
    const when = s === TODAY ? " today" : s < TODAY ? " past" : "";
    cells += `<span class="d ${cls}${ask.has(s) ? ` ${dot(p, partner(p))}` : ""}${theirs.has(s) ? ` ${dot(q, p)}` : ""}${year.blocked.has(s) ? " blocked" : ""}${events.has(s) ? " event" : ""}${when}" data-day="${s}" title="${escape(s === TODAY ? `vandaag ${tip}`.trim() : tip)}">${+s.slice(8)}</span>`;
  }
  return `<div class="month"><h3>${MONTHS[m]}</h3><div class="grid">${cells}</div></div>`;
}

const rows = () => (profile() ? suggestions(profile()) : []);
const row = (k) => rows().find((x) => key(x) === k);

function pickDay(s) {
  // Zelf plannen: een werkdag aan- of uittikken; vrije dagen tellen vanzelf mee
  if (!view(profile()).work.includes(s)) return toast("Die dag ben je al vrij");
  const open = rows().find((w) => key(w) === selected);
  picked = picked.includes(s) ? picked.filter((d) => d !== s) : [...picked, s];
  // een open kaart blijft open: de periode krijgt een nieuwe sleutel, dus zoek het blok met die dag, anders wat er van de oude periode over is
  const now = open && (rows().find((w) => w.start <= s && w.end >= s) || rows().find((w) => overlaps(w, open)));
  selected = now ? key(now) : null;
  render();
}

function span(w) {
  const out = [];
  for (let s = w.start; s <= w.end; s = add(s, 1)) out.push(s);
  return out;
}

// ---- acties

const REMOVES = "aanpassingen en bestemming";

async function toggle(k) {
  const p = profile(), v = view(p), q = mate(p), w = row(k), e = entryFor(p, w);
  if (e) {
    const both = e.owner.names ? `, bij ${e.owner.names.join(" en ")}` : "";
    const text = `${day(w.start)} → ${day(w.end)} uit het plan halen?\n\nDit verwijdert alle gegevens van deze periode (${REMOVES})${both}, ook op de andere toestellen na het synchroniseren.`;
    if (!(await confirmDialog(text, "Verwijderen", "Annuleren"))) return;
    e.owner.plan.splice(e.owner.plan.indexOf(e.item), 1);
    return changed(e.owner);
  }
  const blocked = blockedDays(v, w);
  if (blocked.length) return toast(`Dat kan niet: ${day(blocked[0])} is geblokkeerd (${v.blocked.get(blocked[0])})`);
  for (const x of q ? [p, q] : [p]) {
    const clash = [...entries(x), ...(q ? joint(p, q) : [])].find((c) => overlaps(c, w));
    if (clash) return toast(`${q ? `${x.name} heeft` : "Je hebt"} al ${day(clash.start)} → ${day(clash.end)} in het plan`);
  }
  const dest = dests[kind] ? { dest: dests[kind] } : {};
  if (q) {
    const J = jointOf(p, q);
    J.plan.push({ start: w.start, end: w.end, status: { [who(p)]: STATUSES[0], [who(q)]: STATUSES[0] }, ...dest });
    changed(J);
  } else {
    p.plan.push({ start: w.start, end: w.end, cost: w.cost, status: STATUSES[0], ...dest });
    changed(p);
  }
}

function editPlanDay(k, d) {
  // Mijn plan: een dag in de kalender van een open kaart aan- of uittikken, zoals bij Zelf plannen (bij een gezamenlijke: voor allebei)
  const p = profile(), e = entryFor(p, row(k)), v = e.owner.names ? pairOf(p, e.q) : year;
  if (!v.work.includes(d)) return toast("Die dag ben je al vrij");
  if (v.blocked.has(d) && !requestDays(v, e).includes(d)) return toast(`Dat kan niet: ${day(d)} is geblokkeerd (${v.blocked.get(d)})`);
  const ws = toggleDay(v, e, d);
  if (!ws.length) return toast("Een periode heeft minstens 1 verlofdag. Haal ze weg met 'In plan'.");
  const others = e.owner.names ? [...entries(p), ...entries(e.q), ...joint(p, e.q)] : entries(p);
  const clash = others.find((x) => x.item !== e.item && ws.some((w) => overlaps(x, w)));
  if (clash) return toast(`Dan overlapt het met ${day(clash.start)} → ${day(clash.end)} in het plan`);
  // een gat in het midden geeft twee periodes, allebei met dezelfde bestemming
  const items = ws.map((w) => ({ ...e.item, start: w.start, end: w.end, adjusted: true, ...(e.owner.names ? {} : { cost: w.cost }) }));
  e.owner.plan.splice(e.owner.plan.indexOf(e.item), 1, ...items);
  const now = rows().find((w) => w.start <= d && w.end >= d) || rows().find((w) => overlaps(w, e));
  selected = now ? key(now) : null; // de kaart blijft open
  changed(e.owner);
}

function setDest(k, cc) {
  const e = entryFor(profile(), row(k));
  if (cc) e.item.dest = cc;
  else delete e.item.dest;
  changed(e.owner);
}

const actions = {
  file: pickFile,
  edit: openEdit,
  ics: exportIcs,
  agenda: readAgenda,
  sync: () => sync(true),
  samen: () => {
    samen = !samen;
    keep("verlofmania-samen", samen);
    selected = null;
    render();
  },
  adopt: async () => {
    // Samen: het jaarplan wordt het gezamenlijke plan; periodes die botsen met wat al vastligt, vallen weg
    const p = profile(), q = mate(p), list = rows(), target = q ? jointOf(p, q) : p;
    const whose = q ? `het gezamenlijke plan van ${p.name} en ${q.name}` : `het plan van ${p.name}`;
    const text = `Dit jaarplan vervangt ${whose}.\n\nDit verwijdert alle gegevens van de ${target.plan.length} periode(s) die er nu in staan (${REMOVES}).`;
    if (target.plan.length && !(await confirmDialog(text, "Vervangen", "Annuleren"))) return;
    target.plan = [];
    const others = q ? [...entries(p), ...entries(q)] : entries(p);
    const fits = list.filter((w) => !others.some((x) => overlaps(x, w)));
    const dest = dests[kind] ? { dest: dests[kind] } : {};
    target.plan = fits.map((w) => (q ? { start: w.start, end: w.end, status: { [who(p)]: STATUSES[0], [who(q)]: STATUSES[0] }, ...dest }
      : { start: w.start, end: w.end, cost: w.cost, status: STATUSES[0], ...dest }));
    toast(fits.length < list.length ? `Overgenomen, behalve ${list.length - fits.length} periode(s) die botsen met wat al gepland is` : "Jaarplan overgenomen");
    changed(target);
  },
  clear: async () => {
    const p = profile(), q = mate(p), target = q ? jointOf(p, q) : p;
    if (!target.plan.length) return toast("Dit plan is al leeg");
    const whose = q ? `Het gezamenlijke plan van ${p.name} en ${q.name}` : `Het plan van ${p.name}`;
    const text = `${whose} wissen?\n\nDit verwijdert alle gegevens van dit plan: ${target.plan.length} periode(s) met hun ${REMOVES}. `
      + "Ook op de andere toestellen, na het synchroniseren. Dit kan je niet ongedaan maken.";
    if (await confirmDialog(text, "Alles wissen", "Annuleren")) {
      target.plan = [];
      changed(target);
    }
  },
  delete: async () => {
    if (!(await confirmDialog(`Profiel ${profile().name} van dit toestel verwijderen? De Excel en het plan in Drive blijven bestaan.`))) return;
    delete store.profiles[store.current];
    store.current = Object.keys(store.profiles)[0] || null;
    save();
    render();
  },
};

document.addEventListener("click", (e) => {
  if (e.target.closest("select, input, label")) return; // een keuzelijst op een kaart selecteert de kaart niet
  const d = kind === "custom" && e.target.closest(".d[data-day]");
  if (d) return pickDay(d.dataset.day);
  const c = e.target.closest(".tappable .d[data-day]");
  if (c) return editPlanDay(c.closest(".card").dataset.key, c.dataset.day);
  const t = e.target.closest("[data-act], [data-kind], [data-toggle], .card");
  if (!t) return;
  if (t.dataset.act) {
    $("menu").close();
    actions[t.dataset.act]();
  } else if (t.dataset.kind) {
    kind = t.dataset.kind;
    selected = null;
    render();
  } else if (t.dataset.toggle) toggle(t.dataset.toggle);
  else {
    selected = selected === t.dataset.key ? null : t.dataset.key;
    render();
  }
});
$("menu-open").addEventListener("click", () => $("menu").showModal());
$("profile").addEventListener("change", (e) => {
  store.current = e.target.value;
  selected = null;
  save();
  render();
});
$("partner").addEventListener("change", (e) => {
  partnerId = e.target.value;
  selected = null;
  render();
});
$("sort").innerHTML = SORTS.map(([k, t]) => `<option value="${k}">${t}</option>`).join("");
$("sort").value = sort;
$("sort").addEventListener("change", (e) => {
  sort = e.target.value;
  try {
    localStorage.setItem("verlofmania-sorteren", sort);
  } catch {} // privévenster: dan geldt de keuze alleen tot de app sluit
  render();
});
// bestemming per strategie (de lijst bovenaan) en per periode in het plan (de lijst op de kaart)
$("quiet").addEventListener("change", (e) => {
  quiet = e.target.checked;
  keep("verlofmania-zonder-schoolvakanties", quiet);
  selected = null;
  render();
});
$("dest").addEventListener("change", (e) => {
  dests[kind] = e.target.value;
  keep(DESTS, dests);
  render();
});
document.addEventListener("change", (e) => e.target.dataset.dest && setDest(e.target.dataset.dest, e.target.value));
document.querySelectorAll("[data-icon]").forEach((e) => e.insertAdjacentHTML("afterbegin", icon(e.dataset.icon)));
for (const [button, panel] of [["info-open", "hint"], ["filter-open", "filters"]]) {
  $(button).addEventListener("click", () => {
    $(panel).hidden = !$(panel).hidden;
    $(button).setAttribute("aria-expanded", String(!$(panel).hidden));
  });
}
document.querySelectorAll("[data-month]").forEach((b) => b.addEventListener("click", () => {
  pickMonth = Math.min(11, Math.max(0, pickMonth + +b.dataset.month));
  render();
}));
$("pick-clear").addEventListener("click", () => {
  picked = [];
  selected = null;
  render();
});
if (!countries.length) {
  fetch("https://date.nager.at/api/v3/AvailableCountries").then((r) => r.json()).then((list) => {
    countries = list.map((c) => c.countryCode);
    keep(COUNTRIES, countries);
    render();
  }).catch(() => {}); // offline: de volgende keer
}
// thema per toestel, standaard Leo; "auto" volgt de telefoon. Het script in <head> zet het al voor het eerste tekenen.
$("theme").value = document.documentElement.dataset.theme || "auto";
$("theme").addEventListener("change", (e) => {
  const t = e.target.value;
  if (t !== "auto") document.documentElement.dataset.theme = t;
  else delete document.documentElement.dataset.theme;
  document.querySelector("meta[name=theme-color]").content = t === "leo" ? "#ffffff" : "#1f5fbf"; // kleur van de Android-statusbalk
  try {
    localStorage.setItem("verlofmania-thema", t);
  } catch {} // privévenster: dan geldt de keuze alleen tot de app sluit
});
$("file").addEventListener("change", (e) => e.target.files[0] && importFile(e.target.files[0]));
// terug naar de app: nieuwe wijzigingen van de andere toestellen ophalen zolang de koppeling nog geldig is
document.addEventListener("visibilitychange", () => document.visibilityState === "visible" && sync(false));

for (const p of Object.values(store.profiles)) {
  // plannen van vóór de synchronisatie: status geven, en een tijdstip zodat de eerste sync ze niet overschrijft met Drive
  for (const w of p.plan) w.status ??= STATUSES[0];
  if (p.plan.length && !p.updated) p.updated = new Date().toISOString();
}
migrate();
save();
navigator.storage?.persist?.(); // vraag Android om de profielen niet op te ruimen bij plaatsgebrek
if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js");
render();
