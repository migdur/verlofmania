// Verlofmania PWA: profielen in localStorage, dagen uit een Excel per profiel, voorstellen uit plan.js.
// Met een Google-koppeling (drive.js) komen Excels en plannen uit de gedeelde Drive-map, zodat telefoons en desktop gelijk lopen.
import {
  MONTHS, STATUSES, STRATEGIES, WEEKDAYS, add, adjust, blockedDays, buildYear, day, decodePlan, encodePlan, key, label, length, planFile,
  SORTS, planIcs, profileKey, ratio, readWorkbook, requestDays, requestText, sortRows, strategy, together, togetherRatio, weekday,
} from "./plan.js";
import * as drive from "./drive.js";

const STORE = "verlofmania";
// vandaag in de tijdzone van het toestel (sv-SE geeft JJJJ-MM-DD); ?vandaag=2027-05-12 in het adres om te testen
const TODAY = new URLSearchParams(location.search).get("vandaag") || new Date().toLocaleDateString("sv-SE");
const $ = (id) => document.getElementById(id);

// {current, profiles: {id: {name, key, data, warnings, plan: [{start, end, cost, status}], updated, source: {id, modified}}}}
// updated = tijdstip van de laatste planwijziging; de nieuwste kant wint bij het synchroniseren
let store = load();
let kind = "bridges", selected = null, year = null, cache = {}, syncing = false, partnerId = null;
// per toestel: gekozen bestemming met haar feestdagen per jaar, en de ingelezen agenda per jaar (niet naar Drive)
const DEST = "verlofmania-bestemming", AGENDA = "verlofmania-agenda";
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
let dest = local(DEST, { cc: "", years: {} }), agenda = local(AGENDA, {}), destLoading = false;
const countryName = (cc) => {
  try {
    return new Intl.DisplayNames(["nl"], { type: "region" }).of(cc);
  } catch {
    return cc;
  }
};
let sort = (() => {
  try {
    return localStorage.getItem("verlofmania-sorteren") || "";
  } catch {
    return "";
  }
})();

function load() {
  try {
    return JSON.parse(localStorage.getItem(STORE)) || { current: null, profiles: {} };
  } catch {
    return { current: null, profiles: {} };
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
    const files = await drive.list(), problems = [];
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
    for (const p of Object.values(store.profiles)) await syncPlan(p, files);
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

async function syncPlan(p, files) {
  const name = planFile(p.data), remote = files.find((f) => f.name === name);
  if (remote && (!p.updated || remote.modifiedTime > p.updated)) {
    const plan = decodePlan(new TextDecoder().decode(await drive.download(remote)));
    if (plan) [p.plan, p.updated] = [plan, remote.modifiedTime];
  } else if (p.updated && (!remote || p.updated > remote.modifiedTime)) {
    p.updated = (await drive.upload(name, encodePlan(p.data, p.plan), p.updated, remote?.id)).modifiedTime;
  }
}

function changed(...ps) {
  // Elke planwijziging: tijdstip zetten (alleen bij de gewijzigde plannen), bewaren en kort daarna naar Drive
  for (const p of ps) p.updated = new Date().toISOString();
  save();
  render();
  clearTimeout(changed.timer);
  if (drive.connected()) changed.timer = setTimeout(() => sync(false), 1500);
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
  if (cache.id !== store.current || cache.data !== p.data) {
    year = buildYear(p.data);
    cache = { id: store.current, data: p.data };
  }
  renderSummary(p);
  $("chips").innerHTML = STRATEGIES.map(([k, t]) => `<button data-kind="${k}" aria-pressed="${k === kind}">${t}</button>`).join("");
  const q = kind === "together" && partner(p);
  $("hint").textContent = STRATEGIES.find(([k]) => k === kind)[2] + (q ? ` Samen met ${q.name}.` : "");
  renderList(p);
  $("calendar").innerHTML = MONTHS.map((_, m) => month(m, p)).join("");
  $("warnings").innerHTML = (p.warnings || []).map((w) => `<p>${escape(w)}</p>`).join("");
}

function renderSync() {
  const b = $("sync");
  b.classList.toggle("busy", syncing);
  b.title = syncing ? "Bezig met synchroniseren…" : drive.connected() ? "Gekoppeld met Google Drive: tik om nu te synchroniseren"
    : "Synchroniseren met Google Drive";
  b.classList.toggle("on", drive.connected());
}

function renderSummary(p) {
  const used = p.plan.reduce((s, w) => s + w.cost, 0), left = year.available - used;
  const imposed = year.budget - year.available;
  $("summary").innerHTML = `<div><b>${year.budget}</b><span>vakantiedagen ${year.year}</span></div>
    <div><b>${imposed}</b><span>opgelegd</span></div><div><b>${left}</b><span>nog vrij te kiezen</span></div>`;
  $("status").textContent = `Mijn plan: ${used} verlofdagen voor ${p.plan.reduce((s, w) => s + length(w), 0)} dagen vrij · nog ${left} over`;
  $("status").classList.toggle("over", left < 0);
}

function partners(p) {
  // de andere profielen met hetzelfde jaar: daarmee kan je samen vrij nemen
  return Object.keys(store.profiles).filter((id) => id !== store.current && store.profiles[id].data.year === p.data.year);
}

function partner(p) {
  const ids = partners(p);
  if (!ids.includes(partnerId)) partnerId = ids[0] ?? null;
  return partnerId && store.profiles[partnerId];
}

function suggestions(p) {
  if (kind === "mine") return [...p.plan].sort((a, b) => (a.start < b.start ? -1 : 1));
  if (kind === "together") {
    const q = partner(p);
    if (!q) return [];
    if (cache.together?.q !== q || cache.together.qdata !== q.data) {
      cache.together = { q, qdata: q.data, qyear: buildYear(q.data), rows: null };
      cache.together.rows = together(year, cache.together.qyear);
    }
    return cache.together.rows;
  }
  cache[kind] ??= strategy(year, kind);
  return cache[kind];
}

// ---- bestemming (Nager.Date) en agenda: extra regels op de kaarten

function destHolidays(y) {
  // De feestdagen van het bestemmingsland in dat jaar; de eerste keer opgehaald en daarna bewaard (ook offline)
  if (!dest.cc) return [];
  if (!dest.years[y] && !destLoading) {
    destLoading = true;
    fetch(`https://date.nager.at/api/v3/PublicHolidays/${y}/${dest.cc}`)
      .then((r) => (r.ok ? r.json() : Promise.reject()))
      .then((list) => {
        dest.years[y] = list.map((h) => ({ date: h.date, name: h.localName === h.name ? h.name : `${h.localName} (${h.name})`, regional: !h.global }));
        keep(DEST, dest);
        render();
      })
      .catch(() => toast(`Feestdagen van ${countryName(dest.cc)} ophalen lukt niet (offline?)`))
      .finally(() => (destLoading = false));
  }
  return dest.years[y] || [];
}

function extraLines(w) {
  const lines = [];
  const hol = destHolidays(year.year).filter((h) => h.date >= w.start && h.date <= w.end);
  if (hol.length) {
    lines.push(`<div class="extra">🌍 <b>${escape(countryName(dest.cc))}:</b> ${hol.map((h) => `${day(h.date)} ${escape(h.name)}${h.regional ? " (regio)" : ""}`).join(", ")}</div>`);
  }
  const ev = (agenda[year.year]?.events || []).filter((e) => e.from <= w.end && e.to >= w.start)
    .sort((a, b) => (a.from < b.from ? -1 : a.from > b.from ? 1 : 0));
  if (ev.length) {
    const shown = ev.slice(0, 3).map((e) => `${day(e.from)} ${escape(e.title)}`).join(", ");
    lines.push(`<div class="extra">📅 <b>Agenda:</b> ${shown}${ev.length > 3 ? ` +${ev.length - 3} meer` : ""}</div>`);
  }
  return lines.join("");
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
  const p = profile();
  if (!p.plan.length) return toast("Je plan is nog leeg");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([planIcs(year, p.name, p.plan)], { type: "text/calendar" }));
  a.download = `verlof-${p.key ?? profileKey(p.data)}.ics`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  toast("Agendabestand gedownload: open het om je plan in je agenda te zetten");
}

const inPlan = (q, w) => q.plan.some((x) => x.start === w.start && x.end === w.end);

function renderTogether(p) {
  const q = partner(p), others = partners(p);
  $("partner").hidden = others.length < 2;
  $("partner").innerHTML = others.map((id) => `<option value="${id}" ${id === partnerId ? "selected" : ""}>${escape(store.profiles[id].name)}</option>`).join("");
  if (!q) {
    $("list").innerHTML = `<p class="hint">Laad eerst een tweede profiel met hetzelfde jaar (bv. van je partner), via ⟳ of een Excel.</p>`;
    return;
  }
  const rows = sortRows(suggestions(p), sort), qyear = cache.together.qyear; // suggestions() vult cache.together
  $("list").innerHTML = rows.map((w) => {
    const k = key(w), r = togetherRatio(w), both = (!w.costs[0] || inPlan(p, w)) && (!w.costs[1] || inPlan(q, w));
    const names = [...new Set([label(year, w), label(qyear, w)].join(", ").split(", ").filter(Boolean))].join(", ");
    const asks = (who, y, n) => `<div class="request"><b>${escape(who)}:</b> ${n ? requestText(requestDays(y, w)) : "niets, al vrij"}</div>`;
    return `<article class="card ${both ? "in-plan" : ""} ${k === selected ? "selected" : ""}" data-key="${k}">
      <div class="when">${day(w.start)} → ${day(w.end)}</div>
      <button class="toggle" data-both="${k}">${both ? "✓ Beiden in plan" : "+ Beiden plannen"}</button>
      <div><b>${length(w)} dagen samen vrij</b> voor ${w.costs[0]} + ${w.costs[1]} verlofdagen
        · <span class="ratio ${r >= 2 ? "good" : ""}">×${r.toFixed(1).replace(".", ",")}</span></div>
      ${asks(p.name, year, w.costs[0])}${asks(q.name, qyear, w.costs[1])}
      <div class="names">${escape(names)}</div>${extraLines(w)}
      ${k === selected ? `<div class="mini calendar">${months(w).map((m) => month(m, p, w)).join("")}</div>` : ""}
    </article>`;
  }).join("") || `<p class="hint">Geen periodes gevonden.</p>`;
}

function toggleBoth(k) {
  // In of uit het plan van allebei; elk krijgt zijn eigen aan te vragen dagen in deze periode
  const p = profile(), q = partner(p), w = suggestions(p).find((x) => key(x) === k), qyear = cache.together.qyear;
  const people = [[p, year, w.costs[0]], [q, qyear, w.costs[1]]].filter(([, , n]) => n);
  if (people.every(([x]) => inPlan(x, w))) {
    for (const [x] of people) x.plan = x.plan.filter((e) => !(e.start === w.start && e.end === w.end));
  } else {
    for (const [x] of people) {
      const clash = x.plan.find((e) => !(e.start === w.start && e.end === w.end) && e.start <= w.end && w.start <= e.end);
      if (clash) return toast(`${x.name} heeft al ${day(clash.start)} → ${day(clash.end)} in het plan`);
    }
    for (const [x, , n] of people) if (!inPlan(x, w)) x.plan.push({ start: w.start, end: w.end, cost: n, status: STATUSES[0] });
  }
  changed(...people.map(([x]) => x));
}

function renderList(p) {
  $("partner").hidden = true;
  if (kind === "together") return renderTogether(p);
  const rows = sortRows(suggestions(p), sort), planned = new Map(p.plan.map((w) => [key(w), w]));
  let html = rows.map((w) => {
    const k = key(w), r = ratio(w), mine = planned.get(k);
    return `<article class="card ${mine ? "in-plan" : ""} ${k === selected ? "selected" : ""}" data-key="${k}">
      <div class="when">${day(w.start)} → ${day(w.end)}</div>
      <button class="toggle" data-toggle="${k}">${mine ? "✓ In plan" : "+ Plan"}</button>
      <div><b>${length(w)} dagen vrij</b> voor ${w.cost} verlofdag${w.cost > 1 ? "en" : ""}
        · <span class="ratio ${r >= 2 ? "good" : ""}">×${r.toFixed(1).replace(".", ",")}</span></div>
      <div class="request"><b>Aanvragen:</b> ${requestText(requestDays(year, w))}</div>
      ${blockedDays(year, w).length ? `<div class="warn">⚠ Bevat een geblokkeerde dag: ${requestText(blockedDays(year, w))}</div>` : ""}
      <div class="names">${escape(label(year, w))}</div>${extraLines(w)}
      ${mine ? `<div class="tags"><button class="state ${mine.status}" data-status="${k}" title="Tik om de status te wijzigen">${mine.status}</button>
        ${mine.adjusted ? `<span class="tag">aangepast</span>` : ""}</div>` : ""}
      ${mine && kind === "mine" ? `<div class="edit">
        <button data-adjust="${k}|start|1">+ dag ervoor</button><button data-adjust="${k}|start|-1">− eerste dag</button>
        <button data-adjust="${k}|end|-1">− laatste dag</button><button data-adjust="${k}|end|1">+ dag erna</button></div>` : ""}
      ${k === selected ? `<div class="mini calendar">${months(w).map((m) => month(m, p, w)).join("")}</div>` : ""}
    </article>`;
  }).join("");
  if (kind.startsWith("plan")) {
    html += `<div class="total"><span>Totaal: ${rows.reduce((s, w) => s + length(w), 0)} dagen vrij voor ${rows.reduce((s, w) => s + w.cost, 0)} verlofdagen</span>
      <button data-act="adopt">Neem dit plan over</button></div>`;
  }
  if (!rows.length) html = `<p class="hint">${kind === "mine" ? "Nog niets gekozen. Tik bij een voorstel op '+ Plan'." : "Geen voorstellen."}</p>`;
  $("list").innerHTML = html;
}

const months = (w) => [...new Set([+w.start.slice(5, 7) - 1, +w.end.slice(5, 7) - 1])];

function month(m, p, current = rows().find((w) => key(w) === selected)) {
  const planned = new Set(p.plan.flatMap((w) => span(w)));
  const shown = new Set(current ? span(current) : []);
  // stipje in de dagen die je moet aanvragen, van de getoonde periode en van je plan
  const events = new Map();
  for (const e of agenda[year.year]?.events || []) for (let s = e.from; s <= e.to; s = add(s, 1)) events.set(s, [...(events.get(s) || []), e.title]);
  const ask = new Set([...(current ? requestDays(year, current) : []), ...p.plan.flatMap((w) => requestDays(year, w))]);
  const first = `${year.year}-${String(m + 1).padStart(2, "0")}-01`;
  let cells = WEEKDAYS.map((d) => `<span class="wd">${d}</span>`).join("") + "<span></span>".repeat(weekday(first));
  for (let s = first; s.slice(5, 7) === first.slice(5, 7); s = add(s, 1)) {
    const cls = shown.has(s) ? "sel" : planned.has(s) ? "plan" : year.free.has(s) ? "free" : year.imposed.has(s) ? "imposed"
      : !year.workdays.includes(weekday(s)) ? "off" : "";
    const title = year.free.get(s) || year.imposed.get(s) || (year.blocked.has(s) ? `geblokkeerd: ${year.blocked.get(s)}` : "");
    const tip = [ask.has(s) ? "aanvragen" : title, ...(events.get(s) || [])].filter(Boolean).join(" · ");
    const when = s === TODAY ? " today" : s < TODAY ? " past" : "";
    cells += `<span class="d ${cls}${ask.has(s) ? " ask" : ""}${year.blocked.has(s) ? " blocked" : ""}${events.has(s) ? " event" : ""}${when}" title="${escape(s === TODAY ? `vandaag ${tip}`.trim() : tip)}">${+s.slice(8)}</span>`;
  }
  return `<div class="month"><h3>${MONTHS[m]}</h3><div class="grid">${cells}</div></div>`;
}

const rows = () => (profile() ? suggestions(profile()) : []);

function span(w) {
  const out = [];
  for (let s = w.start; s <= w.end; s = add(s, 1)) out.push(s);
  return out;
}

// ---- acties

function toggle(k) {
  const p = profile(), w = rows().find((x) => key(x) === k) || p.plan.find((x) => key(x) === k);
  const i = p.plan.findIndex((x) => key(x) === k);
  if (i >= 0) p.plan.splice(i, 1);
  else {
    const clash = p.plan.find((x) => x.start <= w.end && w.start <= x.end);
    if (clash) return toast(`Overlapt met ${day(clash.start)} → ${day(clash.end)} in je plan`);
    p.plan.push({ start: w.start, end: w.end, cost: w.cost, status: STATUSES[0] });
  }
  changed(p);
}

function adjustPlan(spec) {
  // Eén werkdag erbij of eraf; periode, rendement en aan te vragen dagen volgen uit de nieuwe periode
  const [k, edge, delta] = spec.split("|"), p = profile(), i = p.plan.findIndex((x) => key(x) === k);
  const w = adjust(year, p.plan[i], edge, +delta);
  if (!w) return toast(+delta < 0 ? "Een periode heeft minstens 1 verlofdag" : "Verder kan niet: einde van het jaar");
  const blocked = blockedDays(year, w);
  if (blocked.length) return toast(`Dat kan niet: ${day(blocked[0])} is geblokkeerd (${year.blocked.get(blocked[0])})`);
  const clash = p.plan.find((x, j) => j !== i && x.start <= w.end && w.start <= x.end);
  if (clash) return toast(`Dan overlapt het met ${day(clash.start)} → ${day(clash.end)} in je plan`);
  p.plan[i] = { ...w, status: p.plan[i].status, adjusted: true };
  if (selected === k) selected = key(w);
  changed(p);
}

function cycleStatus(k) {
  const w = profile().plan.find((x) => key(x) === k);
  w.status = STATUSES[(STATUSES.indexOf(w.status) + 1) % STATUSES.length];
  changed(profile());
}

const actions = {
  file: pickFile,
  ics: exportIcs,
  agenda: readAgenda,
  sync: () => sync(true),
  adopt: () => {
    profile().plan = rows().map(({ start, end, cost }) => ({ start, end, cost, status: STATUSES[0] }));
    toast("Jaarplan overgenomen als je plan");
    changed(profile());
  },
  clear: async () => {
    if (await confirmDialog(`Het plan van ${profile().name} wissen? Ook op je andere toestellen, na het synchroniseren.`)) {
      profile().plan = [];
      changed(profile());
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
  const t = e.target.closest("[data-act], [data-kind], [data-toggle], [data-both], [data-status], [data-adjust], .card");
  if (!t) return;
  if (t.dataset.act) {
    $("menu").close();
    actions[t.dataset.act]();
  } else if (t.dataset.kind) {
    kind = t.dataset.kind;
    selected = null;
    render();
  } else if (t.dataset.toggle) toggle(t.dataset.toggle);
  else if (t.dataset.both) toggleBoth(t.dataset.both);
  else if (t.dataset.status) cycleStatus(t.dataset.status);
  else if (t.dataset.adjust) adjustPlan(t.dataset.adjust);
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
// thema per toestel; een lege keuze volgt weer de telefoon. Het script in <head> zet het al voor het eerste tekenen.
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
// bestemming: de landenlijst pas ophalen als het menu opengaat; offline blijft de huidige keuze zichtbaar
$("dest").innerHTML = `<option value="">Geen</option>${dest.cc ? `<option value="${dest.cc}">${escape(countryName(dest.cc))}</option>` : ""}`;
$("dest").value = dest.cc;
$("menu-open").addEventListener("click", async () => {
  if ($("dest").options.length > 2) return;
  try {
    const list = await (await fetch("https://date.nager.at/api/v3/AvailableCountries")).json();
    $("dest").innerHTML = `<option value="">Geen</option>` + list.map((c) => [c.countryCode, countryName(c.countryCode)])
      .sort((a, b) => a[1].localeCompare(b[1], "nl")).map(([cc, n]) => `<option value="${cc}">${escape(n)}</option>`).join("");
    $("dest").value = dest.cc;
  } catch {} // offline
});
$("dest").addEventListener("change", (e) => {
  dest = { cc: e.target.value, years: {} };
  keep(DEST, dest);
  render();
});
$("theme").value = document.documentElement.dataset.theme || "";
$("theme").addEventListener("change", (e) => {
  const t = e.target.value;
  if (t) document.documentElement.dataset.theme = t;
  else delete document.documentElement.dataset.theme;
  try {
    if (t) localStorage.setItem("verlofmania-thema", t);
    else localStorage.removeItem("verlofmania-thema");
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
save();
navigator.storage?.persist?.(); // vraag Android om de profielen niet op te ruimen bij plaatsgebrek
if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js");
render();
