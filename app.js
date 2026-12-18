// Verlofmania PWA: profielen in localStorage, dagen uit een Excel per profiel, voorstellen uit plan.js.
import { MONTHS, STRATEGIES, WEEKDAYS, add, buildYear, day, key, label, length, ratio, readWorkbook, strategy, weekday } from "./plan.js";

const STORE = "verlofmania";
const $ = (id) => document.getElementById(id);

let store = load(); // {current, profiles: {id: {name, data, warnings, plan: [window]}}}
let kind = "bridges", selected = null, year = null, cache = {}, importInto = null;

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

// ---- Excel inladen

async function importFile(file) {
  let result;
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await file.arrayBuffer());
    result = readWorkbook(wb);
  } catch {
    return toast("Dit bestand kan ik niet lezen. Is het een .xlsx-bestand?");
  }
  if (result.errors.length) return showErrors(result.errors);
  const { data, warnings } = result;
  let id = importInto;
  if (!id) {
    id = crypto.randomUUID();
    const name = data.name || file.name.replace(/\.xlsx$/i, "");
    store.profiles[id] = { name, plan: [] };
  }
  const p = store.profiles[id];
  if (p.data && p.data.year !== data.year) p.plan = []; // ander jaar: het oude plan klopt niet meer
  p.data = data;
  p.warnings = warnings;
  store.current = id;
  save();
  toast(`${p.name}: ${data.year} ingeladen`);
  render();
}

function showErrors(errors) {
  confirmDialog("", "OK", "");
  $("confirm-text").innerHTML = "<b>De Excel bevat fouten, er is niets ingeladen:</b><br>" + errors.map(escape).join("<br>");
}

const escape = (s) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);

function pickFile(into) {
  importInto = into;
  $("file").value = "";
  $("file").click();
}

// ---- tekenen

function render() {
  const p = profile();
  $("profile").innerHTML = Object.entries(store.profiles)
    .map(([id, q]) => `<option value="${id}" ${id === store.current ? "selected" : ""}>${escape(q.name)}</option>`).join("");
  $("profile").hidden = !p;
  document.querySelectorAll(".pname").forEach((e) => (e.textContent = p ? p.name : ""));
  document.querySelectorAll("[data-needs-profile]").forEach((e) => (e.hidden = !p));
  $("empty").hidden = !!p;
  $("main").hidden = $("status").hidden = !p;
  if (!p) return;
  if (cache.id !== store.current || cache.data !== p.data) {
    year = buildYear(p.data);
    cache = { id: store.current, data: p.data };
  }
  renderSummary(p);
  $("chips").innerHTML = STRATEGIES.map(([k, t]) => `<button data-kind="${k}" aria-pressed="${k === kind}">${t}</button>`).join("");
  $("hint").textContent = STRATEGIES.find(([k]) => k === kind)[2];
  renderList(p);
  $("calendar").innerHTML = MONTHS.map((_, m) => month(m, p)).join("");
  $("warnings").innerHTML = (p.warnings || []).map((w) => `<p>${escape(w)}</p>`).join("");
}

function renderSummary(p) {
  const used = p.plan.reduce((s, w) => s + w.cost, 0), left = year.available - used;
  const imposed = year.budget - year.available;
  $("summary").innerHTML = `<div><b>${year.budget}</b><span>vakantiedagen ${year.year}</span></div>
    <div><b>${imposed}</b><span>opgelegd</span></div><div><b>${left}</b><span>nog vrij te kiezen</span></div>`;
  $("status").textContent = `Mijn plan: ${used} verlofdagen voor ${p.plan.reduce((s, w) => s + length(w), 0)} dagen vrij · nog ${left} over`;
  $("status").classList.toggle("over", left < 0);
}

function suggestions(p) {
  if (kind === "mine") return [...p.plan].sort((a, b) => (a.start < b.start ? -1 : 1));
  cache[kind] ??= strategy(year, kind);
  return cache[kind];
}

function renderList(p) {
  const rows = suggestions(p), planned = new Set(p.plan.map(key));
  let html = rows.map((w) => {
    const k = key(w), r = ratio(w), mine = planned.has(k);
    return `<article class="card ${mine ? "in-plan" : ""} ${k === selected ? "selected" : ""}" data-key="${k}">
      <div class="when">${day(w.start)} → ${day(w.end)}</div>
      <button class="toggle" data-toggle="${k}">${mine ? "✓ In plan" : "+ Plan"}</button>
      <div><b>${length(w)} dagen vrij</b> voor ${w.cost} verlofdag${w.cost > 1 ? "en" : ""}
        · <span class="ratio ${r >= 2 ? "good" : ""}">×${r.toFixed(1).replace(".", ",")}</span></div>
      <div class="names">${escape(label(year, w))}</div>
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
  const first = `${year.year}-${String(m + 1).padStart(2, "0")}-01`;
  let cells = WEEKDAYS.map((d) => `<span class="wd">${d}</span>`).join("") + "<span></span>".repeat(weekday(first));
  for (let s = first; s.slice(5, 7) === first.slice(5, 7); s = add(s, 1)) {
    const cls = shown.has(s) ? "sel" : planned.has(s) ? "plan" : year.free.has(s) ? "free" : year.imposed.has(s) ? "imposed"
      : !year.workdays.includes(weekday(s)) ? "off" : "";
    const title = year.free.get(s) || year.imposed.get(s) || "";
    cells += `<span class="d ${cls}" title="${escape(title)}">${+s.slice(8)}</span>`;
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
    p.plan.push({ start: w.start, end: w.end, cost: w.cost });
  }
  save();
  render();
}

const actions = {
  new: () => pickFile(null),
  reload: () => pickFile(store.current),
  adopt: () => {
    profile().plan = rows().map(({ start, end, cost }) => ({ start, end, cost }));
    save();
    toast("Jaarplan overgenomen als je plan");
    render();
  },
  clear: async () => {
    if (await confirmDialog(`Het plan van ${profile().name} wissen?`)) {
      profile().plan = [];
      save();
      render();
    }
  },
  delete: async () => {
    if (!(await confirmDialog(`Profiel ${profile().name} en zijn plan van dit toestel verwijderen? Je Excel blijft bestaan.`))) return;
    delete store.profiles[store.current];
    store.current = Object.keys(store.profiles)[0] || null;
    save();
    render();
  },
};

document.addEventListener("click", (e) => {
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
$("file").addEventListener("change", (e) => e.target.files[0] && importFile(e.target.files[0]));

navigator.storage?.persist?.(); // vraag Android om de profielen niet op te ruimen bij plaatsgebrek
if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js");
render();
