// Verlofplan: de dagen uit de Excel en de optimalisatie van verlof. Puur rekenwerk, gedeeld door de app, de tests en scripts/make-excel.mjs.
// Een dag is overal een ISO-tekst "2027-07-21", gerekend in UTC zodat tijdzones niets verschuiven.

export const WEEKDAYS = ["ma", "di", "wo", "do", "vr", "za", "zo"];
export const MONTHS = ["januari", "februari", "maart", "april", "mei", "juni", "juli", "augustus", "september", "oktober", "november", "december"];
export const MAX_COST = 20; // langste aaneengesloten aanvraag die we bekijken, in werkdagen
export const KINDS = ["vrij", "opgelegd", "geblokkeerd"]; // geblokkeerd: een werkdag waarop je geen verlof kan nemen

const DAY = 86400000;
const toDate = (s) => new Date(s + "T00:00:00Z");
export const iso = (d) => d.toISOString().slice(0, 10);
export const add = (s, n) => iso(new Date(toDate(s).getTime() + n * DAY));
export const weekday = (s) => (toDate(s).getUTCDay() + 6) % 7; // 0 = maandag
export const length = (w) => Math.round((toDate(w.end) - toDate(w.start)) / DAY) + 1;
export const ratio = (w) => length(w) / w.cost;
export const key = (w) => `${w.start}/${w.end}/${w.cost}`;
export const day = (s) => `${WEEKDAYS[weekday(s)]} ${s.slice(8)}/${s.slice(5, 7)}`;

export function easter(year) {
  // Paaszondag, anonieme Gregoriaanse berekening
  const a = year % 19, b = Math.floor(year / 100), c = year % 100, d = Math.floor(b / 4), e = b % 4;
  const g = Math.floor((8 * b + 13) / 25), h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
  const n = h + l - 7 * m + 114;
  return iso(new Date(Date.UTC(year, Math.floor(n / 31) - 1, (n % 31) + 1)));
}

export function legalHolidays(year) {
  // De 10 wettelijke Belgische feestdagen, als [datum, naam]
  const p = easter(year);
  return [[`${year}-01-01`, "Nieuwjaar"], [add(p, 1), "Paasmaandag"], [`${year}-05-01`, "Dag van de Arbeid"],
    [add(p, 39), "O.H. Hemelvaart"], [add(p, 50), "Pinkstermaandag"], [`${year}-07-21`, "Nationale feestdag"],
    [`${year}-08-15`, "O.L.V. Hemelvaart"], [`${year}-11-01`, "Allerheiligen"], [`${year}-11-11`, "Wapenstilstand"],
    [`${year}-12-25`, "Kerstmis"]];
}

export function parseDate(v) {
  // Een datumcel zoals ExcelJS ze geeft (Date, serieel getal, formule) of als tekst 2027-03-19 / 19/03/2027
  if (v && typeof v === "object" && !(v instanceof Date)) v = v.result ?? v.text ?? null;
  if (v instanceof Date) return isNaN(v) ? null : iso(v);
  if (typeof v === "number") return iso(new Date(Date.UTC(1899, 11, 30) + Math.round(v) * DAY));
  const s = String(v ?? "").trim();
  let m, y, mo, d;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) [, y, mo, d] = m;
  else if ((m = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/))) [, d, mo, y] = m;
  else return null;
  const out = new Date(Date.UTC(+y, +mo - 1, +d));
  return out.getUTCMonth() === +mo - 1 && out.getUTCDate() === +d ? iso(out) : null; // 31/02 is geen datum
}

export function readProfile(fields, rows) {
  // fields: {naam, jaar, vakantiedagen, werkdagen} als tekst; rows: [rijnummer, van, tot, soort, omschrijving]
  const errors = [], warnings = [];
  const year = parseInt(fields.jaar, 10), budget = parseInt(fields.vakantiedagen, 10);
  if (!(year >= 2000 && year <= 2100)) errors.push("Profiel: vul 'Jaar' in, bv. 2027.");
  if (!(budget >= 0)) errors.push("Profiel: vul 'Vakantiedagen' in (je totaal, opgelegde dagen inbegrepen).");
  const names = (fields.werkdagen || "ma di wo do vr").toLowerCase().split(/[\s,;/]+/).filter(Boolean);
  const workdays = [...new Set(names.map((n) => WEEKDAYS.indexOf(n.slice(0, 2))))].sort();
  if (!workdays.length || workdays.includes(-1)) errors.push("Profiel: 'Werkdagen' zijn afkortingen zoals: ma di wo do vr.");
  const days = [];
  for (const [n, a, b, kind, desc] of rows) {
    const from = parseDate(a), to = b == null || b === "" ? from : parseDate(b);
    const k = String(kind || "").trim().toLowerCase();
    if (!from || !to || to < from) errors.push(`Dagen, rij ${n}: datum niet begrepen (gebruik bv. 19/03/${year || 2027}).`);
    else if (!KINDS.includes(k)) errors.push(`Dagen, rij ${n}: 'Soort' moet 'vrij', 'opgelegd' of 'geblokkeerd' zijn.`);
    else {
      if (to.slice(0, 4) !== String(year) && from.slice(0, 4) !== String(year)) warnings.push(`Dagen, rij ${n}: valt niet in ${year} en telt niet mee.`);
      days.push({ from, to, kind: k, name: String(desc || "").trim() || k });
    }
  }
  return { errors, warnings, data: { name: String(fields.naam || "").trim(), year, budget, workdays, days } };
}

export function readWorkbook(wb) {
  // Een ExcelJS-werkboek (browser of node) met de tabbladen Profiel en Dagen
  const sheet = (name) => wb.worksheets.find((s) => s.name.trim().toLowerCase() === name);
  const profiel = sheet("profiel"), dagen = sheet("dagen");
  if (!profiel || !dagen) return { errors: ["De Excel heeft geen tabbladen 'Profiel' en 'Dagen'. Vertrek van het sjabloon."], warnings: [] };
  const text = (cell) => String(cell.text ?? "").trim();
  const fields = {}, rows = [];
  profiel.eachRow((r) => { const k = text(r.getCell(1)).toLowerCase(); if (k) fields[k] = text(r.getCell(2)); });
  dagen.eachRow((r, n) => {
    const v = (i) => r.getCell(i).value;
    if (n > 1 && (v(1) != null || v(3) != null)) rows.push([n, v(1), v(2), text(r.getCell(3)), text(r.getCell(4))]);
  });
  return readProfile(fields, rows);
}

export function writeWorkbook(wb, data) {
  // Het omgekeerde van readWorkbook: vakantiedagen, werkdagen en dagen terug in hetzelfde werkboek; opmaak en keuzelijst blijven staan
  const sheet = (name) => wb.worksheets.find((s) => s.name.trim().toLowerCase() === name);
  const profiel = sheet("profiel"), dagen = sheet("dagen");
  const values = { vakantiedagen: data.budget, werkdagen: data.workdays.map((d) => WEEKDAYS[d]).join(" ") };
  profiel.eachRow((r) => {
    const k = String(r.getCell(1).text ?? "").trim().toLowerCase();
    if (k in values) {
      r.getCell(2).value = values[k];
      delete values[k];
    }
  });
  for (const [k, v] of Object.entries(values)) profiel.addRow([k[0].toUpperCase() + k.slice(1), v]); // rij ontbrak (werkdagen is optioneel)
  const date = (s) => new Date(`${s}T00:00:00Z`);
  for (let n = 2, last = Math.max(dagen.rowCount, data.days.length + 1); n <= last; n++) {
    const d = data.days[n - 2], r = dagen.getRow(n);
    [d ? date(d.from) : null, d && d.to !== d.from ? date(d.to) : null, d?.kind ?? null, d?.name ?? null].forEach((v, i) => (r.getCell(i + 1).value = v));
    r.getCell(1).numFmt = r.getCell(2).numFmt = "dd/mm/yyyy";
  }
}

export function buildYear({ year, budget, workdays, days }) {
  const free = new Map(), imposedAll = new Map(), blockedAll = new Map();
  const target = { vrij: free, opgelegd: imposedAll, geblokkeerd: blockedAll };
  for (const d of days) for (let s = d.from; s <= d.to; s = add(s, 1)) target[d.kind].set(s, d.name);
  const all = [];
  for (let s = `${year}-01-01`; s <= `${year}-12-31`; s = add(s, 1)) all.push(s);
  const isWork = (s) => workdays.includes(weekday(s));
  // opgelegd verlof op een feestdag of vrije dag kost niets (21/7 valt in de Gentse Feesten)
  const imposed = new Map([...imposedAll].filter(([s]) => isWork(s) && !free.has(s) && s.startsWith(String(year))));
  const work = all.filter((s) => isWork(s) && !free.has(s) && !imposed.has(s));
  const blocked = new Map([...blockedAll].filter(([s]) => work.includes(s))); // alleen werkdagen kunnen geblokkeerd zijn
  // shortcut: periodes stoppen op 1/1 en 31/12, ook als een vakantie doorloopt in het andere jaar
  const y = { year, budget, workdays, free, imposed, blocked, all, work, available: budget - imposed.size };
  y.windows = windowsOf(y);
  return y;
}

function windowsOf(y) {
  // Alle periodes rond 1 tot MAX_COST aaneengesloten werkdagen
  const out = [];
  for (let i = 0; i < y.work.length; i++) {
    for (let k = 1; k <= MAX_COST && i + k <= y.work.length; k++) {
      if (y.blocked.has(y.work[i + k - 1])) break; // een periode die een geblokkeerde dag zou vragen, kan niet
      out.push(windowAt(y, i, k));
    }
  }
  return out;
}

export function pair(a, b) {
  // Twee profielen met hetzelfde jaar als één jaar: een werkdag is een dag waarop minstens één van beiden werkt.
  // Elke periode krijgt costs = [verlofdagen a, verlofdagen b]; cost = samen.
  const aw = new Set(a.work), bw = new Set(b.work);
  const j = { year: a.year, all: a.all, work: a.all.filter((s) => aw.has(s) || bw.has(s)), blocked: new Map([...a.blocked, ...b.blocked]),
    people: [a, b], available: a.available + b.available };
  j.windows = windowsOf(j).map((w) => withCosts(j, w));
  return j;
}

export function withCosts(j, w) {
  const costs = j.people.map((y) => requestDays(y, w).length);
  return { start: w.start, end: w.end, cost: costs[0] + costs[1], costs };
}

function windowAt(y, i, k) {
  // De periode rond k werkdagen vanaf werkdag nummer i, met de vrije dagen ervoor en erna
  return { start: i ? add(y.work[i - 1], 1) : y.all[0], end: i + k < y.work.length ? add(y.work[i + k], -1) : y.all.at(-1), cost: k };
}

export function adjust(y, w, edge, delta) {
  // Een werkdag erbij (delta 1) of eraf (-1) aan het begin (edge "start") of het einde ("end"); null als dat niet kan
  const days = y.work.filter((s) => s >= w.start && s <= w.end);
  if (!days.length) return null;
  let i = y.work.indexOf(days[0]), k = days.length + delta;
  if (edge === "start") i -= delta;
  if (!(k >= 1 && i >= 0 && i + k <= y.work.length)) return null;
  return y.people ? withCosts(y, windowAt(y, i, k)) : windowAt(y, i, k);
}

export function custom(y, from, to) {
  // Zelf gekozen dagen, aangevuld met de vrije dagen ervoor en erna zoals elk voorstel; null als je dan al vrij bent
  const days = y.work.filter((s) => s >= from && s <= to);
  if (!days.length) return null;
  const w = windowAt(y, y.work.indexOf(days[0]), days.length);
  return y.people ? withCosts(y, w) : w;
}

export function picks(y, days) {
  // Losse zelf gekozen werkdagen: per blok aaneengesloten dagen één periode, met de vrije dagen ervoor en erna
  const out = [];
  for (const d of [...days].sort()) {
    const w = custom(y, d, d), last = out.at(-1);
    if (!w) continue; // geen werkdag (meer), bv. na het wisselen naar Samen
    if (last && add(last.end, 1) >= w.start) out[out.length - 1] = custom(y, last.start, w.end); // raakt het vorige blok
    else out.push(w);
  }
  return out;
}

export function label(y, w) {
  const names = [];
  for (let s = w.start; s <= w.end; s = add(s, 1)) {
    const n = y.free.get(s) || y.imposed.get(s);
    if (n && !names.includes(n)) names.push(n);
  }
  return names.join(", ");
}

export function requestDays(y, w) {
  // De werkdagen in de periode: precies die vraag je aan als verlof
  return y.work.filter((s) => s >= w.start && s <= w.end);
}

export const blockedDays = (y, w) => requestDays(y, w).filter((s) => y.blocked.has(s));

export function requestText(days) {
  // "vr 16/07" of "ma 12/07 – vr 16/07, ma 19/07": aaneensluitende dagen als één reeks, een weekend ertussen splitst
  const runs = [];
  for (const s of days) {
    if (runs.length && add(runs.at(-1)[1], 1) === s) runs.at(-1)[1] = s;
    else runs.push([s, s]);
  }
  return runs.map(([a, b]) => (a === b ? day(a) : `${day(a)} – ${day(b)}`)).join(", ");
}

export const togetherRatio = (w) => (2 * length(w)) / w.cost;

export function together(a, b, top = 40) {
  // Brugdagen voor twee: elk vraagt zijn eigen werkdagen aan (max. 5); samen-rendement = vrije dagen per persoon per verlofdag
  return a.year === b.year ? bridges(pair(a, b), top) : [];
}

export function bridges(y, top = 40) {
  // Hoogste rendement eerst: korte aanvragen die feestdagen aan een weekend koppelen
  return y.windows.filter((w) => (w.costs || [w.cost]).every((c) => c <= 5))
    .sort((a, b) => ratio(b) - ratio(a) || length(b) - length(a) || (a.start < b.start ? -1 : 1)).slice(0, top);
}

export function longest(y) {
  // Per aantal verlofdagen de langste periode (de vroegste bij gelijkstand)
  const out = [];
  for (let k = 1; k <= MAX_COST; k++) {
    const best = y.windows.filter((w) => w.cost === k).reduce((b, w) => (!b || length(w) > length(b) ? w : b), null);
    if (best) out.push(best);
  }
  return out;
}

export function plan(y, periods, budget = y.available) {
  // shortcut: voor twee (pair) telt één gezamenlijk budget, dus één van beiden kan over zijn budget gaan; de app toont dat in het rood
  // Hoogstens `periods` losse periodes, samen hoogstens `budget` verlofdagen, zo veel mogelijk dagen vrij
  const B = Math.max(0, budget), P = periods, S = (B + 1) * (P + 1);
  const ws = [...y.windows].sort((a, b) => (a.end < b.end ? -1 : a.end > b.end ? 1 : 0));
  const ends = ws.map((w) => w.end);
  const prev = ws.map((w) => { // aantal vensters dat eindigt voor w begint
    let lo = 0, hi = ends.length;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (ends[mid] < w.start) lo = mid + 1; else hi = mid; }
    return lo;
  });
  // best[j*S + b*(P+1) + p] = meeste vrije dagen met de eerste j vensters, b verlofdagen, p periodes
  const best = new Int16Array((ws.length + 1) * S).fill(-1), took = new Uint8Array((ws.length + 1) * S);
  best[0] = 0;
  ws.forEach((w, i) => {
    const j = i + 1, row = j * S, from = prev[i] * S, len = length(w);
    best.copyWithin(row, row - S, row);
    for (let b = w.cost; b <= B; b++) {
      for (let p = 1; p <= P; p++) {
        const base = best[from + (b - w.cost) * (P + 1) + p - 1];
        if (base >= 0 && base + len > best[row + b * (P + 1) + p]) {
          best[row + b * (P + 1) + p] = base + len;
          took[row + b * (P + 1) + p] = 1;
        }
      }
    }
  });
  let j = ws.length, bb = 0, pp = 0;
  for (let b = 0; b <= B; b++) for (let p = 0; p <= P; p++) if (best[j * S + b * (P + 1) + p] > best[j * S + bb * (P + 1) + pp]) [bb, pp] = [b, p];
  const chosen = [];
  while (j > 0 && pp > 0) {
    if (took[j * S + bb * (P + 1) + pp]) {
      const w = ws[j - 1];
      chosen.push(w);
      bb -= w.cost; pp -= 1; j = prev[j - 1];
    } else j -= 1;
  }
  return chosen.sort((a, b) => (a.start < b.start ? -1 : 1));
}

// ---- het planbestand in de Drive-map: plan-<Naam>-<Jaar>.json

export const STATUSES = ["gepland", "aangevraagd", "goedgekeurd"];
export const slug = (s) => String(s || "").replace(/[^\w.-]+/g, "-").replace(/^-+|-+$/g, "") || "profiel";
export const profileKey = (data) => `${slug(data.name)}-${data.year}`;
export const planFile = (data) => `plan-${profileKey(data)}.json`;

export function encodePlan(data, plan) {
  const periodes = [...plan].sort((a, b) => (a.start < b.start ? -1 : 1))
    .map((w) => ({ van: w.start, tot: w.end, verlofdagen: w.cost, status: STATUSES.includes(w.status) ? w.status : STATUSES[0],
      ...(w.adjusted ? { aangepast: true } : {}), ...(w.dest ? { bestemming: w.dest } : {}) }));
  return JSON.stringify({ profiel: data.name, jaar: data.year, periodes }, null, 2) + "\n";
}

export function decodePlan(text) {
  // null als het bestand onleesbaar is; periodes met een ongeldige datum of kost vallen weg
  try {
    const iso = /^\d{4}-\d\d-\d\d$/;
    return JSON.parse(text).periodes
      .filter((x) => iso.test(x.van) && iso.test(x.tot) && x.van <= x.tot && Number.isInteger(x.verlofdagen) && x.verlofdagen > 0)
      .map((x) => ({ start: x.van, end: x.tot, cost: x.verlofdagen, status: STATUSES.includes(x.status) ? x.status : STATUSES[0],
        ...(x.aangepast === true ? { adjusted: true } : {}), ...dest(x) }));
  } catch {
    return null;
  }
}

const dest = (x) => (/^[A-Z]{2}$/.test(x.bestemming) ? { dest: x.bestemming } : {});

// ---- het gezamenlijke plan van twee profielen: samen-<NaamA>-<NaamB>-<Jaar>.json, één bron voor beide toestellen.
// Wat elk moet aanvragen volgt uit zijn eigen Excel; de status is per persoon: {"Miguel": "gepland", "Annelies": "aangevraagd"}

export const jointFile = (a, b) => `samen-${[slug(a.name), slug(b.name)].sort().join("-")}-${a.year}.json`;

export function encodeJoint(names, year, plan) {
  const periodes = [...plan].sort((a, b) => (a.start < b.start ? -1 : 1)).map((w) => ({ van: w.start, tot: w.end, status: w.status,
    ...(w.adjusted ? { aangepast: true } : {}), ...(w.dest ? { bestemming: w.dest } : {}) }));
  return JSON.stringify({ profielen: names, jaar: year, periodes }, null, 2) + "\n";
}

export function decodeJoint(text) {
  try {
    const iso = /^\d{4}-\d\d-\d\d$/;
    return JSON.parse(text).periodes.filter((x) => iso.test(x.van) && iso.test(x.tot) && x.van <= x.tot).map((x) => ({
      start: x.van, end: x.tot,
      status: Object.fromEntries(Object.entries(x.status || {}).filter(([, v]) => STATUSES.includes(v))),
      ...(x.aangepast === true ? { adjusted: true } : {}), ...dest(x),
    }));
  } catch {
    return null;
  }
}

export function overlapGroups(a, b) {
  // Periodes uit twee plannen die (via elkaar) overlappen, als groepen met minstens één periode uit elk plan: [{start, end, a: [..], b: [..]}]
  const items = [...a.map((w) => [w, "a"]), ...b.map((w) => [w, "b"])].sort(([x], [y]) => (x.start < y.start ? -1 : 1));
  const groups = [];
  for (const [w, side] of items) {
    const g = groups.at(-1);
    if (g && w.start <= g.end) {
      g[side].push(w);
      if (w.end > g.end) g.end = w.end;
    } else groups.push({ start: w.start, end: w.end, a: [], b: [], [side]: [w] });
  }
  return groups.filter((g) => g.a.length && g.b.length);
}

export function mergePlans(mine, theirs) {
  // Beide kanten gewijzigd sinds de vorige synchronisatie: hun versie, plus mijn periodes die daar niet mee overlappen.
  // Liever een gewiste periode terug dan een nieuwe kwijt.
  return [...theirs, ...mine.filter((w) => !theirs.some((x) => x.start <= w.end && w.start <= x.end))];
}

export const STRATEGIES = [
  ["bridges", "Brugdagen", "Kort verlof met het hoogste rendement."],
  ["longest", "Langste vakantie", "Per aantal verlofdagen de langste periode."],
  ["plan2", "Jaarplan 2", "Je hele budget in 2 lange periodes, bv. zomer en winter."],
  ["plan4", "Jaarplan 4", "Een vakantie per seizoen."],
  ["plan6", "Jaarplan 6", "Om de 2 maanden er even tussenuit."],
  ["plan10", "Jaarplan 10", "Alle bruggen pakken plus enkele langere periodes."],
  ["custom", "Zelf plannen", "Tik in de kalender de werkdagen aan die je vrij wilt (nog eens tikken haalt ze weg): elk blok wordt een periode, met de vrije dagen ervoor en erna, het rendement en wat je moet aanvragen."],
  ["mine", "Mijn plan", "Wat je zelf hebt gekozen."],
];

export function strategy(y, kind) {
  return kind === "bridges" ? bridges(y) : kind === "longest" ? longest(y) : plan(y, parseInt(kind.slice(4), 10));
}

// Sorteren van de voorstellen; "" laat de volgorde van de strategie. Bij gelijke waarde: de vroegste periode eerst.
export const SORTS = [
  ["", "Standaard"], ["rendement-af", "Rendement ↓"], ["rendement-op", "Rendement ↑"], ["datum-op", "Datum ↑"], ["datum-af", "Datum ↓"],
];

export function sortRows(rows, mode) {
  const byDate = (a, b) => (a.start < b.start ? -1 : a.start > b.start ? 1 : a.end < b.end ? -1 : a.end > b.end ? 1 : 0);
  if (mode === "rendement-af") return [...rows].sort((a, b) => ratio(b) - ratio(a) || byDate(a, b));
  if (mode === "rendement-op") return [...rows].sort((a, b) => ratio(a) - ratio(b) || byDate(a, b));
  if (mode === "datum-op") return [...rows].sort(byDate);
  if (mode === "datum-af") return [...rows].sort((a, b) => byDate(b, a));
  return rows;
}

// ---- agenda-export: het plan als .ics (iCalendar), één evenement over de hele dag per periode

const icsText = (s) => String(s).replace(/\\/g, "\\\\").replace(/;/g, "\;").replace(/,/g, "\\,").replace(/\n/g, "\\n");
// lijnen van max. 75 tekens; een vervolglijn begint met een spatie (RFC 5545). shortcut: telt tekens, geen bytes
const fold = (line) => line.match(/.{1,60}/gu).join("\r\n ");

export function planIcs(y, name, plan, stamp = new Date().toISOString()) {
  const dt = (s) => s.replaceAll("-", "");
  const events = [...plan].sort((a, b) => (a.start < b.start ? -1 : 1)).map((w) => [
    "BEGIN:VEVENT",
    `UID:${dt(w.start)}-${dt(w.end)}-${slug(name)}@verlofmania`, // vast per periode: opnieuw importeren werkt bij
    `DTSTAMP:${stamp.replace(/[-:]/g, "").slice(0, 15)}Z`,
    `DTSTART;VALUE=DATE:${dt(w.start)}`,
    `DTEND;VALUE=DATE:${dt(add(w.end, 1))}`,
    `SUMMARY:${icsText(`Verlof ${name} (${w.status || STATUSES[0]}${w.adjusted ? ", aangepast" : ""})`)}`,
    `DESCRIPTION:${icsText(`Aanvragen: ${requestText(requestDays(y, w))}\n${length(w)} dagen vrij voor ${w.cost} verlofdag${w.cost > 1 ? "en" : ""}`)}`,
    "TRANSP:TRANSPARENT",
    "END:VEVENT",
  ]).flat();
  return ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Verlofmania//NL", "CALSCALE:GREGORIAN", "METHOD:PUBLISH", ...events, "END:VCALENDAR"]
    .map(fold).join("\r\n") + "\r\n";
}
