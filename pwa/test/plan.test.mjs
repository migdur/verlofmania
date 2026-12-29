import assert from "node:assert/strict";
import test from "node:test";
import ExcelJS from "exceljs";
import { buildYear, bridges, easter, key, length, parseDate, plan, readProfile, readWorkbook, writeWorkbook } from "../plan.js";
import { ugent, workbook } from "../scripts/make-excel.mjs";

const fromExcel = async (wb) => {
  const back = new ExcelJS.Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  return readWorkbook(back);
};

test("pasen", () => {
  assert.equal(easter(2027), "2027-03-28");
  assert.equal(easter(2026), "2026-04-05");
});

test("datums uit Excel", () => {
  assert.equal(parseDate(new Date("2027-03-19T00:00:00Z")), "2027-03-19");
  assert.equal(parseDate(46465), "2027-03-19");
  assert.equal(parseDate("19/03/2027"), "2027-03-19");
  assert.equal(parseDate("2027-3-9"), "2027-03-09");
  assert.equal(parseDate({ formula: "A1", result: "1-2-2027" }), "2027-02-01");
  assert.equal(parseDate("31/02/2027"), null);
  assert.equal(parseDate(""), null);
});

test("fouten in het profiel", () => {
  const r = readProfile({ jaar: "2027", vakantiedagen: "", werkdagen: "ma xx" }, [[2, "morgen", null, "vrij", ""], [3, "1/1/2027", null, "ziek", ""]]);
  assert.equal(r.errors.length, 4);
});

test("UGent 2027 via Excel, zelfde uitkomst als de Python-versie", async () => {
  const { errors, data } = await fromExcel(workbook({ name: "Test", budget: 38, rows: ugent }));
  assert.deepEqual(errors, []);
  const y = buildYear(data);
  assert.equal(y.available, 33);
  assert.equal(y.work.at(-1), "2027-12-24"); // kerstweek is compensatieverlof
  assert.deepEqual(bridges(y)[0], { start: "2027-07-16", end: "2027-07-25", cost: 1 });
  const p4 = plan(y, 4);
  assert.equal(p4.reduce((s, w) => s + length(w), 0), 73);
  assert.equal(p4.reduce((s, w) => s + w.cost, 0), 33);
  assert.ok(p4.every((w, i) => i === 0 || p4[i - 1].end < w.start));
  assert.ok(plan(y, 6).reduce((s, w) => s + length(w), 0) >= 73);
  assert.equal(new Set(y.windows.map(key)).size, y.windows.length);
});

test("deeltijds: de vaste vrije dag kost niets", async () => {
  const { data } = await fromExcel(workbook({ budget: 30, rows: [] }));
  const y = buildYear({ ...data, workdays: [0, 1, 3, 4] });
  assert.ok(!y.work.some((d) => new Date(d).getUTCDay() === 3));
});

test("planbestand: heen en terug", async () => {
  const { decodePlan, encodePlan, planFile, slug } = await import("../plan.js");
  const data = { name: "Zoë De Smet", year: 2027 };
  assert.equal(slug(data.name), "Zo-De-Smet");
  assert.equal(planFile({ name: "", year: 2027 }), "plan-profiel-2027.json");
  const plan = [{ start: "2027-07-16", end: "2027-07-25", cost: 1, status: "aangevraagd" }, { start: "2027-05-05", end: "2027-05-09", cost: 1 }];
  const back = decodePlan(encodePlan(data, plan));
  assert.deepEqual(back, [{ start: "2027-05-05", end: "2027-05-09", cost: 1, status: "gepland" }, plan[0]]);
  assert.equal(decodePlan("geen json"), null);
  assert.deepEqual(decodePlan('{"periodes":[{"van":"2027-13","tot":"x","verlofdagen":1}]}'), []);
  assert.deepEqual(decodePlan(SAMPLE), [{ start: "2027-11-27", end: "2027-12-31", cost: 20, status: "goedgekeurd" }]);
});

const SAMPLE = '{"profiel": "Miguel", "jaar": 2027, "periodes": [{"van": "2027-11-27", "tot": "2027-12-31", "verlofdagen": 20, "status": "goedgekeurd"}]}';

test("aan te vragen dagen", async () => {
  const { buildYear, requestDays, requestText } = await import("../plan.js");
  const y = buildYear({ year: 2027, budget: 38, workdays: [0, 1, 2, 3, 4], days: [{ from: "2027-05-06", to: "2027-05-06", kind: "vrij", name: "Hemelvaart" }] });
  // za 1/5 t/m zo 16/5: do 6/5 is vrij, dus 9 werkdagen in drie reeksen
  const days = requestDays(y, { start: "2027-05-01", end: "2027-05-16", cost: 9 });
  assert.equal(days.length, 9);
  assert.equal(requestText(days), "ma 03/05 – wo 05/05, vr 07/05, ma 10/05 – vr 14/05");
  assert.equal(requestText(["2027-07-16"]), "vr 16/07");
});

test("een periode uit het plan aanpassen", async () => {
  const { buildYear, decodePlan, encodePlan, length, requestDays, toggleDay } = await import("../plan.js");
  const y = buildYear({ year: 2027, budget: 38, workdays: [0, 1, 2, 3, 4], days: [{ from: "2027-07-21", to: "2027-07-21", kind: "vrij", name: "21 juli" }] });
  const w = { start: "2027-07-17", end: "2027-07-25", cost: 4 };          // ma 19 - vr 23/7 zonder 21/7
  assert.deepEqual(toggleDay(y, w, "2027-07-26"), [{ start: "2027-07-17", end: "2027-07-26", cost: 5 }]); // + ma 26/7, geen weekend erna
  assert.deepEqual(toggleDay(y, w, "2027-07-16"), [{ start: "2027-07-16", end: "2027-07-25", cost: 5 }]); // + vr 16/7 (do 15/7 is een werkdag)
  const [shorter] = toggleDay(y, w, "2027-07-19");                          // - ma 19/7: begint op di 20/7
  assert.deepEqual(shorter, { start: "2027-07-20", end: "2027-07-25", cost: 3 });
  assert.equal(requestDays(y, shorter).length, shorter.cost);
  assert.deepEqual(toggleDay(y, w, "2027-07-22"),                           // - do 22/7 in het midden: twee periodes
    [{ start: "2027-07-17", end: "2027-07-21", cost: 2 }, { start: "2027-07-23", end: "2027-07-25", cost: 1 }]);
  assert.deepEqual(toggleDay(y, { start: "2027-07-16", end: "2027-07-18", cost: 1 }, "2027-07-16"), []); // geen verlofdag meer
  assert.deepEqual(toggleDay(y, w, "2027-07-24"), [w]);                     // za: geen werkdag, niets verandert
  const back = decodePlan(encodePlan({ name: "x", year: 2027 }, [{ ...shorter, status: "gepland", adjusted: true }, { ...w, status: "gepland" }]));
  assert.deepEqual(back.map((x) => !!x.adjusted), [false, true]);
  assert.equal(length(shorter), 6);
});

test("voorstellen sorteren", async () => {
  const { sortRows } = await import("../plan.js");
  const a = { start: "2027-05-05", end: "2027-05-09", cost: 1 }, b = { start: "2027-07-16", end: "2027-07-25", cost: 1 };
  const c = { start: "2027-03-01", end: "2027-03-07", cost: 5 }, d = { start: "2027-11-01", end: "2027-11-07", cost: 5 };
  const rows = [b, a, d, c];
  assert.deepEqual(sortRows(rows, "rendement-af"), [b, a, c, d]);   // ×10, ×5, dan ×1,4 vroegste eerst
  assert.deepEqual(sortRows(rows, "rendement-op"), [c, d, a, b]);
  assert.deepEqual(sortRows(rows, "datum-op"), [c, a, b, d]);
  assert.deepEqual(sortRows(rows, "datum-af"), [d, b, a, c]);
  assert.equal(sortRows(rows, ""), rows);
  assert.deepEqual(rows, [b, a, d, c]);                              // de lijst van de strategie blijft ongemoeid
});

test("geblokkeerde dagen", async () => {
  const { blockedDays, buildYear, readProfile, toggleDay } = await import("../plan.js");
  const { errors, data } = readProfile({ jaar: "2027", vakantiedagen: "30" },
    [[2, "2027-07-14", "2027-07-14", "geblokkeerd", "deadline"], [3, "2027-07-21", null, "vrij", "21 juli"]]);
  assert.deepEqual(errors, []);
  const y = buildYear(data);
  assert.equal(y.blocked.get("2027-07-14"), "deadline");
  assert.ok(y.work.includes("2027-07-14"));                                 // geblokkeerd blijft een werkdag
  assert.ok(y.windows.every((w) => !blockedDays(y, w).length));             // geen enkel voorstel vraagt 14/7 aan
  const w = { start: "2027-07-15", end: "2027-07-18", cost: 2 };            // do 15 en vr 16/7
  const [grown] = toggleDay(y, w, "2027-07-14");                             // + wo 14/7
  assert.deepEqual(blockedDays(y, grown), ["2027-07-14"]);                   // daarop weigert de app de aanpassing
  assert.equal(readProfile({ jaar: "2027", vakantiedagen: "1" }, [[2, "2027-01-04", null, "ziek", ""]]).errors.length, 1);
});

test("samen vrij", async () => {
  const { buildYear, requestDays, together, togetherRatio } = await import("../plan.js");
  const base = { year: 2027, budget: 30, workdays: [0, 1, 2, 3, 4] };
  // A heeft Hemelvaart (do 6/5) en de brug (vr 7/5, opgelegd) vrij; B alleen Hemelvaart
  const a = buildYear({ ...base, days: [{ from: "2027-05-06", to: "2027-05-06", kind: "vrij", name: "Hemelvaart" }, { from: "2027-05-07", to: "2027-05-07", kind: "opgelegd", name: "brug" }] });
  const b = buildYear({ ...base, days: [{ from: "2027-05-06", to: "2027-05-06", kind: "vrij", name: "Hemelvaart" }, { from: "2027-01-08", to: "2027-01-08", kind: "geblokkeerd", name: "x" }] });
  const rows = together(a, b);
  // beste: do 6 t/m zo 9/5, alleen B vraagt vr 7/5 aan: 4 dagen samen vrij voor 1 verlofdag = ×8
  assert.deepEqual(rows[0], { start: "2027-05-06", end: "2027-05-09", cost: 1, costs: [0, 1] });
  assert.equal(togetherRatio(rows[0]), 8);
  for (const w of rows) assert.deepEqual(w.costs, [requestDays(a, w).length, requestDays(b, w).length]);
  assert.ok(rows.every((w) => w.costs[0] <= 5 && w.costs[1] <= 5));
  assert.ok(!rows.some((w) => w.start <= "2027-01-08" && "2027-01-08" <= w.end && w.costs[1] > 0 && requestDays(b, w).includes("2027-01-08")));
  assert.deepEqual(together(a, buildYear({ ...base, year: 2028, days: [] })), []);
});

test("plan als agenda (.ics)", async () => {
  const { buildYear, planIcs } = await import("../plan.js");
  const y = buildYear({ year: 2027, budget: 30, workdays: [0, 1, 2, 3, 4], days: [] });
  const plan = [{ start: "2027-07-17", end: "2027-07-27", cost: 7, status: "aangevraagd", adjusted: true }];
  const ics = planIcs(y, "Zoë, test", plan, "2026-12-18T12:34:56.000Z");
  assert.ok(ics.startsWith("BEGIN:VCALENDAR\r\n") && ics.endsWith("END:VCALENDAR\r\n"));
  assert.ok(ics.includes("DTSTART;VALUE=DATE:20270717\r\nDTEND;VALUE=DATE:20270728\r\n"));   // einde exclusief
  assert.ok(ics.includes("UID:20270717-20270727-Zo-test@verlofmania"));
  assert.ok(ics.includes("DTSTAMP:20261218T123456Z"));
  assert.ok(ics.includes("SUMMARY:Verlof Zoë\\, test (aangevraagd\\, aangepast)"));
  assert.ok(ics.split("\r\n").every((l) => l.length <= 75));
  const unfolded = ics.replace(/\r\n /g, "");
  assert.ok(unfolded.includes("DESCRIPTION:Aanvragen: ma 19/07 – vr 23/07\\, ma 26/07 – di 27/07\\n11 dagen vrij voor 7 verlofdagen"));
});

test("samen als modus: jaarplan, zelf plannen en aanpassen voor twee", async () => {
  const { buildYear, custom, pair, plan, requestDays, strategy, toggleDay } = await import("../plan.js");
  const base = { year: 2027, budget: 30, workdays: [0, 1, 2, 3, 4] };
  const a = buildYear({ ...base, days: [{ from: "2027-05-06", to: "2027-05-07", kind: "vrij", name: "Hemelvaart" }] });
  const b = buildYear({ ...base, workdays: [0, 1, 2, 3], days: [] }); // B werkt niet op vrijdag
  const j = pair(a, b);
  for (const w of j.windows.slice(0, 300)) assert.deepEqual(w.costs, [requestDays(a, w).length, requestDays(b, w).length]);
  const p4 = plan(j, 4);
  assert.ok(p4.length <= 4 && p4.reduce((s, w) => s + w.cost, 0) <= a.available + b.available);
  assert.deepEqual(strategy(j, "plan4"), p4);
  // zelf gekozen: ma 3 t/m do 6/5 (A is do 6 vrij), aangevuld tot het weekend ervoor en erna (vr 7 vrij voor allebei)
  const w = custom(j, "2027-05-03", "2027-05-06");
  assert.deepEqual(w, { start: "2027-05-01", end: "2027-05-09", cost: 7, costs: [3, 4] });
  assert.equal(custom(a, "2027-05-08", "2027-05-09"), null); // weekend: geen verlof nodig
  assert.deepEqual(custom(a, "2027-05-04", "2027-05-04"), { start: "2027-05-04", end: "2027-05-04", cost: 1 });
  // losse dagen: elk blok een periode; 5/5 en 10/5 raken elkaar via de vrije dagen ertussen
  const { picks } = await import("../plan.js");
  assert.deepEqual(picks(a, ["2027-05-10", "2027-05-03", "2027-05-04", "2027-05-08"]),
    [{ start: "2027-05-01", end: "2027-05-04", cost: 2 }, { start: "2027-05-06", end: "2027-05-10", cost: 1 }]);
  assert.deepEqual(picks(a, ["2027-05-05", "2027-05-10"]), [{ start: "2027-05-05", end: "2027-05-10", cost: 2 }]);
  assert.deepEqual(toggleDay(j, w, "2027-05-10"), [{ start: "2027-05-01", end: "2027-05-10", cost: 9, costs: [4, 5] }]);
});

test("gezamenlijk plan, bestemming en samenvoegen", async () => {
  const { decodeJoint, decodePlan, encodeJoint, encodePlan, jointFile, mergePlans } = await import("../plan.js");
  assert.equal(jointFile({ name: "Miguel", year: 2027 }, { name: "Annelies", year: 2027 }), "samen-Annelies-Miguel-2027.json");
  const plan = [{ start: "2027-05-01", end: "2027-05-09", status: { Miguel: "aangevraagd", Annelies: "gepland" }, dest: "ES", adjusted: true }];
  assert.deepEqual(decodeJoint(encodeJoint(["Miguel", "Annelies"], 2027, plan)), plan);
  assert.deepEqual(decodeJoint('{"periodes":[{"van":"2027-05-01","tot":"2027-05-02","status":{"x":"ziek"},"bestemming":"spanje"}]}'),
    [{ start: "2027-05-01", end: "2027-05-02", status: {} }]);
  assert.equal(decodeJoint("kapot"), null);
  const own = [{ start: "2027-07-01", end: "2027-07-04", cost: 2, status: "gepland", dest: "FR" }];
  assert.deepEqual(decodePlan(encodePlan({ name: "x", year: 2027 }, own)), own);
  // mijn nieuwe periode blijft, hun versie wint bij overlap
  const theirs = [{ start: "2027-07-02", end: "2027-07-05", cost: 2 }], mine = [own[0], { start: "2027-09-01", end: "2027-09-02", cost: 2 }];
  assert.deepEqual(mergePlans(mine, theirs), [theirs[0], mine[1]]);
});

test("overlappende periodes van twee plannen groeperen", async () => {
  const { overlapGroups } = await import("../plan.js");
  const mine = [{ start: "2027-05-01", end: "2027-05-09" }, { start: "2027-10-30", end: "2027-11-07" }, { start: "2027-03-01", end: "2027-03-07" }];
  const hers = [{ start: "2027-05-01", end: "2027-05-17" }, { start: "2027-10-30", end: "2027-11-15" }, { start: "2027-08-01", end: "2027-08-08" }];
  assert.deepEqual(overlapGroups(mine, hers).map((g) => [g.start, g.end, g.a.length, g.b.length]),
    [["2027-05-01", "2027-05-17", 1, 1], ["2027-10-30", "2027-11-15", 1, 1]]);
  // ketting: één lange periode van haar overlapt twee korte van mij
  const g = overlapGroups([{ start: "2027-07-01", end: "2027-07-04" }, { start: "2027-07-10", end: "2027-07-20" }], [{ start: "2027-07-03", end: "2027-07-12" }]);
  assert.deepEqual(g.map((x) => [x.start, x.end, x.a.length, x.b.length]), [["2027-07-01", "2027-07-20", 2, 1]]);
});

test("excel bewerken en terugschrijven", async () => {
  const wb = workbook({ name: "Miguel", budget: 38, rows: ugent });
  const { data } = await fromExcel(wb);
  const days = [...data.days.slice(1), { from: "2027-08-02", to: "2027-08-04", kind: "geblokkeerd", name: "Deadline" }];
  writeWorkbook(wb, { ...data, budget: 30, workdays: [0, 1, 3, 4], days });
  const back = await fromExcel(wb);
  assert.deepEqual(back.errors, []);
  assert.equal(back.data.name, "Miguel");
  assert.equal(back.data.budget, 30);
  assert.deepEqual(back.data.workdays, [0, 1, 3, 4]);
  assert.deepEqual(back.data.days, days); // de eerste rij is weg, de lege rij op het einde telt niet mee
});

test("afspraken uit de agenda: welke dagen", async () => {
  const { eventDays } = await import("../drive.js");
  const days = (start, end) => { const { from, to } = eventDays({ summary: "x", start, end }); return [from, to]; };
  assert.deepEqual(days({ date: "2027-02-23" }, { date: "2027-02-24" }), ["2027-02-23", "2027-02-23"]); // verjaardag
  assert.deepEqual(days({ date: "2027-02-23" }, { date: "2027-02-26" }), ["2027-02-23", "2027-02-25"]);
  assert.deepEqual(days({ dateTime: "2027-02-23T20:00:00+01:00" }, { dateTime: "2027-02-24T00:00:00+01:00" }), ["2027-02-23", "2027-02-23"]);
  assert.deepEqual(days({ dateTime: "2027-02-23T22:00:00+01:00" }, { dateTime: "2027-02-24T02:00:00+01:00" }), ["2027-02-23", "2027-02-24"]);
  assert.deepEqual(days({ dateTime: "2027-02-23T00:00:00+01:00" }, { dateTime: "2027-02-23T00:00:00+01:00" }), ["2027-02-23", "2027-02-23"]);
});
