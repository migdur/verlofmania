import assert from "node:assert/strict";
import test from "node:test";
import ExcelJS from "exceljs";
import { buildYear, bridges, easter, key, length, parseDate, plan, readProfile, readWorkbook } from "../plan.js";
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

test("planbestand: heen en terug, en hetzelfde formaat als de desktop", async () => {
  const { decodePlan, encodePlan, planFile, slug } = await import("../plan.js");
  const data = { name: "Zoë De Smet", year: 2027 };
  assert.equal(slug(data.name), "Zo-De-Smet");
  assert.equal(planFile({ name: "", year: 2027 }), "plan-profiel-2027.json");
  const plan = [{ start: "2027-07-16", end: "2027-07-25", cost: 1, status: "aangevraagd" }, { start: "2027-05-05", end: "2027-05-09", cost: 1 }];
  const back = decodePlan(encodePlan(data, plan));
  assert.deepEqual(back, [{ start: "2027-05-05", end: "2027-05-09", cost: 1, status: "gepland" }, plan[0]]);
  assert.equal(decodePlan("geen json"), null);
  assert.deepEqual(decodePlan('{"periodes":[{"van":"2027-13","tot":"x","verlofdagen":1}]}'), []);
  // dezelfde tekst staat in de Python-test (verlofplan.decode_plan)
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
  const { adjust, buildYear, decodePlan, encodePlan, length, requestDays } = await import("../plan.js");
  const y = buildYear({ year: 2027, budget: 38, workdays: [0, 1, 2, 3, 4], days: [{ from: "2027-07-21", to: "2027-07-21", kind: "vrij", name: "21 juli" }] });
  const w = { start: "2027-07-17", end: "2027-07-25", cost: 4 };          // ma 19 - vr 23/7 zonder 21/7
  assert.deepEqual(adjust(y, w, "end", 1), { start: "2027-07-17", end: "2027-07-26", cost: 5 });   // + ma 26/7, geen weekend erna
  assert.deepEqual(adjust(y, w, "start", 1), { start: "2027-07-16", end: "2027-07-25", cost: 5 }); // + vr 16/7 (do 15/7 is een werkdag)
  const shorter = adjust(y, w, "start", -1);                                // - ma 19/7: begint op di 20/7
  assert.deepEqual(shorter, { start: "2027-07-20", end: "2027-07-25", cost: 3 });
  assert.equal(requestDays(y, shorter).length, shorter.cost);
  assert.equal(adjust(y, { start: "2027-07-16", end: "2027-07-18", cost: 1 }, "end", -1), null); // minstens 1 dag
  assert.equal(adjust(y, { start: "2027-01-01", end: "2027-01-04", cost: 1 }, "start", 1), null); // niet voor 1/1
  const back = decodePlan(encodePlan({ name: "x", year: 2027 }, [{ ...shorter, status: "gepland", adjusted: true }, { ...w, status: "gepland" }]));
  assert.deepEqual(back.map((x) => !!x.adjusted), [false, true]);
  assert.equal(length(shorter), 6);
});
