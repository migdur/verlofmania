// Maakt het lege sjabloon (sjabloon-2027.xlsx, downloadbaar in de app) en het ingevulde UGent-profiel (profielen/, niet in git).
// node scripts/make-excel.mjs
import { mkdirSync } from "node:fs";
import ExcelJS from "exceljs";
import { legalHolidays, weekday } from "../plan.js";

const YEAR = 2027;
const INPUT = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF4C2" } };
const HEAD = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F5FBF" } };
const WEEKEND = ["zaterdag", "zondag"];

function header(ws) {
  ws.getRow(1).eachCell((c) => { c.font = { bold: true, color: { argb: "FFFFFFFF" } }; c.fill = HEAD; });
  ws.views = [{ state: "frozen", ySplit: 1 }];
}

export function workbook({ name = "", budget = null, rows }) {
  const wb = new ExcelJS.Workbook();
  const profiel = wb.addWorksheet("Profiel");
  profiel.columns = [{ width: 16 }, { width: 20 }, { width: 90 }];
  profiel.addRows([
    ["Veld", "Waarde", "Uitleg"],
    ["Naam", name, "Hoe je profiel heet in de app."],
    ["Jaar", YEAR, "Het jaar waarover dit bestand gaat."],
    ["Vakantiedagen", budget, "Je volledige recht voor het jaar, opgelegde vakantiedagen inbegrepen (staat op je loonbrief of personeelsportaal)."],
    ["Werkdagen", "ma di wo do vr", "De dagen dat je normaal werkt. Deeltijds? Laat je vaste vrije dag weg, bv. 'ma di do vr'."],
  ]);
  header(profiel);
  for (let r = 2; r <= 5; r++) profiel.getCell(r, 2).fill = INPUT;

  const dagen = wb.addWorksheet("Dagen");
  dagen.columns = [{ header: "Van", width: 14 }, { header: "Tot (optioneel)", width: 16 }, { header: "Soort", width: 12 }, { header: "Omschrijving", width: 60 }];
  header(dagen);
  for (const [from, to, kind, desc] of rows) {
    const date = (s) => (s ? new Date(s + "T00:00:00Z") : null);
    dagen.addRow([date(from), date(to), kind, desc]);
  }
  dagen.getColumn(1).numFmt = dagen.getColumn(2).numFmt = "dd/mm/yyyy";
  dagen.dataValidations.add("C2:C300", {
    type: "list", allowBlank: true, formulae: ['"vrij,opgelegd,geblokkeerd"'], showErrorMessage: true,
    errorTitle: "Soort", error: "Kies 'vrij', 'opgelegd' of 'geblokkeerd'.",
  });

  const uitleg = wb.addWorksheet("Uitleg");
  uitleg.columns = [{ width: 120 }];
  uitleg.addRows([
    ["Zo vul je dit bestand in"], [""],
    ["1. Tabblad Profiel: vul de gele cellen in (naam, jaar, aantal vakantiedagen en je werkdagen)."],
    ["2. Tabblad Dagen: één regel per dag of periode waarop je niet moet werken."],
    ["   Van / Tot: de datum, of bij een periode de eerste en laatste dag (bv. 19/07/2027 tot 23/07/2027). Tot mag leeg."],
    ["   Soort 'vrij': je bent vrij en het kost geen vakantiedag (feestdag, vervangdag, dag die je werkgever geeft)."],
    ["   Soort 'opgelegd': je werkgever legt een vakantiedag op (collectieve sluiting). Je bent vrij, maar hij gaat van je vakantiedagen af."],
    ["   Soort 'geblokkeerd': een werkdag waarop je geen verlof kan of wil nemen (deadline, examens, collega met verlof). Voorstellen vermijden die dag."],
    ["   De wettelijke feestdagen staan er al in. Vult je werkgever een feestdag in het weekend aan met een vervangdag? Voeg die toe als 'vrij'."],
    ["   Weekends en je vaste vrije dagen moet je niet invullen."],
    ["3. Bewaar het bestand, bv. in een gedeelde map van Google Drive."],
    ["4. In de app: menu ⋯ > 'Nieuw profiel uit Excel' (de eerste keer) of 'Excel opnieuw inladen' (na een wijziging)."],
  ]);
  uitleg.getCell("A1").font = { bold: true, size: 14 };
  return wb;
}

const legal = (year, note = true) => legalHolidays(year).map(([d, n]) => {
  const w = weekday(d);
  return [d, null, "vrij", note && w >= 5 ? `${n} (valt op ${WEEKEND[w - 5]}: vervangdag apart toevoegen)` : n];
});

// UGent, personeelspagina "Vakantie- en feestdagen 2027"
export const ugent = [
  ...legal(YEAR, false), // UGent compenseert ze met de rij van 27/12
  ["2027-07-11", null, "vrij", "Feest van de Vlaamse Gemeenschap (decretaal)"],
  ["2027-03-19", null, "vrij", "Dies Natalis (dienstvrijstelling)"],
  ["2027-05-07", null, "opgelegd", "Brugdag"],
  ["2027-07-19", "2027-07-20", "opgelegd", "Gentse Feesten"],
  ["2027-07-22", "2027-07-23", "opgelegd", "Gentse Feesten"],
  ["2027-11-02", null, "vrij", "Allerzielen (reglementair)"],
  ["2027-12-26", null, "vrij", "Tweede Kerstdag (reglementair)"],
  ["2027-12-27", "2027-12-31", "vrij", "Compensatieverlof voor feestdagen in het weekend"],
].sort((a, b) => (a[0] < b[0] ? -1 : 1));

if (import.meta.url === `file://${process.argv[1]}`) {
  await workbook({ rows: legal(YEAR) }).xlsx.writeFile(`sjabloon-${YEAR}.xlsx`);
  mkdirSync("profielen", { recursive: true });
  await workbook({ name: "Miguel", budget: 38, rows: ugent }).xlsx.writeFile(`profielen/Miguel-${YEAR}.xlsx`);
  console.log(`sjabloon-${YEAR}.xlsx en profielen/Miguel-${YEAR}.xlsx gemaakt`);
}
