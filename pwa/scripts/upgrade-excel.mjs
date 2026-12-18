// Zet de keuzelijst van 'Soort' in een bestaande profiel-Excel op vrij/opgelegd/geblokkeerd (de gegevens blijven ongemoeid).
// node scripts/upgrade-excel.mjs <bestand.xlsx> [...]
import ExcelJS from "exceljs";

const LIST = {
  type: "list", allowBlank: true, formulae: ['"vrij,opgelegd,geblokkeerd"'], showErrorMessage: true,
  errorTitle: "Soort", error: "Kies 'vrij', 'opgelegd' of 'geblokkeerd'.",
};

for (const file of process.argv.slice(2)) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const dagen = wb.worksheets.find((s) => s.name.trim().toLowerCase() === "dagen");
  if (!dagen) {
    console.error(`${file}: geen tabblad Dagen, overgeslagen`);
    process.exitCode = 1;
    continue;
  }
  const model = dagen.dataValidations.model;
  for (const range of Object.keys(model)) if (JSON.stringify(model[range].formulae || []).includes("vrij")) delete model[range];
  dagen.dataValidations.add("C2:C300", LIST);
  await wb.xlsx.writeFile(file);
  console.log(`${file}: keuzelijst bijgewerkt`);
}
