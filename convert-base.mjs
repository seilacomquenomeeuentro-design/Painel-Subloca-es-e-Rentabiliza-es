import fs from "fs";
import * as XLSX from "xlsx";

const workbook = XLSX.readFile("base.xlsx", {cellDates:false});
const sheetName =
  workbook.SheetNames.find(n => String(n).trim().toUpperCase() === "GERAL") ||
  workbook.SheetNames[0];

if (!sheetName) throw new Error("A planilha não possui abas.");

const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
  header: 1, defval: null, raw: true
});

const headerIndex = rows.findIndex(r =>
  Array.isArray(r) &&
  r.some(c => String(c ?? "").trim().toUpperCase() === "REGIONAL") &&
  r.some(c => String(c ?? "").trim() === "Nome_unidade")
);
if (headerIndex < 0) throw new Error("Cabeçalhos REGIONAL e Nome_unidade não encontrados.");

const headers = rows[headerIndex].map(c => String(c ?? "").trim());
const regIdx = headers.findIndex(h => h.toUpperCase() === "REGIONAL");
const unitIdx = headers.findIndex(h => h === "Nome_unidade");

let currentRegional = "";
const data = [];

for (let i = headerIndex + 1; i < rows.length; i++) {
  const row = rows[i] || [];
  const rawReg = String(row[regIdx] ?? "").trim();
  if (rawReg && rawReg.toUpperCase() !== "FONTE:") currentRegional = rawReg;

  const unit = String(row[unitIdx] ?? "").trim();
  if (!unit) continue;
  const up = unit.toUpperCase();
  if (up === "TOTAL" || up.startsWith("REGIONAL ") || up.startsWith("FONTE:")) continue;
  if (!currentRegional) continue;

  const obj = {};
  headers.forEach((h, j) => { if (h) obj[h] = row[j] ?? 0; });
  obj.REGIONAL = currentRegional;
  obj.Nome_unidade = unit;
  data.push(obj);
}

if (!data.length) throw new Error("Nenhuma unidade válida encontrada na aba GERAL.");

const firstRow = rows[0] || [];
const updated = firstRow.find(v => typeof v === "string" && v.toLowerCase().includes("atualizado")) || "";

fs.writeFileSync("base.json", JSON.stringify({updated, rows:data}));
console.log(`base.json gerado com ${data.length} unidades.`);
