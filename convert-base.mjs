import fs from "fs";
import * as XLSX from "xlsx";
const workbook=XLSX.readFile("base.xlsx");
const sheetName=workbook.SheetNames.find(n=>String(n).trim().toUpperCase()==="GERAL")||workbook.SheetNames[0];
const rows=XLSX.utils.sheet_to_json(workbook.Sheets[sheetName],{header:1,defval:null,raw:true});
const hi=rows.findIndex(r=>Array.isArray(r)&&r.some(c=>String(c??"").trim().toUpperCase()==="REGIONAL")&&r.some(c=>String(c??"").trim()==="Nome_unidade"));
if(hi<0) throw new Error("Cabeçalhos REGIONAL e Nome_unidade não encontrados.");
const headers=rows[hi].map(c=>String(c??"").trim());
const ri=headers.findIndex(h=>h.toUpperCase()==="REGIONAL");
const ui=headers.findIndex(h=>h==="Nome_unidade");
let currentRegional=""; const data=[];
for(let i=hi+1;i<rows.length;i++){
 const row=rows[i]||[];
 const rr=String(row[ri]??"").trim();
 if(rr&&rr.toUpperCase()!=="FONTE:") currentRegional=rr;
 const unit=String(row[ui]??"").trim();
 if(!unit) continue;
 const up=unit.toUpperCase();
 if(up==="TOTAL"||up.startsWith("REGIONAL ")||up.startsWith("FONTE:")) continue;
 const o={};
 headers.forEach((h,j)=>{if(h)o[h]=row[j]??0;});
 o.REGIONAL=currentRegional; o.Nome_unidade=unit; data.push(o);
}
const first=rows[0]||[];
const updated=first.find(v=>typeof v==="string"&&v.toLowerCase().includes("atualizado"))||"";
fs.writeFileSync("base.json",JSON.stringify({updated,rows:data}));
console.log(`base.json gerado com ${data.length} unidades.`);
