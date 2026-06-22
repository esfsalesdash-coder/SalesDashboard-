import * as XLSX from "xlsx";
import { readFileSync } from "fs";
import { resolve } from "path";

const filePath = resolve(process.cwd(), "../attached_assets/SALES_VS._TARGET_June_18,_2026_1781896937630.xlsx");
const buf = readFileSync(filePath);
const wb = XLSX.read(buf, { type: "buffer", raw: false });
console.log("Sheets:", wb.SheetNames.join(" | "));

const dumpName = wb.SheetNames.find((s: string) => /sales.*data.*dump/i.test(s));
console.log("Dump sheet:", dumpName);

if (dumpName) {
  const ws = wb.Sheets[dumpName]!;
  const rows = XLSX.utils.sheet_to_json<(string|number)[]>(ws, { header: 1, defval: "", raw: false });
  console.log("Total rows:", rows.length);
  for (let i = 0; i < Math.min(10, rows.length); i++) {
    const row = rows[i]!;
    if (row.some(c => c !== "")) console.log(`Row ${i}:`, JSON.stringify(row).slice(0, 400));
  }
}
