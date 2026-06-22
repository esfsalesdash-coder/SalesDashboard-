import * as XLSX from "xlsx";
import { readFileSync } from "fs";
import { resolve } from "path";

const filePath = resolve(process.cwd(), "../attached_assets/SALES_VS._TARGET_June_18,_2026_1781896937630.xlsx");
const buf = readFileSync(filePath);
const wb = XLSX.read(buf, { type: "buffer", raw: false });

const dumpName = wb.SheetNames.find((s: string) => /sales.*data.*dump/i.test(s))!;
const ws = wb.Sheets[dumpName]!;
const rows = XLSX.utils.sheet_to_json<(string|number)[]>(ws, { header: 1, defval: "", raw: false });

// Find header row
let headerIdx = -1;
let colSv = 2, colAe = 3;
for (let i = 0; i < 10; i++) {
  const r = rows[i]!;
  if (r.some(c => /^sales\s*person$/i.test(String(c).trim()))) {
    headerIdx = i;
    r.forEach((cell, idx) => {
      const h = String(cell).toLowerCase().trim();
      if (h === "supervisor") colSv = idx;
      if (h === "sales person") colAe = idx;
    });
    break;
  }
}
console.log("Header row:", headerIdx, " | colSv:", colSv, " | colAe:", colAe);
console.log("Header:", JSON.stringify(rows[headerIdx]!).slice(0, 500));

// Collect unique supervisors and AE→supervisor mapping
const svSet = new Map<string, Set<string>>(); // supervisor → set of AEs
let empty = 0, total = 0;
let consecEmpty = 0;
for (let i = headerIdx + 1; i < rows.length; i++) {
  const r = rows[i]!;
  const ae = String(r[colAe] ?? "").trim();
  const sv = String(r[colSv] ?? "").trim();
  if (!ae && !sv) { consecEmpty++; if (consecEmpty >= 30) break; continue; }
  consecEmpty = 0;
  if (!ae) continue;
  total++;
  if (!sv) { empty++; continue; }
  const aeClean = ae.replace(/^\d+\s+/, "");
  if (!svSet.has(sv)) svSet.set(sv, new Set());
  svSet.get(sv)!.add(aeClean);
}
console.log(`\nTotal data rows: ${total}, rows with empty supervisor: ${empty}`);
console.log("\nUnique supervisors in col", colSv, ":");
for (const [sv, aes] of svSet) {
  console.log(` "${sv}" → ${aes.size} AEs: ${[...aes].slice(0,5).join(", ")}${aes.size > 5 ? "..." : ""}`);
}
