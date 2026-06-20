// eslint-disable-next-line @typescript-eslint/no-require-imports
const XLSX = require("xlsx") as typeof import("xlsx");

const wb = XLSX.readFile("./attached_assets/SALES_VS._TARGET_June_18,_2026_1781896937630.xlsx");
console.log("Sheets:", wb.SheetNames);

// Find supervisor summary sheet
const sheetName = wb.SheetNames.find((s: string) => s.toLowerCase().includes("supervisor")) ?? wb.SheetNames[1];
console.log("\nUsing sheet:", sheetName);

const ws = wb.Sheets[sheetName];
const rows: unknown[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" }) as unknown[][];

rows.slice(0, 80).forEach((row, i) => {
  const hasContent = (row as string[]).some(c => c !== "");
  if (hasContent) console.log(`Row ${i}:`, JSON.stringify(row).slice(0, 250));
});
