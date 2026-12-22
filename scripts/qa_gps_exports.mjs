import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const projectRoot = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const exportDir = path.join(projectRoot, "exports");
const previewDir = path.join(projectRoot, "qa_previews");
await fs.mkdir(previewDir, { recursive: true });
const reportMonth = process.argv[2] || "2026-09";
const [year, month] = reportMonth.split("-").map(Number);
if (!year || !month || month < 1 || month > 12) {
  throw new Error("Usage: node scripts/qa_gps_exports.mjs YYYY-MM");
}
const label = new Date(Date.UTC(year, month - 1, 1))
  .toLocaleString("en-US", { month: "short", timeZone: "UTC" });
const suffix = `${label}'${String(year).slice(-2)}.xlsx`;
const files = [
  `Outlet Visit in ${suffix}`,
  `Product Display in ${suffix}`,
  `Combined Tracking Summary in ${suffix}`,
  `All Banner Tracking in ${suffix}`,
  `Report GP in ${suffix}`,
];

for (const filename of files) {
  const input = await FileBlob.load(path.join(exportDir, filename));
  const workbook = await SpreadsheetFile.importXlsx(input);
  const sheets = await workbook.inspect({
    kind: "sheet",
    include: "id,name",
    maxChars: 3000,
  });
  const errors = await workbook.inspect({
    kind: "match",
    searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    options: { useRegex: true, maxResults: 100 },
    maxChars: 4000,
  });
  console.log(JSON.stringify({ filename, sheets: sheets.ndjson, errors: errors.ndjson }));

  for (const sheet of workbook.worksheets.items) {
    const used = sheet.getUsedRange(true);
    if (!used) continue;
    const rowCount = Math.min(30, used.rowCount);
    const columnCount = Math.min(30, used.columnCount);
    const previewRange = sheet.getRangeByIndexes(0, 0, rowCount, columnCount);
    const preview = await workbook.render({
      sheetName: sheet.name,
      range: previewRange.address,
      scale: 1,
      format: "png",
    });
    const safeName = `${filename}__${sheet.name}`.replace(/[^a-z0-9._-]+/gi, "_");
    await fs.writeFile(
      path.join(previewDir, `${safeName}.png`),
      new Uint8Array(await preview.arrayBuffer()),
    );
  }

  if (filename.startsWith("Product Display in ")) {
    const detail = workbook.worksheets.getItem("Detail");
    const used = detail.getUsedRange(true);
    console.log(JSON.stringify({
      productDisplayUsedRange: used?.address || null,
    }));
  }
}
