// CLI entry point — batch-generates renewal/rent-modification notices from an Excel data sheet.
// Usage: node generate.js data.xlsx [outputDir]
const path = require("path");
const { generateNotices } = require("./lib");

async function main() {
  const [, , dataFile, outDirArg] = process.argv;
  if (!dataFile) {
    console.error("Usage: node generate.js data.xlsx [outputDir]");
    process.exit(1);
  }
  const outDir = outDirArg || path.join(__dirname, "output");
  const { count, warnings } = await generateNotices(dataFile, outDir);
  warnings.forEach((w) => console.warn("Warning:", w));
  console.log(`Generated ${count} notice(s) in ${outDir}`);
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
