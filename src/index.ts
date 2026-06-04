import fs from "fs";
import { PDFDocument } from "pdf-lib";

async function main(): Promise<void> {
  const args = process.argv.slice(2);

  if (args.length < 3) {
    console.error("Usage: npm start -- <input1.pdf> <input2.pdf> ... <output.pdf>");
    process.exit(1);
  }

  const outputPath = args[args.length - 1];
  const inputPaths = args.slice(0, -1);

  for (const inputPath of inputPaths) {
    if (!fs.existsSync(inputPath)) {
      console.error(`Input file not found: ${inputPath}`);
      process.exit(1);
    }
  }

  const mergedPdf = await PDFDocument.create();

  for (const inputPath of inputPaths) {
    const fileBytes = fs.readFileSync(inputPath);
    const pdf = await PDFDocument.load(fileBytes);
    const copiedPages = await mergedPdf.copyPages(pdf, pdf.getPageIndices());
    copiedPages.forEach((page) => mergedPdf.addPage(page));
  }

  const mergedBytes = await mergedPdf.save();
  fs.writeFileSync(outputPath, mergedBytes);

  console.log(`Merged ${inputPaths.length} PDFs into ${outputPath}`);
}

main().catch((error) => {
  console.error("Merge failed:", error);
  process.exit(1);
});
