// Build a Word document of the weekly TruTime screenshots and bundle it with
// the Excel sheet into a per-month deliverables folder.
//   Run with:  npm run report:doc
//
// Uses the screenshots in screenshots/ and the workbook in output/ produced by
// `npm run capture`. No browser needed.

const fs = require('fs');
const path = require('path');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  HeadingLevel,
  AlignmentType,
} = require('docx');

const ROOT = path.resolve(__dirname, '..');
const SHOTS_DIR = path.join(ROOT, 'screenshots');
const OUTPUT_DIR = path.join(ROOT, 'output');
// The project lives directly on the Desktop, so its parent is the Desktop.
const DESKTOP_DIR = path.dirname(ROOT);

/** Read width/height (px) straight from a PNG's IHDR header. */
function pngSize(buffer) {
  return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) };
}

function main() {
  // Find the weekly screenshots, e.g. "May_2026_Week-1_Mon-2026-05-04.png".
  const allWeekFiles = fs
    .readdirSync(SHOTS_DIR)
    .filter((f) => /_Week-\d+_Mon-.*\.png$/i.test(f));

  if (allWeekFiles.length === 0) {
    console.error('No weekly screenshots found in screenshots/. Run `npm run capture` first.');
    process.exit(1);
  }

  // Pick the month from the MOST RECENTLY captured screenshot, so leftover
  // screenshots from an earlier month don't get picked instead.
  const newest = allWeekFiles
    .map((f) => ({ f, m: fs.statSync(path.join(SHOTS_DIR, f)).mtimeMs }))
    .sort((a, b) => b.m - a.m)[0].f;
  const prefix = newest.split('_Week-')[0]; // e.g. "May_2026"
  const monthLabel = prefix.replace(/_/g, ' ');

  // Only this month's weekly screenshots, in week order.
  const weekFiles = allWeekFiles.filter((f) => f.startsWith(`${prefix}_Week-`)).sort();

  // Locate the matching Excel workbook.
  const xlsxName = `TruTime_${prefix}.xlsx`;
  const xlsxSrc = path.join(OUTPUT_DIR, xlsxName);
  const hasXlsx = fs.existsSync(xlsxSrc);

  // Save the deliverables directly onto the Desktop.
  const destDir = DESKTOP_DIR;

  // Build the document children.
  const children = [
    new Paragraph({
      text: `TruTime TopUp Report — ${monthLabel}`,
      heading: HeadingLevel.HEADING_1,
      alignment: AlignmentType.CENTER,
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({
          text: `Generated ${new Date().toLocaleString()} • ${weekFiles.length} weeks`,
          italics: true,
          color: '666666',
        }),
      ],
    }),
    new Paragraph({ text: '' }),
  ];

  const MAX_WIDTH = 620; // px, fits an A4/Letter page with margins
  weekFiles.forEach((file, idx) => {
    const data = fs.readFileSync(path.join(SHOTS_DIR, file));
    const { width, height } = pngSize(data);
    const scale = Math.min(1, MAX_WIDTH / width);

    children.push(
      new Paragraph({
        text: `Week ${idx + 1}`,
        heading: HeadingLevel.HEADING_2,
      }),
      new Paragraph({
        children: [new TextRun({ text: file, size: 16, color: '888888' })],
      }),
      new Paragraph({
        children: [
          new ImageRun({
            type: 'png',
            data,
            transformation: { width: Math.round(width * scale), height: Math.round(height * scale) },
          }),
        ],
      }),
      new Paragraph({ text: '' })
    );
  });

  const doc = new Document({ sections: [{ children }] });

  const docName = `TruTime_${prefix}.docx`;
  const outputDocPath = path.join(OUTPUT_DIR, docName); // keep a copy alongside the Excel
  const docPath = path.join(destDir, docName);

  return Packer.toBuffer(doc).then((buffer) => {
    // Write the screenshots doc into output/ (next to the workbook)...
    fs.writeFileSync(outputDocPath, buffer);
    console.log(`Word document written: ${outputDocPath}`);
    // ...and also save it to the Desktop deliverables.
    fs.writeFileSync(docPath, buffer);
    console.log(`Word document written: ${docPath}`);

    if (hasXlsx) {
      const xlsxDest = path.join(destDir, xlsxName);
      fs.copyFileSync(xlsxSrc, xlsxDest);
      console.log(`Excel copied:          ${xlsxDest}`);
    } else {
      console.log(`(!) Excel ${xlsxName} not found in output/ — skipped.`);
    }

    console.log(`\nIn output/: ${OUTPUT_DIR}`);
    console.log(`  • ${docName}`);
    if (hasXlsx) console.log(`  • ${xlsxName}`);
    console.log(`\nSaved to Desktop: ${destDir}`);
    console.log(`  • ${docName}`);
    if (hasXlsx) console.log(`  • ${xlsxName}`);
  });
}

// Run directly (`npm run report:doc`); also exported so `capture.js` can build
// the Word doc at the end of a capture run.
if (require.main === module) {
  main();
}

module.exports = { main };
