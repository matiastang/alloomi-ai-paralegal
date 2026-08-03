// Generates a synthetic sample contract .docx for the docx-preview spike.
// The contract text embeds every evidence string from issueSeed (DesignScreens.jsx)
// verbatim into the matching clause, so annotation marking can hit all 11 issues.
//
// The paragraph structure lives in src/contractDocument.js and is shared with
// the browser-side export builders (src/reviewPackage.js).
//
// Run:  node scripts/generate-sample-docx.mjs
import { Document, Packer, Paragraph, TextRun, AlignmentType } from "docx";
import { writeFileSync, mkdirSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { contractParagraphs, segmentText } from "../src/contractDocument.js";

const here = dirname(fileURLToPath(import.meta.url));
const outDir = resolve(here, "..", "public", "samples");
mkdirSync(outDir, { recursive: true });

// ---- style helpers (sizes are half-points) ----
const SERIF = "宋体";
const SANS = "黑体";

const renderers = {
  title: (text) =>
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240 },
      children: [new TextRun({ text, bold: true, size: 40, font: SANS })],
    }),

  lead: (text) =>
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 360 },
      children: [new TextRun({ text, size: 22, font: SERIF, color: "5F6D80" })],
    }),

  section: (text) =>
    new Paragraph({
      spacing: { before: 280, after: 120 },
      children: [new TextRun({ text, bold: true, size: 28, font: SANS })],
    }),

  clause: (segments) =>
    new Paragraph({
      spacing: { after: 120 },
      indent: { firstLine: 480 }, // ~2 char indent, typical for CN contracts
      children: segments.map(
        (segment) =>
          new TextRun({ text: segmentText(segment), size: 24, font: SERIF }),
      ),
    }),
};

const children = contractParagraphs.map((paragraph) =>
  paragraph.type === "clause"
    ? renderers.clause(paragraph.segments)
    : renderers[paragraph.type](paragraph.text),
);

const doc = new Document({
  creator: "Alloomi spike",
  title: "软件即服务采购与使用协议",
  styles: {
    default: {
      document: { run: { font: SERIF, size: 24 } },
    },
  },
  sections: [{ properties: {}, children }],
});

const buffer = await Packer.toBuffer(doc);
const outPath = resolve(outDir, "saas-contract.docx");
writeFileSync(outPath, buffer);
console.log(`✓ wrote ${outPath} (${buffer.length} bytes)`);
console.log(`  evidence clauses embedded: 11 (ISS-001 ~ ISS-011)`);
