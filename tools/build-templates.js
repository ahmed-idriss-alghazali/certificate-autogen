// Builds the four Word certificate templates in ../templates from code.
//
//   cd tools && npm install && npm run build
//
// The templates are plain .docx files; you can also edit them directly in
// Word. Keep the [Placeholder] tags intact - Module1.bas replaces them.
"use strict";

const fs = require("fs");
const path = require("path");
const {
  AlignmentType,
  BorderStyle,
  Document,
  Header,
  HeightRule,
  HorizontalPositionRelativeFrom,
  ImageRun,
  Packer,
  PageOrientation,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  VerticalPositionRelativeFrom,
  WidthType,
} = require("docx");
const { strFromU8, strToU8, unzipSync, zipSync } = require("fflate");

const ROOT = path.resolve(__dirname, "..");
const OUT_DIR = path.join(ROOT, "templates");
const BACKGROUND = path.join(ROOT, "assets", "certificate-background.png");

const ORG_NAME = "ACME TRAINING CENTER";
// "Forest & Silver" palette
const FOREST = "14532D"; // titles, names
const SAGE = "5B7F64"; // deep sage for small accent text (sage #84A98C is too light for text)
const SILVER = "9CA3AF"; // rules under names and signatures
const GRAY = "5F636E";

// A4 landscape, in twips (1/20 pt)
const PAGE_W = 16838;
const PAGE_H = 11906;
const MARGIN_X = 1600;
const TEXT_W = PAGE_W - 2 * MARGIN_X;

const TYPES = [
  { file: "COP_TEMPLATE.docx", title: "Certificate of Participation", sub: "OF PARTICIPATION", lead: "in recognition of active participation in" },
  { file: "COC_TEMPLATE.docx", title: "Certificate of Completion", sub: "OF COMPLETION", lead: "for successfully completing the program" },
  { file: "COT_TEMPLATE.docx", title: "Certificate of Training", sub: "OF TRAINING", lead: "for successfully attending the training course" },
  { file: "COE_TEMPLATE.docx", title: "Certificate of Excellence", sub: "OF EXCELLENCE", lead: "in recognition of outstanding performance in" },
];

const NO_BORDER = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const NO_BORDERS = { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER };

function line(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: opts.after ?? 0 },
    indent: opts.indent ? { left: opts.indent, right: opts.indent } : undefined,
    border: opts.border,
    children: [
      new TextRun({
        text,
        font: opts.font ?? "Segoe UI",
        size: opts.size ?? 24, // half-points
        color: opts.color ?? GRAY,
        bold: opts.bold ?? false,
        italics: opts.italics ?? false,
        characterSpacing: opts.spacing,
      }),
    ],
  });
}

const silverRule = (side) => ({ [side]: { style: BorderStyle.SINGLE, size: 6, color: SILVER, space: 2 } });

function signatureCell(value, label) {
  return new TableCell({
    width: { size: Math.floor(TEXT_W / 3), type: WidthType.DXA },
    borders: NO_BORDERS,
    verticalAlign: VerticalAlign.BOTTOM,
    children: [
      line(value, { font: "Georgia", size: 30, color: FOREST, italics: true, after: 40 }),
      line(label, { font: "Segoe UI Semibold", size: 17, color: GRAY, spacing: 20, indent: 600, border: silverRule("top"), after: 120 }),
    ],
  });
}

function qrCell() {
  return new TableCell({
    width: { size: TEXT_W - 2 * Math.floor(TEXT_W / 3), type: WidthType.DXA },
    borders: NO_BORDERS,
    verticalAlign: VerticalAlign.BOTTOM,
    children: [
      // The macro finds this tag, deletes it and inserts the QR image here.
      line("[QRCode]", { size: 16, after: 20 }),
      line("ID: [CertificateID]", { font: "Segoe UI Semibold", size: 17, color: FOREST }),
      line("Scan to verify", { size: 15, after: 120 }),
    ],
  });
}

function buildDocument(type, background) {
  const header = new Header({
    children: [
      new Paragraph({
        children: [
          new ImageRun({
            type: "png",
            data: background,
            // pixels at 96 dpi -> full A4 landscape page
            transformation: { width: Math.round((PAGE_W / 20) * (96 / 72)), height: Math.round((PAGE_H / 20) * (96 / 72)) },
            altText: { title: "Background", description: "Certificate border artwork", name: "CertificateBackground" },
            floating: {
              horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: 0 },
              verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: 0 },
              behindDocument: true,
              allowOverlap: true,
              lockAnchor: true,
            },
          }),
        ],
      }),
    ],
  });

  const footerTable = new Table({
    width: { size: TEXT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(TEXT_W / 3), Math.floor(TEXT_W / 3), TEXT_W - 2 * Math.floor(TEXT_W / 3)],
    layout: TableLayoutType.FIXED,
    alignment: AlignmentType.CENTER,
    borders: { ...NO_BORDERS, insideHorizontal: NO_BORDER, insideVertical: NO_BORDER },
    rows: [
      new TableRow({
        height: { value: 2240, rule: HeightRule.ATLEAST },
        children: [signatureCell("[Trainer]", "TRAINER"), signatureCell("[CompletionDate]", "DATE OF COMPLETION"), qrCell()],
      }),
    ],
  });

  return new Document({
    creator: "Certificate AutoGen",
    lastModifiedBy: "Certificate AutoGen",
    title: type.title,
    subject: "Certificate template",
    description: "Template for Module1.bas - keep the [Placeholder] tags.",
    styles: {
      default: { document: { run: { font: "Segoe UI" } } },
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: PAGE_H, height: PAGE_W, orientation: PageOrientation.LANDSCAPE },
            margin: { top: 1450, bottom: 700, left: MARGIN_X, right: MARGIN_X, header: 400, footer: 400 },
          },
        },
        headers: { default: header },
        children: [
          line(ORG_NAME, { font: "Segoe UI Semibold", size: 20, color: SAGE, spacing: 60, after: 200 }),
          line("CERTIFICATE", { font: "Georgia", size: 88, color: FOREST, bold: true, spacing: 120 }),
          line(type.sub, { font: "Georgia", size: 30, color: SAGE, spacing: 80, after: 420 }),
          line("This certificate is proudly presented to", { italics: true, after: 80 }),
          line("[EmployeeName]", {
            font: "Georgia",
            size: 64,
            color: FOREST,
            italics: true,
            indent: 3400,
            border: silverRule("bottom"),
            after: 40,
          }),
          line("Employee ID: [EmployeeID]", { size: 19, spacing: 20, after: 240 }),
          line(type.lead, { after: 80 }),
          line("[ProgramName]", { font: "Georgia", size: 38, color: FOREST, bold: true, after: 420 }),
          footerTable,
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "", size: 2 })] }),
        ],
      },
    ],
  });
}

// The docx package ships Word's stock theme and heading/hyperlink styles
// (blues, orange and gold). Swap them for the palette above so every colour
// in the package matches the certificate design.
const THEME_COLORS = {
  dk2: "3F4A44",
  lt2: "E8EBE6",
  accent1: "2D6A4F",
  accent2: "84A98C",
  accent3: "52796F",
  accent4: "9CA3AF",
  accent5: "5B7F64",
  accent6: "6B7280",
  hlink: "2D6A4F",
  folHlink: "52796F",
};
const STYLE_COLOR = "2D6A4F"; // headings / hyperlink style in styles.xml

function recolorPackage(buffer) {
  const files = unzipSync(new Uint8Array(buffer));
  const theme = "word/theme/theme1.xml";
  const styles = "word/styles.xml";
  if (files[theme]) {
    let xml = strFromU8(files[theme]);
    for (const [slot, hex] of Object.entries(THEME_COLORS)) {
      xml = xml.replace(new RegExp(`(<a:${slot}>\\s*<a:srgbClr val=")[0-9A-Fa-f]{6}`), `$1${hex}`);
    }
    files[theme] = strToU8(xml);
  }
  if (files[styles]) {
    const xml = strFromU8(files[styles]).replace(/(<w:color w:val=")[0-9A-Fa-f]{6}/g, `$1${STYLE_COLOR}`);
    files[styles] = strToU8(xml);
  }
  return Buffer.from(zipSync(files, { level: 6 }));
}

async function main() {
  const background = fs.readFileSync(BACKGROUND);
  fs.mkdirSync(OUT_DIR, { recursive: true });
  for (const type of TYPES) {
    const buffer = recolorPackage(await Packer.toBuffer(buildDocument(type, background)));
    const out = path.join(OUT_DIR, type.file);
    fs.writeFileSync(out, buffer);
    console.log("wrote", path.relative(ROOT, out));
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
