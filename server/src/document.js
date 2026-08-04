import {
  AlignmentType, BorderStyle, Document, HeadingLevel, Packer, Paragraph,
  Table, TableCell, TableRow, TextRun, WidthType, ShadingType
} from "docx";
import { resolveWording } from "./wording.js";

const money = (value) => value === null || value === undefined || value === ""
  ? "N/A"
  : new Intl.NumberFormat("en-US", { style: "currency", currency: "USD" }).format(Number(value));

const labelCell = (text) => new TableCell({
  shading: { fill: "E7E6E6", type: ShadingType.CLEAR },
  children: [new Paragraph({ children: [new TextRun({ text, bold: true })] })]
});
const valueCell = (text) => new TableCell({ children: [new Paragraph(String(text || ""))] });

export async function createBudgetWorksheet(bid) {
  const wording = resolveWording(bid.wordingCodes);
  const pricingRows = [
    ["Base Bid / First Rental Period", money(bid.baseBid)],
    [`Per ${bid.rentalPeriodDays || 30} Day Month Thereafter`, money(bid.monthlyRental)],
    ["P.D.A. / Per Day Thereafter", money(bid.pda)],
    ...bid.alternates.map((a, i) => [`Alternate ${i + 1}: ${a.description}`, money(a.amount)])
  ];

  const doc = new Document({
    styles: {
      default: { document: { run: { font: "Arial", size: 20 } } }
    },
    sections: [{
      properties: {},
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: "NOR-CAL SCAFFOLDING, INC.", bold: true, size: 30 })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: "BUDGET WORKSHEET", bold: true, size: 26 })]
        }),
        new Paragraph(""),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            ["BID #", bid.bidNumber], ["DATE", bid.date], ["ESTIMATOR", bid.estimator],
            ["CUSTOMER", bid.customer], ["CONTACT", bid.contact], ["PHONE", bid.phone],
            ["EMAIL", bid.email], ["PROJECT", bid.projectName], ["PROJECT ADDRESS", bid.projectAddress]
          ].map(([label, value]) => new TableRow({ children: [labelCell(label), valueCell(value)] }))
        }),
        new Paragraph({ text: "SCOPE OF WORK", heading: HeadingLevel.HEADING_2, spacing: { before: 300 } }),
        new Paragraph({ children: [new TextRun(bid.scope || "")], spacing: { after: 180 } }),
        new Paragraph({ text: "BUDGET / PRICING", heading: HeadingLevel.HEADING_2 }),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({ children: [labelCell("DESCRIPTION"), labelCell("AMOUNT")] }),
            ...pricingRows.map(([description, amount]) => new TableRow({ children: [valueCell(description), valueCell(amount)] }))
          ]
        }),
        new Paragraph({ text: "PROJECT CONDITIONS / EXACT BID WORDING", heading: HeadingLevel.HEADING_2, spacing: { before: 300 } }),
        ...(wording.length ? wording.map(({ code, text }) => new Paragraph({
          bullet: { level: 0 },
          children: [new TextRun({ text: `${code} — ${text}` })]
        })) : [new Paragraph("No wording codes selected.")]),
        new Paragraph({ text: "NOTES", heading: HeadingLevel.HEADING_2, spacing: { before: 300 } }),
        new Paragraph(bid.notes || ""),
        new Paragraph({
          spacing: { before: 500 },
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: "808080" } },
          children: [new TextRun({ text: "Prepared from the estimator's bid sheet. Review all information before sending.", italics: true, size: 16 })]
        })
      ]
    }]
  });

  return Packer.toBuffer(doc);
}
