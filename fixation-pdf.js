// fixation-pdf.js — build a PDF summary of a TAL-004 rent fixation result.
const { Document, Paragraph, TextRun, AlignmentType, Table, TableRow, TableCell, WidthType } = require("docx");

const FONT = "Arial";
const SZ_TITLE = 28;
const SZ_H = 22;
const SZ_BODY = 20;
const SZ_SMALL = 18;

function p(text, opts = {}) {
  const { bold, size = SZ_BODY, align, after = 120 } = opts;
  return new Paragraph({
    alignment: align,
    spacing: { after },
    children: [new TextRun({ text, bold, font: FONT, size })],
  });
}

function blank(after = 80) {
  return new Paragraph({ spacing: { after }, children: [] });
}

function cell(text, opts = {}) {
  const { bold, width } = opts;
  return new TableCell({
    width: width ? { size: width, type: WidthType.PERCENTAGE } : undefined,
    children: [new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text, bold, font: FONT, size: SZ_BODY })] })],
  });
}

function buildSummary(data) {
  const i = data.inputs || {};
  const r = data.rentRoll || {};
  const t = data.total || {};
  const pct = (n) => (n || 0).toFixed(2) + "%";
  const money = (n) => (n < 0 ? "-$" : "$") + Math.abs(n || 0).toFixed(2);

  const children = [
    p("TAL Rent Fixation 2027 \u2014 Summary", { bold: true, size: SZ_TITLE, align: AlignmentType.CENTER, after: 60 }),
        p("Estimate under the Regulation respecting the criteria for the fixing of rent", {
      size: SZ_H, align: AlignmentType.CENTER, after: 30,
    }),
    p("Current rent: $" + (i.currentRent || 0).toFixed(2) + "/mo  |  Total units: " + (i.totalUnits || 0) + "  |  Base rate: " + pct(i.ipcPct), {
      bold: true, size: SZ_TITLE, align: AlignmentType.CENTER, after: 280,
    }),

    p("Building Income (December 2026)", { bold: true, size: SZ_H, after: 80 }),
    blank(0),
  ];

  // Income table
  const incomeRows = [
    new TableRow({ children: [
      cell("Category", { bold: true, width: 50 }), cell("Units", { bold: true, width: 20 }), cell("Monthly Rent", { bold: true, width: 30 }),
    ]}),
    new TableRow({ children: [
      cell("Rented dwellings"), cell(String(i.rentedUnits || 0)), cell("$" + (i.rentedTotalRent || 0).toFixed(2)),
    ]}),
    new TableRow({ children: [
      cell("Vacant dwellings"), cell(String(i.vacantUnits || 0)), cell("$" + (i.vacantTotalRent || 0).toFixed(2)),
    ]}),
  ];
  if ((i.commercialUnits || 0) > 0) {
    incomeRows.push(new TableRow({ children: [
      cell("Non-residential spaces"), cell(String(i.commercialUnits)), cell("$" + (i.commercialTotalRent || 0).toFixed(2)),
    ]}));
  }
  incomeRows.push(new TableRow({ children: [
    cell("Building total", { bold: true }), cell(""), cell("$" + (r.totalMonthlyRent || 0).toFixed(2) + " /mo"),
  ]}));

  if (i.otherIncome) incomeRows.push(new TableRow({ children: [cell("Other income"), cell(""), cell(money(i.otherIncome) + " /yr")] }));
  if (data.share) incomeRows.push(new TableRow({ children: [cell("This unit's share", { bold: true }), cell(""), cell(pct(data.share * 100))] }));
  children.push(new Table({ rows: incomeRows, width: { size: 100, type: WidthType.PERCENTAGE } }));
  children.push(blank(200));

  // Taxes & Insurance
  children.push(p("Taxes & Insurance", { bold: true, size: SZ_H, after: 80 }));
  children.push(blank(0));
  const taxRows = [
    new TableRow({ children: [
      cell("", { bold: true, width: 40 }), cell("Current", { bold: true, width: 30 }), cell("Prior", { bold: true, width: 30 }),
    ]}),
    new TableRow({ children: [
          cell("Municipal Taxes"),
          cell("$" + (i.taxMunicipalCurrent || 0).toFixed(2)),
          cell("$" + (i.taxMunicipalPrior || 0).toFixed(2)),
        ]}),
        new TableRow({ children: [
          cell("School Taxes"),
          cell("$" + (i.taxSchoolCurrent || 0).toFixed(2)),
          cell("$" + (i.taxSchoolPrior || 0).toFixed(2)),
        ]}),
        new TableRow({ children: [
          cell("Insurance"),
          cell("$" + (i.insuranceCurrent || 0).toFixed(2)),
          cell("$" + (i.insurancePrior || 0).toFixed(2)),
        ]}),
  ];
  children.push(new Table({ rows: taxRows, width: { size: 100, type: WidthType.PERCENTAGE } }));
  children.push(blank(200));

  // Major repairs
    children.push(p("Major Repairs or Improvements (Performed in 2026)", { bold: true, size: SZ_H, after: 80 }));
    const repairRows = [
      new TableRow({ children: [
        cell("Description", { bold: true, width: 40 }), cell("Amount", { bold: true, width: 15 }),
        cell("Aid", { bold: true, width: 15 }), cell("Net", { bold: true, width: 15 }), cell("Units", { bold: true, width: 15 }),
      ]}),
    ];
    if (data.repairs && data.repairs.length > 0) {
      data.repairs.forEach(rp => {
        repairRows.push(new TableRow({ children: [
          cell(rp.description || ""), cell("$" + (rp.amount || 0).toFixed(2)),
          cell("$" + (rp.aid || 0).toFixed(2)), cell("$" + (rp.net || 0).toFixed(2)),
          cell(rp.units ? String(rp.units) : "All"),
        ]}));
      });
    } else {
      repairRows.push(new TableRow({ children: [
        cell("None"), cell(""), cell(""), cell(""), cell(""),
      ]}));
    }
    children.push(new Table({ rows: repairRows, width: { size: 100, type: WidthType.PERCENTAGE } }));
    children.push(blank(160));

  // Adjustment result
  children.push(p("Adjustment Result", { bold: true, size: SZ_TITLE, align: AlignmentType.CENTER, after: 80 }));
  if (i.address) {
    children.push(p(i.address + (i.unit ? ", Unit " + i.unit : ""), { bold: true, size: SZ_TITLE, align: AlignmentType.CENTER, after: 120 }));
  }
  children.push(blank(0));
  const adjRows = [
    new TableRow({ children: [
      cell("Component", { bold: true, width: 60 }), cell("Monthly Amount", { bold: true, width: 40 }),
    ]}),
    new TableRow({ children: [cell(`Base adjustment (${pct(i.ipcPct)} of the rent)`), cell(money(t.baseAdjMonthly))] }),
    ...(data.taxItems || []).filter((x) => x.prior).map((x) => new TableRow({ children: [
      cell(`${x.label}: ${x.variationPct > 0 ? `up ${pct(x.variationPct)}, ${pct(x.appliedPct)} above the base rate` : `down ${pct(-x.variationPct)}`}, on ${money(x.unitMonthly)}/mo for this unit`),
      cell(money(x.monthly)),
    ] })),
    ...(data.repairs || []).map((x) => new TableRow({ children: [
      cell(`${x.description || "Major repair"}: 5% a year of ${money(x.net)}, ${pct(x.share * 100)} share`), cell(money(x.monthly)),
    ] })),
    new TableRow({ children: [cell("Total monthly adjustment", { bold: true }), cell(`${money(t.totalAdjMonthly)} (${pct(t.increasePct * 100)})`)] }),
    new TableRow({ children: [cell("New monthly rent"), cell(money(t.newRent))] }),
    new TableRow({ children: [cell("Rounded to nearest dollar", { bold: true }), cell(money(t.roundedRent), { bold: true })] }),
  ];
  children.push(new Table({ rows: adjRows, width: { size: 100, type: WidthType.PERCENTAGE } }));
  children.push(blank(200));
  for (const note of data.notes || []) children.push(p(note, { size: SZ_SMALL }));

  return new Document({
    title: "TAL Rent Fixation Summary",
    subject: "Rent adjustment calculation",
    creator: "SpyderDocs",
    description: "TAL-004 rent fixation summary",
    sections: [{
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1080, bottom: 1080, left: 1100, right: 1100 },
        },
      },
      children,
    }],
  });
}

module.exports = { buildSummary };