// EN renewal / rent-modification notice builder (arts. 1942-1943 C.C.Q.)
// Sized for one Letter (8.5x11) page: the tenant-specific notice content is set
// larger/bolder (what the tenant actually needs to read and act on), while the
// fixed statutory boilerplate is set smaller and tighter to make room for it.
const {
  Paragraph, TextRun, AlignmentType, BorderStyle, ImageRun,
  Table, TableRow, TableCell, WidthType,
} = require("docx");

const FONT = "Arial";

// Size tiers (half-points)
const SZ_TITLE = 26;    // 13pt — title
const SZ_NOTICE = 22;   // 11pt — the actual notice: dates, address, rent, term
const SZ_MID = 19;      // 9.5pt — entity/signatory/contact block
const SZ_FIXED = 18;     // 8.5pt — fixed statutory boilerplate paragraphs
const SZ_FIXED_SUB = 15; // 7pt — small sub-bullets within the boilerplate

function boxedParagraphs(paragraphs) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      left: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      right: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            children: paragraphs,
            margins: { top: 10, bottom: 10, left: 100, right: 100 },
          }),
        ],
      }),
    ],
  });
}

function p(text, opts = {}) {
  const { bold, italic, size = SZ_FIXED, spacingAfter = 60, alignment } = opts;
  return new Paragraph({
    alignment,
    spacing: { after: spacingAfter },
    children: [new TextRun({ text, bold, italics: italic, font: FONT, size })],
  });
}

function arrowList(items, opts = {}) {
  const { bold, italic, size = SZ_FIXED } = opts;
  return items.map(
    (t) =>
      new Paragraph({
        indent: { left: 300 },
        spacing: { after: 50 },
        children: [new TextRun({ text: `\u27A2 ${t}`, bold, italics: italic, font: FONT, size })],
      })
  );
}

function squareList(items, opts = {}) {
  const { bold, italic, size = SZ_FIXED_SUB } = opts;
  return items.map(
    (t) =>
      new Paragraph({
        indent: { left: 300 },
        spacing: { after: 50 },
        children: [new TextRun({ text: `\u25AA ${t}`, bold, italics: italic, font: FONT, size })],
      })
  );
}

function fmtMoney(n, fallback = "[Rent Amount]") {
  if (n === undefined || n === null || n === "") return fallback;
  if (typeof n !== "number" || !Number.isFinite(n)) return String(n);
  return n.toLocaleString("en-CA", { minimumFractionDigits: 0, maximumFractionDigits: 2 });
}

function fmtPercent(n, fallback = "[Increase Percent]") {
  if (n === undefined || n === null || n === "") return fallback;
  if (typeof n !== "number" || !Number.isFinite(n)) return String(n);
  return n.toFixed(2).replace(/\.?0+$/, "");
}

function buildEnglishNotice(d) {
  const isNum = (v) => typeof v === "number" && Number.isFinite(v);
  const increaseAmount =
    d.increaseAmount ?? (isNum(d.newRent) && isNum(d.currentRent) ? d.newRent - d.currentRent : undefined);
  const increasePercent =
    d.increasePercent ?? (isNum(increaseAmount) && isNum(d.currentRent) ? (increaseAmount / d.currentRent) * 100 : undefined);
  const address = `${d.unitNumber ? d.unitNumber + " - " : ""}${d.streetAddress}, ${d.city} ${d.province} ${d.postalCode}`;

  const children = [];

  // Title
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 90 },
      children: [
        new TextRun({
          text: "NOTICE OF RENT INCREASE / MODIFICATION OTHER CONDITIONS OF LEASE.",
          bold: true,
          font: FONT,
          size: SZ_TITLE,
        }),
      ],
    })
  );

  // Legal basis box (fixed)
  children.push(
    boxedParagraphs([
      p(
        "This notice is given in accordance with articles 1942 and 1943 of the Civil Code of Québec, as well as with the Regulation respecting the mandatory content of a notice of modification of the lease of a dwelling. It must be sent to each of the lessees individually. The lessor should keep a copy of the notice and proof that the served notice was received.",
        { bold: true, italic: true, spacingAfter: 0, size: SZ_FIXED }
      ),
    ])
  );

  children.push(p("", { spacingAfter: 50, size: 4 }));

  // ---- The actual notice: everything below is tenant-specific, set larger ----

  // Date
  children.push(
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 130 },
      children: [new TextRun({ text: `Date: ${d.noticeDate}`, bold: true, font: FONT, size: SZ_NOTICE })],
    })
  );

  // Notice to
  children.push(
    new Paragraph({
      spacing: { after: 110 },
      children: [
        new TextRun({ text: "Notice to\u00A0: ", bold: true, font: FONT, size: SZ_NOTICE }),
        new TextRun({ text: d.tenantName, bold: true, font: FONT, size: SZ_NOTICE }),
      ],
    })
  );

  // Dwelling
  children.push(
    new Paragraph({
      spacing: { after: 110 },
      children: [
        new TextRun({ text: "For the dwelling located at: ", font: FONT, size: SZ_NOTICE }),
        new TextRun({ text: address, bold: true, font: FONT, size: SZ_NOTICE }),
      ],
    })
  );

  // Term end
  children.push(
    new Paragraph({
      spacing: { after: 80 },
      children: [
        new TextRun({ text: "Upon renewal of your lease coming to term on: ", font: FONT, size: SZ_NOTICE }),
        new TextRun({ text: d.leaseEndDate, font: FONT, size: SZ_NOTICE }),
      ],
    })
  );

  // Conditions header
  children.push(
    new Paragraph({
      spacing: { after: 80 },
      children: [new TextRun({ text: "Certain conditions will be modified:", bold: true, font: FONT, size: SZ_NOTICE })],
    })
  );

  // Bullet 1: rent
  if (d.pendingTal) {
    children.push(
      new Paragraph({
        indent: { left: 500 },
        spacing: { after: 120, line: 235, lineRule: "auto" },
        children: [
          new TextRun({ text: "● Your rent for the lease ending on ", font: FONT, size: SZ_NOTICE }),
          new TextRun({ text: `${d.leaseEndDate}`, bold: true, font: FONT, size: SZ_NOTICE }),
          new TextRun({
            text: ", currently the subject of an application to review the fixing of rent, will be increased by ",
            font: FONT,
            size: SZ_NOTICE,
          }),
          new TextRun({ text: `${fmtPercent(increasePercent)}%`, bold: true, italics: true, font: FONT, size: SZ_NOTICE }),
          new TextRun({
            text: ", the rent to be determined by the Tribunal.",
            bold: true,
            italics: true,
            font: FONT,
            size: SZ_NOTICE,
          }),
        ],
      })
    );
  } else {
    children.push(
      new Paragraph({
        indent: { left: 500 },
        spacing: { after: 120, line: 235, lineRule: "auto" },
        children: [
          new TextRun({ text: "● Your rent of: ", font: FONT, size: SZ_NOTICE }),
          new TextRun({ text: `$${fmtMoney(d.currentRent, "[Current Rent]")} /month, will be adjusted to: `, font: FONT, size: SZ_NOTICE }),
          new TextRun({ text: `$${fmtMoney(d.newRent, "[New Rent]")} /month, `, bold: true, font: FONT, size: SZ_NOTICE }),
          new TextRun({
            text: `an increase of $${fmtMoney(increaseAmount, "[Increase Amount]")} (${fmtPercent(increasePercent)}%)`,
            bold: true,
            font: FONT,
            size: SZ_NOTICE,
          }),
        ],
      })
    );
  }

  // Bullet 2: term
  children.push(
    new Paragraph({
      indent: { left: 500 },
      spacing: { after: 120, line: 235, lineRule: "auto" },
      children: [
        new TextRun({ text: "● The term of your lease will be: ", font: FONT, size: SZ_NOTICE }),
        new TextRun({
          text: `${d.newTermStart} to ${d.newTermEnd} (${d.termMonths} months)`,
          bold: true,
          font: FONT,
          size: SZ_NOTICE,
        }),
      ],
    })
  );

  // Separator
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: "000000", space: 1 } },
      spacing: { before: 60, after: 100 },
      children: [new TextRun({ text: "", size: 2 })],
    })
  );

  // Confirmation of receipt (fixed, small) — sits above the statutory boilerplate
  children.push(
    new Paragraph({
      tabStops: [{ type: "left", position: 6300 }],
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: "Confirmation of receipt by lessee, to be signed only if served in person.",
          bold: true,
          italics: true,
          font: FONT,
          size: SZ_FIXED,
        }),
        new TextRun({ text: "\tDate:", font: FONT, size: SZ_FIXED }),
        new TextRun({ text: "_______________________", font: FONT, size: SZ_FIXED }),
      ],
    })
  );
  children.push(p("", { spacingAfter: 0 }));
  children.push(
    new Paragraph({
      children: [
        new TextRun({ text: "Signature: ", font: FONT, size: SZ_FIXED }),
        new TextRun({ text: "_______________________________________________________________", font: FONT, size: SZ_FIXED }),
      ],
    })
  );

  children.push(p("", { spacingAfter: 160, size: 4 }));

  // ---- Fixed statutory boilerplate: set smaller and tighter ----
  children.push(
    boxedParagraphs([
      p(
        "To the lessee: IF YOU REFUSE the modification(s) or YOU ARE NOT RENEWING AND MOVING at the end of the lease, YOU MUST RESPOND to this notice IN WRITING within ONE MONTH of its receipt.",
        { bold: true, italic: true, spacingAfter: 50 }
      ),
      new Paragraph({
        indent: { left: 300 },
        spacing: { after: 80 },
        children: [
          new TextRun({ text: "\u27A2 Otherwise, the lease will be renewed under the new conditions.", bold: true, italics: true, font: FONT, size: SZ_FIXED }),
        ],
      }),
      p("A lessee who receives this notice has three options:", { bold: true, italic: true, spacingAfter: 50 }),
      ...arrowList(
        [
          "I accept the renewal of the lease with its modifications;",
          "I object to the proposed modifications and I renew my lease;",
          "I do not renew my lease and I will vacate upon termination of the lease.",
        ],
        { bold: true, italic: true }
      ),
      p(
        "A lessee who objects to the modifications or intends to vacate upon termination of the lease must notify the lessor within one month after receiving the notice of modification of the lease. If the lessee fails to do so, the lessee is deemed to have accepted the renewal of the lease on the conditions proposed by the lessor. Objection to the proposed modifications requires the lessee to vacate the dwelling upon termination of the lease in the following cases (arts. 1945 and 1955 C.C.Q):",
        { italic: true, spacingAfter: 50 }
      ),
      ...squareList(
        [
          "The section of the lease related to the restrictions of the right to fix the rent and the modification of the lease indicates that the dwelling is situated in a housing cooperative of which the lessee is a member;",
          "The section of the lease related to the restrictions of the right to fix the rent and the modification of the lease indicates that the dwelling is situated in an immovable constructed or whose destination has changed in the past 5 years or less.",
        ],
        { italic: true }
      ),
      p(
        "In the latter case, if the lease is entered into after 20 February 2024 and the immovable is ready for its intended use after that date, the lessor must also, to set up the restriction of the right to fix the rent against the lessee, indicate in the lease the maximum rent the lessor may impose in the 5 years following the date on which the immovable is ready for habitation.",
        { italic: true, size: SZ_FIXED_SUB, spacingAfter: 50 }
      ),
      p(
        "To facilitate the negotiation of an agreement on a rent increase, you can use the calculation tool available in the \u201CLease/Renewal of the lease and fixing of rent\u201D section of the Tribunal administratif du logement's website (www.tal.gouv.qc.ca/en). If the lessee objects to the proposed modifications, such as a rent increase, the lessor may apply to the Tribunal administratif du logement, within one month after receiving the notice of objection, to have the rent fixed or for a ruling on any other modification of the lease. The lessee and the lessor must then comply with the decision of the Tribunal. If the lessor does not apply to the Tribunal within the month following the objection, the lease is renewed at the same rent and on the same other conditions.",
        { italic: true, spacingAfter: 50 }
      ),
      p(
        "The costs related to the lessor's application are borne by the lessor. The Tribunal has the discretion to order the lessee to reimburse the costs, in particular if the Tribunal grants a rent increase at least equal to that requested by the lessor in the notice of modification of the lease and the lessor had, before filing the proceeding, allowed the lessee to have access to the relevant data in order to make an informed decision on the increase. Other conditions may apply, depending on the circumstances.",
        { italic: true, spacingAfter: 0 }
      ),
    ])
  );

  children.push(p("", { spacingAfter: 340, size: 4 }));

  // Entity + signature block (mid-tier) — at the very bottom, below the statutory boilerplate.
  // Contact info matches the French presentation ("Contact : phone / email").
  children.push(
    new Paragraph({
      spacing: { after: 0 },
      children: [new TextRun({ text: `${d.entityName}, ${d.entityAddress}`, bold: true, font: FONT, size: SZ_MID })],
    })
  );
  if (d.signatureImage) {
    children.push(
      new Paragraph({
        spacing: { after: 40 },
        children: [
          new TextRun({ text: "Signed\u00A0: ", italics: true, font: FONT, size: SZ_MID }),
          new ImageRun({
            type: "png",
            data: d.signatureImage,
            transformation: { width: 145, height: 31 },
          }),
        ],
      })
    );
  } else {
    children.push(
      new Paragraph({
        spacing: { after: 40 },
        children: [
          new TextRun({ text: "Signed\u00A0: ", italics: true, font: FONT, size: SZ_MID }),
          new TextRun({ text: "[Signature]", italics: true, font: FONT, size: SZ_MID }),
        ],
      })
    );
  }

  children.push(
    new Paragraph({
      tabStops: [{ type: "left", position: 5000 }],
      spacing: { after: 100 },
      children: [
        new TextRun({ text: `${d.signatoryName} \u2013 ${d.signatoryTitle}`, font: FONT, size: SZ_MID }),
        new TextRun({ text: "\tContact\u00A0: ", font: FONT, size: SZ_MID }),
        new TextRun({ text: `${d.contactPhone} / ${d.contactEmail}`, italics: true, font: FONT, size: SZ_MID }),
      ],
    })
  );

  return children;
}

module.exports = { buildEnglishNotice };
