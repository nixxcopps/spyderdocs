// cautionnement.js — Quebec Lease Suretyship (Cautionnement de bail) builder.
const { Document, Paragraph, TextRun, AlignmentType } = require("docx");

const FONT = "Arial";
const SZ_TITLE = 28;
const SZ_SUB = 22;
const SZ_BODY = 24;
const SZ_SIGN = 18;

function p(text, opts = {}) {
  const { bold, size = SZ_BODY, alignment, spacingAfter = 100, line = 280 } = opts;
  return new Paragraph({
    alignment,
    spacing: { after: spacingAfter, line, lineRule: "auto" },
    children: [new TextRun({ text, bold, font: FONT, size })],
  });
}

function blank(after = 80) {
  return new Paragraph({ spacing: { after }, children: [] });
}

function line(label, value, opts = {}) {
  const { after = 100 } = opts;
  const display = value ? "  " + value : "  ____________________";
  return new Paragraph({
    spacing: { after },
    children: [
      new TextRun({ text: label, bold: true, font: FONT, size: SZ_BODY }),
      new TextRun({ text: display, font: FONT, size: SZ_BODY }),
    ],
  });
}

function sigLine(label, after = 0, lineLen = 29) {
  return new Paragraph({
    spacing: { after },
    children: [
      new TextRun({ text: label + "  ", bold: true, font: FONT, size: SZ_BODY }),
      new TextRun({ text: "_".repeat(lineLen), font: FONT, size: SZ_SIGN }),
    ],
  });
}

function bullet(text, opts = {}) {
  const { after = 120, line = 340 } = opts;
  return new Paragraph({
    indent: { left: 400, hanging: 200 },
    spacing: { after, line, lineRule: "auto" },
    children: [new TextRun({ text: "\u2022  " + text, font: FONT, size: SZ_BODY })],
  });
}

function buildCautionnement({ guarantor, dobDay, dobMonth, dobYear, address, phoneRes, phoneCell, employer, tenant, tenant2, leaseAddress, leaseDay, leaseMonth, leaseYear, maxRent }) {
  const g = (guarantor || "").trim();
  const ten = [tenant, tenant2].filter(Boolean).join(" et ") || "________________";
  const dob = dobDay && dobMonth && dobYear ? `${dobDay} ${dobMonth} ${dobYear}` : "__/__/____";
  const rent = maxRent || "________";
  const addr = leaseAddress ? leaseAddress : "________________";

  children = [
    p("CAUTIONNEMENT DU BAIL", { bold: true, size: SZ_TITLE, alignment: AlignmentType.CENTER, spacingAfter: 140 }),
    blank(20),
    p(["Je, soussign\u00e9(e)", g || "________________", "(endosseur)"].join(" "), { size: SZ_BODY, spacingAfter: 60 }),
    blank(20),
    line("DATE DE NAISSANCE :", dob),
    line("ADRESSE :", address || "________________"),
    line("T\u00c9L\u00c9PHONE R\u00e9sidence :", phoneRes || "(___) ___-____"),
    line("Cellulaire :", phoneCell || "(___) ___-____"),
    line("EMPLOYEUR :", employer || "________________"),
    leaseDay && leaseMonth && leaseYear ? line("BAIL SIGN\u00c9 LE :", leaseDay + " " + leaseMonth + " " + leaseYear) : null,
    blank(100),

    // Guarantee body — tenant and address on their own lines, then bullets
    p("Garantis solidairement avec le(s) locataire(s) :", { bold: true, spacingAfter: 60 }),
    p(ten, { spacingAfter: 40, line: 320 }),
    addr !== "________________" ? p("Logement : " + addr, { spacingAfter: 80, line: 320 }) : blank(40),

    bullet("l'ex\u00e9cution de toutes les obligations stipul\u00e9es au bail et de ses renouvellements, pour une p\u00e9riode maximale de cinq (5) ans;"),
    bullet("plus particuli\u00e8rement mais non limitativement, les paiements de loyer pour un montant maximum de $" + rent + " par mois, ainsi que toutes autres r\u00e9clamations relativement \u00e0 ce bail et de ses renouvellements;"),
    bullet("la renonciation au b\u00e9n\u00e9fice de division et de discussion, le pr\u00e9sent cautionnement faisant du bail et de ses renouvellements mon affaire personnelle.", { after: 120 }),

    blank(60),
    p(["Je deviens, par la pr\u00e9sente, conjointement et solidairement responsable avec le(s) locataire(s) de l'ex\u00e9cution des obligations du bail."].join(" "), { size: SZ_BODY, spacingAfter: 120, line: 360 }),
    p("Je reconnais avoir pris connaissance du bail, de ses annexes et du r\u00e8glement de l'immeuble, s'il y a lieu.", { size: SZ_BODY, spacingAfter: 180, line: 360 }),

    // Signature blocks — label + underline on the same line per the reference
    blank(20),
    sigLine("Date :", 0, 14),
        sigLine("SIGNATURE DE LA CAUTION :", 260),
        blank(160),
        sigLine("Date :", 0, 14),
        sigLine("SIGNATURE DU LOCATEUR :", 260),
  ];

  return new Document({
    title: "Cautionnement du Bail",
    subject: "Lease Suretyship / Cautionnement de bail",
    creator: "SpyderDocs",
    description: "Quebec lease guarantee form",
    sections: [{
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1080, bottom: 1080, left: 1100, right: 1100 },
        },
      },
      children: children.filter(Boolean),
    }],
  });
}

module.exports = { buildCautionnement };