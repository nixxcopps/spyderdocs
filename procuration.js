// procuration.js — TAL mandate ("Procuration") builder.
// Fillable: dossier (tenant + number), société, signataire, date.
const { Document, Paragraph, TextRun, AlignmentType } = require("docx");

const FONT = "Arial";
const SZ_TITLE = 28;   // 14pt
const SZ_SUB = 20;     // 10pt
const SZ_BODY = 20;    // 10pt
const SZ_SIGN = 18;    // 9pt

function p(text, opts = {}) {
  const { bold, italic, size = SZ_BODY, alignment, spacingAfter = 160, line = 300 } = opts;
  return new Paragraph({
    alignment,
    spacing: { after: spacingAfter, line, lineRule: "auto" },
    children: [new TextRun({ text, bold, italics: italic, font: FONT, size })],
  });
}

function blank(after = 100) {
  return new Paragraph({ spacing: { after }, children: [] });
}

function bullet(text, opts = {}) {
  const { bold, size = SZ_BODY, spacingAfter = 160 } = opts;
  return new Paragraph({
    indent: { left: 400, hanging: 200 },
    spacing: { after: spacingAfter, line: 300, lineRule: "auto" },
    children: [new TextRun({ text: "•  " + text, bold, font: FONT, size })],
  });
}

function subBullet(text, opts = {}) {
  const { bold, size = SZ_BODY, spacingAfter = 80 } = opts;
  return new Paragraph({
    indent: { left: 900, hanging: 240 },
    spacing: { after: spacingAfter, line: 300, lineRule: "auto" },
    children: [new TextRun({ text: "–  " + text, bold, font: FONT, size })],
  });
}

// French ordinal day: 1 -> "1er", else "12e"
function ordinalDay(d) {
  return d === 1 ? "1er" : `${d}e`;
}

const MONTHS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"];

// False for a blank or impossible date, such as 31 février.
function isRealDate(day, month, year) {
  const m = MONTHS.indexOf(month);
  return m >= 0 && Number.isInteger(day) && day >= 1 && day <= new Date(year, m + 1, 0).getDate();
}

function buildProcuration({ tenant, tenant2, dossier, company, signatory, signatoryTitle, mandataire, mandataireTitle, honorific, day, month, year }) {
  const m = (mandataire || "Nicola Coppola").trim();
  const h = honorific ? honorific + " " : "";
  const tenants = [tenant, tenant2].filter(Boolean).map((t) => t.trim()).join(" et ");
  const dossierLine = dossier
    ? `Pour le dossier : ${dossier} — ${tenants}`
    : `Pour le dossier : ${tenants}`;
  const children = [
    p("PROCURATION", { bold: true, size: SZ_TITLE, alignment: AlignmentType.CENTER, spacingAfter: 120 }),
    p("Mandat de représentation devant le Tribunal administratif du logement", {
      size: SZ_SUB, alignment: AlignmentType.CENTER, spacingAfter: 320,
    }),
    p(dossierLine, { bold: true, spacingAfter: 260 }),
    p("Agissant en qualité de président de la société :", { spacingAfter: 60 }),
    p(`${company} (ci-après la « Société »),`, { bold: true, spacingAfter: 60 }),
    p("dûment autorisés à engager celle-ci aux présentes, déclarons ce qui suit :", { spacingAfter: 220 }),
    bullet(
      `Par les présentes, la Société constitue et nomme ${h}${m} à titre de mandataire, avec plein pouvoir de la représenter, en son nom et pour son compte, dans tout dossier introduit devant le Tribunal administratif du logement impliquant la Société, notamment :`,
      { spacingAfter: 100 }
    ),
    subBullet("de comparaître pour et au nom de la Société devant le Tribunal administratif du logement;"),
    subBullet("de produire tout document et de présenter et recevoir toute preuve;"),
    subBullet("de faire toute admission et de présenter toute défense;"),
    subBullet("de négocier et de conclure toute entente ou tout règlement;"),
    subBullet(
      "et généralement, de poser tout acte et prendre toute mesure qu'il jugera utile ou nécessaire à la bonne représentation des intérêts de la Société dans le cadre de ce dossier.",
      { spacingAfter: 180 }
    ),
    bullet(
      `La Société ratifie d'avance tout acte accompli par son mandataire, ${h}${m}, dans les limites du présent mandat.`
    ),
    bullet(
      "La présente procuration demeure valide jusqu'à révocation écrite par la Société ou jusqu'au règlement final du dossier visé."
    ),
    blank(160),
    p("EN FOI DE QUOI, NOUS AVONS SIGNÉ :", { bold: true, spacingAfter: 200 }),
    p(`À Montréal, ce ${ordinalDay(Number(day))} jour de ${month} ${year}`, { spacingAfter: 340 }),
    blank(60),
    p("_________________________________", { size: SZ_SIGN, spacingAfter: 60 }),
    p((signatory || "CARMINE LATELLA").toUpperCase(), { bold: true, size: SZ_SIGN, spacingAfter: 40 }),
    p(signatoryTitle || "Président, Société Immobilière Latella Enr.", { size: SZ_SIGN, spacingAfter: 300 }),
    blank(120),
    p("ACCEPTATION DU MANDAT", { bold: true, spacingAfter: 200 }),
    p(
      `Je, soussigné, ${m}, accepte le mandat qui précède et m'engage à représenter les intérêts de ${/^Soci[eé]t[eé]/i.test(company) ? "la " : ""}${company} avec diligence dans le cadre du dossier visé devant le Tribunal administratif du logement.`
    ),
    blank(200),
    p("_________________________________", { size: SZ_SIGN, spacingAfter: 60 }),
    p(m.toUpperCase(), { bold: true, size: SZ_SIGN, spacingAfter: 40 }),
    p(mandataireTitle || "Mandataire", { size: SZ_SIGN, spacingAfter: 40 }),
  ];

  return new Document({
    title: "Procuration TAL",
    subject: "Mandat de représentation devant le Tribunal administratif du logement",
    creator: "Gestion Spyder",
    description: "Procuration Latella TAL",
    sections: [
      {
        properties: {
          page: {
            size: { width: 12240, height: 15840 }, // 8.5 x 11 (letter)
            margin: { top: 1080, bottom: 1080, left: 1100, right: 1100 },
          },
        },
        children,
      },
    ],
  });
}

module.exports = { buildProcuration, isRealDate };