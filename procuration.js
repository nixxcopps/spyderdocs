// procuration.js — TAL mandate ("Procuration") builder.
// Fillable: dossier (tenant + number), société, signataire(s), date.
const { Document, Paragraph, TextRun, AlignmentType, Table, TableRow, TableCell, WidthType, BorderStyle } = require("docx");

const FONT = "Arial";
const SZ_TITLE = 28;   // 14pt
const SZ_SUB = 20;     // 10pt
const SZ_BODY = 20;    // 10pt
const SZ_SIGN = 18;    // 9pt

function p(text, opts = {}) {
  const { bold, italic, size = SZ_BODY, alignment, spacingAfter = 160, line = 300, keepNext } = opts;
  return new Paragraph({
    alignment,
    keepNext,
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

// What the form still needs for this company type, or null. An inc. can be left blank:
// the document then falls back on its default company and signatory.
function missingForType({ companyType, company, partners = [], generalPartner, owner, signatory }) {
  if (companyType === "enr") {
    if (!company) return "Enter the business name.";
    if (!owner) return "Enter the owner's name.";
  }
  if (companyType === "senc") {
    if (!company) return "Enter the company name.";
    if (partners.length < 2) return "Enter the name of every partner. A SENC has at least two.";
  }
  if (companyType === "sec") {
    if (!company) return "Enter the company name.";
    if (!generalPartner) return "Enter the name of the general partner.";
    if (!signatory) return "Enter the name of the person signing for the general partner.";
  }
  return null;
}

const SIGN_LINE = "_________________________________";

// One signature per partner, two to a row so that several still fit on the page.
function partnerSignatures(partners) {
  const none = { style: BorderStyle.NONE, size: 0, color: "auto" };
  const borders = { top: none, bottom: none, left: none, right: none };
  const cell = (partner) => new TableCell({
    borders,
    margins: { left: 0, right: 100 },
    width: { size: 5000, type: WidthType.DXA },
    children: partner
      ? [
        p(SIGN_LINE, { size: SZ_SIGN, spacingAfter: 60 }),
        p(partner.name.toUpperCase(), { bold: true, size: SZ_SIGN, spacingAfter: 40 }),
        p(partner.signedBy ? `Associé, représenté par ${partner.signedBy}` : "Associé(e)", { size: SZ_SIGN, spacingAfter: 260 }),
      ]
      : [blank(0)],
  });
  const rows = [];
  for (let i = 0; i < partners.length; i += 2) {
    rows.push(new TableRow({ cantSplit: true, children: [cell(partners[i]), cell(partners[i + 1])] }));
  }
  return new Table({
    columnWidths: [5000, 5000],
    width: { size: 10000, type: WidthType.DXA },
    borders: { ...borders, insideHorizontal: none, insideVertical: none },
    rows,
  });
}

// The parts of the document that depend on the company type.
function typeWording({ companyType, company, partners, generalPartner, owner, signatory, signatoryTitle }) {
  const signatures = (name, title) => [
    p(SIGN_LINE, { size: SZ_SIGN, spacingAfter: 60 }),
    p(name.toUpperCase(), { bold: true, size: SZ_SIGN, spacingAfter: 40 }),
    p(title, { size: SZ_SIGN, spacingAfter: 300 }),
  ];
  // An "enr." is only a business name: its owner gives the mandate personally.
  if (companyType === "enr") {
    return {
      capacity: "Je, soussigné(e) :",
      party: `${owner}, faisant affaires sous le nom de ${company} (ci-après le « Mandant »),`,
      authority: "déclare ce qui suit :",
      grantor: "le Mandant",
      the: "le Mandant", of: "du Mandant", pronoun: "le",
      signed: "EN FOI DE QUOI, J'AI SIGNÉ :",
      interests: "du Mandant",
      signatures: signatures(owner, `Faisant affaires sous le nom de ${company}`),
    };
  }
  const shared = {
    party: `${company} (ci-après la « Société »),`,
    the: "la Société", of: "de la Société", pronoun: "la",
    signed: "EN FOI DE QUOI, NOUS AVONS SIGNÉ :",
    interests: `de ${/^Soci[eé]t[eé]/i.test(company) ? "la " : ""}${company}`,
  };
  if (companyType === "senc") {
    return {
      ...shared,
      capacity: "Agissant en qualité d'associés de la société en nom collectif :",
      authority: "étant tous les associés de celle-ci et dûment autorisés à l'engager aux présentes, déclarons ce qui suit :",
      grantor: "la Société, par tous ses associés,",
      signatures: [partnerSignatures(partners)],
    };
  }
  if (companyType === "sec") {
    const isSelf = signatory.toLowerCase() === generalPartner.toLowerCase();
    return {
      ...shared,
      capacity: isSelf
        ? "Agissant en qualité de commandité de la société en commandite :"
        : `Agissant pour ${generalPartner}, commandité de la société en commandite :`,
      authority: "dûment autorisés à engager celle-ci aux présentes, déclarons ce qui suit :",
      grantor: "la Société, représentée par son commandité,",
      signatures: signatures(signatory, isSelf
        ? `Commandité de ${company}`
        : `${signatoryTitle ? signatoryTitle + ", pour" : "Pour"} ${generalPartner}, commandité de ${company}`),
    };
  }
  return {
    ...shared,
    capacity: "Agissant en qualité de président de la société :",
    authority: "dûment autorisés à engager celle-ci aux présentes, déclarons ce qui suit :",
    grantor: "la Société",
    signatures: signatures(signatory || "CARMINE LATELLA", signatoryTitle || "Président, Société Immobilière Latella Enr."),
  };
}

function buildProcuration({ companyType, partners, generalPartner, owner, tenant, tenant2, dossier, company, signatory, signatoryTitle, mandataire, mandataireTitle, honorific, day, month, year }) {
  const m = (mandataire || "Nicola Coppola").trim();
  const h = honorific ? honorific + " " : "";
  const tenants = [tenant, tenant2].filter(Boolean).map((t) => t.trim()).join(" et ");
  const dossierLine = dossier
    ? `Pour le dossier : ${dossier} — ${tenants}`
    : `Pour le dossier : ${tenants}`;
  // Three partners or more take extra rows. Closing up the spacing keeps up to four on one
  // page; with more, the whole acceptance section moves to the second page.
  const tight = companyType === "senc" && partners.length > 2;
  const gap = (after) => (tight ? [] : [blank(after)]);
  const wording = typeWording({ companyType, company, partners, generalPartner, owner, signatory, signatoryTitle });
  const { the, of } = wording;
  const children = [
    p("PROCURATION", { bold: true, size: SZ_TITLE, alignment: AlignmentType.CENTER, spacingAfter: 120 }),
    p("Mandat de représentation devant le Tribunal administratif du logement", {
      size: SZ_SUB, alignment: AlignmentType.CENTER, spacingAfter: 320,
    }),
    p(dossierLine, { bold: true, spacingAfter: 260 }),
    p(wording.capacity, { spacingAfter: 60 }),
    p(wording.party, { bold: true, spacingAfter: 60 }),
    p(wording.authority, { spacingAfter: 220 }),
    bullet(
      `Par les présentes, ${wording.grantor} constitue et nomme ${h}${m} à titre de mandataire, avec plein pouvoir de ${wording.pronoun} représenter, en son nom et pour son compte, dans tout dossier introduit devant le Tribunal administratif du logement impliquant ${the}, notamment :`,
      { spacingAfter: 100 }
    ),
    subBullet(`de comparaître pour et au nom ${of} devant le Tribunal administratif du logement;`),
    subBullet("de produire tout document et de présenter et recevoir toute preuve;"),
    subBullet("de faire toute admission et de présenter toute défense;"),
    subBullet("de négocier et de conclure toute entente ou tout règlement;"),
    subBullet(
      `et généralement, de poser tout acte et prendre toute mesure qu'il jugera utile ou nécessaire à la bonne représentation des intérêts ${of} dans le cadre de ce dossier.`,
      { spacingAfter: 180 }
    ),
    bullet(
      `${the[0].toUpperCase() + the.slice(1)} ratifie d'avance tout acte accompli par son mandataire, ${h}${m}, dans les limites du présent mandat.`
    ),
    bullet(
      `La présente procuration demeure valide jusqu'à révocation écrite par ${the} ou jusqu'au règlement final du dossier visé.`
    ),
    ...gap(160),
    p(wording.signed, { bold: true, spacingAfter: 200 }),
    p(`À Montréal, ce ${ordinalDay(Number(day))} jour de ${month} ${year}`, { spacingAfter: 340 }),
    ...gap(60),
    ...wording.signatures,
    ...gap(120),
    p("ACCEPTATION DU MANDAT", { bold: true, spacingAfter: 200, keepNext: true }),
    p(
      `Je, soussigné, ${m}, accepte le mandat qui précède et m'engage à représenter les intérêts ${wording.interests} avec diligence dans le cadre du dossier visé devant le Tribunal administratif du logement.`,
      { spacingAfter: tight ? 480 : 160, keepNext: true }
    ),
    ...gap(200),
    p(SIGN_LINE, { size: SZ_SIGN, spacingAfter: 60, keepNext: true }),
    p(m.toUpperCase(), { bold: true, size: SZ_SIGN, spacingAfter: 40, keepNext: true }),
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
            margin: { top: tight ? 720 : 1080, bottom: tight ? 720 : 1080, left: 1100, right: 1100 },
          },
        },
        children,
      },
    ],
  });
}

module.exports = { buildProcuration, isRealDate, missingForType };
