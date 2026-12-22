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

const MONTHS_EN = {
  janvier: "January", "f\u00e9vrier": "February", mars: "March", avril: "April", mai: "May", juin: "June",
  juillet: "July", "ao\u00fbt": "August", septembre: "September", octobre: "October", novembre: "November", "d\u00e9cembre": "December",
};

const TEXT = {
  fr: {
    and: " et ",
    date: (d, m, y) => `${d} ${m} ${y}`,
    title: "CAUTIONNEMENT DU BAIL",
    undersigned: "Je, soussign\u00e9(e)", role: "(endosseur)",
    dob: "DATE DE NAISSANCE :", address: "ADRESSE :", phoneRes: "T\u00c9L\u00c9PHONE R\u00e9sidence :", phoneCell: "Cellulaire :",
    employer: "EMPLOYEUR :", leaseDate: "BAIL SIGN\u00c9 LE :",
    guarantee: "Garantis solidairement avec le(s) locataire(s) :", dwelling: "Logement : ",
    bullets: (rent) => [
      "l'ex\u00e9cution de toutes les obligations stipul\u00e9es au bail et de ses renouvellements, pour une p\u00e9riode maximale de cinq (5) ans;",
      "plus particuli\u00e8rement mais non limitativement, les paiements de loyer pour un montant maximum de $" + rent + " par mois, ainsi que toutes autres r\u00e9clamations relativement \u00e0 ce bail et de ses renouvellements;",
      "la renonciation au b\u00e9n\u00e9fice de division et de discussion, le pr\u00e9sent cautionnement faisant du bail et de ses renouvellements mon affaire personnelle.",
    ],
    liable: "Je deviens, par la pr\u00e9sente, conjointement et solidairement responsable avec le(s) locataire(s) de l'ex\u00e9cution des obligations du bail.",
    read: "Je reconnais avoir pris connaissance du bail, de ses annexes et du r\u00e8glement de l'immeuble, s'il y a lieu.",
    signDate: "Date :", signSurety: "SIGNATURE DE LA CAUTION :", signLessor: "SIGNATURE DU LOCATEUR :",
  },
  en: {
    and: " and ",
    date: (d, m, y) => `${MONTHS_EN[m] || m} ${d}, ${y}`,
    title: "LEASE GUARANTEE (SURETYSHIP)",
    undersigned: "I, the undersigned,", role: "(guarantor)",
    dob: "DATE OF BIRTH:", address: "ADDRESS:", phoneRes: "TELEPHONE Home:", phoneCell: "Cell:",
    employer: "EMPLOYER:", leaseDate: "LEASE SIGNED ON:",
    guarantee: "Guarantee, solidarily with the lessee(s):", dwelling: "Dwelling: ",
    bullets: (rent) => [
      "the performance of all the obligations set out in the lease and its renewals, for a maximum period of five (5) years;",
      "more particularly, but without limitation, the payment of rent up to a maximum of $" + rent + " per month, and any other claim relating to the lease and its renewals;",
      "the waiver of the benefits of division and discussion, this guarantee making the lease and its renewals my personal affair.",
    ],
    liable: "I hereby become jointly and solidarily liable with the lessee(s) for the performance of the obligations of the lease.",
    read: "I acknowledge having read the lease, its annexes and the by-laws of the immovable, if any.",
    // Charter of the French language, s. 55: French version first, then an express choice.
    choice: [
      "I confirm that I was given the French version of this guarantee before signing, and that it is my express wish to be bound only by this English version.",
      "Je confirme avoir re\u00e7u la version fran\u00e7aise du pr\u00e9sent cautionnement avant de signer et vouloir express\u00e9ment \u00eatre li\u00e9(e) seulement par sa version anglaise.",
    ],
    initials: "Guarantor's initials / Initiales de la caution :",
    signDate: "Date:", signSurety: "SIGNATURE OF THE GUARANTOR:", signLessor: "SIGNATURE OF THE LESSOR:",
  },
};

function versionChildren(t, { guarantor, dobDay, dobMonth, dobYear, address, phoneRes, phoneCell, employer, tenant, tenant2, leaseAddress, leaseDay, leaseMonth, leaseYear, maxRent }) {
  const g = (guarantor || "").trim();
  const ten = [tenant, tenant2].filter(Boolean).join(t.and) || "________________";
  const dob = dobDay && dobMonth && dobYear ? t.date(dobDay, dobMonth, dobYear) : "__/__/____";

  return [
    p(t.title, { bold: true, size: SZ_TITLE, alignment: AlignmentType.CENTER, spacingAfter: 140 }),
    blank(20),
    p([t.undersigned, g || "________________", t.role].join(" "), { size: SZ_BODY, spacingAfter: 60 }),
    blank(20),
    line(t.dob, dob),
    line(t.address, address || "________________"),
    line(t.phoneRes, phoneRes || "(___) ___-____"),
    line(t.phoneCell, phoneCell || "(___) ___-____"),
    line(t.employer, employer || "________________"),
    leaseDay && leaseMonth && leaseYear ? line(t.leaseDate, t.date(leaseDay, leaseMonth, leaseYear)) : null,
    blank(t.choice ? 20 : 100),

    // Guarantee body — tenant and address on their own lines, then bullets
    p(t.guarantee, { bold: true, spacingAfter: 60 }),
    p(ten, { spacingAfter: 40, line: 320 }),
    leaseAddress ? p(t.dwelling + leaseAddress, { spacingAfter: 80, line: 320 }) : blank(40),
    ...t.bullets(maxRent || "________").map((b) => bullet(b)),

    blank(t.choice ? 0 : 60),
    p(t.liable, { size: SZ_BODY, spacingAfter: 120, line: t.choice ? 280 : 360 }),
    p(t.read, { size: SZ_BODY, spacingAfter: t.choice ? 120 : 180, line: t.choice ? 280 : 360 }),
    ...(t.choice ? [
      p(t.choice[0], { bold: true, spacingAfter: 60 }),
      p(t.choice[1], { spacingAfter: 100 }),
      sigLine(t.initials, 0, 14),
    ] : []),

    // Signature blocks — label + underline on the same line per the reference
    blank(20),
    sigLine(t.signDate, 0, 14),
    sigLine(t.signSurety, t.choice ? 120 : 260),
    blank(t.choice ? 60 : 160),
    sigLine(t.signDate, 0, 14),
    sigLine(t.signLessor, t.choice ? 0 : 260),
  ].filter(Boolean);
}

// lang "en" gives the French version on its own page first, then the English one: the
// surety must receive the French before choosing to be bound by the English.
function buildCautionnement({ lang, ...params }) {
  const versions = lang === "en" ? [TEXT.fr, TEXT.en] : [TEXT.fr];
  const page = {
    size: { width: 12240, height: 15840 },
    margin: { top: 1080, bottom: 1080, left: 1100, right: 1100 },
  };

  return new Document({
    title: "Cautionnement du Bail",
    subject: "Lease Suretyship / Cautionnement de bail",
    creator: "SpyderDocs",
    description: "Quebec lease guarantee form",
    sections: versions.map((t) => ({ properties: { page }, children: versionChildren(t, params) })),
  });
}

module.exports = { buildCautionnement };
