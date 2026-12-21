// FR renewal / rent-modification notice builder (art. 1942-1943 C.c.Q.)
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
  // Wraps a set of paragraphs in a bordered box using a 1x1 table (standard docx-js trick)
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
  const { bold, italic, size = SZ_FIXED, spacingAfter = 60, alignment, indent } = opts;
  return new Paragraph({
    alignment,
    indent,
    spacing: { after: spacingAfter, line: opts.line, lineRule: opts.lineRule },
    children: [new TextRun({ text, bold, italics: italic, font: FONT, size })],
  });
}

function bullet(runs, opts = {}) {
  return new Paragraph({
    indent: { left: 500 },
    spacing: { after: 120, line: 235, lineRule: "auto" },
    children: runs.map((r) => new TextRun({ font: FONT, size: SZ_NOTICE, ...r })),
  });
}

function fmtMoney(n, fallback = "[Rent Amount]") {
  if (n === undefined || n === null || n === "") return fallback;
  if (typeof n !== "number" || !Number.isFinite(n)) return String(n);
  return n.toLocaleString("fr-CA", { minimumFractionDigits: 0, maximumFractionDigits: 2 });
}

function fmtPercent(n, fallback = "[Increase Percent]") {
  if (n === undefined || n === null || n === "") return fallback;
  if (typeof n !== "number" || !Number.isFinite(n)) return String(n);
  return n.toFixed(2).replace(/\.?0+$/, "");
}

function buildFrenchNotice(d) {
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
          text: "AVIS D'AUGMENTATION DE LOYER / MODIFICATION D'AUTRE CONDITION DU BAIL",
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
        "Cet avis est donné suivant les articles 1942 et 1943 du Code civil du Québec ainsi que suivant le Règlement sur le contenu obligatoire de l'avis de modification du bail d'un logement. Il doit être transmis individuellement à chacun des locataires concernés. Le locateur devrait conserver une copie et une preuve de réception de l'avis donné.",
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
      children: [new TextRun({ text: `Le ${d.noticeDate}`, bold: true, font: FONT, size: SZ_NOTICE })],
    })
  );

  // Avis à
  children.push(
    new Paragraph({
      spacing: { after: 110 },
      children: [
        new TextRun({ text: "Avis à\u00A0: ", bold: true, font: FONT, size: SZ_NOTICE }),
        new TextRun({ text: d.tenantName, bold: true, font: FONT, size: SZ_NOTICE }),
      ],
    })
  );

  // Logement
  children.push(
    new Paragraph({
      spacing: { after: 110 },
      children: [
        new TextRun({ text: "Pour le logement situé au\u00A0: ", font: FONT, size: SZ_NOTICE }),
        new TextRun({ text: address, bold: true, font: FONT, size: SZ_NOTICE }),
      ],
    })
  );

  // Echeance
  children.push(
    new Paragraph({
      spacing: { after: 90 },
      children: [
        new TextRun({ text: "A l\u2019échéance de votre bail prenant fin\u00A0le\u00A0: ", font: FONT, size: SZ_NOTICE }),
        new TextRun({ text: d.leaseEndDate, bold: true, font: FONT, size: SZ_NOTICE }),
      ],
    })
  );

  // Conditions header
  children.push(
    new Paragraph({
      spacing: { after: 80 },
      children: [new TextRun({ text: "Certaines conditions en seront modifiées\u00A0:", bold: true, font: FONT, size: SZ_NOTICE })],
    })
  );

  // Bullet 1: rent
  if (d.pendingTal) {
    const SZ_PENDING = 19; // slightly smaller than SZ_NOTICE so this longer FR sentence fits 2 lines, not 3
    children.push(
      bullet([
        { text: "● Votre loyer pour le bail se terminant le\u00A0", bold: true, size: SZ_PENDING },
        { text: `${d.leaseEndDate}`, bold: true, size: SZ_PENDING },
        { text: ", faisant présentement l'objet d'une demande en fixation de loyer, sera augmenté de ", size: SZ_PENDING },
        { text: `${fmtPercent(increasePercent)} %`, bold: true, italics: true, size: SZ_PENDING },
        { text: " du loyer, ce dernier devant être déterminé par le Tribunal.", bold: true, italics: true, size: SZ_PENDING },
      ])
    );
  } else {
    children.push(
      bullet([
        { text: "● Votre loyer\u00A0: ", bold: true },
        { text: `${fmtMoney(d.currentRent, "[Current Rent]")} $/mois, sera ajusté à\u00A0: ` },
        { text: `${fmtMoney(d.newRent, "[New Rent]")} $/mois`, bold: true, italics: true },
        { text: `, augmentation de ${fmtMoney(increaseAmount, "[Increase Amount]")}$ (${fmtPercent(increasePercent)}%)`, bold: true, italics: true },
      ])
    );
  }

  // Bullet 2: term
  children.push(
    bullet([
      { text: "● Votre nouveau terme sera\u00A0de\u00A0: ", bold: true },
      { text: `${d.newTermStart} au ${d.newTermEnd} (${d.termMonths} mois)`, bold: true },
    ])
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

  // Accusé de réception (fixed, small) — sits above the statutory boilerplate
  children.push(
    new Paragraph({
      tabStops: [{ type: "right", position: 10440 }],
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: "Accusé de réception par le locataire, à être signé seulement si remis en main propre.",
          bold: true,
          font: FONT,
          size: SZ_FIXED,
        }),
        new TextRun({ text: "\tDate\u00A0: ", font: FONT, size: SZ_FIXED }),
        new TextRun({ text: "____________________", font: FONT, size: SZ_FIXED }),
      ],
    })
  );
  children.push(p("", { spacingAfter: 0 }));
  children.push(
    new Paragraph({
      children: [
        new TextRun({ text: "Signé\u00A0: ", font: FONT, size: SZ_FIXED }),
        new TextRun({ text: "_______________________________________________________________", font: FONT, size: SZ_FIXED }),
      ],
    })
  );

  children.push(p("", { spacingAfter: 160, size: 4 }));

  // ---- Fixed statutory boilerplate: set smaller and tighter ----
  children.push(
    boxedParagraphs([
      p(
        "Avis au locataire\u00A0: SI VOUS REFUSEZ la ou les modifications ou SI VOUS DÉMÉNAGEZ à la fin du bail, VOUS DEVEZ RÉPONDRE par ÉCRIT à cet avis dans le MOIS de sa réception.",
        { bold: true, italic: true, spacingAfter: 50 }
      ),
      new Paragraph({
        indent: { left: 300 },
        spacing: { after: 80 },
        children: [
          new TextRun({ text: "\u27A2 SINON LE BAIL SERA RENOUVELÉ AUX NOUVELLES CONDITIONS.", bold: true, italics: true, font: FONT, size: SZ_FIXED }),
        ],
      }),
      p("Le locataire qui reçoit cet avis a le choix entre TROIS réponses\u00A0:", { italic: true, spacingAfter: 50 }),
      ...[
        "J'accepte le renouvellement du bail avec ses modifications;",
        "Je refuse les modifications proposées et je renouvelle mon bail;",
        "Je ne renouvellerai pas mon bail et je quitterai le logement à la fin du bail.",
      ].map(
        (t) =>
          new Paragraph({
            indent: { left: 300 },
            spacing: { after: 50 },
            children: [new TextRun({ text: `\u27A2 ${t}`, italics: true, font: FONT, size: SZ_FIXED })],
          })
      ),
      p(
        "Le locataire qui refuse les modifications ou qui a l'intention de quitter le logement à la fin du bail doit aviser le locateur dans le mois de la réception de l'avis de modification du bail. S'il omet de le faire, il est réputé avoir accepté la reconduction du bail aux conditions proposées par le locateur. Le refus des modifications proposées oblige le locataire à quitter le logement à la fin du bail dans les cas suivants (art. 1945 et 1955 C.c.Q.)\u00A0:",
        { italic: true, spacingAfter: 50 }
      ),
      ...[
        "la section du bail relative aux restrictions au droit à la fixation du loyer et à la modification du bail indique que le logement est situé dans une coopérative d'habitation dont le locataire est membre;",
        "la section du bail relative aux restrictions au droit à la fixation du loyer et à la modification du bail indique que le logement est situé dans un immeuble construit ou dont l'affectation a été changée depuis cinq ans ou moins.",
      ].map(
        (t) =>
          new Paragraph({
            indent: { left: 300 },
            spacing: { after: 50 },
            children: [new TextRun({ text: `\u25AA ${t}`, italics: true, font: FONT, size: SZ_FIXED_SUB })],
          })
      ),
      p(
        "Dans ce dernier cas, si le bail a été conclu après le 20 février 2024 et que l'immeuble était prêt à l'usage auquel il est destiné après cette date, le locateur doit également, pour invoquer la restriction au droit à la fixation du loyer à l'encontre du locataire, indiquer au bail le loyer maximal qu'il pourra imposer dans les 5 années qui suivent la date à laquelle l'immeuble était prêt à l'habitation.",
        { italic: true, size: SZ_FIXED_SUB, spacingAfter: 50 }
      ),
      p(
        "Pour faciliter la négociation d'une entente sur l'augmentation de loyer, il est possible d'utiliser l'outil de calcul mis à votre disposition dans la section \u00AB Bail/Reconduction du bail et fixation de loyer \u00BB du site Web du Tribunal administratif du logement (www.tal.gouv.qc.ca). Si le locataire refuse les modifications proposées, telle une augmentation de loyer, le locateur peut, dans le mois de la réception de l'avis de refus, s'adresser au Tribunal administratif du logement pour faire fixer le loyer ou faire statuer sur toute autre modification du bail. Le locataire et le locateur devront alors respecter la décision du Tribunal. Si le locateur ne s'adresse pas au Tribunal dans le mois suivant le refus, le bail est renouvelé au même loyer et aux mêmes autres conditions.",
        { italic: true, spacingAfter: 50 }
      ),
      p(
        "Les frais liés à la demande du locateur sont à sa charge. Le Tribunal a toutefois la discrétion d'ordonner au locataire de rembourser ces frais, notamment lorsque le Tribunal accorde une augmentation au moins égale à celle demandée par le locateur dans l'avis de modification du bail et que celui-ci avait, avant le dépôt de son recours, permis au locataire d'avoir accès à des données pertinentes afin de prendre une décision éclairée sur l'augmentation. D'autres conditions peuvent s'appliquer selon les circonstances.",
        { italic: true, spacingAfter: 0 }
      ),
    ])
  );

  children.push(p("", { spacingAfter: 340, size: 4 }));

  // Entity + signature block (mid-tier) — at the very bottom, below the statutory boilerplate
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
          new TextRun({ text: "Signé\u00A0: ", italics: true, font: FONT, size: SZ_MID }),
          new ImageRun({
            type: "png",
            data: d.signatureImage,
            transformation: { width: 130, height: 46 },
          }),
        ],
      })
    );
  } else {
    children.push(
      new Paragraph({
        spacing: { after: 40 },
        children: [
          new TextRun({ text: "Signé\u00A0: ", italics: true, font: FONT, size: SZ_MID }),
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

module.exports = { buildFrenchNotice };
