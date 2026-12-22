// Core merge logic for Nixx-Global Renewal Template ver_1.
// Used by both generate.js (CLI) and server.js (web UI) so the two never drift apart.
const fs = require("fs");
const path = require("path");
const XLSX = require("xlsx");
const { Document, Packer } = require("docx");
const { checkNotice, summarize } = require("./notice-check");
const { buildFrenchNotice } = require("./templates/fr");
let buildEnglishNotice;
try {
  ({ buildEnglishNotice } = require("./templates/en"));
} catch (e) {
  buildEnglishNotice = null; // English template not yet available
}

const TEMPLATE_NAME = "Nixx-Global Renewal Template ver_1";

function sanitizeFilename(s) {
  return String(s).replace(/[\\/:*?"<>|]/g, "").trim();
}

const FR_MONTHS = [
  "janvier", "février", "mars", "avril", "mai", "juin",
  "juillet", "août", "septembre", "octobre", "novembre", "décembre",
];

function formatDate(v, language, fallback) {
  if (v instanceof Date && !isNaN(v)) {
    const day = v.getDate();
    const year = v.getFullYear();
    if (language === "EN") {
      const month = v.toLocaleDateString("en-CA", { month: "long" });
      return `${month} ${day}, ${year}`;
    }
    const month = FR_MONTHS[v.getMonth()];
    return day === 1 ? `1er ${month} ${year}` : `${day} ${month} ${year}`;
  }
  if (typeof v === "string" && v.trim() !== "") return v;
  return fallback;
}

function isoDate(v, fallback) {
  // Filename-safe, sortable date (YYYY-MM-DD). Falls back to the raw text if it
  // isn't a real date (e.g. a placeholder like "[Notice Date]" left in the sheet).
  if (v instanceof Date && !isNaN(v)) {
    const y = v.getFullYear();
    const m = String(v.getMonth() + 1).padStart(2, "0");
    const d = String(v.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  if (typeof v === "string" && v.trim() !== "") return v;
  return fallback;
}

function coerceRow(row) {
  // Normalizes an Excel row (object keyed by header) into the data shape the templates expect.
  // For numeric fields, keep the original text (e.g. a "[Current Rent]" placeholder) whenever
  // it isn't actually a number, instead of collapsing it to NaN/undefined.
  const numOrRaw = (v) => {
    if (v === undefined || v === "") return undefined;
    const n = Number(v);
    return Number.isFinite(n) ? n : v;
  };
  // Missing columns -> empty string (not undefined) so templates never print "undefined".
  const s = (v) => (v === undefined || v === null ? "" : v);
  // Header-tolerant lookup: exact key first, then whitespace-normalized. Excel produces
  // wrapped headers like "Pending TAL\n Rent Fixation" when a cell is wrapped; sheet_to_json
  // keeps those newlines in the row keys, so we match by collapsing whitespace.
  const cell = (name) => {
    if (row[name] !== undefined) return row[name];
    const norm = String(name).replace(/\s+/g, " ").trim();
    for (const k of Object.keys(row)) {
      if (String(k).replace(/\s+/g, " ").trim() === norm) return row[k];
    }
    return undefined;
  };
  const language = String(cell("Language") || "FR").toUpperCase();
  return {
    language,
    // As entered, for the checks in notice-check.js.
    dates: {
      notice: cell("Notice Date"), leaseEnd: cell("Current Lease End Date"),
      termStart: cell("New Term Start"), termEnd: cell("New Term End"),
    },
    noticeDate: formatDate(cell("Notice Date"), language, "[Notice Date]"),
    noticeDateFilename: isoDate(cell("Notice Date"), "NoticeDate"),
    tenantName: cell("Tenant Name"),
    unitNumber: cell("Unit Number") || "",
    addressNumber: cell("Address Number") || "",
    streetName: cell("Street Name"),
    streetAddress: `${cell("Address Number") || ""} ${cell("Street Name") || ""}`.trim(),
    city: cell("City"),
    province: cell("Province") || "QC",
    postalCode: cell("Postal Code"),
    leaseEndDate: formatDate(cell("Current Lease End Date"), language, "[Current Lease End Date]"),
    currentRent: numOrRaw(cell("Current Rent")),
    newRent: numOrRaw(cell("New Rent")),
    increaseAmount: numOrRaw(cell("Increase Amount")), // legacy column; auto-calculated from rents if absent
    // Percent entered as a fraction (0.05) means 5% — normalize to a percent.
    increasePercent: (() => {
      const v = numOrRaw(cell("Increase Percent (only if Pending TAL = Yes)") ?? cell("Increase Percent"));
      return typeof v === "number" && v > 0 && v <= 1 ? v * 100 : v;
    })(),
    newTermStart: formatDate(cell("New Term Start"), language, "[New Term Start]"),
    newTermEnd: formatDate(cell("New Term End"), language, "[New Term End]"),
    termMonths: cell("Term Length (months)"),
    entityName: s(cell("Entity Name")),
    entityAddress: s(cell("Entity Address")),
    signatoryName: s(cell("Signatory Name")),
    signatoryTitle: s(cell("Signatory Title")),
    contactPhone: s(cell("Contact Phone")),
    contactEmail: s(cell("Contact Email")),
    signatureImagePath: cell("Signature Image Path") || null,
    pendingTal: /^(y|yes|true|oui|1)$/i.test(String(cell("Pending TAL Rent Fixation") || "").trim()),
  };
}

// A row in the shape the templates expect, with the batch-level sender and signature
// applied. Null for a blank row.
function prepareRow(raw, baseDir, signatureImage, sender) {
  const d = coerceRow(raw);
  if (!d.tenantName) return null;

  // Batch-level sender (filled on the site) overrides the per-row sender columns.
  if (sender) {
    for (const k of ["entityName", "entityAddress", "signatoryName", "signatoryTitle", "contactPhone", "contactEmail"]) {
      if (sender[k]) d[k] = sender[k];
    }
  }

  // Batch-level signature (uploaded at request time) wins and applies to every notice.
  // The per-row "Signature Image Path" column is only a legacy fallback (old sheets / CLI).
  if (signatureImage && signatureImage.length) {
    d.signatureImage = signatureImage;
    d.signatureImagePath = null;
  } else {
    const sigPath = d.signatureImagePath ? path.resolve(baseDir, d.signatureImagePath) : null;
    d.signatureImage = sigPath && fs.existsSync(sigPath) ? fs.readFileSync(sigPath) : undefined;
  }
  return d;
}

// What to look at before these rows are sent to tenants, as readable lines.
function checkRows(rows, assetsDir, signatureImage, sender) {
  const notices = rows.map((raw) => prepareRow(raw, assetsDir || ".", signatureImage, sender)).filter(Boolean);
  return summarize(notices.map((d) => ({ tenant: d.tenantName, issues: checkNotice(d) })));
}

/**
 * Reads an Excel data sheet and writes one .docx per row into outDir.
 * @param {string} dataFile - path to the .xlsx data sheet
 * @param {string} outDir - directory to write generated .docx files into
 * @param {string} [assetsDir] - directory to resolve "Signature Image Path" values against
 *   (defaults to the data file's own directory, matching the CLI's original behaviour)
 * @param {Buffer} [signatureImage] - optional batch-level signature image (PNG bytes)
 *   uploaded at request time; when provided it is applied to EVERY notice and the
 *   per-row "Signature Image Path" column is ignored (legacy fallback only).
 * @param {Object} [sender] - optional batch-level sender/landlord details filled on the
 *   site (entityName, entityAddress, signatoryName, signatoryTitle, contactPhone,
 *   contactEmail). When provided, non-empty values override the per-row columns of the
 *   same name (which remain as a legacy fallback for old sheets / CLI).
 * @returns {Promise<{count: number, files: string[], warnings: string[]}>}
 */
async function generateRows(rows, outDir, assetsDir, signatureImage, sender) {
  fs.mkdirSync(outDir, { recursive: true });
  const baseDir = assetsDir || ".";

  let count = 0;
  const files = [];
  const warnings = [];
  const summary = { talStandard: 0, talPending: 0, langs: {} };

  for (const raw of rows) {
    const d = prepareRow(raw, baseDir, signatureImage, sender);
    if (!d) continue; // skip blank rows
    if (d.signatureImagePath && !d.signatureImage) {
      warnings.push(`${d.tenantName}: signature image "${d.signatureImagePath}" not found, using placeholder.`);
    }

    let children;
    if (d.language === "EN") {
      if (!buildEnglishNotice) {
        warnings.push(`Skipped ${d.tenantName}: English template not available.`);
        continue;
      }
      children = buildEnglishNotice(d);
    } else {
      children = buildFrenchNotice(d);
    }
    // Count what actually got generated (after skips) for usage stats.
    if (d.pendingTal) summary.talPending++; else summary.talStandard++;
    summary.langs[d.language] = (summary.langs[d.language] || 0) + 1;

    const doc = new Document({
      title: TEMPLATE_NAME,
      subject:
        d.language === "EN"
          ? "Notice of Rent Increase / Lease Modification"
          : "Avis d'augmentation de loyer / modification du bail",
      creator: d.entityName || "Villatella",
      description: `Generated from ${TEMPLATE_NAME}`,
      sections: [
        {
          properties: {
            page: {
              size: { width: 12240, height: 15840 }, // 8.5 x 11 (letter)
              margin: { top: 1080, bottom: 1080, left: 850, right: 850 },
            },
          },
          children,
        },
      ],
    });

    const buffer = await Packer.toBuffer(doc);
    const status = d.pendingTal ? "PendingTAL" : "Standard";
    // Filename lead: with a unit -> "101-3320" (unit-address number); without -> full street address.
    const addrLead = d.unitNumber && d.addressNumber ? `${d.unitNumber}-${d.addressNumber}` : d.streetAddress;
    const fname = `${sanitizeFilename(addrLead)}_${sanitizeFilename(
      d.tenantName
    )}_${d.language}_${status}_${sanitizeFilename(d.noticeDateFilename)}.docx`;
    const fpath = path.join(outDir, fname);
    fs.writeFileSync(fpath, buffer);
    files.push(fpath);
    count++;
  }

  return { count, files, warnings, summary };
}

function readRows(dataFile) {
  const wb = XLSX.readFile(dataFile, { cellDates: true });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(sheet, { defval: "" });
}

async function generateNotices(dataFile, outDir, assetsDir, signatureImage, sender) {
  return generateRows(readRows(dataFile), outDir, assetsDir, signatureImage, sender);
}

module.exports = { generateNotices, generateRows, readRows, checkRows, TEMPLATE_NAME, sanitizeFilename };
