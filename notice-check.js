// notice-check.js — what to look at before a renewal notice goes to a tenant: blanks that
// would print as "[New Rent]", and dates outside the legal notice period.

const isDate = (v) => v instanceof Date && !isNaN(v);
const blank = (v) => v === undefined || v === null || String(v).trim() === "";
const isAmount = (v) => typeof v === "number" && Number.isFinite(v) && v > 0;
const list = (items) => items.length < 2 ? items.join("") : items.slice(0, -1).join(", ") + " and " + items[items.length - 1];
const show = (d) => d.toLocaleDateString("en-CA", { year: "numeric", month: "long", day: "numeric" });
const day = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());

// Months before a date. The last day of a month stays a last day: June 30 less 3 is March 31.
function monthsBefore(date, n) {
  const last = (y, m) => new Date(y, m + 1, 0).getDate();
  const y = date.getFullYear(), m = date.getMonth();
  const target = new Date(y, m - n, 1);
  const end = last(target.getFullYear(), target.getMonth());
  const d = date.getDate() === last(y, m) ? end : Math.min(date.getDate(), end);
  return new Date(target.getFullYear(), target.getMonth(), d);
}

// C.c.Q. art. 1942: 3 to 6 months before the end of a lease of 12 months or more, 1 to 2
// months for a shorter one. The current lease's length isn't asked for, so both are named.
function timingIssue(noticeDate, leaseEnd) {
  const notice = day(noticeDate), end = day(leaseEnd);
  if (notice >= end) return `the notice date (${show(notice)}) is not before the end of the lease (${show(end)})`;
  const opens = monthsBefore(end, 6), closes = monthsBefore(end, 3);
  if (notice >= opens && notice <= closes) return null;
  const period = `For a lease of 12 months or more ending ${show(end)}, the notice must be given between ${show(opens)} and ${show(closes)}`;
  if (notice < opens) return `the notice date (${show(notice)}) is too early. ${period}`;
  const short = notice >= monthsBefore(end, 2) && notice <= monthsBefore(end, 1);
  return `the notice date (${show(notice)}) is ${short ? "only on time if the current lease is shorter than 12 months" : "too late"}. ${period}`;
}

/** Issues for one row. d: coerceRow()'s output, with the sender and signature applied. */
function checkNotice(d) {
  const issues = [];
  const missing = [];
  const need = (value, label) => { if (blank(value)) missing.push(label); };
  if (d.pendingTal) {
    if (!isAmount(d.increasePercent)) missing.push("increase percent");
  } else {
    if (!isAmount(d.currentRent)) missing.push("current rent");
    if (!isAmount(d.newRent)) missing.push("new rent");
  }
  need(d.dates.notice, "notice date");
  need(d.dates.leaseEnd, "lease end date");
  need(d.streetAddress, "address");
  need(d.city, "city");
  need(d.postalCode, "postal code");
  need(d.dates.termStart, "new term start");
  need(d.dates.termEnd, "new term end");
  need(d.termMonths, "term length");
  need(d.entityName, "company name");
  need(d.entityAddress, "company address");
  need(d.signatoryName, "sender name");
  if (blank(d.contactPhone) && blank(d.contactEmail)) missing.push("sender phone or email");
  if (missing.length) issues.push(`missing ${list(missing)}`);
  if (!d.signatureImage) issues.push('no signature image, so "[Signature]" will be printed');

  if (!d.pendingTal && isAmount(d.currentRent) && isAmount(d.newRent) && d.newRent < d.currentRent) {
    issues.push(`the new rent ($${d.newRent}) is lower than the current rent ($${d.currentRent})`);
  }
  if (!["FR", "EN"].includes(d.language)) issues.push(`the language "${d.language}" is not FR or EN, so the notice will be in French`);

  const { notice, leaseEnd, termStart } = d.dates;
  if (isDate(notice) && isDate(leaseEnd)) {
    const timing = timingIssue(notice, leaseEnd);
    if (timing) issues.push(timing);
  } else if (!blank(notice) && !blank(leaseEnd)) {
    issues.push("the notice date or lease end is typed as text, so the notice period couldn't be checked");
  }
  if (isDate(leaseEnd) && isDate(termStart)) {
    const next = new Date(leaseEnd.getFullYear(), leaseEnd.getMonth(), leaseEnd.getDate() + 1);
    if (+day(termStart) !== +next) issues.push(`the new term starts ${show(termStart)}, not the day after the lease ends`);
  }
  return issues;
}

/** One line per distinct issue: something true of every notice is said once, not per tenant. */
function summarize(checked) {
  const byIssue = new Map();
  for (const { tenant, issues } of checked) {
    for (const i of issues) byIssue.set(i, [...(byIssue.get(i) || []), tenant]);
  }
  return [...byIssue].map(([issue, tenants]) => {
    const who = checked.length > 1 && tenants.length === checked.length ? `All ${checked.length} notices`
      : tenants.length > 3 ? `${tenants.slice(0, 3).join(", ")} and ${tenants.length - 3} more` : list(tenants);
    return `${who}: ${issue}.`;
  });
}

module.exports = { checkNotice, summarize, timingIssue, monthsBefore };
