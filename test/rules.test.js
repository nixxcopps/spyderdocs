const test = require("node:test");
const assert = require("node:assert/strict");
const { calculate, InputError } = require("../fixation");
const { checkNotice, summarize, timingIssue, monthsBefore } = require("../notice-check");

const building = { currentRent: 1000, ipcPct: 3.1, totalUnits: 10, rentedUnits: 10, rentedTotalRent: 10000 };
const total = (extra) => calculate({ ...building, ...extra }).total;

test("base percentage only", () => {
  assert.equal(total().newRent, 1031);
});
test("only the part of a tax increase above the base percentage counts, on the unit's share", () => {
  // 20,000 / 12 x 10% share = 166.67 a month; 10% - 3.1% = 6.9%
  assert.equal(total({ taxMunicipalPrior: 20000, taxMunicipalCurrent: 22000 }).taxesInsAdjMonthly, 11.5);
  assert.equal(total({ insurancePrior: 10000, insuranceCurrent: 10200 }).taxesInsAdjMonthly, 0);
});
test("a decrease applies in full", () => {
  assert.equal(total({ taxSchoolPrior: 12000, taxSchoolCurrent: 10800 }).taxesInsAdjMonthly, -10);
});
test("repairs count at 5% a year, net of aid", () => {
  assert.equal(total({ majorRepairs: [{ amount: 12000 }] }).repairsAdjMonthly, 5);
  assert.equal(total({ majorRepairs: [{ amount: 12000, aid: 6000 }] }).repairsAdjMonthly, 2.5);
  assert.equal(total({ majorRepairs: [{ amount: 1200, units: 1 }] }).repairsAdjMonthly, 5);
  assert.equal(total({ majorRepairs: [{ amount: 12000, units: 2, unitsRent: 2500 }] }).repairsAdjMonthly, 20);
});
test("shares follow rent, not the number of units", () => {
  const r = calculate({ ...building, rentedTotalRent: 7000, vacantTotalRent: 1000, commercialTotalRent: 1500, otherIncome: 6000 });
  assert.equal(r.share, 0.1);
});
test("rounds the final rent to the nearest dollar", () => {
  assert.equal(total({ currentRent: 1050 }).roundedRent, 1083); // 1082.55
});
test("asks for what is missing instead of guessing", () => {
  assert.throws(() => calculate({ ...building, taxMunicipalCurrent: 100 }), InputError);
  assert.throws(() => calculate({ currentRent: 1000, taxMunicipalCurrent: 100, taxMunicipalPrior: 90 }), InputError);
  assert.throws(() => calculate({}), InputError);
});

const d = (y, m, day) => new Date(y, m - 1, day);
test("notice period for a June 30 lease end is December 31 to March 31", () => {
  assert.deepEqual(monthsBefore(d(2027, 6, 30), 6), d(2026, 12, 31));
  assert.deepEqual(monthsBefore(d(2027, 8, 31), 6), d(2027, 2, 28));
  assert.equal(timingIssue(d(2026, 12, 31), d(2027, 6, 30)), null);
  assert.equal(timingIssue(d(2027, 3, 31), d(2027, 6, 30)), null);
  assert.match(timingIssue(d(2026, 12, 30), d(2027, 6, 30)), /too early/);
  assert.match(timingIssue(d(2027, 4, 1), d(2027, 6, 30)), /too late/);
  assert.match(timingIssue(d(2027, 5, 15), d(2027, 6, 30)), /shorter than 12 months/);
  assert.match(timingIssue(d(2027, 7, 1), d(2027, 6, 30)), /not before/);
});

const good = {
  tenantName: "A", language: "FR", currentRent: 1000, newRent: 1031, streetAddress: "1 Rue A", city: "Laval", postalCode: "H7T 0B7",
  termMonths: 12, entityName: "Co", entityAddress: "2 Rue B", signatoryName: "S", contactPhone: "1", signatureImage: Buffer.from("x"),
  dates: { notice: d(2027, 2, 1), leaseEnd: d(2027, 6, 30), termStart: d(2027, 7, 1), termEnd: d(2028, 6, 30) },
};
test("a complete, on-time notice has no issues", () => assert.deepEqual(checkNotice(good), []));
test("blank and lower rents are reported", () => {
  assert.deepEqual(checkNotice({ ...good, newRent: undefined }), ["missing new rent"]);
  assert.match(checkNotice({ ...good, newRent: 900 })[0], /lower/);
  assert.deepEqual(checkNotice({ ...good, pendingTal: true, newRent: undefined, currentRent: undefined, increasePercent: 5 }), []);
});
test("a shared issue is listed once", () => {
  const all = ["A", "B", "C", "D"].map((tenant) => ({ tenant, issues: ["x"] }));
  assert.deepEqual(summarize(all), ["All 4 notices: x."]);
});
test("the French notice reproduces the regulation's Schedule I wording", () => {
  // T-15.01, r. 1.1, annexe I: phrases the notice once paraphrased.
  const { buildFrenchNotice } = require("../templates/fr");
  const text = JSON.stringify(buildFrenchNotice({}));
  for (const phrase of [
    "a le choix entre 3 réponses",
    "Je ne renouvelle pas mon bail et je quitterai le logement à la fin du bail.",
    "doit en aviser le locateur dans le mois",
    "oblige toutefois le locataire à quitter",
    "depuis 5 ans ou moins",
    "avoir accès aux données pertinentes",
  ]) assert.ok(text.includes(phrase), phrase);
});
