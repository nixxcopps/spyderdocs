// fixation.js — TAL Rent Fixation (TAL-004) calculation engine.
// Implements the 2026 TAL rent-adjustment formula for a single unit.

const IPC_2026 = 3.10;

/**
 * Calculate the full rent adjustment.
 *
 * @param {Object} params
 * @param {number} params.currentRent - monthly rent of the target unit
 * @param {number} params.ipcPct - IPC percentage (e.g. 3.10)
 * @param {number} params.totalUnits - total units in the building
 * @param {number} [params.rentedUnits] - rented dwelling units count
 * @param {number} [params.rentedTotalRent] - total monthly rent of rented dwellings
 * @param {number} [params.vacantUnits] - vacant dwelling units count
 * @param {number} [params.vacantTotalRent] - notional rent of vacant dwellings
 * @param {number} [params.commercialUnits] - non-residential units count
 * @param {number} [params.commercialTotalRent] - total monthly rent of commercial spaces
 * @param {number} params.taxMunicipalCurrent
 * @param {number} params.taxMunicipalPrior
 * @param {number} params.taxSchoolCurrent
 * @param {number} params.taxSchoolPrior
 * @param {number} params.insuranceCurrent
 * @param {number} params.insurancePrior
 * @param {Array} params.majorRepairs
 */
function calculate(params) {
  const {
    currentRent = 0, ipcPct = IPC_2026, totalUnits = 1,
    address = "", unit = "",
    rentedUnits = 0, rentedTotalRent = 0,
    vacantUnits = 0, vacantTotalRent = 0,
    commercialUnits = 0, commercialTotalRent = 0,
    taxMunicipalCurrent = 0, taxMunicipalPrior = 0,
    taxSchoolCurrent = 0, taxSchoolPrior = 0,
    insuranceCurrent = 0, insurancePrior = 0,
    majorRepairs = [],
  } = params;

  const rent = Math.max(0, currentRent);

  // ── Rent roll summary ──
  const effectiveUnits = Math.max(1, totalUnits + Math.max(0, commercialUnits));
  const totalRentedRent = rentedTotalRent + vacantTotalRent + commercialTotalRent;
  const avgRentPerUnitDwelling = totalUnits > 0 ? totalRentedRent / totalUnits : 0;
  const rentRoll = {
    rentedUnits: Math.max(0, rentedUnits),
    rentedTotalRent: Math.max(0, rentedTotalRent),
    vacantUnits: Math.max(0, vacantUnits),
    vacantTotalRent: Math.max(0, vacantTotalRent),
    commercialUnits: Math.max(0, commercialUnits),
    commercialTotalRent: Math.max(0, commercialTotalRent),
    totalMonthlyRent: round2(totalRentedRent),
    annualRentRoll: round2(totalRentedRent * 12),
  };

  // 1. Base IPC adjustment
  const baseAdjMonthly = rent * (ipcPct / 100);
  const baseAdjAnnual = baseAdjMonthly * 12;

  // 2. Taxes & insurance
  const pct = (cur, prev) => prev > 0 ? (cur - prev) / prev : 0;

  const pctMunTax = pct(taxMunicipalCurrent, taxMunicipalPrior);
  const pctSchTax = pct(taxSchoolCurrent, taxSchoolPrior);
  const pctInsur  = pct(insuranceCurrent, insurancePrior);

  const taxAdjMonthly = (pctMunTax * rent * 0.25) / Math.max(1, effectiveUnits);
  const taxSchAdjMonthly = (pctSchTax * rent * 0.25) / Math.max(1, effectiveUnits);
  const insAdjMonthly = (pctInsur * rent * 0.25) / Math.max(1, effectiveUnits);
  const taxesInsAdjMonthly = taxAdjMonthly + taxSchAdjMonthly + insAdjMonthly;

  // 3. Major repairs
  let repairsAdjMonthly = 0;
  const repairDetails = (majorRepairs || []).map(r => {
    const net = Math.max(0, (r.amount || 0) - (r.aid || 0));
    const amortized = net / Math.max(1, (r.units || 1)) / 10;
    const monthly = amortized / 12;
    repairsAdjMonthly += monthly;
    return {
      description: r.description || '', amount: r.amount || 0, aid: r.aid || 0, net,
      units: r.units || 1, monthlyAdjustment: round2(monthly),
    };
  });

  // Totals
  const totalAdjMonthly = round2(baseAdjMonthly + taxesInsAdjMonthly + repairsAdjMonthly);
  const newRent = round2(rent + totalAdjMonthly);

  return {
    inputs: { address, unit, currentRent, ipcPct, totalUnits, rentedUnits, rentedTotalRent, vacantUnits, vacantTotalRent, commercialUnits, commercialTotalRent, taxMunicipalCurrent, taxMunicipalPrior, taxSchoolCurrent, taxSchoolPrior, insuranceCurrent, insurancePrior },
    rentRoll,
    base: { ipcPct, baseAdjMonthly: round2(baseAdjMonthly), baseAdjAnnual: round2(baseAdjAnnual) },
    taxesInsurance: {
      municipalTaxPct: round4(pctMunTax), schoolTaxPct: round4(pctSchTax), insurancePct: round4(pctInsur),
      taxAdjMonthly: round2(taxAdjMonthly), taxSchAdjMonthly: round2(taxSchAdjMonthly),
      insAdjMonthly: round2(insAdjMonthly), taxesInsTotalMonthly: round2(taxesInsAdjMonthly),
    },
    repairs: repairDetails,
    repairsAdjMonthly: round2(repairsAdjMonthly),
    total: {
      baseAdjMonthly: round2(baseAdjMonthly),
      taxesInsAdjMonthly: round2(taxesInsAdjMonthly),
      repairsAdjMonthly: round2(repairsAdjMonthly),
      totalAdjMonthly, newRent,
      increasePct: rent > 0 ? round4(totalAdjMonthly / rent) : 0,
    },
  };
}

function round2(n) { return Math.round(n * 100) / 100; }
function round4(n) { return Math.round(n * 10000) / 10000; }

module.exports = { calculate, IPC_2026 };