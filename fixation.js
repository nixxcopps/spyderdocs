// fixation.js — rent adjustment for one dwelling under Quebec's Regulation respecting the
// criteria for the fixing of rent (T-15.01, r. 2) as in force since January 1, 2026:
//   s. 3.1  base percentage (published each January by the TAL) x the rent
//   s. 4    taxes and insurance: each item's variation, less the base percentage when the
//           variation is positive, x the dwelling's monthly share of the earlier amount
//   s. 3(5) major repairs: 5% a year of the cost, net of aid (s. 13)
//   s. 5    dwelling's share = its rent / the building's income
//   s. 15.1 the fixed rent is rounded to the nearest dollar

// Latest published base percentage. Update both when the TAL publishes a new one.
const BASE_PCT = 3.10;
const BASE_PCT_PERIOD = "leases starting April 2, 2026 to April 1, 2027";
const REPAIR_RATE = 0.05;

// A problem the person can fix; the message is shown on the page.
class InputError extends Error {}

const num = (v) => (Number.isFinite(Number(v)) ? Math.max(0, Number(v)) : 0);

function calculate(params) {
  const p = params || {};
  const inputs = { address: String(p.address || ""), unit: String(p.unit || "") };
  for (const k of [
    "currentRent", "totalUnits", "rentedUnits", "rentedTotalRent", "vacantUnits", "vacantTotalRent",
    "commercialUnits", "commercialTotalRent", "otherIncome", "taxMunicipalCurrent", "taxMunicipalPrior",
    "taxSchoolCurrent", "taxSchoolPrior", "insuranceCurrent", "insurancePrior",
  ]) inputs[k] = num(p[k]);
  const basePct = p.ipcPct === undefined || p.ipcPct === null || p.ipcPct === "" ? BASE_PCT : num(p.ipcPct);
  inputs.ipcPct = basePct;
  const rent = inputs.currentRent;
  if (!rent) throw new InputError("Enter the current monthly rent.");

  const totalMonthlyRent = inputs.rentedTotalRent + inputs.vacantTotalRent + inputs.commercialTotalRent;
  const annualIncome = totalMonthlyRent * 12 + inputs.otherIncome;
  const items = [
    ["Municipal taxes", inputs.taxMunicipalCurrent, inputs.taxMunicipalPrior],
    ["School taxes", inputs.taxSchoolCurrent, inputs.taxSchoolPrior],
    ["Insurance", inputs.insuranceCurrent, inputs.insurancePrior],
  ];
  const repairsIn = (Array.isArray(p.majorRepairs) ? p.majorRepairs : []).filter((r) => num(r?.amount) > 0);
  const single = inputs.totalUnits === 1 && !inputs.commercialUnits && !inputs.commercialTotalRent && !inputs.otherIncome;

  for (const [label, cur, prior] of items) {
    if (!cur !== !prior) throw new InputError(`${label}: enter the amounts for both years, or leave both blank.`);
  }
  const needsShare = items.some(([, cur]) => cur) || repairsIn.some((r) => !num(r.units));
  if (needsShare && !single) {
    if (!totalMonthlyRent) {
      throw new InputError("Enter the building's monthly rents. They set this unit's share of taxes, insurance and repairs.");
    }
    if (totalMonthlyRent < rent) {
      throw new InputError("The building's monthly rents add up to less than this unit's rent. Include this unit in the totals.");
    }
  }
  const share = single ? 1 : annualIncome ? Math.min(1, (rent * 12) / annualIncome) : 0;

  // 1. Base percentage
  const baseAdj = rent * (basePct / 100);

  // 2. Taxes and insurance. A decrease is applied in full: s. 4 only subtracts the base
  // percentage from positive variations.
  const taxItems = items.map(([label, current, prior]) => {
    const variationPct = prior ? ((current - prior) / prior) * 100 : 0;
    const appliedPct = variationPct > 0 ? Math.max(0, variationPct - basePct) : variationPct;
    const unitMonthly = (prior / 12) * share;
    return { label, current, prior, variationPct, appliedPct, unitMonthly, monthly: unitMonthly * (appliedPct / 100) };
  });
  const taxesInsAdj = taxItems.reduce((sum, t) => sum + t.monthly, 0);

  // 3. Major repairs. Blank units = whole building. For work on some dwellings only, the
  // share is this rent over those dwellings' rents; without those rents, split evenly.
  const notes = [];
  const repairs = repairsIn.map((r) => {
    const amount = num(r.amount);
    const aid = num(r.aid);
    const units = Math.floor(num(r.units));
    const unitsRent = num(r.unitsRent);
    const description = String(r.description || "");
    let part = share;
    if (units === 1) part = 1;
    else if (units > 1 && unitsRent) {
      if (unitsRent < rent) throw new InputError(`Repair "${description || amount}": the rent of the units affected must include this unit's rent.`);
      part = rent / unitsRent;
    } else if (units > 1) {
      part = 1 / units;
      notes.push(`"${description || "Repair"}" is split evenly between ${units} units. Enter those units' total rent for the exact share.`);
    }
    const net = Math.max(0, amount - aid);
    return { description, amount, aid, net, units, share: part, monthly: (net * REPAIR_RATE * part) / 12 };
  });
  const repairsAdj = repairs.reduce((sum, r) => sum + r.monthly, 0);

  if (basePct === BASE_PCT) {
    notes.unshift(`${BASE_PCT.toFixed(2)}% is the rate for ${BASE_PCT_PERIOD}. For later leases this result is an estimate until the TAL publishes the next rate, usually in January.`);
  }

  const totalAdj = baseAdj + taxesInsAdj + repairsAdj;
  const newRent = Math.max(0, rent + totalAdj);
  return {
    inputs, share, notes,
    rentRoll: { totalMonthlyRent: round2(totalMonthlyRent), annualIncome: round2(annualIncome) },
    taxItems: taxItems.map((t) => ({ ...t, monthly: round2(t.monthly) })),
    repairs: repairs.map((r) => ({ ...r, monthly: round2(r.monthly) })),
    total: {
      baseAdjMonthly: round2(baseAdj),
      taxesInsAdjMonthly: round2(taxesInsAdj),
      repairsAdjMonthly: round2(repairsAdj),
      totalAdjMonthly: round2(totalAdj),
      newRent: round2(newRent),
      roundedRent: Math.round(round2(newRent)),
      increasePct: totalAdj / rent,
    },
  };
}

function round2(n) { return Math.round(n * 100) / 100; }

module.exports = { calculate, InputError, BASE_PCT, BASE_PCT_PERIOD };
