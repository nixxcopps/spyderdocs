// usage.js — lightweight usage tracking for the renewal generator.
// Append-only JSONL event log (no DB); /stats aggregates on demand.
const fs = require("fs");
const path = require("path");
const { ownsEvent } = require("./users");
const homedir = require("os").homedir();

const LOG_DIR = process.env.SPYDERDOCS_DATA || path.join(homedir, ".spyderdocs");
const LOG = path.join(LOG_DIR, "usage.log");

function logUsage(e, storeParams) {
  const rec = Object.assign({ ts: new Date().toISOString(), _id: Date.now().toString(36) + Math.random().toString(36).slice(2, 8) }, e);
  if (storeParams) rec._params = storeParams;
  try {
    fs.appendFileSync(LOG, JSON.stringify(rec) + "\n");
  } catch (err) {
    console.error("usage log write failed:", err.message);
  }
}

// accounts: the current user list. In byUser each one gets a row, active or not, with
// events from before a rename included. Work done by deleted accounts gets its own rows,
// so the table still adds up to the totals.
// only: { name, deleted } limits everything except byUser to that person's events.
function getStats(accounts, only) {
  const all = [];
  try {
    const txt = fs.readFileSync(LOG, "utf8");
    for (const line of txt.split("\n")) {
      const l = line.trim();
      if (!l) continue;
      try {
        all.push(JSON.parse(l));
      } catch (_) { /* skip corrupt lines */ }
    }
  } catch (_) { /* no log yet */ }

  // Which person an event belongs to: a current account, else a deleted one of that name.
  const personOf = (r) => {
    const a = accounts.find((x) => ownsEvent(x, r));
    return a ? { name: a.name, deleted: false } : { name: r.user || "?", deleted: true };
  };
  const key = (p) => (p.deleted ? "deleted:" : "current:") + p.name;
  const people = new Map();
  const rowFor = (p) => {
    if (!people.has(key(p))) people.set(key(p), { ...p, logins: 0, notices: 0, failed: 0, procurations: 0 });
    return people.get(key(p));
  };
  for (const a of accounts) rowFor({ name: a.name, deleted: false });
  const rows = [];
  for (const r of all) {
    const p = personOf(r);
    if (r.type === "login") rowFor(p).logins++;
    else if (r.type === "generate") rowFor(p).notices += r.count || 1;
    else if (r.type === "procuration") rowFor(p).procurations++;
    else if (r.type === "generate_fail") rowFor(p).failed++;
    if (!only || key(p) === key(only)) rows.push({ ...r, user: p.name });
  }

  const byType = {};
  const byFormat = {};
  const byLang = {};
  let totalNotices = 0;
  let totalLogins = 0;
  let totalFailedLogins = 0;
  let talStandard = 0;
  let talPending = 0;
  let failedGenerations = 0;
  let totalProcurations = 0;

  for (const r of rows) {
    byType[r.type] = (byType[r.type] || 0) + 1;
    if (r.type === "login") {
      totalLogins++;
    } else if (r.type === "login_fail") {
      totalFailedLogins++;
    } else if (r.type === "generate") {
      const n = r.count || 1;
      totalNotices += n;
      byFormat[r.format] = (byFormat[r.format] || 0) + 1;
      if (r.langs) {
        for (const [l, c] of Object.entries(r.langs)) byLang[l] = (byLang[l] || 0) + c;
      } else if (r.lang) {
        byLang[r.lang] = (byLang[r.lang] || 0) + 1;
      }
      if (r.talPending || r.talStandard) {
        talPending += r.talPending || 0;
        talStandard += r.talStandard || 0;
      } else if (r.pendingTal) {
        talPending++;
      } else {
        talStandard++;
      }
    } else if (r.type === "procuration") {
      totalProcurations++;
      byFormat[r.format] = (byFormat[r.format] || 0) + 1;
    } else if (r.type === "generate_fail") {
      failedGenerations++;
    }
  }

  return {
    totalNotices,
    totalLogins,
    totalFailedLogins,
    failedGenerations,
    totalProcurations,
    byUser: [...people.values()],
    byType,
    byFormat,
    byLang,
    tal: { standard: talStandard, pending: talPending },
    recent: rows.slice(-50).reverse(),
  };
}


function getEventById(id) {
  try {
    const txt = fs.readFileSync(LOG, "utf8");
    for (const line of txt.split("\n")) {
      const l = line.trim();
      if (!l) continue;
      try {
        const r = JSON.parse(l);
        if (r._id === id) return r;
      } catch (_) {}
    }
  } catch (_) {}
  return null;
}


function getHistory(opts = {}) {
  const rows = [];
  try {
    const txt = fs.readFileSync(LOG, "utf8");
    for (const line of txt.split("\n")) {
      const l = line.trim();
      if (!l) continue;
      try { rows.push(JSON.parse(l)); } catch (_) {}
    }
  } catch (_) {}
  
  let filtered = rows;
  if (opts.type) filtered = filtered.filter(r => r.type === opts.type);
  if (opts.owner) filtered = filtered.filter(r => ownsEvent(opts.owner, r));
  
  // Sort newest first
  filtered.sort((a, b) => (b.ts || "").localeCompare(a.ts || ""));
  
  const limit = opts.limit || 50;
  const offset = opts.offset || 0;
  return filtered.slice(offset, offset + limit);
}

// Username -> time of their latest sign-in.
function getLastLogins() {
  const last = {};
  for (const r of getHistory({ type: "login", limit: Infinity })) {
    if (r.user && !last[r.user]) last[r.user] = r.ts;
  }
  return last;
}

module.exports = { getLastLogins, logUsage, getStats, getHistory, getEventById };
