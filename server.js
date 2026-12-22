// Web front-end for Nixx-Global Renewal Template ver_1.
// Upload an Excel data sheet (and optional signature images), get back a zip of
// generated .docx notices. Designed to run as a small Docker container on the homelab.
const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFile, execSync } = require("child_process");
const { promisify } = require("util");
const express = require("express");
const multer = require("multer");
const archiver = require("archiver");
const { generateRows, readRows, checkRows, TEMPLATE_NAME, sanitizeFilename } = require("./lib");
const usage = require("./usage");
const users = require("./users");
const adminRouter = require("./admin");
const { buildProcuration, isRealDate, missingForType } = require("./procuration");
const { calculate, InputError, BASE_PCT, BASE_PCT_PERIOD } = require("./fixation");
const { buildSummary } = require("./fixation-pdf");
const { buildCautionnement } = require("./cautionnement");
const { Packer } = require("docx");
const execFileP = promisify(execFile);

const PORT = process.env.PORT || 3000;
const upload = multer({ dest: os.tmpdir(), limits: { fileSize: 25 * 1024 * 1024 } });

// ── Icons (inline SVG line icons, stroke = currentColor) ──
const ICON_PATHS = {
  home: '<rect x="3" y="3" width="7" height="9" rx="1.5"/><rect x="14" y="3" width="7" height="5" rx="1.5"/><rect x="14" y="12" width="7" height="9" rx="1.5"/><rect x="3" y="16" width="7" height="5" rx="1.5"/>',
  history: '<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/><path d="M12 7v5l3 2"/>',
  file: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><path d="M9 13h6M9 17h4"/>',
  files: '<path d="M15 3H9a2 2 0 0 0-2 2v11a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V7z"/><path d="M15 3v4h4"/><path d="M4 8v11a2 2 0 0 0 2 2h8"/>',
  calc: '<rect x="5" y="3" width="14" height="18" rx="2"/><path d="M8 7h8"/><path d="M8 11h.01M12 11h.01M16 11h.01M8 15h.01M12 15h.01M16 15h.01M8 18h.01M12 18h4"/>',
  scale: '<path d="M12 3v18M7 21h10M5 7h14"/><path d="M5 7l-3 7a3 3 0 0 0 6 0z"/><path d="M19 7l-3 7a3 3 0 0 0 6 0z"/>',
  shield: '<path d="M12 3l7 3v6c0 4.5-3 7.5-7 9-4-1.5-7-4.5-7-9V6z"/><path d="M9 12l2 2 4-4"/>',
  book: '<path d="M4 5a2 2 0 0 1 2-2h13v16H6a2 2 0 0 0-2 2z"/><path d="M4 19V5"/><path d="M8 7h7"/>',
  folder: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
  chart: '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
  users: '<circle cx="9" cy="8" r="3.5"/><path d="M2.5 20a6.5 6.5 0 0 1 13 0"/><path d="M16 4.8a3.5 3.5 0 0 1 0 6.4M18 14.2a6.5 6.5 0 0 1 3.5 5.8"/>',
  download: '<path d="M12 4v11"/><path d="M7 10l5 5 5-5"/><path d="M5 20h14"/>',
  out: '<path d="M15 4h3a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2h-3"/><path d="M10 17l-5-5 5-5"/><path d="M5 12h11"/>',
  search: '<circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/>',
  ext: '<path d="M14 4h6v6"/><path d="M20 4l-9 9"/><path d="M18 14v4a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4"/>',
};
const icon = name => `<svg class="i" viewBox="0 0 24 24" aria-hidden="true">${ICON_PATHS[name] || ""}</svg>`;

// Guides under the page header: the first point always shows, the rest open on a click. Legal points: C.c.Q. art. 1942 (when to
// give the notice) and the TAL's instructions (one notice per tenant, signature, proof).
const NOTICE_TIMING = "For a lease of 12 months or more, give the notice 3 to 6 months before the lease ends. For a shorter lease, 1 to 2 months before.";
const NOTICE_PROOF = "Send it by registered mail, or hand it over and have the tenant sign the receipt line. Keep a copy and the proof.";
const PAGE_GUIDES = {
  "/single": [
    ["One notice per tenant", "Two people on the lease means two notices."],
    ["Send it on time", `${NOTICE_TIMING} Enter the last day of the current lease as the renewal date.`],
    ["Rent before the TAL", "If the TAL is still deciding the current rent, check Pending TAL and enter only the increase percent."],
    ["Sign it", "Add a signature image, or sign by hand. Without an image, <code>[Signature]</code> is printed in its place."],
    ["Check, then save", "You&rsquo;ll see a list of anything missing or late before the notice is made. Save the file, as it can&rsquo;t be downloaded again from History."],
    ["Keep proof", NOTICE_PROOF],
  ],
  "/batch": [
    ["One row per tenant", "Two people on the lease means two rows."],
    ["Send them on time", NOTICE_TIMING],
    ["Rent before the TAL", "If the TAL is still deciding a tenant&rsquo;s current rent, put Yes under Pending TAL Rent Fixation and fill in the increase percent."],
    ["Sign them", "One signature image goes on every notice. Without it, <code>[Signature]</code> is printed and each notice must be signed by hand."],
    ["Check, then save", "You&rsquo;ll see a list of anything missing or late before the notices are made. Save the zip file, as it can&rsquo;t be downloaded again from History."],
    ["Keep proof", NOTICE_PROOF.replace("Send it", "Send each one")],
  ],
  "/fixation": [
    ["For leases ending April 1 to December 31, 2027", "The years on this page are set for them."],
    ["Count every unit", "Building income includes this unit. For a vacant or owner-occupied unit, use the rent of a comparable unit."],
    ["Enter both years", "Each tax or insurance line needs this year&rsquo;s and last year&rsquo;s amount. Leave both blank to skip it."],
    ["Repairs", "Leave the units blank when the work benefits the whole building. Otherwise enter how many units it affects and their total rent, including this unit."],
    ["Base rate", `${BASE_PCT.toFixed(2)}% is for ${BASE_PCT_PERIOD}. For later leases the result is an estimate until the TAL publishes the new rate.`],
  ],
  "/procuration": [
    ["Valid until the case ends", "The company can also revoke it in writing."],
    ["Signing date", "Enter the day it will be signed. The date is required, as it is printed in the document."],
    ["Fields left blank", "For an inc., the document falls back on Soci&eacute;t&eacute; Immobili&egrave;re Latella Enr., Carmine Latella and Nicola Coppola. Fill them in for any other company."],
    ["Who signs", "The signatory of an inc., every partner of a SENC, the general partner of a SEC, or the owner of an enr. Then the representative signs to accept the mandate."],
    ["Fixed wording", "The text says it is signed in Montr&eacute;al and, for an inc., that the signatory is the president. Use the Word version to change either."],
  ],
  "/cautionnement": [
    ["Cinq ans au maximum", "Le cautionnement couvre le bail et ses renouvellements."],
    ["Avant de signer", "La caution confirme avoir pris connaissance du bail, de ses annexes et du r&egrave;glement de l&rsquo;immeuble. Remettez-les-lui d&rsquo;abord."],
    ["Version anglaise", "Elle vient toujours avec la version fran&ccedil;aise, &agrave; remettre en premier. La caution met ses initiales pour confirmer son choix."],
    ["Signatures", "La caution et le locateur datent et signent &agrave; la main."],
    ["Champs vides", "Une ligne &agrave; remplir est imprim&eacute;e pour la plupart des champs laiss&eacute;s vides, dont le montant maximum du loyer."],
  ],
};
// Heading of a form section: red label, a question, and an optional short note on the same line.
const sectionTitle = (label, question, aside) => `<span class="eyebrow">${label}</span><h2>${question}${aside ? ` <span class="aside">(${aside})</span>` : ""}</h2>`;
const sectionHead = (...args) => `<div class="senderhead">${sectionTitle(...args)}</div>`;
const pageGuide = ([[lead, text], ...rest], more = "Full guide") => `<details class="guide"><summary><span><b>${lead}.</b> ${text}</span><span class="more">${more}</span></summary><dl>${rest.map(([t, d]) => `<div><dt>${t}</dt><dd>${d}</dd></div>`).join("")}</dl></details>`;

// Page headers for tool pages whose bodies start straight with a form.
const PAGE_HEADS = {
  "/single": ["Renewal notices", "Prepare one renewal notice at a time and download it as Word or PDF."],
  "/batch": ["Renewal notices", "Upload an Excel data sheet and generate a notice for every tenant in it."],
  "/fixation": ["Tools", "Work out the TAL-004 per-unit adjustment from base rate, taxes, insurance and major repairs."],
  "/procuration": ["Tools", "Mandate authorizing a representative to act for the company before the TAL."],
  "/cautionnement": ["Tools", "Garantie du bail sign&eacute;e par un endosseur (lease guarantee)."],
};

// ── Dashboard layout helper ──
function layout(user, pageTitle, activeNav, bodyContent) {
  const initials = (user || "NA").slice(0, 2).toUpperCase();
  const isAdm = user === AUTH_USER;
  const nav = items => items.map(([label, url, ic, lang]) =>
    `<a href="${url}"${url === activeNav ? ' class="act" aria-current="page"' : ""} title="${label}">${icon(ic)}<span>${label}</span>${lang ? `<em class="lang">${lang}</em>` : ""}</a>`
  ).join("");
  const grp = label => `<div class="grp">${label}</div>`;
  const head = PAGE_HEADS[activeNav]
    ? `<div class="page-head"><span class="eyebrow">${PAGE_HEADS[activeNav][0]}</span><h1>${pageTitle}</h1><p>${PAGE_HEADS[activeNav][1]}</p>${PAGE_GUIDES[activeNav] ? pageGuide(PAGE_GUIDES[activeNav], activeNav === "/cautionnement" ? "Guide complet" : undefined) : ""}</div>`
    : "";
  const crumbs = activeNav === "/"
    ? `<b>Dashboard</b>`
    : `<a href="/">SpyderDocs</a><span class="sep">/</span><b>${pageTitle}</b>`;

  return `<!doctype html><html lang="en"><head><meta charset="utf-8"><title>${pageTitle} &middot; SpyderDocs</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Playfair+Display:wght@600;700&display=swap" rel="stylesheet">
<link rel="icon" type="image/png" sizes="32x32" href="/favicon-spyder-32.png">
<link rel="icon" type="image/png" sizes="16x16" href="/favicon-spyder-16.png">
<link rel="stylesheet" href="/static/style.css?v=16">
<style>
.repair-head{display:grid;grid-template-columns:1fr 100px 100px 70px 110px 30px;gap:0.5rem;margin:0.5rem 0;font-size:0.72rem;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:0.05em}
.repair-row{display:grid;grid-template-columns:1fr 100px 100px 70px 110px 30px;gap:0.5rem;align-items:center;margin-bottom:0.5rem}
.repair-row .field{margin:0}
</style></head><body><nav class="db-side" aria-label="Main">
  <a class="db-logo" href="/"><img class="mk" src="/static/logo.png" alt="Gestion Spyder logo"><span class="wm">Spyder<em>Docs</em><span class="sub2">Gestion Spyder</span></span></a>
  <div class="db-nav">
    ${grp("Overview")}
    ${nav([["Dashboard", "/", "home"], ["History", "/history", "history"]])}
    ${grp("Renewal notices")}
    ${nav([["Single notice", "/single", "file"], ["Batch of notices", "/batch", "files"]])}
    ${grp("Tools")}
    ${nav([["Rent fixation", "/fixation", "calc"], ["Procuration", "/procuration", "scale"], ["Cautionnement", "/cautionnement", "shield"]])}
    ${grp("Forms library")}
    ${nav([["TAL forms", "/forms/en", "book", "EN"], ["Formulaires TAL", "/forms/fr", "book", "FR"], ["APQ forms", "/useful/apq/en", "folder", "EN"], ["Formulaires APQ", "/useful/apq/fr", "folder", "FR"]])}
    ${isAdm ? grp("Admin") + nav([["Users", "/admin/users", "users"], ["Usage stats", "/stats", "chart"]]) : ""}
  </div>
</nav>
<div class="db-main">
  <header class="db-top">
    <div class="crumbs">${crumbs}</div>
    <div class="right">
      <span class="who"><span class="avatar">${initials}</span><span>${esc(user)}</span></span>
      <form method="post" action="/logout" style="margin:0"><button type="submit" class="signout">${icon("out")}<span>Sign out</span></button></form>
    </div>
  </header>
  <main class="db-body">
    ${head}
    ${bodyContent}
  </main>
</div></body></html>`;
}

// Password protection via a login page + signed session cookie (no browser popup).
const crypto = require("crypto");
let config = {};
try {
  const cfgPath = path.join(require("os").homedir(), ".spyderdocs", "config.json");
  config = JSON.parse(fs.readFileSync(cfgPath, "utf8"));
} catch (_) {}
const AUTH_USER = process.env.AUTH_USER || config.auth_user || "nicola";
const AUTH_PASS = process.env.AUTH_PASS || config.auth_pass || "";
const AUTH_SECRET = process.env.AUTH_SECRET || config.auth_secret || "";
// Fail hard if no signing secret is configured — the public fallback is a security hole.
if (!AUTH_SECRET) {
  console.error("AUTH_SECRET is not set. Set it via environment variable or ~/.spyderdocs/config.json");
  process.exit(1);
}
// Additional users as comma-separated "user:password" pairs (see systemd/compose env).
// AUTH_USER is the administrator. These passwords only seed users.json on the first start;
// after that, accounts are managed at /admin/users.
function envUsers() {
  const seed = {};
  if (AUTH_USER && AUTH_PASS) seed[AUTH_USER] = AUTH_PASS;
  for (const pair of String(process.env.AUTH_USERS || "").split(",")) {
    const i = pair.indexOf(":");
    if (i > 0) seed[pair.slice(0, i).trim()] = pair.slice(i + 1).trim();
  }
  return seed;
}
try {
  if (users.init(envUsers())) console.log(`Created ${users.FILE} from the configured accounts`);
  if (!users.find(AUTH_USER)) console.error(`Warning: administrator "${AUTH_USER}" is not in ${users.FILE}`);
} catch (e) {
  console.error("Could not load user accounts:", e.message);
  process.exit(1);
}
function esc(s){return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;")}
const SESSION_COOKIE = "renewals_session";
const SESSION_MAXAGE = 7 * 24 * 60 * 60 * 1000; // 7 days

// `s` is the account's session stamp: it changes with the password or username, which
// ends every session opened before the change.
function signSession(account) {
  const payload = Buffer.from(JSON.stringify({ u: account.name, s: account.session, exp: Date.now() + SESSION_MAXAGE })).toString("base64url");
  const sig = crypto.createHmac("sha256", AUTH_SECRET).update(payload).digest("base64url");
  return payload + "." + sig;
}
function verifySession(token) {
  if (!token) return null;
  const parts = token.split(".");
  if (parts.length !== 2) return null;
  const expected = crypto.createHmac("sha256", AUTH_SECRET).update(parts[0]).digest("base64url");
  const a = Buffer.from(parts[1]);
  const b = Buffer.from(expected);
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;
  try {
    const data = JSON.parse(Buffer.from(parts[0], "base64url").toString("utf8"));
    if (!data || data.exp < Date.now()) return null;
    const account = users.find(data.u);
    return account && account.session === (data.s || "") ? account.name : null;
  } catch {
    return null;
  }
}
function readCookie(req) {
  const raw = req.headers.cookie || "";
  for (const part of raw.split(";")) {
    const i = part.indexOf("=");
    if (i > 0 && part.slice(0, i).trim() === SESSION_COOKIE) return part.slice(i + 1).trim();
  }
  return null;
}
function startSession(res, account) {
  res.setHeader(
    "Set-Cookie",
    SESSION_COOKIE + "=" + signSession(account) + "; HttpOnly; SameSite=Lax; Path=/; Max-Age=" + Math.floor(SESSION_MAXAGE / 1000)
  );
}
// Tied to the session cookie, so another site can't submit the admin forms.
function csrfToken(req) {
  return crypto.createHmac("sha256", AUTH_SECRET).update("csrf:" + readCookie(req)).digest("base64url");
}
function isAuthed(req) {
  return !!verifySession(readCookie(req));
}
function requireAuth(req, res, next) {
  if (isAuthed(req)) return next();
  if (req.path.startsWith("/favicon")) return next(); // icons are fine public
  if (req.path.startsWith("/generate") || req.path.startsWith("/sample")) {
    return res.status(401).json({ error: "Authentication required" });
  }
  return res.redirect("/login");
}

function loginPage(hasError) {
  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Sign in - SpyderDocs</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&family=Playfair+Display:wght@600;700&display=swap" rel="stylesheet">
<link rel="icon" type="image/png" sizes="32x32" href="/favicon-spyder-32.png">
<link rel="icon" type="image/png" sizes="16x16" href="/favicon-spyder-16.png">
<link rel="stylesheet" href="/static/style.css?v=16">
<style>
  body { min-height: 100vh; background: radial-gradient(1200px 600px at 15% -10%, #efe7da 0%, transparent 60%), radial-gradient(900px 500px at 110% 110%, #f2dedb 0%, transparent 55%), var(--bg); display: flex; align-items: center; justify-content: center; padding: 1rem; }
  .card { max-width: 400px; width: 100%; box-shadow: var(--shadow-lg); padding: 2.4rem 2.4rem 2rem; border-radius: 20px; }
  .brand { text-align: center; margin-bottom: 1.8rem; }
  .brand .logo { display: block; margin: 0 auto 0.9rem; width: 64px; height: 64px; border-radius: 15px; background: #000; box-shadow: 0 6px 16px rgba(27,24,20,.25); }
  .brand .mark { font-family: var(--serif); font-weight: 700; font-size: 1.6rem; letter-spacing: -0.01em; line-height: 1.1; }
  .brand .mark em { font-style: normal; color: var(--red); }
  .brand .sub { font-size: 0.7rem; font-weight: 700; color: var(--muted); margin-top: 0.45rem; letter-spacing: 0.14em; text-transform: uppercase; }
  .brand .tagline { font-size: 0.8rem; color: var(--muted); margin-top: 0.35rem; }
  h1 { font-size: 1rem; font-weight: 600; margin: 0 0 1.1rem; text-align: center; color: var(--ink-2); }
  label { display: block; font-size: 0.82rem; font-weight: 600; color: var(--ink-2); margin: 0 0 0.35rem; }
  .field { margin-bottom: 1rem; }
  button { width: 100%; margin-top: 0.5rem; padding: 0.8rem; font-size: 0.95rem; font-weight: 600; font-family: inherit; color: #fff; background: var(--red); border: 0; border-radius: 10px; cursor: pointer; box-shadow: 0 1px 2px rgba(168,28,26,.3); }
  button:hover { background: var(--red-600); }
  .error { background: var(--red-50); border: 1px solid var(--red-100); color: var(--red-600); border-radius: 10px; padding: 0.6rem 0.8rem; font-size: 0.85rem; margin-bottom: 1rem; text-align: center; }
  .foot { margin-top: 1.6rem; padding-top: 1.1rem; border-top: 1px solid var(--line); text-align: center; font-size: 0.75rem; color: var(--muted); }
</style>
</head>
<body>
  <div class="card">
    <div class="brand">
      <img class="logo" src="/static/logo.png" alt="Gestion Spyder logo">
      <div class="mark">Gestion <em>Spyder</em></div>
      <div class="sub">Property Management</div>
      <div class="tagline">Notices &middot; Tools &middot; Templates &middot; Forms</div>
    </div>
    <h1>Sign in to SpyderDocs</h1>
    ${hasError ? '<div class="error">Incorrect username or password. Please try again.</div>' : ""}
    <form method="post" action="/login" autocomplete="on">
      <div class="field">
        <label for="username">Username</label>
        <input type="text" id="username" name="username" required autofocus autocomplete="username">
      </div>
      <div class="field">
        <label for="password">Password</label>
        <input type="password" id="password" name="password" required autocomplete="current-password">
      </div>
      <button type="submit">Sign in</button>
    </form>
    <div class="foot">Nicola Coppola &middot; nicola@gestionspyder.com</div>
  </div>
</body>
</html>`;
}

const app = express();
app.use(express.urlencoded({ extended: false }));
app.use("/static", express.static(path.join(__dirname, "static")));

// Public: login page + session endpoints.
app.get("/login", (req, res) => {
  if (isAuthed(req)) return res.redirect("/");
  res.type("html").send(loginPage(req.query.error === "1"));
});
app.post("/login", async (req, res) => {
  const u = String(req.body.username || "");
  const p = String(req.body.password || "");
  let account;
  try {
    account = await users.verify(u, p);
  } catch (e) {
    console.error("Sign-in failed:", e.message);
    return res.status(500).send("Sign-in is unavailable right now.");
  }
  if (account) {
    usage.logUsage({ type: "login", user: u });
    startSession(res, account);
    return res.redirect("/");
  }
  usage.logUsage({ type: "login_fail", user: esc(u).slice(0, 20) });
  return res.redirect("/login?error=1");
});
app.post("/logout", (req, res) => {
  usage.logUsage({ type: "logout", user: verifySession(readCookie(req)) || "?" });
  res.setHeader("Set-Cookie", SESSION_COOKIE + "=; HttpOnly; SameSite=Lax; Path=/; Max-Age=0");
  res.redirect("/login");
});

const EVENT_TAGS = {
  login: { text: "Login", cls: "tag-login" },
  login_fail: { text: "Fail", cls: "tag-fail" },
  generate: { text: "Notice", cls: "tag-gen" },
  procuration: { text: "Procuration", cls: "tag-proc" },
  cautionnement: { text: "Cautionnement", cls: "tag-caut" },
  generate_fail: { text: "Failed", cls: "tag-fail" },
  user_add: { text: "User added", cls: "tag-login" },
  user_edit: { text: "User changed", cls: "tag-login" },
  user_delete: { text: "User deleted", cls: "tag-fail" }
};
const eventTag = (type) => EVENT_TAGS[type] || { text: esc(type), cls: "" };
const userBadge = (name, extra = "") =>
  `<span class="usr"><span class="avatar">${esc(name.slice(0, 2).toUpperCase())}</span><b>${esc(name)}</b>${extra}</span>`;

// only: the person the page is filtered to ({ name, deleted }), or null for everyone.
function statsPage(user, st, only) {
  const label = (p) => (p.name === "?" ? "Unknown" : p.name);
  const badge = (p) => userBadge(label(p), p.deleted && p.name !== "?" ? '<span class="tag">Deleted</span>' : "");
  const isOnly = (p) => !!only && p.name === only.name && p.deleted === only.deleted;
  const url = (p) => "/stats?u=" + encodeURIComponent(p.name) + (p.deleted ? "&amp;deleted=1" : "");
  const time = (ts) => new Date(ts).toLocaleString("en-CA", { timeZone: "America/Montreal", dateStyle: "medium", timeStyle: "short" });

  const userRows = [...st.byUser]
    .sort((a, b) => a.deleted - b.deleted || b.notices - a.notices || a.name.localeCompare(b.name))
    .map((p) => `<tr${isOnly(p) ? ' class="sel"' : ""}><td><a class="usr-link" href="${isOnly(p) ? "/stats" : url(p)}"${isOnly(p) ? ' aria-current="true"' : ""}>${badge(p)}</a></td><td>${p.logins}</td><td>${p.notices}</td><td>${p.procurations}</td><td>${p.failed}</td></tr>`)
    .join("");
  const langRows = Object.entries(st.byLang).map(([l, n]) => `<tr><td>${esc(l.toUpperCase())}</td><td>${n}</td></tr>`).join("");
  const eventRows = st.recent.map((r) => {
    const tag = eventTag(r.type);
    const detail = [r.format && r.format.toUpperCase(), r.lang, r.count && r.count + " notice" + (r.count > 1 ? "s" : ""), r.pendingTal && "TAL", r.target]
      .filter(Boolean).map(esc).join(" &middot; ");
    return `<tr><td class="when">${r.ts ? time(r.ts) : ""}</td><td>${userBadge(r.user && r.user !== "?" ? String(r.user) : "Unknown")}</td><td><span class="tag ${tag.cls}">${tag.text}</span></td><td>${detail}</td></tr>`;
  }).join("");
  const kpis = [
    [st.totalNotices, "Notices generated"],
    [st.totalProcurations, "Procurations"],
    [st.totalLogins, "Logins"],
    [st.totalFailedLogins, "Failed logins"],
    [st.failedGenerations, "Failed generations"],
    [`${st.byFormat.pdf || 0} / ${st.byFormat.docx || 0}`, "PDF / Word"],
    [`${st.tal.standard} / ${st.tal.pending}`, "Standard / TAL notices"],
  ].map(([n, text]) => `<div class="kpi"><b>${n}</b><span>${text}</span></div>`).join("");
  const table = (heads, rows, empty) =>
    `<div class="tblwrap"><table class="evt-table"><thead><tr>${heads.map((h) => `<th>${h}</th>`).join("")}</tr></thead><tbody>${rows || `<tr><td colspan="${heads.length}"><span class="hint">${empty}</span></td></tr>`}</tbody></table></div>`;

  return layout(user, "Usage stats", "/stats", `<div class="page-head"><span class="eyebrow">Admin</span><h1>Usage stats</h1><p>${only ? "Activity for one person." : "Activity for everyone. Click a user to see only theirs."}</p></div>
<div class="admin">
  ${only ? `<div class="filterbar">${badge(only)}<a class="dlbtn" href="/stats">Show everyone</a></div>` : ""}
  <div class="kpis">${kpis}</div>
  <h2 class="sec-title">Users</h2>
  ${table(["User", "Logins", "Notices", "Procurations", "Failed"], userRows, "No users.")}
  <h2 class="sec-title">Languages</h2>
  ${table(["Language", "Generations"], langRows, "No notices yet.")}
  <h2 class="sec-title">Recent activity</h2>
  ${table(["Time (Montreal)", "User", "Type", "Details"], eventRows, "No activity yet.")}
</div>`);
}

app.get("/stats", requireAuth, (req, res) => {
  const user = verifySession(readCookie(req));
  if (user !== AUTH_USER) {
    return res.status(403).send("Access denied — usage stats are visible to the primary account only.");
  }
  const accounts = users.list();
  const only = req.query.u ? { name: String(req.query.u), deleted: req.query.deleted === "1" } : null;
  const st = usage.getStats(accounts, only);
  // An old link to someone who was renamed or deleted since: show everyone instead.
  if (only && !st.byUser.some((p) => p.name === only.name && p.deleted === only.deleted)) return res.redirect("/stats");
  res.type("html").send(statsPage(user, st, only));
});

// Protect every other route: the page, generation, sample download.
app.use(requireAuth);
app.use("/admin", adminRouter({
  adminName: AUTH_USER, layout, esc, userBadge, csrfToken, startSession,
  currentUser: (req) => verifySession(readCookie(req)),
}));
// ── Regenerate (re-download) ──
// Procurations made before every field was stored can't be rebuilt: the mandataire and
// date are missing. Those entries lack "honorific", which is now always saved.
function canRedownload(event) {
  if (!event._params) return false;
  return event.type === "cautionnement" || (event.type === "procuration" && "honorific" in event._params);
}
app.post("/regenerate", express.json(), async (req, res) => {
  const id = String(req.body?.id || "").trim();
  if (!id) return res.status(400).send("Missing event id.");
  const event = usage.getEventById(id);
  if (!event) return res.status(404).send("Event not found.");
  
  const requestingUser = verifySession(readCookie(req));
  if (requestingUser !== AUTH_USER && !users.ownsEvent(users.find(requestingUser), event)) {
    return res.status(403).send("Access denied.");
  }
  
  const params = event._params;
  if (!params) return res.status(400).send("No parameters stored for this event.");
  
  const fmt = String(req.body?.fmt || event.format || "docx").toLowerCase() === "pdf" ? "pdf" : "docx";
  
  try {
    let doc, base;
    if (event.type === "cautionnement") {
      function compA(num, st, u, ci, pr, pc){var p=[];if(num)p.push(num);if(st)p.push(st);if(u)p.push("#"+u);if(ci&&pr)p.push(ci+", "+pr+(pc?" "+pc:""));else if(ci)p.push(ci);else if(pr)p.push(pr);return p.join(" ");}
      doc = buildCautionnement({
        lang: params.lang,
        guarantor: params.guarantor || "",
        dobDay: params.dobDay || "",
        dobMonth: params.dobMonth || "",
        dobYear: params.dobYear || "",
        address: compA(params.addrNumber||"", params.addrStreet||"", params.addrUnit||"", params.addrCity||"", params.addrProv||"", params.addrPC||""),
        phoneRes: params.phoneRes || "",
        phoneCell: params.phoneCell || "",
        employer: params.employer || "",
        tenant: params.tenant || "",
        tenant2: params.tenant2 || "",
        leaseAddress: compA(params.leaseNumber||"", params.leaseStreet||"", params.leaseUnit||"", params.leaseCity||"", params.leaseProv||"", params.leasePC||""),
        leaseDay: params.leaseDay || "",
        leaseMonth: params.leaseMonth || "",
        leaseYear: params.leaseYear || "",
        maxRent: params.maxRent || "",
      });
      base = `Cautionnement_${params.lang === "en" ? "EN_" : ""}${(params.tenant || "regenerated").replace(/\W/g, "_")}`;
    } else if (event.type === "procuration") {
      if (!canRedownload(event)) return res.status(410).send("This older entry doesn't have every detail of the original. Create the procuration again instead.");
      doc = buildProcuration(params);
      base = `Procuration_${(params.tenant || "regenerated").replace(/\W/g, "_")}`;
    } else {
      return res.status(400).send("Cannot regenerate " + event.type + " documents.");
    }
    
    const workDir = fs.mkdtempSync(path.join(os.tmpdir(), "regen-"));
    const outDir = path.join(workDir, "output");
    fs.mkdirSync(outDir, { recursive: true });
    const fpath = path.join(outDir, base + ".docx");
    fs.writeFileSync(fpath, await Packer.toBuffer(doc));
    
    cleanupAfter(res, workDir);
    await deliverSingle(res, [fpath], outDir, fmt, 1, []);
  } catch (err) {
    console.error("Regenerate error:", err);
    if (!res.headersSent) res.status(500).send("Regeneration failed: " + err.message);
  }
});


// ── Generation History ──
app.get("/history", (req, res) => {
  const user = verifySession(readCookie(req));
  const typeFilter = req.query.type || "";
  const isAdmin = user === AUTH_USER;
  const events = usage.getHistory({ type: typeFilter || undefined, limit: 100, owner: isAdmin ? undefined : users.find(user) });
  const fmtTime = ts => { const d = new Date(ts); return d.toLocaleString("en-CA", { timeZone: "America/Montreal" }); };

  // Build filter dropdown
  const typeOptions = ["", "login", "generate", "procuration", "cautionnement", "generate_fail", "login_fail", ...(isAdmin ? ["user_add", "user_edit", "user_delete"] : [])];
  let opts = "";
  for (const t of typeOptions) {
    const label = t || "All types";
    const sel = t === typeFilter ? " selected" : "";
    opts += '<option value="' + esc(t) + '"' + sel + ">" + label + "</option>";
  }

  // Build event rows
  let rows = "";
  for (const e of events) {
    const tl = eventTag(e.type);
    const detail = [];
    if (e.format) detail.push(e.format.toUpperCase());
    if (e.count) detail.push(e.count + " notice" + (e.count > 1 ? "s" : ""));
    if (e.lang) detail.push(esc(e.lang));
    if (e.target) detail.push(esc(e.target));
    if (e.tenant) detail.push(esc(e.tenant));
    if (e.pendingTal) detail.push("TAL");
    const ts = fmtTime(e.ts);
    let dlBtn = "";
    if (canRedownload(e)) {
      const label = e.format === "pdf" ? "&#8595; PDF" : "&#8595; Word";
      dlBtn = '<button class="dlbtn" data-id="' + esc(e._id) + '" data-fmt="' + esc(e.format || "docx") + '" onclick="redownload(this)">' + label + "</button>";
    } else if (e.type === "procuration") {
      dlBtn = '<a class="hint" href="/procuration" title="This older entry was saved without the mandataire and date">Create again</a>';
    }
    rows += '<tr><td class="mono">' + esc(ts) + '</td><td>' + esc(e.user || "?") + '</td><td><span class="tag ' + tl.cls + '">' + tl.text + '</span></td><td>' + detail.join(" &middot; ") + '</td><td style="text-align:right">' + dlBtn + "</td></tr>";
  }
  if (!rows) {
    rows = '<tr><td colspan="5" style="text-align:center;padding:2rem;color:var(--muted)">No events yet.</td></tr>';
  }

  // Filter form + table HTML
  const filterForm = '<form method="get" action="/history" class="filter-row" style="margin-bottom:1rem"><label class="lbl" for="type" style="display:inline;margin:0">Filter by type</label><select id="type" name="type" onchange="this.form.submit()">' + opts + '</select> &nbsp;<a href="/history" style="color:var(--muted);font-size:0.8rem;text-decoration:none">clear</a></form>';

  const tableHeader = '<table class="evt-table"><thead><tr><th>Time (Montreal)</th><th>User</th><th>Type</th><th>Details</th><th></th></tr></thead><tbody>';
  const tableFooter = '</tbody></table>';

  const body = '<div class="page-head wide"><span class="eyebrow">Overview</span><h1>Generation history</h1><p>All events, most recent first.</p></div>'
    + filterForm
    + tableHeader
    + rows
    + tableFooter
    + `<div id="status" role="status"></div>
<script>
function redownload(btn) {
  var status = document.getElementById("status");
  btn.disabled = true;
  status.className = "";
  fetch("/regenerate", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: btn.dataset.id, fmt: btn.dataset.fmt }) })
    .then(function (res) {
      if (res.redirected) { window.location.href = "/login"; throw new Error("Session expired."); }
      if (!res.ok) return res.text().then(function (t) { throw new Error(t); });
      var m = (res.headers.get("Content-Disposition") || "").match(/filename="?([^";]+)"?/i);
      return res.blob().then(function (blob) {
        var a = document.createElement("a");
        a.href = URL.createObjectURL(blob);
        a.download = m ? m[1] : "document." + btn.dataset.fmt;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () { URL.revokeObjectURL(a.href); }, 2000);
      });
    })
    .catch(function (err) { status.textContent = "Download failed: " + err.message; status.className = "show err"; status.scrollIntoView({ block: "nearest" }); })
    .then(function () { btn.disabled = false; });
}
</script>`;

  res.type("html").send(layout(user, "Generation History", "/history", body));
});


app.get("/", (req, res) => {
  const user = verifySession(readCookie(req));
  const sections = [
    ["Renewal notices", [
      { icon: "file", title: "Single notice", desc: "One tenant at a time &mdash; fill the form and download the notice as Word or PDF.", url: "/single", feature: true },
      { icon: "files", title: "Batch of notices", desc: "Upload an Excel data sheet and generate every tenant&rsquo;s notice at once.", url: "/batch" },
      { icon: "history", title: "Generation history", desc: "Look up and re-download past procurations and guarantees.", url: "/history" },
    ]],
    ["Tools", [
      { icon: "calc", title: "Rent fixation 2027", desc: "Calculate the TAL-004 per-unit adjustment &mdash; base rate, taxes, insurance and major repairs.", url: "/fixation" },
      { icon: "scale", title: "Procuration", desc: "Mandate to represent the company before the TAL.", url: "/procuration" },
      { icon: "shield", title: "Cautionnement", desc: "Lease guarantee (cautionnement de bail) for a guarantor.", url: "/cautionnement" },
    ]],
    ["Forms library", [
      { icon: "book", title: "TAL forms &middot; English", desc: "Official TAL forms &mdash; Lease Annex, Repossession and notice models.", url: "/forms/en" },
      { icon: "book", title: "Formulaires TAL &middot; Fran&ccedil;ais", desc: "Formulaires officiels du TAL &mdash; Bail, fixation de loyer, mod&egrave;les d&rsquo;avis.", url: "/forms/fr" },
      { icon: "folder", title: "APQ forms &middot; English", desc: "APQ notices &mdash; non-payment, lease assignment, subletting and more.", url: "/useful/apq/en" },
      { icon: "folder", title: "Formulaires APQ &middot; Fran&ccedil;ais", desc: "Avis APQ &mdash; non-paiement, cession de bail, sous-location et plus.", url: "/useful/apq/fr" },
    ]],
  ];
  const hour = Number(new Date().toLocaleString("en-CA", { timeZone: "America/Montreal", hour: "numeric", hour12: false }));
  const hello = hour < 12 ? "Good morning" : hour < 18 ? "Good afternoon" : "Good evening";
  const card = t => `<div class="c${t.feature ? " feature" : ""}"><a href="${t.url}"><span class="ic">${icon(t.icon)}</span><h3>${t.title}</h3><p>${t.desc}</p><span class="go-arrow">Open &rarr;</span></a></div>`;
  const body = `<div class="page-head wide"><span class="eyebrow">Gestion Spyder &middot; Property management</span><h1>${hello}, ${esc(user || "")}</h1><p>Notices, calculators and the forms library, all in one place.</p></div>`
    + sections.map(([name, items]) => `<section class="dash-sec"><h3>${name}</h3><div class="dbc">${items.map(card).join("")}</div></section>`).join("");
  res.type("html").send(layout(user, "Dashboard", "/", body));
});

app.get("/batch", (req, res) => {
  const user = verifySession(readCookie(req));
  res.type("html").send(layout(user, "Batch of Notices", "/batch", `
<div class="card">
      <form id="genForm" action="/generate" method="post" enctype="multipart/form-data">
        <div class="senderhead">
          <span class="eyebrow">Sender details</span>
          <h2>Who is sending the notices? <span class="aside">(used on every notice)</span></h2>
        </div>

        <div class="field">
          <label class="lbl" for="entityName">Company name</label>
          <input type="text" id="entityName" name="entityName" class="txt" placeholder="e.g. Gestion Spyder Inc.">
        </div>
        <div class="field">
          <label class="lbl" for="entityAddress">Company address <span class="opt">(street)</span></label>
          <input type="text" id="entityAddress" name="entityAddress" class="txt" placeholder="e.g. 12340 Place de la Minerve">
        </div>
        <div class="grid3">
          <div class="field">
            <label class="lbl" for="entityCity">City</label>
            <input type="text" id="entityCity" name="entityCity" class="txt" placeholder="e.g. Montréal">
          </div>
          <div class="field">
            <label class="lbl" for="entityProvince">Province</label>
            <input type="text" id="entityProvince" name="entityProvince" class="txt" placeholder="e.g. QC">
          </div>
          <div class="field">
            <label class="lbl" for="entityPostalCode">Postal code</label>
            <input type="text" id="entityPostalCode" name="entityPostalCode" class="txt" placeholder="e.g. H4J 1X3" oninput="fmtPC(this)">
          </div>
        </div>
        <div class="grid2">
          <div class="field">
            <label class="lbl" for="signatoryName">Sender name</label>
            <input type="text" id="signatoryName" name="signatoryName" class="txt" placeholder="e.g. Nicola Coppola">
          </div>
          <div class="field">
            <label class="lbl" for="signatoryTitle">Title</label>
            <input type="text" id="signatoryTitle" name="signatoryTitle" class="txt" placeholder="e.g. Gestionnaire / Manager">
          </div>
          <div class="field">
            <label class="lbl" for="contactPhone">Phone</label>
            <input type="tel" id="contactPhone" name="contactPhone" class="txt" placeholder="e.g. 5145551234" onblur="fmtPhone(this)" onfocus="this.select()">
          </div>
          <div class="field">
            <label class="lbl" for="contactEmail">Email</label>
            <input type="email" id="contactEmail" name="contactEmail" class="txt" placeholder="e.g. nicola@gestionspyder.com">
          </div>
        </div>

        <div class="field">
          <label class="lbl" for="signatures">Signature image <span class="opt">(optional &mdash; appears on every notice)</span></label>
          <label class="drop" for="signatures">
            <span class="chip">Choose image</span>
            <span class="fname empty" id="sigName">No image selected</span>
            <input type="file" id="signatures" name="signatures" accept="image/*">
          </label>
          <div class="hint">PNG recommended, wide and short (300&ndash;500 &times; 100&ndash;150 px, ~3:1). Placed on every generated notice.</div>
        </div>

        <hr class="divider">

        <div class="callout"><strong>Required:</strong> <span><a href="/sample">Download the sample data sheet</a> &mdash; <code>sample_data_template-2.xlsx</code> shows the columns, ready to fill in and upload.</span></div>

        <div class="field">
          <label class="lbl" for="dataFile">Data Sheet Upload <span class="opt">(.xlsx &mdash; one row per tenant)</span></label>
          <label class="drop" for="dataFile">
            <span class="chip">Choose file</span>
            <span class="fname empty" id="dataName">No file selected</span>
            <input type="file" id="dataFile" name="dataFile" accept=".xlsx" required>
          </label>
        </div>

        <input type="hidden" id="fmt" name="format" value="docx">
        <div class="btnrow">
          <button type="button" class="go" id="btnDocx" data-format="docx">Generate Word (.docx)</button>
          <button type="button" class="go gold" id="btnPdf" data-format="pdf">Generate PDF</button>
        </div>
        <div id="status"></div>
      </form>

      <details class="help">
        <summary>What goes in the data sheet?</summary>
        <div class="body">
          Columns: <code>Language</code>, <code>Pending TAL Rent Fixation</code>, <code>Increase Percent (only if Pending TAL = Yes)</code>, <code>Notice Date</code>, <code>Tenant Name</code>, <code>Unit Number</code>, <code>Address Number</code>, <code>Street Name</code>, <code>City</code>, <code>Province</code>, <code>Postal Code</code>, <code>Current Lease End Date</code>, <code>Current Rent</code>, <code>New Rent</code>, <code>New Term Start</code>, <code>New Term End</code>, <code>Term Length (months)</code>.
          <br><br>
          Increase amount and percent are calculated automatically from Current / New Rent. Set <code>Pending TAL Rent Fixation</code> to <code>Yes</code> to use the Tribunal-pending wording. You get a list of blanks and dates outside the legal notice period before anything is generated. If you continue, blanks print as bracketed tags such as <code>[New Rent]</code>. Sender details (company, address, name, title, phone, email) and the signature are filled in above and applied to every notice.
        </div>
      </details>
    </div>

    
  </div>

<script>
  function fmtPhone(el){var v=el.value.replace(/\D/g,"");if(v.length===10){el.value="("+v.slice(0,3)+") "+v.slice(3,6)+"-"+v.slice(6)}else if(v.length>0&&v.length<10){el.value=v}}function fmtPC(el){var v=el.value.replace(/[^a-zA-Z0-9]/g,"").toUpperCase();if(v.length===6){el.value=v.slice(0,3)+" "+v.slice(3)}}
(function () {
    var dataInput = document.getElementById("dataFile");
    var sigInput = document.getElementById("signatures");
    var dataName = document.getElementById("dataName");
    var sigName = document.getElementById("sigName");
    var form = document.getElementById("genForm");
    var btnDocx = document.getElementById("btnDocx");
    var btnPdf = document.getElementById("btnPdf");
    var status = document.getElementById("status");

    function setBusy(b) {
      btnDocx.disabled = b;
      btnPdf.disabled = b;
    }

    dataInput.addEventListener("change", function () {
      if (dataInput.files.length) {
        dataName.textContent = dataInput.files[0].name;
        dataName.classList.remove("empty");
      } else {
        dataName.textContent = "No file selected";
        dataName.classList.add("empty");
      }
    });

    sigInput.addEventListener("change", function () {
      var n = sigInput.files.length;
      if (n) {
        sigName.textContent = n === 1 ? sigInput.files[0].name : n + " images selected";
        sigName.classList.remove("empty");
      } else {
        sigName.textContent = "No images selected";
        sigName.classList.add("empty");
      }
    });

    function resetNames() {
      dataInput.value = "";
      sigInput.value = "";
      dataName.textContent = "No file selected";
      dataName.classList.add("empty");
      sigName.textContent = "No image selected";
      sigName.classList.add("empty");
    }

    var confirmed = false;
    function startGenerate(fmt) {
      confirmed = false;
      document.getElementById("fmt").value = fmt;
      form.requestSubmit();
    }
    function showIssues(issues) {
      status.className = "show warn";
      status.innerHTML = '<strong>Check before sending. Nothing has been generated yet.</strong><ul></ul><button type="button" class="dlbtn">Generate anyway</button>';
      issues.forEach(function (text) {
        var li = document.createElement("li");
        li.textContent = text;
        status.querySelector("ul").appendChild(li);
      });
      status.querySelector("button").addEventListener("click", function () { confirmed = true; form.requestSubmit(); });
      status.scrollIntoView({ block: "nearest", behavior: "smooth" });
    }
    btnDocx.addEventListener("click", function () { startGenerate("docx"); });
    btnPdf.addEventListener("click", function () { startGenerate("pdf"); });

    form.addEventListener("submit", function (e) {
      e.preventDefault();
      var fmt = document.getElementById("fmt").value === "pdf" ? "PDF" : "Word";
      status.textContent = fmt === "PDF"
        ? "Generating PDFs\u2026 this can take a minute for a larger batch."
        : "Generating Word documents\u2026 this usually takes a few seconds.";
      status.className = "show busy";
      setBusy(true);

      var data = new FormData(form);
      if (confirmed) data.append("confirmed", "1");
      confirmed = false;
      fetch("/generate", { method: "POST", body: data })
        .then(function (res) {
          if (res.status === 409) return res.json().then(function (r) { throw { issues: r.issues }; });
          if (res.status === 401) {
            window.location.href = "/login";
            throw { status: 401, text: "Session expired" };
          }
          var warnings = res.headers.get("X-Generation-Warnings");
          var count = res.headers.get("X-Notice-Count");
          if (!res.ok) {
            return res.text().then(function (t) {
              throw { status: res.status, text: t };
            });
          }
          return res.blob().then(function (blob) {
            var url = URL.createObjectURL(blob);
            var a = document.createElement("a");
            a.href = url;
            a.download = "renewal-notices.zip";
            document.body.appendChild(a);
            a.click();
            a.remove();
            setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
            return { warnings: warnings, count: count };
          });
        })
        .then(function (r) {
          resetNames();
          var msg = "Generate SUCCESS \u2014 " + (r.count || "N") + " notice(s) downloaded as " + fmt + ". Ready for the next batch.";
          if (r.warnings) {
            status.className = "show warn";
            status.textContent = msg + " Warnings: " + decodeURIComponent(r.warnings);
          } else {
            status.className = "show ok";
            status.textContent = msg;
          }
          setBusy(false);
        })
        .catch(function (err) {
          if (err && err.issues) { setBusy(false); showIssues(err.issues); return; }
          // Keep the selected files so the user can fix the sheet and retry.
          var detail = err && err.text ? " (" + err.status + ") " + err.text : " " + err;
          status.textContent = "Generation failed" + detail;
          status.className = "show err";
          setBusy(false);
        });
    });
  })();
</script>
`));
});

app.get("/single", (req, res) => {
  const user = verifySession(readCookie(req));
  res.type("html").send(layout(user, "Single Notice", "/single", `
<form id="singleForm" enctype="multipart/form-data">
      <input type="hidden" id="fmt" name="fmt" value="docx">

      <div class="card">
        <div class="senderhead split">
          <div>
            <span class="eyebrow">Notice details</span>
            <h2>Who is the notice for?</h2>
          </div>
          <div>
            <label class="lbl" for="langFr">Language</label>
            <label class="chk"><input type="checkbox" id="langFr" name="language" value="FR" checked>Français</label>
            <label class="chk"><input type="checkbox" id="langEn" name="language" value="EN">English</label>
          </div>
        </div>
        <div class="grid3">
          <div class="field span2">
            <label class="lbl" for="tenantName">Tenant name</label>
            <input type="text" id="tenantName" name="tenantName" required placeholder="e.g. Jean Locataire">
          </div>
          <div class="field">
            <label class="lbl" for="noticeDate">Notice date</label>
            <input type="date" id="noticeDate" name="noticeDate" required>
          </div>
        </div>
        <div class="grid3">
          <div class="field">
            <label class="lbl" for="unitNumber">Unit number <span class="opt">(optional)</span></label>
            <input type="text" id="unitNumber" name="unitNumber" placeholder="e.g. 101">
          </div>
          <div class="field">
            <label class="lbl" for="addressNumber">Address number</label>
            <input type="text" id="addressNumber" name="addressNumber" required placeholder="e.g. 3320">
          </div>
          <div class="field">
            <label class="lbl" for="streetName">Street name</label>
            <input type="text" id="streetName" name="streetName" required placeholder="e.g. Boul. Le Carrefour">
          </div>
        </div>
        <div class="grid3">
          <div class="field">
            <label class="lbl" for="city">City</label>
            <input type="text" id="city" name="city" required placeholder="e.g. Laval">
          </div>
          <div class="field">
            <label class="lbl" for="province">Province</label>
            <input type="text" id="province" name="province" value="QC">
          </div>
          <div class="field">
            <label class="lbl" for="postalCode">Postal code</label>
            <input type="text" id="postalCode" name="postalCode" required placeholder="e.g. H1M 1A2" oninput="fmtPC(this)">
          </div>
        </div>
        <div class="field">
          <label class="lbl" for="leaseEnd">Current Lease Renewal Date <span class="opt">(Last day of current term)</span></label>
          <input type="date" id="leaseEnd" name="leaseEnd" required>
          <div class="hint" id="termStartNote">New term starts automatically the day after.</div>
        </div>
        <div class="subbox">
          <div class="grid2">
            <div class="field">
              <label class="lbl" for="pendingTal">Pending TAL</label>
              <label class="chk" style="margin-top:0.3rem;"><input type="checkbox" id="pendingTal" name="pendingTal" value="Yes"><span class="box"></span>Unresolved Prior Renewal</label>
            </div>
            <div class="field">
              <label class="lbl" for="increasePercent">Increase percent</label>
              <input type="number" step="any" min="0" id="increasePercent" name="increasePercent" placeholder="e.g. 3.5">
            </div>
          </div>
          <div class="hint">If checked, enter only the increase percent. If not, enter both rents and the increase is calculated.</div>
        </div>
        <div class="grid3">
          <div class="field">
            <label class="lbl" for="currentRent">Current rent ($)</label>
            <input type="number" step="any" min="0" id="currentRent" name="currentRent" placeholder="e.g. 1050">
          </div>
          <div class="field">
            <label class="lbl" for="newRent">New rent ($)</label>
            <input type="number" step="any" min="0" id="newRent" name="newRent" placeholder="e.g. 1100">
          </div>
          <div class="field">
            <label class="lbl">Increase</label>
            <div class="derived" id="rentPctDisplay">&mdash;</div>
          </div>
        </div>
        <div class="grid2">
          <div class="field">
            <label class="lbl" for="termMonths">Term length (months)</label>
            <input type="number" min="1" id="termMonths" name="termMonths" placeholder="e.g. 12">
          </div>
          <div class="field">
            <label class="lbl">New term end</label>
            <div class="derived" id="termEndDisplay">&mdash;</div>
          </div>
        </div>
      </div>

      <div class="card">
        <div class="senderhead">
          <span class="eyebrow">Sender details</span>
          <h2>Who is sending the notice?</h2>
        </div>
        <div class="field">
          <label class="lbl" for="entityName">Company name</label>
          <input type="text" id="entityName" name="entityName" placeholder="e.g. Gestion Spyder Inc.">
        </div>
        <div class="field">
          <label class="lbl" for="entityAddress">Company address <span class="opt">(street)</span></label>
          <input type="text" id="entityAddress" name="entityAddress" placeholder="e.g. 12340 Place de la Minerve">
        </div>
        <div class="grid3">
          <div class="field">
            <label class="lbl" for="entityCity">City</label>
            <input type="text" id="entityCity" name="entityCity" placeholder="e.g. Montréal">
          </div>
          <div class="field">
            <label class="lbl" for="entityProvince">Province</label>
            <input type="text" id="entityProvince" name="entityProvince" placeholder="e.g. QC">
          </div>
          <div class="field">
            <label class="lbl" for="entityPostalCode">Postal code</label>
            <input type="text" id="entityPostalCode" name="entityPostalCode" placeholder="e.g. H4J 1X3" oninput="fmtPC(this)">
          </div>
        </div>
        <div class="grid2">
          <div class="field">
            <label class="lbl" for="signatoryName">Sender name</label>
            <input type="text" id="signatoryName" name="signatoryName" placeholder="e.g. Nicola Coppola">
          </div>
          <div class="field">
            <label class="lbl" for="signatoryTitle">Title</label>
            <input type="text" id="signatoryTitle" name="signatoryTitle" placeholder="e.g. Gestionnaire / Manager">
          </div>
        </div>
        <div class="grid2">
          <div class="field">
            <label class="lbl" for="contactPhone">Phone</label>
            <input type="text" id="contactPhone" name="contactPhone" placeholder="e.g. 5145551234" onblur="fmtPhone(this)" onfocus="this.select()">
          </div>
          <div class="field">
            <label class="lbl" for="contactEmail">Email</label>
            <input type="text" id="contactEmail" name="contactEmail" placeholder="e.g. nicola@gestionspyder.com">
          </div>
        </div>
        <div class="field">
          <label class="lbl" for="sigInput">Signature image <span class="opt">(PNG, optional)</span></label>
          <label class="drop" for="sigInput">
            <input type="file" id="sigInput" name="signatures" accept="image/png,image/jpeg" style="display:none">
            <span class="chip">Choose image</span>
            <span class="fname empty" id="sigName">No image selected</span>
          </label>
          <div class="hint">Transparent PNG works best &mdash; roughly 300&times;120 px at most.</div>
        </div>

      <div class="btnrow">
          <button type="button" class="go" id="btnDocx">Generate Word (.docx)</button>
          <button type="button" class="go gold" id="btnPdf">Generate PDF</button>
      </div>
      <div id="status"></div>
    </div>
    </form>

    
  </div>

<script>
  function fmtPhone(el){var v=el.value.replace(/\\D/g,"");if(v.length===10){el.value="("+v.slice(0,3)+") "+v.slice(3,6)+"-"+v.slice(6)}}
  function fmtPC(el){var v=el.value.replace(/[^a-zA-Z0-9]/g,"").toUpperCase();if(v.length===6){el.value=v.slice(0,3)+" "+v.slice(3)}}
(function () {
    var form = document.getElementById("singleForm");
    var btnDocx = document.getElementById("btnDocx");
    var btnPdf = document.getElementById("btnPdf");
    var status = document.getElementById("status");
    var sigInput = document.getElementById("sigInput");
    var sigName = document.getElementById("sigName");
    
    // Language checkboxes: mutually exclusive
    var langFr = document.getElementById("langFr");
    var langEn = document.getElementById("langEn");
    if (langFr && langEn) {
      langFr.addEventListener("change", function() { if (this.checked) langEn.checked = false; });
      langEn.addEventListener("change", function() { if (this.checked) langFr.checked = false; });
    }
    
    // Pending TAL: disable current/new rent when checked, disable increasePercent when NOT checked
    var pendingTalChk = document.getElementById("pendingTal");
    var currentRentInput = document.getElementById("currentRent");
    var newRentInput = document.getElementById("newRent");
    var increasePercentInput = document.getElementById("increasePercent");
    if (pendingTalChk && currentRentInput && newRentInput && increasePercentInput) {
      function updateFieldDisabled() {
        currentRentInput.disabled = pendingTalChk.checked;
        newRentInput.disabled = pendingTalChk.checked;
        increasePercentInput.disabled = !pendingTalChk.checked; // Inverse: disable when NOT checked
      }
      pendingTalChk.addEventListener("change", updateFieldDisabled);
      updateFieldDisabled(); // Set initial state
    }

    function setBusy(b) { btnDocx.disabled = b; btnPdf.disabled = b; }

    var rentPctDisplay = document.getElementById("rentPctDisplay");
    var leaseEndInput = document.getElementById("leaseEnd");
    var termStartNote = document.getElementById("termStartNote");
    var termMonthsInput = document.getElementById("termMonths");
    var termEndDisplay = document.getElementById("termEndDisplay");

    function updateRentPct() {
      var cur = parseFloat(currentRentInput.value);
      var neu = parseFloat(newRentInput.value);
      if (isFinite(cur) && isFinite(neu) && cur > 0) {
        var pct = ((neu - cur) / cur) * 100;
        rentPctDisplay.textContent = (Math.round(pct * 100) / 100).toFixed(2).replace(/\.00$/, "") + " %";
      } else {
        rentPctDisplay.textContent = "\u2014";
      }
    }
    currentRentInput.addEventListener("input", updateRentPct);
    newRentInput.addEventListener("input", updateRentPct);

    function fmtDate(d) {
      var p = function (n) { return (n < 10 ? "0" : "") + n; };
      return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate());
    }
    function termEndFromMonths(start, months) {
      // start + N months, then back to the last day of the previous month (day 0)
      var y = start.getFullYear(), m = start.getMonth() + months;
      return new Date(y + Math.floor(m / 12), (m % 12), 0);
    }
    function updateTermHints() {
      if (leaseEndInput.value) {
        var d = new Date(leaseEndInput.value + "T00:00:00");
        d.setDate(d.getDate() + 1);
        termStartNote.textContent = "New term starts " + fmtDate(d) + " (the day after).";
      } else {
        termStartNote.textContent = "New term starts automatically the day after.";
      }
      var months = parseInt(termMonthsInput.value, 10);
      if (months > 0 && d) {
        var end = termEndFromMonths(d, months);
        termEndDisplay.textContent = fmtDate(end);
      } else {
        termEndDisplay.textContent = "\u2014";
      }
    }
    leaseEndInput.addEventListener("change", updateTermHints);
    termMonthsInput.addEventListener("input", updateTermHints);

    sigInput.addEventListener("change", function () {
      if (sigInput.files.length) {
        sigName.textContent = sigInput.files[0].name;
        sigName.classList.remove("empty");
      } else {
        sigName.textContent = "No image selected";
        sigName.classList.add("empty");
      }
    });

    var confirmed = false;
    function startGenerate(fmt) {
      confirmed = false;
      document.getElementById("fmt").value = fmt;
      form.requestSubmit();
    }
    function showIssues(issues) {
      status.className = "show warn";
      status.innerHTML = '<strong>Check before sending. Nothing has been generated yet.</strong><ul></ul><button type="button" class="dlbtn">Generate anyway</button>';
      issues.forEach(function (text) {
        var li = document.createElement("li");
        li.textContent = text;
        status.querySelector("ul").appendChild(li);
      });
      status.querySelector("button").addEventListener("click", function () { confirmed = true; form.requestSubmit(); });
      status.scrollIntoView({ block: "nearest", behavior: "smooth" });
    }
    btnDocx.addEventListener("click", function () { startGenerate("docx"); });
    btnPdf.addEventListener("click", function () { startGenerate("pdf"); });

    form.addEventListener("submit", function (e) {
      e.preventDefault();
      var fmt = document.getElementById("fmt").value === "pdf" ? "PDF" : "Word";
      status.textContent = fmt === "PDF" ? "Generating PDF\\u2026 this can take a minute." : "Generating Word document\\u2026";
      status.className = "show busy";
      setBusy(true);

      var data = new FormData(form);
      if (confirmed) data.append("confirmed", "1");
      confirmed = false;
      fetch("/generate-single", { method: "POST", body: data })
        .then(function (res) {
          if (res.status === 409) return res.json().then(function (r) { throw { issues: r.issues }; });
          if (res.status === 401) { window.location.href = "/login"; throw { status: 401, text: "Session expired" }; }
          var warnings = res.headers.get("X-Generation-Warnings");
          var count = res.headers.get("X-Notice-Count");
          if (!res.ok) {
            return res.text().then(function (t) { throw { status: res.status, text: t }; });
          }
          return res.blob().then(function (blob) {
            var url = URL.createObjectURL(blob);
            var a = document.createElement("a");
            var cd = res.headers.get("Content-Disposition") || "";
            var m = cd.match(/filename="?([^";]+)"?/i);
            a.href = url;
            a.download = m ? m[1] : (fmt === "PDF" ? "renewal-notice.pdf" : "renewal-notice.docx");
            document.body.appendChild(a);
            a.click();
            a.remove();
            setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
            return { warnings: warnings, count: count };
          });
        })
        .then(function (r) {
          sigInput.value = "";
          sigName.textContent = "No image selected";
          sigName.classList.add("empty");
          var msg = "Generate SUCCESS \\u2014 " + (r.count || "1") + " notice downloaded as " + fmt + ".";
          if (r.warnings) {
            status.className = "show warn";
            status.textContent = msg + " Warnings: " + decodeURIComponent(r.warnings);
          } else {
            status.className = "show ok";
            status.textContent = msg;
          }
          setBusy(false);
        })
        .catch(function (err) {
          if (err && err.issues) { setBusy(false); showIssues(err.issues); return; }
          var detail = err && err.text ? " (" + err.status + ") " + err.text : " " + err;
          status.textContent = "Generation failed" + detail;
          status.className = "show err";
          setBusy(false);
        });
    });
  })();
</script>
`));
});

// Who can act for each company type, from the TAL's page on representation at a hearing.
const TAL_REPRESENTATION_URL = "https://www.tal.gouv.qc.ca/en/Who-may-represent-a-person-at-a-hearing";
const COMPANY_RULES = {
  inc: "At the hearing, an officer needs a copy of the company&rsquo;s REQ record. Anyone else, except a lawyer, also needs a board resolution.",
  senc: "Every partner signs. The TAL lists only the partners or a lawyer as representatives, so check with the TAL before sending anyone else.",
  sec: "Only the general partner can act, so the limited partners don&rsquo;t sign. If the general partner is a company, the rules for an inc. apply to it.",
  enr: "The owner signs in their own name and can send anyone they choose. If the REQ shows that a company or partnership owns the business name, pick that type instead.",
};

app.get("/procuration", (req, res) => {
  const user = verifySession(readCookie(req));
  const body = `
<form id="procForm">
    <input type="hidden" id="fmt" name="fmt" value="docx">
    <div class="card">
      ${sectionHead("Case details", "Which case is it for?")}
      <div class="grid3">
      <div class="field">
        <label class="lbl" for="tenant">Tenant 1 (partie au dossier)</label>
        <input type="text" id="tenant" name="tenant" required placeholder="e.g. Rose-Marie Mastropietro">
      </div>
      <div class="field">
        <label class="lbl" for="tenant2">Tenant 2 <span class="opt">(optional)</span></label>
        <input type="text" id="tenant2" name="tenant2" placeholder="e.g. Giovanni Mastropietro">
      </div>
      <div class="field">
        <label class="lbl" for="dossier">Dossier number</label>
        <input type="text" id="dossier" name="dossier" placeholder="e.g. 671955">
      </div>
      </div>
    </div>

    <div class="card">
      ${sectionHead("Company details", "Who is giving the mandate?")}
      <div class="grid3">
        <div class="field">
          <label class="lbl" for="companyType">Company type</label>
          <select id="companyType" name="companyType">
            <option value="inc">Inc.</option>
            <option value="senc">SENC (general partnership)</option>
            <option value="sec">SEC (limited partnership)</option>
            <option value="enr">Enr. (sole owner)</option>
          </select>
        </div>
        <div class="field span2">
          <label class="lbl" for="company">Company name</label>
          <input type="text" id="company" name="company" placeholder="e.g. 1777777 Canada Inc.">
        </div>
      </div>
      ${Object.entries(COMPANY_RULES).map(([type, rule]) => `<p class="hint tight" data-for="${type}">${rule} <a href="${TAL_REPRESENTATION_URL}" target="_blank" rel="noopener">TAL rules</a></p>`).join("\n      ")}
      <fieldset class="bare" data-for="senc">
        <div id="partners"></div>
        <button type="button" class="dlbtn" id="addPartner">+ Add a partner</button>
      </fieldset>
      <fieldset class="bare" data-for="sec">
        <div class="field">
          <label class="lbl" for="generalPartner">General partner (commandit&eacute;)</label>
          <input type="text" id="generalPartner" name="generalPartner" required placeholder="e.g. 9123456 Canada Inc.">
        </div>
      </fieldset>
      <fieldset class="bare" data-for="enr">
        <div class="field">
          <label class="lbl" for="owner">Owner&rsquo;s full name</label>
          <input type="text" id="owner" name="owner" required placeholder="e.g. John Smith">
        </div>
      </fieldset>
      <fieldset class="bare grid2" data-for="inc sec">
        <div class="field">
          <label class="lbl" for="signatory">Signatory name</label>
          <input type="text" id="signatory" name="signatory" placeholder="e.g. John Smith">
        </div>
        <div class="field">
          <label class="lbl" for="signatoryTitle">Signatory title</label>
          <input type="text" id="signatoryTitle" name="signatoryTitle" placeholder="e.g. Pr&eacute;sident.">
        </div>
      </fieldset>
    </div>

    <div class="card">
      ${sectionHead("Representative details", "Who will represent the company?", "the mandataire")}
      <div class="grid3">
        <div class="field">
          <label class="lbl" for="honorific">Title</label>
          <select id="honorific" name="honorific">
            <option value="Monsieur">Monsieur</option>
            <option value="Madame">Madame</option>
            <option value="">&mdash; none &mdash;</option>
          </select>
        </div>
        <div class="field">
          <label class="lbl" for="mandataire">Mandataire name</label>
          <input type="text" id="mandataire" name="mandataire" placeholder="e.g. Nicola Coppola">
        </div>
        <div class="field">
          <label class="lbl" for="mandataireTitle">Mandataire title</label>
          <input type="text" id="mandataireTitle" name="mandataireTitle" placeholder="e.g. Mandataire">
        </div>
      </div>
      <div class="grid3">
        <div class="field">
          <label class="lbl" for="day">Signing date &mdash; day</label>
          <input type="number" min="1" max="31" id="day" name="day" required placeholder="e.g. 15">
        </div>
        <div class="field">
          <label class="lbl" for="month">Month</label>
          <select id="month" name="month" required>
            <option value="">&mdash; month &mdash;</option>
            <option>janvier</option><option>f&eacute;vrier</option><option>mars</option>
            <option>avril</option><option>mai</option><option>juin</option>
            <option>juillet</option><option>ao&ucirc;t</option><option>septembre</option>
            <option>octobre</option><option>novembre</option><option>d&eacute;cembre</option>
          </select>
        </div>
        <div class="field">
          <label class="lbl" for="year">Year</label>
          <input type="number" min="2000" max="2100" id="year" name="year" required value="${new Date().getFullYear()}">
        </div>
      </div>
      <div class="btnrow">
          <button type="button" class="go" id="btnDocx">Generate Word (.docx)</button>
          <button type="button" class="go gold" id="btnPdf">Generate PDF</button>
        </div>
        <div id="status"></div>
    </div>
  </form>
</div>
<script>
  (function () {
    var form = document.getElementById("procForm");
    var type = document.getElementById("companyType");
    var partners = document.getElementById("partners");
    function addPartner() {
      var row = document.createElement("div");
      row.className = "partner-row";
      row.innerHTML = '<div class="field"><label class="lbl"></label><input type="text" name="partnerName" required placeholder="e.g. John Smith"></div>' +
        '<div class="field"><label class="lbl">Signed by <span class="opt">(if the partner is a company)</span></label><input type="text" name="partnerSignedBy" placeholder="e.g. Jane Smith"></div>' +
        '<button type="button" class="dlbtn">Remove</button>';
      row.querySelector("button").addEventListener("click", function () { row.remove(); numberPartners(); });
      partners.appendChild(row);
      numberPartners();
      return row;
    }
    // Labels follow the order, and the last two partners can't be removed.
    function numberPartners() {
      Array.prototype.forEach.call(partners.children, function (row, i) {
        row.querySelector("label").textContent = "Partner " + (i + 1);
        row.querySelectorAll("label").forEach(function (l, j) { l.htmlFor = row.querySelectorAll("input")[j].id = "partner" + (i + 1) + (j ? "SignedBy" : ""); });
        row.querySelector("button").hidden = partners.children.length <= 2;
      });
    }
    // Fields of the other types are disabled too, so they are neither checked nor sent.
    function showType() {
      form.querySelectorAll("[data-for]").forEach(function (el) {
        var on = el.dataset.for.split(" ").indexOf(type.value) >= 0;
        el.hidden = !on;
        if (el.tagName === "FIELDSET") el.disabled = !on;
      });
      document.getElementById("company").required = type.value !== "inc";
      document.querySelector("label[for=company]").textContent = type.value === "enr" ? "Business name" : "Company name";
      document.getElementById("signatory").required = type.value === "sec";
    }
    addPartner(); addPartner();
    document.getElementById("addPartner").addEventListener("click", function () { addPartner().querySelector("input").focus(); });
    type.addEventListener("change", showType);
    showType();
    var btnDocx = document.getElementById("btnDocx");
    var btnPdf = document.getElementById("btnPdf");
    var status = document.getElementById("status");
    function setBusy(b) { btnDocx.disabled = b; btnPdf.disabled = b; }
    function startGenerate(fmt) {
      if (!form.reportValidity()) return;
      document.getElementById("fmt").value = fmt;
      status.textContent = fmt === "pdf" ? "Generating PDF\\u2026 this can take a minute." : "Generating Word document\\u2026";
      status.className = "show busy";
      setBusy(true);
      fetch("/procuration/generate", { method: "POST", body: new FormData(form) })
        .then(function (res) {
          if (res.status === 401) { window.location.href = "/login"; throw { status: 401, text: "Session expired" }; }
          if (!res.ok) { return res.text().then(function (t) { throw { status: res.status, text: t }; }); }
          return res.blob().then(function (blob) {
            var url = URL.createObjectURL(blob);
            var a = document.createElement("a");
            var cd = res.headers.get("Content-Disposition") || "";
            var m = cd.match(/filename="?([^";]+)"?/i);
            a.href = url;
            a.download = m ? m[1] : (fmt === "pdf" ? "procuration.pdf" : "procuration.docx");
            document.body.appendChild(a);
            a.click();
            a.remove();
            setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
          });
        })
        .then(function () {
          status.textContent = "Procuration generated and downloaded.";
          status.className = "show ok";
          setBusy(false);
        })
        .catch(function (err) {
          var detail = err && err.text ? " (" + err.status + ") " + err.text : " " + err;
          status.textContent = "Generation failed" + detail;
          status.className = "show err";
          setBusy(false);
        });
    }
    btnDocx.addEventListener("click", function () { startGenerate("docx"); });
    btnPdf.addEventListener("click", function () { startGenerate("pdf"); });
    form.addEventListener("submit", function (e) { e.preventDefault(); startGenerate("docx"); });
  })();
</script>
`;
  res.type("html").send(layout(user, "Procuration", "/procuration", body));
});

// Everything the document is built from. Stored with the event, so a re-download from
// the history is the same document.
function procurationParams(body) {
  const s = (k) => String(body?.[k] || "").trim();
  const list = (k) => [].concat(body?.[k] ?? []).map((v) => String(v).trim());
  const companyType = ["senc", "sec", "enr"].includes(s("companyType")) ? s("companyType") : "inc";
  const signedBy = list("partnerSignedBy");
  return {
    companyType,
    partners: companyType === "senc"
      ? list("partnerName").map((name, i) => ({ name, signedBy: signedBy[i] || "" })).filter((x) => x.name)
      : [],
    generalPartner: companyType === "sec" ? s("generalPartner") : "",
    owner: companyType === "enr" ? s("owner") : "",
    tenant: s("tenant"),
    tenant2: s("tenant2"),
    dossier: s("dossier"),
    company: s("company") || (companyType === "inc" ? "Société Immobilière Latella Enr." : ""),
    signatory: s("signatory"),
    signatoryTitle: s("signatoryTitle"),
    mandataire: s("mandataire"),
    mandataireTitle: s("mandataireTitle"),
    honorific: String(body?.honorific ?? "Monsieur").trim(),
    day: Number(body?.day) || "",
    month: s("month"),
    year: Number(body?.year) || new Date().getFullYear(),
  };
}

app.post(
  "/procuration/generate",
  upload.none(),
  async (req, res) => {
    const workDir = fs.mkdtempSync(path.join(os.tmpdir(), "procuration-"));
    const outDir = path.join(workDir, "output");
    fs.mkdirSync(outDir, { recursive: true });
    try {
      const tenant = String(req.body?.tenant || "").trim();
      if (!tenant) {
        cleanup(workDir);
        return res.status(400).send("Tenant name is required.");
      }
      const params = procurationParams(req.body);
      if (!Number(req.body?.year) || !isRealDate(params.day, params.month, params.year)) {
        cleanup(workDir);
        return res.status(400).send("Enter a valid signing date.");
      }
      const missing = missingForType(params);
      if (missing) {
        cleanup(workDir);
        return res.status(400).send(missing);
      }
      const doc = buildProcuration(params);
      const today = new Date();
      const ymd = today.toISOString().slice(0, 10);
      const base = `Procuration_${sanitizeFilename(tenant)}_${sanitizeFilename(String(req.body?.dossier || "").trim() || "dossier")}_${ymd}`;
      const fpath = path.join(outDir, base + ".docx");
      fs.writeFileSync(fpath, await Packer.toBuffer(doc));
      const format = String(req.body?.fmt || "docx").toLowerCase() === "pdf" ? "pdf" : "docx";
      usage.logUsage({ type: "procuration", user: verifySession(readCookie(req)) || "?", format, tenant }, { ...params, format });
      await deliverSingle(res, [fpath], outDir, format, 1, []);
    } catch (err) {
      console.error(err);
      if (!res.headersSent) res.status(500).send("Error generating procuration: " + err.message);
    } finally {
      cleanupAfter(res, workDir);
    }
  }
);

app.post(
  "/generate-single",
  upload.fields([{ name: "signatures", maxCount: 1 }]),
  async (req, res) => {
    const workDir = fs.mkdtempSync(path.join(os.tmpdir(), "renewal-single-"));
    const outDir = path.join(workDir, "output");
    const assetsDir = path.join(workDir, "assets");
    fs.mkdirSync(outDir, { recursive: true });
    fs.mkdirSync(assetsDir, { recursive: true });

    try {
      const sigUpload = req.files?.signatures?.[0];
      const signatureImage = sigUpload ? fs.readFileSync(sigUpload.path) : undefined;
      if (sigUpload) cleanup(sigUpload.path);
      const sender = senderFromBody(req.body);

      // A renewal's new term starts the day AFTER the current lease ends — compute it
      // (never ask the user for dates determined by other fields). Term end derives
      // from the months entered: start + N months, then back to the previous month's
      // last day (day 0) — e.g. 2027-07-01 + 12 months -> 2028-06-30.
      const leaseEndDate = dateFromInput(req.body?.leaseEnd);
      const newTermStartDate = leaseEndDate
        ? new Date(leaseEndDate.getFullYear(), leaseEndDate.getMonth(), leaseEndDate.getDate() + 1)
        : undefined;
      const termMonthsNum = parseInt(req.body?.termMonths, 10);
      let newTermEndDate;
      if (newTermStartDate && termMonthsNum > 0) {
        const y = newTermStartDate.getFullYear(), m = newTermStartDate.getMonth() + termMonthsNum;
        newTermEndDate = new Date(y + Math.floor(m / 12), m % 12, 0);
      }

      // One "virtual sheet row" — same shape coerceRow() expects, so all the
      // existing merge/template logic runs unchanged.
      const row = {
        "Language": req.body?.language === "EN" ? "EN" : "FR",
        "Pending TAL Rent Fixation": req.body?.pendingTal === "Yes" ? "Yes" : "No",
        "Notice Date": dateFromInput(req.body?.noticeDate),
        "Tenant Name": req.body?.tenantName,
        "Unit Number": req.body?.unitNumber || "",
        "Address Number": req.body?.addressNumber || "",
        "Street Name": req.body?.streetName || "",
        "City": req.body?.city || "",
        "Province": req.body?.province || "QC",
        "Postal Code": req.body?.postalCode || "",
        "Current Lease End Date": leaseEndDate,
        "Current Rent": req.body?.currentRent,
        "New Rent": req.body?.newRent,
        "Increase Amount": "",
        "Increase Percent (only if Pending TAL = Yes)": req.body?.increasePercent,
        "New Term Start": newTermStartDate,
        "New Term End": newTermEndDate,
        "Term Length (months)": req.body?.termMonths,
      };

      if (askFirst(req, res, checkRows([row], assetsDir, signatureImage, sender))) return;
      const { count, files, warnings } = await generateRows([row], outDir, assetsDir, signatureImage, sender);

      if (count === 0) {
        cleanup(workDir);
        return res.status(400).send("No notice generated — Tenant Name is required.");
      }

      const format = String(req.body?.fmt || "docx").toLowerCase() === "pdf" ? "pdf" : "docx";
      usage.logUsage({
        type: "generate", user: verifySession(readCookie(req)) || "?",
        format, count: 1, lang: row.Language || "?",
        pendingTal: (row["Pending TAL Rent Fixation"] === "Yes"),
      }, { tenant: row["Tenant Name"], format, lang: row.Language, unit: row["Unit Number"] });
      await deliverSingle(res, files, outDir, format, count, warnings);
    } catch (err) {
      console.error(err);
      if (!res.headersSent) res.status(500).send("Error generating notice: " + err.message);
    } finally {
      cleanupAfter(res, workDir);
    }
  }
);

app.post(
  "/generate",
  upload.fields([
    { name: "dataFile", maxCount: 1 },
    { name: "signatures", maxCount: 1 },
  ]),
  async (req, res) => {
    const dataFileUpload = req.files?.dataFile?.[0];
    if (!dataFileUpload) {
      return res.status(400).send("No data sheet uploaded.");
    }

    const workDir = fs.mkdtempSync(path.join(os.tmpdir(), "renewal-"));
    const outDir = path.join(workDir, "output");
    const assetsDir = path.join(workDir, "assets");
    fs.mkdirSync(outDir, { recursive: true });
    fs.mkdirSync(assetsDir, { recursive: true });

    try {
      // Move the uploaded data sheet into the work dir with its original name.
      const dataFilePath = path.join(workDir, dataFileUpload.originalname);
      fs.renameSync(dataFileUpload.path, dataFilePath);

      // Batch-level signature: read it into memory so it applies to every generated notice
      // (eliminates the per-row "Signature Image Path" column from the data sheet).
      const sigUpload = req.files?.signatures?.[0];
      const signatureImage = sigUpload ? fs.readFileSync(sigUpload.path) : undefined;
      if (sigUpload) cleanup(sigUpload.path);

      // Batch-level sender details (filled on the site) — overrides the per-row columns.
      const sender = senderFromBody(req.body);

      const rows = readRows(dataFilePath);
      if (askFirst(req, res, checkRows(rows, assetsDir, signatureImage, sender))) return;
      const { count, files, warnings, summary } = await generateRows(rows, outDir, assetsDir, signatureImage, sender);

      if (count === 0) {
        cleanup(workDir);
        return res.status(400).send("No notices generated — check that Tenant Name is filled in for at least one row.");
      }

      const format = String(req.body?.format || "docx").toLowerCase() === "pdf" ? "pdf" : "docx";

      usage.logUsage({
        type: "generate", user: verifySession(readCookie(req)) || "?",
        format, count, lang: "mixed",
        talPending: (summary || {}).talPending || 0,
        talStandard: (summary || {}).talStandard || 0,
        langs: (summary || {}).langs || {},
      });

      // PDF mode: convert each generated .docx with LibreOffice headless, so the PDF is
      // layout-identical to the Word file (same engine Word would print with).
      await deliverZip(res, files, outDir, format, count, warnings);
    } catch (err) {
      console.error(err);
      if (!res.headersSent) res.status(500).send("Error generating notices: " + err.message);
    } finally {
      cleanupAfter(res, workDir);
    }
  }
);

// Holds back notices that need a second look: sends the list and returns true, unless the
// person has already seen it and chose to generate anyway.
function askFirst(req, res, issues) {
  if (!issues.length || req.body?.confirmed === "1") return false;
  res.status(409).json({ issues });
  return true;
}

// Removes a request's working files once the response is over, sent or aborted.
function cleanupAfter(res, dir) {
  if (res.writableFinished || res.destroyed) cleanup(dir);
  else res.on("close", () => cleanup(dir));
}

function cleanup(dir) {
  fs.rm(dir, { recursive: true, force: true }, () => {});
}

// Compose the batch-level sender object from the site's sender form fields.
// The company address is built from the split street / city / province / postal fields.
function senderFromBody(body) {
  const cityLine = [body?.entityCity, body?.entityProvince, body?.entityPostalCode]
    .filter(Boolean)
    .join(" ");
  const composedAddress = [body?.entityAddress, cityLine].filter(Boolean).join(", ");
  return {
    entityName: body?.entityName,
    entityAddress: composedAddress,
    signatoryName: body?.signatoryName,
    signatoryTitle: body?.signatoryTitle,
    contactPhone: body?.contactPhone,
    contactEmail: body?.contactEmail,
  };
}

// Local-midnight date from a YYYY-MM-DD input (avoids UTC off-by-one in negative TZs).
function dateFromInput(s) {
  if (!s) return undefined;
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return undefined;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

// Convert generated .docx files to PDF with LibreOffice (headless, isolated profile).
async function convertToPdf(files, outDir) {
  const loProfile = fs.mkdtempSync(path.join(os.tmpdir(), "lo_"));
  const converted = [];
  try {
    for (const f of files) {
      await execFileP(
        "libreoffice",
        [
          "--headless", "--norestore",
          "-env:UserInstallation=file://" + loProfile,
          "--convert-to", "pdf",
          "--outdir", outDir,
          f,
        ],
        { timeout: 120000 }
      );
      converted.push(f.replace(/\.docx$/i, ".pdf"));
    }
  } finally {
    cleanup(loProfile);
  }
  return converted;
}

// Batch delivery: convert to PDF if requested, then zip + stream to the client.
async function deliverZip(res, files, outDir, format, count, warnings) {
  let deliverFiles = files;
  if (format === "pdf") {
    deliverFiles = await convertToPdf(files, outDir);
  }

  res.setHeader("Content-Type", "application/zip");
  res.setHeader("Content-Disposition", 'attachment; filename="renewal-notices.zip"');
  res.setHeader("X-Notice-Count", String(count));
  if (warnings.length) {
    res.setHeader("X-Generation-Warnings", encodeURIComponent(warnings.join(" | ")));
  }

  const archive = archiver("zip", { zlib: { level: 9 } });
  archive.on("error", (err) => {
    throw err;
  });
  archive.pipe(res);
  for (const f of deliverFiles) archive.file(f, { name: path.basename(f) });
  await archive.finalize();
}

// Single-notice delivery: convert to PDF if requested, then send the ONE file
// directly — a single notice doesn't need a zip wrapper.
async function deliverSingle(res, files, outDir, format, count, warnings) {
  let deliverFiles = files;
  if (format === "pdf") {
    deliverFiles = await convertToPdf(files, outDir);
  }
  const file = deliverFiles[0];
  res.setHeader("Content-Type", format === "pdf" ? "application/pdf" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
  res.setHeader("X-Notice-Count", String(count));
  if (warnings.length) {
    res.setHeader("X-Generation-Warnings", encodeURIComponent(warnings.join(" | ")));
  }
  res.download(file, path.basename(file));
}

// ── Cautionnement (Lease Guarantee) ──

app.get("/cautionnement", (req, res) => {
  const user = verifySession(readCookie(req));
  const body = `<form id="cautForm">
<input type="hidden" id="fmt" name="fmt" value="docx">

<div class="card">
  <div class="senderhead split">
    <div>${sectionTitle("Endosseur", "Qui garantit le bail&nbsp;?")}</div>
    <div>
      <label class="lbl" for="lang">Langue du document</label>
      <select id="lang" name="lang">
        <option value="fr">Fran&ccedil;ais</option>
        <option value="en">English (avec le fran&ccedil;ais)</option>
      </select>
    </div>
  </div>
  <div class="hint tight" id="langHint" hidden>Page 1&nbsp;: version fran&ccedil;aise, &agrave; remettre d&rsquo;abord &agrave; la caution. Page 2&nbsp;: version anglaise, &agrave; signer, avec les initiales de la caution pour confirmer ce choix.</div>
  <div class="field">
    <label class="lbl" for="guarantor">Nom complet de l&rsquo;endosseur</label>
    <input type="text" id="guarantor" name="guarantor" placeholder="e.g. Jean Tremblay">
  </div>
  <div class="grid3">
    <div class="field"><label class="lbl" for="dobDay">Date de naissance &mdash; jour</label><input type="number" min="1" max="31" id="dobDay" name="dobDay" placeholder="e.g. 15"></div>
    <div class="field"><label class="lbl" for="dobMonth">Mois</label>
      <select id="dobMonth" name="dobMonth">
        <option value="">&mdash; mois &mdash;</option>
        <option>janvier</option><option>f&eacute;vrier</option><option>mars</option>
        <option>avril</option><option>mai</option><option>juin</option>
        <option>juillet</option><option>ao&ucirc;t</option><option>septembre</option>
        <option>octobre</option><option>novembre</option><option>d&eacute;cembre</option>
      </select>
    </div>
    <div class="field"><label class="lbl" for="dobYear">Ann&eacute;e</label><input type="number" min="1900" max="2100" id="dobYear" name="dobYear" placeholder="e.g. 1980"></div>
  </div>
  <div class="addr-label">Adresse de la caution</div>
  <div class=\"grid3\">
    <div class=\"field\"><label class=\"lbl\" for=\"addrUnit\">No. unit&#233; <span class=\"opt\">(optionnel)</span></label><input type=\"text\" id=\"addrUnit\" name=\"addrUnit\" placeholder=\"e.g. 101\"></div>
    <div class=\"field\"><label class=\"lbl\" for=\"addrNumber\">No. civique</label><input type=\"text\" id=\"addrNumber\" name=\"addrNumber\" placeholder=\"e.g. 1234\"></div>
    <div class=\"field\"><label class=\"lbl\" for=\"addrStreet\">Rue</label><input type=\"text\" id=\"addrStreet\" name=\"addrStreet\" placeholder=\"e.g. rue Principale\"></div>
  </div>
  <div class=\"grid3\">
    <div class=\"field\"><label class=\"lbl\" for=\"addrCity\">Ville</label><input type=\"text\" id=\"addrCity\" name=\"addrCity\" placeholder=\"e.g. Laval\"></div>
    <div class=\"field\"><label class=\"lbl\" for=\"addrProv\">Province</label><input type=\"text\" id=\"addrProv\" name=\"addrProv\" value=\"QC\"></div>
    <div class=\"field\"><label class=\"lbl\" for=\"addrPC\">Code postal</label><input type=\"text\" id=\"addrPC\" name=\"addrPC\" placeholder=\"e.g. H1M 1A2\" oninput=\"fmtPC(this)\"></div>
  </div>
  <div class="grid2">
    <div class="field"><label class="lbl" for="phoneRes">T&eacute;l&eacute;phone r&eacute;sidence</label><input type="text" id="phoneRes" name="phoneRes" placeholder="e.g. 5145551234" onblur="fmtPhone(this)" onfocus="this.select()"></div>
    <div class="field"><label class="lbl" for="phoneCell">Cellulaire</label><input type="text" id="phoneCell" name="phoneCell" placeholder="e.g. 5145551234" onblur="fmtPhone(this)" onfocus="this.select()"></div>
  </div>
  <div class="field"><label class="lbl" for="employer">Employeur</label><input type="text" id="employer" name="employer" placeholder="e.g. Gestion Spyder Inc."></div>
</div>

<div class="card">
  ${sectionHead("Locataire et logement", "Quel bail est garanti&nbsp;?")}
  <div class="grid2">
  <div class="field"><label class="lbl" for="tenant">Locataire</label><input type="text" id="tenant" name="tenant" required placeholder="e.g. Rose-Marie Mastropietro"></div>
  <div class="field"><label class="lbl" for="tenant2">Locataire 2 <span class="opt">(optionnel)</span></label><input type="text" id="tenant2" name="tenant2" placeholder="e.g. Giovanni Mastropietro"></div>
  </div>
  <div class="addr-label">Adresse du logement lou&eacute;</div>
  <div class=\"grid3\">
      <div class=\"field\"><label class=\"lbl\" for=\"leaseUnit\">No. unit&eacute; <span class=\"opt\">(optionnel)</span></label><input type=\"text\" id=\"leaseUnit\" name=\"leaseUnit\" placeholder=\"e.g. 104\"></div>
      <div class=\"field\"><label class=\"lbl\" for=\"leaseNumber\">No. civique</label><input type=\"text\" id=\"leaseNumber\" name=\"leaseNumber\" placeholder=\"e.g. 7211\"></div>
      <div class=\"field\"><label class=\"lbl\" for=\"leaseStreet\">Rue</label><input type=\"text\" id=\"leaseStreet\" name=\"leaseStreet\" placeholder=\"e.g. ave. Fielding\"></div>
    </div>
    <div class=\"grid3\">
      <div class=\"field\"><label class=\"lbl\" for=\"leaseCity\">Ville</label><input type=\"text\" id=\"leaseCity\" name=\"leaseCity\" placeholder=\"e.g. Laval\"></div>
      <div class=\"field\"><label class=\"lbl\" for=\"leaseProv\">Province</label><input type=\"text\" id=\"leaseProv\" name=\"leaseProv\" value=\"QC\"></div>
      <div class=\"field\"><label class=\"lbl\" for=\"leasePC\">Code postal</label><input type=\"text\" id=\"leasePC\" name=\"leasePC\" placeholder=\"e.g. H7T 0B7\" oninput=\"fmtPC(this)\"></div>
    </div>
  <div class="grid3">
    <div class="field"><label class="lbl" for="leaseDay">Date du bail &mdash; jour</label><input type="number" min="1" max="31" id="leaseDay" name="leaseDay" placeholder="e.g. 1"></div>
    <div class="field"><label class="lbl" for="leaseMonth">Mois</label>
      <select id="leaseMonth" name="leaseMonth">
        <option value="">&mdash; mois &mdash;</option>
        <option>janvier</option><option>f&eacute;vrier</option><option>mars</option>
        <option>avril</option><option>mai</option><option>juin</option>
        <option>juillet</option><option>ao&ucirc;t</option><option>septembre</option>
        <option>octobre</option><option>novembre</option><option>d&eacute;cembre</option>
      </select>
    </div>
    <div class="field"><label class="lbl" for="leaseYear">Ann&eacute;e</label><input type="number" min="2000" max="2100" id="leaseYear" name="leaseYear" placeholder="e.g. 2026"></div>
  </div>
  <div class="field"><label class="lbl" for="maxRent">Montant maximum du loyer garanti ($/mois)</label><input type="text" inputmode="decimal" id="maxRent" name="maxRent" placeholder="e.g. 1500"></div>

<div class="btnrow">
  <button type="button" class="go" id="btnDocx">G&eacute;n&eacute;rer Word (.docx)</button>
  <button type="button" class="go gold" id="btnPdf">G&eacute;n&eacute;rer PDF</button>
</div>
<div id="status"></div>
</div>
</form>

<script>
function fmtPhone(el){var v=el.value.replace(/\D/g,"");if(v.length===10){el.value="("+v.slice(0,3)+") "+v.slice(3,6)+"-"+v.slice(6)}else if(v.length>0&&v.length<10){el.value=v}}function fmtPC(el){var v=el.value.replace(/[^a-zA-Z0-9]/g,"").toUpperCase();if(v.length===6){el.value=v.slice(0,3)+" "+v.slice(3)}}
(function(){
  var form = document.getElementById("cautForm");
  var lang = document.getElementById("lang");
  function showLangHint(){ document.getElementById("langHint").hidden = lang.value !== "en"; }
  lang.addEventListener("change", showLangHint);
  showLangHint();
  var btnDocx = document.getElementById("btnDocx");
  var btnPdf = document.getElementById("btnPdf");
  var status = document.getElementById("status");
  function setBusy(b){ btnDocx.disabled = b; btnPdf.disabled = b; }
  function startGenerate(fmt){
    document.getElementById("fmt").value = fmt;
    status.textContent = fmt === "pdf" ? "Génération du PDF…" : "Génération du document…";
    status.className = "show busy";
    setBusy(true);
    fetch("/cautionnement/generate", { method: "POST", body: new FormData(form) })
      .then(function(r){
        if(r.status === 401){ window.location.href = "/login"; throw {}; }
        if(!r.ok) return r.text().then(function(t){ throw {status: r.status, text: t}; });
        return r.blob().then(function(blob){
          var url = URL.createObjectURL(blob);
          var a = document.createElement("a");
          var cd = r.headers.get("Content-Disposition") || "";
          var m = cd.match(/filename="?([^";]+)"?/i);
          a.href = url;
          a.download = m ? m[1] : (fmt === "pdf" ? "Cautionnement.pdf" : "Cautionnement.docx");
          document.body.appendChild(a); a.click(); a.remove();
          setTimeout(function(){ URL.revokeObjectURL(url); }, 2000);
        });
      })
      .then(function(){
        status.textContent = "Document généré et téléchargé.";
        status.className = "show ok";
        setBusy(false);
      })
      .catch(function(err){
        var detail = err && err.text ? " (" + err.status + ") " + err.text : " " + err;
        status.textContent = "Génération échouée" + detail;
        status.className = "show err";
        setBusy(false);
      });
  }
  btnDocx.addEventListener("click", function(){ startGenerate("docx"); });
  btnPdf.addEventListener("click", function(){ startGenerate("pdf"); });
  form.addEventListener("submit", function(e){ e.preventDefault(); startGenerate("docx"); });
})();
</script>`;
  res.type("html").send(layout(user, "Cautionnement du bail", "/cautionnement", body));
});

app.post("/cautionnement/generate", requireAuth, upload.none(), async (req, res) => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), "caut-"));
  const outDir = path.join(workDir, "output");
  fs.mkdirSync(outDir, { recursive: true });
  try {
    const tenant = String(req.body?.tenant || "").trim();
    if (!tenant) { cleanup(workDir); return res.status(400).send("Tenant name is required."); }
    
  function composeAddr(num, street, unit, city, prov, pc) {
    var parts = [];
    if (num) parts.push(num);
    if (street) parts.push(street);
    if (unit) parts.push("#" + unit);
    if (city && prov) parts.push(city + ", " + prov + (pc ? " " + pc : ""));
    else if (city) parts.push(city);
    else if (prov) parts.push(prov);
    return parts.join(" ");
  }

const lang = req.body?.lang === "en" ? "en" : "fr";
const doc = buildCautionnement({
      lang,
      guarantor: String(req.body?.guarantor || "").trim(),
      dobDay: String(req.body?.dobDay || "").trim(),
      dobMonth: String(req.body?.dobMonth || "").trim(),
      dobYear: String(req.body?.dobYear || "").trim(),
      address: composeAddr(req.body?.addrNumber || "", req.body?.addrStreet || "", req.body?.addrUnit || "", req.body?.addrCity || "", req.body?.addrProv || "", req.body?.addrPC || ""),
      phoneRes: String(req.body?.phoneRes || "").trim(),
      phoneCell: String(req.body?.phoneCell || "").trim(),
      employer: String(req.body?.employer || "").trim(),
      tenant,
      tenant2: String(req.body?.tenant2 || "").trim(),
      leaseAddress: composeAddr(req.body?.leaseNumber || "", req.body?.leaseStreet || "", req.body?.leaseUnit || "", req.body?.leaseCity || "", req.body?.leaseProv || "", req.body?.leasePC || ""),
      leaseDay: String(req.body?.leaseDay || "").trim(),
      leaseMonth: String(req.body?.leaseMonth || "").trim(),
      leaseYear: String(req.body?.leaseYear || "").trim(),
      maxRent: String(req.body?.maxRent || "").trim(),
    });
    const sanitized = sanitizeFilename(tenant);
    const base = `Cautionnement_${lang === "en" ? "EN_" : ""}${sanitized}_${new Date().toISOString().slice(0, 10)}`;
    const fpath = path.join(outDir, base + ".docx");
    fs.writeFileSync(fpath, await Packer.toBuffer(doc));
    const format = String(req.body?.fmt || "docx").toLowerCase() === "pdf" ? "pdf" : "docx";
    usage.logUsage({ type: "cautionnement", user: verifySession(readCookie(req)) || "?", format, tenant, ...(lang === "en" ? { lang: "EN" } : {}) }, { lang, tenant, tenant2: req.body?.tenant2, leaseNumber: req.body?.leaseNumber, leaseStreet: req.body?.leaseStreet, leaseUnit: req.body?.leaseUnit, leaseCity: req.body?.leaseCity, leaseProv: req.body?.leaseProv, leasePC: req.body?.leasePC, leaseDay: req.body?.leaseDay, leaseMonth: req.body?.leaseMonth, leaseYear: req.body?.leaseYear, guarantor: req.body?.guarantor, dobDay: req.body?.dobDay, dobMonth: req.body?.dobMonth, dobYear: req.body?.dobYear, addrNumber: req.body?.addrNumber, addrStreet: req.body?.addrStreet, addrUnit: req.body?.addrUnit, addrCity: req.body?.addrCity, addrProv: req.body?.addrProv, addrPC: req.body?.addrPC, phoneRes: req.body?.phoneRes, phoneCell: req.body?.phoneCell, employer: req.body?.employer, maxRent: req.body?.maxRent, format });
    await deliverSingle(res, [fpath], outDir, format, 1, []);
  } catch (err) {
    console.error(err);
    if (!res.headersSent) res.status(500).send("Error g&eacute;n&eacute;rant le cautionnement: " + err.message);
  } finally {
    cleanupAfter(res, workDir);
  }
});

// ── TAL Rent Fixation (TAL-004) calculator ──

app.get("/fixation", (req, res) => {
  const user = verifySession(readCookie(req));
  res.type("html").send(layout(user, "Rent Fixation 2027", "/fixation", `<form id="fixForm">

<div class="card">
  ${sectionHead("Unit details", "Which unit is it for?")}
  <div class="grid3">
    <div class="field span2">
      <label class="lbl" for="address">Address</label>
      <input type="text" id="address" name="address" placeholder="e.g. 1234 Any Street">
    </div>
    <div class="field">
      <label class="lbl" for="unit">Unit no.</label>
      <input type="text" id="unit" name="unit" placeholder="e.g. 101">
    </div>
  </div>
  <div class="grid3">
    <div class="field">
      <label class="lbl" for="currentRent">Current monthly rent ($)</label>
      <input type="text" inputmode="decimal" id="currentRent" name="currentRent" placeholder="e.g. $1,000.00" required>
    </div>
    <div class="field">
      <label class="lbl" for="totalUnits">Total dwelling units</label>
      <input type="number" min="1" id="totalUnits" name="totalUnits" placeholder="e.g. 24">
    </div>
    <div class="field">
      <label class="lbl" for="ipcPct">TAL base rate (%)</label>
      <input type="number" step="0.01" id="ipcPct" name="ipcPct" min="0" value="${BASE_PCT.toFixed(2)}">
    </div>
  </div>
  <div class="hint tight">${BASE_PCT.toFixed(2)}% is for ${BASE_PCT_PERIOD}. Enter the new rate once the TAL publishes it.</div>
</div>

<div class="card">
  ${sectionHead("Building income", "What does the building bring in?", "December 2026, including this unit")}
  <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:0.4rem 1rem;align-items:center;">
    <div style="font-weight:600;font-size:0.82rem;color:var(--muted);"></div>
    <div style="font-weight:600;font-size:0.82rem;color:var(--muted);">Units</div>
    <div style="font-weight:600;font-size:0.82rem;color:var(--muted);">Monthly rent ($)</div>

    <div style="padding:0.25rem 0;font-size:0.9rem;">Rented dwellings</div>
    <div class="field" style="margin:0"><input type="number" min="0" id="rentedUnits" placeholder="e.g. 23"></div>
    <div class="field" style="margin:0"><input type="text" inputmode="decimal" min="0" id="rentedTotalRent" placeholder="e.g. $24,000.00"></div>

    <div style="padding:0.25rem 0;font-size:0.9rem;">Vacant dwellings</div>
    <div class="field" style="margin:0"><input type="number" min="0" id="vacantUnits" placeholder="e.g. 1"></div>
    <div class="field" style="margin:0"><input type="text" inputmode="decimal" min="0" id="vacantTotalRent" placeholder="e.g. $1,000.00"></div>

    <div style="padding:0.25rem 0;font-size:0.9rem;">Non-residential spaces</div>
    <div class="field" style="margin:0"><input type="number" min="0" id="commercialUnits" placeholder="e.g. 1"></div>
    <div class="field" style="margin:0"><input type="text" inputmode="decimal" min="0" id="commercialTotalRent" placeholder="e.g. $0.00"></div>
  </div>
  <div class="grid3" style="margin-top:1rem;">
    <div class="field">
      <label class="lbl" for="otherIncome">Other building income <span class="opt">(per year)</span></label>
      <input type="text" inputmode="decimal" id="otherIncome" placeholder="e.g. laundry, $1,200.00">
    </div>
  </div>
</div>

<div class="card">
  ${sectionHead("Taxes and insurance", "How much did they change?", "full-year amounts, both years")}
  <div class="grid3">
    <div class="field">
      <label class="lbl" for="taxMunicipalCurrent">Municipal Taxes (2027)</label>
      <input type="text" inputmode="decimal" id="taxMunicipalCurrent" placeholder="e.g. $21,000.00">
    </div>
    <div class="field">
      <label class="lbl" for="taxMunicipalPrior">Prior (2026)</label>
      <input type="text" inputmode="decimal" id="taxMunicipalPrior" placeholder="e.g. $20,500.00">
    </div>
    <div class="field"></div>
  </div>
  <div class="grid3">
    <div class="field">
      <label class="lbl" for="taxSchoolCurrent">School Taxes (2026-2027)</label>
      <input type="text" inputmode="decimal" id="taxSchoolCurrent" placeholder="e.g. $2,000.00">
    </div>
    <div class="field">
      <label class="lbl" for="taxSchoolPrior">Prior (2025-2026)</label>
      <input type="text" inputmode="decimal" id="taxSchoolPrior" placeholder="e.g. $1,950.00">
    </div>
    <div class="field"></div>
  </div>
  <div class="grid3">
    <div class="field">
      <label class="lbl" for="insuranceCurrent">Insurance (@ Dec. 31st 2026)</label>
      <input type="text" inputmode="decimal" id="insuranceCurrent" placeholder="e.g. $11,000.00">
    </div>
    <div class="field">
      <label class="lbl" for="insurancePrior">Prior (@ Dec. 31st 2025)</label>
      <input type="text" inputmode="decimal" id="insurancePrior" placeholder="e.g. $10,500.00">
    </div>
    <div class="field"></div>
  </div>
</div>

<div class="card">
  ${sectionHead("Major repairs or improvements", "What work was done in 2026?", "one line per expense")}
  <div class="repair-head"><span>Description of Repair</span><span>Cost $</span><span>Aid $ (if applicable)</span><span>Units affected</span><span>Rent of those units</span><span></span></div>
  <div id="repairContainer"></div>
  <button type="button" id="addRepair" style="font-size:0.85rem;padding:0.4rem 0.8rem;border:1px dashed var(--line);background:none;border-radius:8px;cursor:pointer;color:var(--muted);">&plus; Add repair</button>
  <div class="btnrow">
    <button type="submit" class="go" id="calcBtn">Calculate adjustment</button>
  </div>
</div>
</form>

<div id="results"></div>

<script>
window.fmt$ = function(n){return (n < 0 ? "-$" : "$") + Math.abs(Number(n)).toLocaleString("en-US", {minimumFractionDigits:2, maximumFractionDigits:2});};
window.un$ = function(v){return v.replace(/[$ ,]/g, "");};
(function(){
  var f = document.getElementById("fixForm"), rb = document.getElementById("calcBtn"), rx = document.getElementById("results");
  var rc = document.getElementById("repairContainer");
  var rIdx = 0;
    function fmt$(n) { return window.fmt$(n); }
    function un$(v) { return window.un$(v); }
    function bindCurrency(el) {
    el.addEventListener("focus", function(){ this.value = un$(this.value); });
    el.addEventListener("blur", function(){ if (this.value) this.value = fmt$(un$(this.value)); });
  }
  function addRow(desc, amt, aid, units){
    var i = rIdx++;
    var d = document.createElement("div"); d.className = "repair-row"; d.dataset.idx = i;
    d.innerHTML =
      '<div class="field"><input type="text" data-field="desc" placeholder="Description (e.g. Windows)" value="' + (desc||"") + '"></div>' +
      '<div class="field"><input type="text" data-field="amount" placeholder="Cost $" value="' + (amt||"") + '"></div>' +
      '<div class="field"><input type="text" data-field="aid" placeholder="Aid $" value="' + (aid||"") + '"></div>' +
      '<div class="field"><input type="number" min="1" data-field="units" placeholder="All" value="' + (units||"") + '"></div>' +
      '<div class="field"><input type="text" data-field="unitsRent" placeholder="$ / month"></div>' +
      '<button type="button" class="rclose" onclick="this.parentElement.remove()">&times;</button>';
    bindCurrency(d.querySelector("[data-field=amount]"));
    bindCurrency(d.querySelector("[data-field=aid]"));
    bindCurrency(d.querySelector("[data-field=unitsRent]"));
    rc.appendChild(d);
  }
  document.getElementById("addRepair").onclick = function(){ addRow(); };
  // Start with 1 empty row
  addRow();

  // Bind currency formatting to all dollar fields
  bindCurrency(document.getElementById("currentRent"));
  bindCurrency(document.getElementById("rentedTotalRent"));
  bindCurrency(document.getElementById("vacantTotalRent"));
  bindCurrency(document.getElementById("commercialTotalRent"));
  bindCurrency(document.getElementById("otherIncome"));
  bindCurrency(document.getElementById("taxMunicipalCurrent"));
  bindCurrency(document.getElementById("taxMunicipalPrior"));
  bindCurrency(document.getElementById("taxSchoolCurrent"));
  bindCurrency(document.getElementById("taxSchoolPrior"));
  bindCurrency(document.getElementById("insuranceCurrent"));
  bindCurrency(document.getElementById("insurancePrior"));

  function esc(v){ var d = document.createElement("div"); d.textContent = v; return d.innerHTML; }
  function line(label, amount, hint){
    return '<tr><td style="padding:0.4rem 0">' + esc(label) + (hint ? '<div class="hint" style="margin:0">' + esc(hint) + '</div>' : '') +
      '</td><td style="text-align:right;font-weight:600;vertical-align:top;padding:0.4rem 0">' + fmt$(amount) + '</td></tr>';
  }
  function pct(n){ return n.toFixed(2) + "%"; }
  function showError(message){
    rx.innerHTML = '<div class="card" role="alert" style="background:#fdf0ee;color:#8f2a27;"><p>' + esc(message) + '</p></div>';
    rx.className = "show";
  }

  f.onsubmit = function(e){
    e.preventDefault(); rb.disabled = true; rb.textContent = "Calculating\u2026";
    fetch("/fixation/generate", { method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(fixationInputs()) })
      .then(function(r){ return r.json(); })
      .then(function(d){
        if (d.error) { showError(d.error); return; }
        var t = d.total, rows = line("Base adjustment", t.baseAdjMonthly, pct(d.inputs.ipcPct) + " of " + fmt$(d.inputs.currentRent));
        d.taxItems.forEach(function(x){
          if (!x.prior) return;
          var change = x.variationPct > 0
            ? "Up " + pct(x.variationPct) + ", " + pct(x.appliedPct) + " above the base rate"
            : "Down " + pct(-x.variationPct);
          rows += line(x.label, x.monthly, change + " \u00d7 " + fmt$(x.unitMonthly) + " a month for this unit");
        });
        d.repairs.forEach(function(x){
          rows += line(x.description || "Major repair", x.monthly, "5% a year of " + fmt$(x.net) + " \u00d7 " + pct(x.share * 100) + " share");
        });
        rx.innerHTML =
          '<div class="card"><h2>Adjustment result</h2>' +
          '<p class="hint" style="margin:0 0 0.6rem">' + (d.share ? "This unit is " + pct(d.share * 100) + " of the building\u2019s income (" + fmt$(d.rentRoll.annualIncome || d.inputs.currentRent * 12) + " a year). " : "") + 'Amounts are per month.</p>' +
          '<table style="width:100%;border-collapse:collapse;font-size:0.9rem;">' + rows +
          '<tr style="border-top:2px solid var(--gold)"><td style="padding:0.6rem 0;font-weight:700">Total monthly adjustment</td><td style="text-align:right;font-weight:700">' + fmt$(t.totalAdjMonthly) + ' (' + pct(t.increasePct * 100) + ')</td></tr>' +
          '<tr><td style="padding:0.4rem 0;font-weight:700">New monthly rent<div class="hint" style="margin:0;font-weight:400">' + fmt$(t.newRent) + ' rounded to the nearest dollar</div></td><td style="text-align:right;font-weight:700;font-size:1.25rem">' + fmt$(t.roundedRent) + '</td></tr>' +
          '</table>' +
          d.notes.map(function(n){ return '<p class="callout" style="margin:0.8rem 0 0">' + esc(n) + '</p>'; }).join("") +
          '<div class="btnrow" style="margin-top:1.2rem">' +
          '<button type="button" class="go" onclick="downloadPdf()">Download PDF Summary</button>' +
          '<button type="button" class="go" style="background:var(--ink)" onclick="downloadDocx()">Download Word</button>' +
          '</div></div>';
        rx.className = "show";
        window.scrollTo({top:rx.offsetTop-20,behavior:"smooth"});
      })
      .catch(function(err){ showError("Error: " + err.message); })
      .then(function(){ rb.disabled = false; rb.textContent = "Calculate adjustment"; });
  };
})();
function fixationInputs() {
  var money = function(el){ return parseFloat(un$(el.value)) || 0; };
  var body = { majorRepairs: [] };
  ["address", "unit", "ipcPct"].forEach(function(id){ body[id] = document.getElementById(id).value; });
  ["totalUnits", "rentedUnits", "vacantUnits", "commercialUnits"].forEach(function(id){ body[id] = parseInt(document.getElementById(id).value) || 0; });
  ["currentRent", "rentedTotalRent", "vacantTotalRent", "commercialTotalRent", "otherIncome", "taxMunicipalCurrent", "taxMunicipalPrior",
    "taxSchoolCurrent", "taxSchoolPrior", "insuranceCurrent", "insurancePrior"].forEach(function(id){ body[id] = money(document.getElementById(id)); });
  document.querySelectorAll(".repair-row").forEach(function(row){
    var field = function(name){ return row.querySelector("[data-field=" + name + "]"); };
    if (money(field("amount")) > 0) body.majorRepairs.push({
      description: field("desc").value, amount: money(field("amount")), aid: money(field("aid")),
      units: parseInt(field("units").value) || 0, unitsRent: money(field("unitsRent"))
    });
  });
  return body;
}
function downloadFix(fmt) {
  var body = fixationInputs();
  body.fmt = fmt;
  var btn = document.querySelector(".btnrow .go");
  if (btn) btn.disabled = true;
  var addr_slug = (document.getElementById("address").value || "property").replace(/[^a-zA-Z0-9-]/g, "_").replace(/_+/g, "_").replace(/^_|_$/g, "").substring(0, 30) || "property";
  var unt_slug = (document.getElementById("unit").value || "unit").replace(/[^a-zA-Z0-9-]/g, "_").replace(/_+/g, "_").replace(/^_|_$/g, "") || "unit";
  fetch("/fixation/download", { method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(body) })
    .then(function(r){ if(!r.ok) throw Error(r.statusText); return r.blob(); })
    .then(function(blob){
      var a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = fmt === "pdf" ? addr_slug + "_" + unt_slug + "_TAL_Rent_Fixation_Summary.pdf" : addr_slug + "_" + unt_slug + "_TAL_Rent_Fixation_Summary.docx";
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function(){ URL.revokeObjectURL(a.href); }, 2000);
      if (btn) btn.disabled = false;
    })
    .catch(function(err){ alert("Download failed: " + err.message); if (btn) btn.disabled = false; });
}
function downloadPdf() { downloadFix("pdf"); }
function downloadDocx() { downloadFix("docx"); }
</script>`));
});

app.post("/fixation/generate", requireAuth, express.json(), (req, res) => {
  try {
    const result = calculate(req.body);
    usage.logUsage({ type: "fixation", user: verifySession(readCookie(req)) || "?" });
    res.json(result);
  } catch (err) {
    if (!(err instanceof InputError)) console.error(err);
    res.status(400).json({ error: err instanceof InputError ? err.message : "The calculation failed." });
  }
});

app.post("/fixation/download", requireAuth, express.json(), async (req, res) => {
  try {
    const result = calculate(req.body);
    const doc = buildSummary(result);
    const workDir = fs.mkdtempSync(path.join(os.tmpdir(), "fixpdf-"));
    const outDir = path.join(workDir, "output");
    fs.mkdirSync(outDir, { recursive: true });
    const addr = sanitizeFilename(String(req.body?.address || "")) || "property";
    const unt = sanitizeFilename(String(req.body?.unit || "")) || "unit";
    const base = `${addr}_${unt}_TAL_Rent_Fixation_Summary`;
    const fpath = path.join(outDir, base + ".docx");
    fs.writeFileSync(fpath, await Packer.toBuffer(doc));
    const format = String(req.body?.fmt || "pdf").toLowerCase() === "pdf" ? "pdf" : "docx";
    usage.logUsage({ type: "fixation_download", user: verifySession(readCookie(req)) || "?", format });
    await deliverSingle(res, [fpath], outDir, format, 1, []);
    cleanupAfter(res, workDir);
  } catch (err) {
    console.error(err);
    if (!res.headersSent) res.status(err instanceof InputError ? 400 : 500).send("Error generating summary: " + err.message);
  }
});

// TAL forms — static PDFs served from the tal-forms/ directory.
const TAL_FORMS_DIR = path.join(__dirname, "tal-forms");
const TAL_FORMS = [
  { section: "en", filename: "Lease_Annex_EN.pdf", label: "Lease of a Dwelling — Annex (Mandatory Form)", desc: "Official TAL Lease Annex in English (C.c.Q.). Mandatory form for every Québec residential lease with all legal particulars, tables, and signatures." },
  { section: "en", filename: "TAL_102_Repossession_EN.pdf", label: "Application for Repossession of a Dwelling (TAL-102-E)", desc: "TAL Form 102-E in English. Used by a landlord-owner to apply to repossess a dwelling — complete with notification, conciliation, and settlement sections." },
  { section: "fr", filename: "Bail_Logement_FR.pdf", label: "Bail de logement — Annexe (Formulaire obligatoire)", desc: "Formulaire obligatoire du Tribunal administratif du logement en français (C.c.Q.). Annexe au bail résidentiel québécois avec toutes les mentions légales, tableaux et signatures." },
  { section: "fr", filename: "RN_2026_Fixation_FR.pdf", label: "Renseignements nécessaires à la fixation du loyer 2026-2027 (TAL-004-E/F)", desc: "Formulaire TAL-004-E en français. État des revenus et dépenses de l'immeuble pour la fixation du loyer — section 12 pour les réparations majeures, frais d'énergie, assurances, et plus. Année de référence 2025." },
];

function formsPage(user, title, eyebrow, forms, lang) {
  const cards = forms.map(f => `<div class="card" style="margin-bottom:0.9rem;"><h2>${f.label}</h2><p>${f.desc}</p><a class="downlink" href="/tal-forms/${encodeURIComponent(f.filename)}" download>Download PDF &rarr;</a></div>`).join("");
  return layout(user, title, "/forms/" + lang, `<h2>${title}</h2><div class="sub">${eyebrow}</div>${cards}`);
}

app.get("/useful", requireAuth, (req, res) => res.redirect("/useful/apq"));

app.get("/useful/apq", requireAuth, (req, res) => res.redirect("/useful/apq/fr"));

const APQ_EN_FILES = new Set([
  "2018-10-building-regulations-apq.pdf",
  "animals-v06-24.pdf", "announcement-v06-24.pdf",
  "electricity-v06-24.pdf", "exterminator-v06-24.pdf",
  "frequent-late-payment-of-rent-v06-24.pdf",
  "lease-termination-agreement-v06-24.pdf",
  "mandate-for-a-hearing-v06-24.pdf",
  "non-collaboration-pour-la-location-du-logement-v06-24.pdf",
  "non-cooperation-for-the-rental-of-the-dwelling-v06-24.pdf",
  "non-payment-of-rent-notice-v06-24.pdf",
  "notice-of-lease-assignment-v06-24.pdf",
  "notice-of-major-repair-andor-improvement-v06-24.pdf",
  "notice-of-production-of-an-expert-report-v06-24.pdf",
  "notice-of-subletting-of-dwelling-v06-24.pdf",
  "nsf-cheque-notice-v06-24.pdf",
  "odors-of-cannabis-v06-24.pdf",
  "peaceful-enjoyment-v06-24.pdf",
  "presence-of-a-bbq-v06-24.pdf",
  "rent-due-reminder.pdf",
  "response-to-a-notice-of-lease-assignment-acceptation-v06-24.pdf",
  "response-to-a-notice-of-subletting-of-dwelling-refusal-v06-24.pdf",
  "sanitation-v06-24.pdf",
  "suretyship-of-a-lease-cautionnement-du-bail.pdf",
  "use-of-common-areasbicycles-v06-24.pdf",
  "visit-of-the-apartment-v06-24.pdf",
  "washer-andor-dryer-v06-24.pdf",
  "apq_eng_offre-de-location2022-dynamique.pdf",
  "le-guide-du-propriétaire-locatif-ang-2022.pdf",
  "letter-caution-bbq.pdf",
]);

function apqLabel(f) {
  let base = f.replace(/\.pdf$/i, "").replace(/[-_]/g, " ").replace(/\s+/g, " ").trim();
  const fillable = /\bremplissable\b/i.test(base);
  const version = (base.match(/\bv06 24\b/i) ? "v. 06-24" : (base.match(/(20\d\d)/) || [])[1]) || "";
  base = base.replace(/\bremplissable\b/i, "").replace(/\bv06 24\b/i, "").replace(/(20\d\d)( \d\d)?\b/g, "")
    .replace(/\bapq\b/ig, "").replace(/\bdynamique\b/i, "").replace(/\s+/g, " ").trim();
  base = base.slice(0, 1).toUpperCase() + base.slice(1);
  return { title: base || f, fillable, version };
}

function serveAPQ(lang, req, res) {
  const apqDir = path.join(__dirname, "useful", "apq");
  // One row per form: the print PDF and its fillable twin (if any) side by side.
  const groups = new Map();
  try {
    for (const f of fs.readdirSync(apqDir)) {
      if (!f.endsWith(".pdf") || (lang === "en" ? !APQ_EN_FILES.has(f) : APQ_EN_FILES.has(f))) continue;
      const d = apqLabel(f);
      const key = d.title.toLowerCase() + "|" + d.version;
      const g = groups.get(key) || { title: d.title, version: d.version, files: [] };
      g.files.push(d.fillable ? { f, fill: true } : { f, fill: false });
      groups.set(key, g);
    }
  } catch (_) {}
  const items = [...groups.values()].sort((a, b) => a.title.localeCompare(b.title, "fr"));
  items.forEach(g => g.files.sort((a, b) => Number(a.fill) - Number(b.fill)));
  const fillTxt = lang === "en" ? "Fillable" : "Remplissable";
  const list = items.map(g =>
    `<div class="doc row" data-q="${esc((g.title + " " + g.files.map(x => x.f).join(" ")).toLowerCase())}"><span class="fi">${icon("file")}</span><span class="t">${esc(g.title)}${g.version ? `<small>${esc(g.version)}</small>` : ""}</span><span class="acts">${g.files.map(x =>
      `<a${x.fill ? ' class="fill"' : ""} href="/useful/apq/${encodeURIComponent(x.f)}" download>${icon("download")}${x.fill ? fillTxt : "PDF"}</a>`).join("")}</span></div>`
  ).join("");

  const user = verifySession(readCookie(req));
  const t = lang === "en"
    ? { title: "APQ forms", sub: "Notices and letters from the Association des propriétaires du Québec.", ph: "Search forms…", none: "No forms match your search.", n: "forms" }
    : { title: "Formulaires APQ", sub: "Avis et lettres de l&rsquo;Association des propri&eacute;taires du Qu&eacute;bec.", ph: "Rechercher un formulaire…", none: "Aucun formulaire ne correspond.", n: "formulaires" };
  const body = `<div class="page-head wide"><span class="eyebrow">Forms library</span><h1>${t.title}</h1><p>${t.sub}</p></div>
<div class="doc-tools">
  <div class="search">${icon("search")}<input type="search" id="docq" placeholder="${t.ph}" autocomplete="off"></div>
  <div class="seg"><a href="/useful/apq/en"${lang === "en" ? ' class="on"' : ""}>English</a><a href="/useful/apq/fr"${lang === "fr" ? ' class="on"' : ""}>Fran&ccedil;ais</a></div>
  <span class="doc-count" id="doccount">${items.length} ${t.n}</span>
</div>
<div class="doc-list" id="doclist">${list}</div>
<p class="doc-empty" id="docempty">${t.none}</p>
<script>
(function(){var q=document.getElementById("docq"),docs=[].slice.call(document.querySelectorAll("#doclist .doc")),c=document.getElementById("doccount"),e=document.getElementById("docempty");
q.addEventListener("input",function(){var v=q.value.trim().toLowerCase(),n=0;docs.forEach(function(d){var m=!v||d.dataset.q.indexOf(v)>-1;d.style.display=m?"":"none";if(m)n++});c.textContent=n+" ${t.n}";e.style.display=n?"none":"block"});})();
</script>`;
  res.type("html").send(layout(user, t.title, "/useful/apq/" + lang, body));
}

app.get("/useful/apq/en", requireAuth, (req, res) => serveAPQ("en", req, res));
app.get("/useful/apq/fr", requireAuth, (req, res) => serveAPQ("fr", req, res));

// ── TAL notice forms (English) hosted externally on tal.gouv.qc.ca ──
const TAL_NOTICES_EN = [
  { cat: "General Notice", items: [
    { label: "Discontinuance or agreement", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_013A_E.pdf" },
    { label: "Notice of change of address", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_047A_E.pdf" },
    { label: "Translation of a decision", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_129A_E.pdf" },
    { label: "Unavailability", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_126A_E.pdf" },
  ]},
  { cat: "Notices for Lessors — Dwelling", items: [
    { label: "Notice of intent to convert a rental property to divided co-ownership", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/AV_041.pdf" },
    { label: "Notice of major improvements or repairs", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_808A_E.pdf" },
    { label: "Offer to sell", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/AV_051.pdf" },
  ]},
  { cat: "Notices for Lessors — Notices to Lessee(s)", items: [
    { label: "Notice of eviction for subdivision, enlargement or change of destination", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_815A_E.pdf" },
    { label: "Notice of rent increase and modification of another condition of the lease", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_806A_E.pdf" },
    { label: "Notice of rent increase and modification – Lease including services of personal nature", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_819A_E.pdf" },
    { label: "Notice of repossession", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_809A_E.pdf" },
    { label: "Notice to a new lessee (last rent paid)", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_823A_E.pdf" },
    { label: "Notice to a new lessee (maximum rent)", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_827A_E.pdf" },
    { label: "Notice to new lessee (change of destination – dwelling for seniors)", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_824A_E.pdf" },
    { label: "Response to a notice of assignment of lease (as of February 21, 2024)", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_828A_E.pdf" },
    { label: "Written notice of modifications to a lease upon renewal", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_816A_E.pdf" },
  ]},
  { cat: "Notices for Lessees — Termination of a Lease", items: [
    { label: "Termination because of spousal violence, sexual violence or violence towards a child", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_818A_E.pdf" },
    { label: "Termination due to a disability", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_821A_E.pdf" },
    { label: "Termination due to admission to a residential and long-term care centre", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_813A_E.pdf" },
    { label: "Termination due to allocation of a dwelling in low-rental housing", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_812A_E.pdf" },
  ]},
  { cat: "Notices for Lessees — Modification of Lease, Rent, Sublet", items: [
    { label: "Assignment of lease agreement", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_817A_E.pdf" },
    { label: "Lessee's response to a notice of rent increase and modification of the lease", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_810A_E.pdf" },
    { label: "Notice of lease assignment", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_802A_E.pdf" },
    { label: "Notice of non-renewal of the lease by the lessee", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_807A_E.pdf" },
    { label: "Notice of rent deposit", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_805A_E.pdf" },
    { label: "Notice of subletting of dwelling", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_814A_E.pdf" },
  ]},
  { cat: "Notices for Lessees — Other Notices", items: [
    { label: "Notice of abandonment of a dwelling", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_801A_E.pdf" },
    { label: "Notice of cessation of cohabitation", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_803A_E.pdf" },
    { label: "Notice of lessee's death", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_804A_E.pdf" },
    { label: "Rent deposit (TAL-003A-E)", url: "https://www.tal.gouv.qc.ca/sites/default/files/TAL_003A_E.pdf" },
    { label: "Response to a notice of eviction", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_826A_E.pdf" },
    { label: "Response to a notice of repossession", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_811A_E.pdf" },
  ]},
];

function talFormsPage(lang, req, res) {
  const en = lang === "en";
  const sections = en ? TAL_NOTICES_EN : TAL_NOTICES;
  const hosted = TAL_FORMS.filter(f => f.section === lang).map(f =>
    `<div class="feat-doc"><span class="eyebrow">${en ? "Mandatory form" : "Formulaire"}</span><h4>${f.label}</h4><p>${f.desc}</p><a class="downlink" href="/tal-forms/${encodeURIComponent(f.filename)}" download>${icon("download")}${en ? "Download PDF" : "T&eacute;l&eacute;charger le PDF"}</a></div>`
  ).join("");
  const noticeSections = sections.map(sec =>
    `<h2 class="sec-title">${sec.cat}</h2><div class="doc-list">${sec.items.map(item =>
      `<a class="doc" href="${item.url}" target="_blank" rel="noopener"><span class="fi">${icon("file")}</span><span class="t">${item.label}</span><span class="dl">${icon("ext")}</span></a>`
    ).join("")}</div>`
  ).join("");
  const t = en
    ? { title: "TAL forms", sub: "Official Tribunal administratif du logement forms and notice models.", src: "https://www.tal.gouv.qc.ca/en/models-of-notices/find-a-notice-model", note: "official notices may be updated by the Tribunal." }
    : { title: "Formulaires TAL", sub: "Formulaires officiels et mod&egrave;les d&rsquo;avis du Tribunal administratif du logement.", src: "https://www.tal.gouv.qc.ca/fr/modeles-d-avis/trouver-un-modele-d-avis", note: "les avis officiels peuvent &ecirc;tre mis &agrave; jour par le Tribunal." };
  const body = `<div class="page-head wide"><span class="eyebrow">Forms library</span><h1>${t.title}</h1><p>${t.sub}</p></div>
<div class="doc-tools"><div class="seg"><a href="/forms/en"${en ? ' class="on"' : ""}>English</a><a href="/forms/fr"${!en ? ' class="on"' : ""}>Fran&ccedil;ais</a></div></div>
<div class="feat-list">${hosted}</div>
${noticeSections}
<p class="smallnote">Source&nbsp;: <a href="${t.src}" target="_blank" rel="noopener">tal.gouv.qc.ca</a> &mdash; ${t.note}</p>`;
  res.type("html").send(layout(verifySession(readCookie(req)), t.title, "/forms/" + lang, body));
}

app.get("/forms/en", requireAuth, (req, res) => talFormsPage("en", req, res));

// ── TAL notice forms hosted externally on tal.gouv.qc.ca (linked, not self-hosted) ──
const TAL_NOTICES = [
  { cat: "Avis généraux", items: [
    { label: "Avis de changement d'adresse", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_047_E.pdf" },
    { label: "Bon de commande – Transcription d'une audience", url: "https://www.tal.gouv.qc.ca/sites/default/files/TAL_050_I.pdf" },
    { label: "Désistement ou entente", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_013_E.pdf" },
    { label: "Non-disponibilités", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_126_E.pdf" },
    { label: "Traduction d'une décision", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_129_E.pdf" },
  ]},
  { cat: "Avis d'un locateur au locataire — Logement", items: [
    { label: "Avis d'intention de convertir un immeuble locatif en copropriété divise", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/AV_040.pdf" },
    { label: "Avis de réparation ou d'amélioration majeure", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_808_E.pdf" },
    { label: "Offre de vente", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/AV_050.pdf" },
  ]},
  { cat: "Avis d'un locateur au locataire — Avis au(x) locataire(s)", items: [
    { label: "Avis au nouveau locataire (changement d'affectation d'un logement pour aînés)", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_824_E.pdf" },
    { label: "Avis au nouveau locataire (dernier loyer payé)", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_823_E.pdf" },
    { label: "Avis au nouveau locataire (loyer maximal)", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_827_E.pdf" },
    { label: "Avis d'augmentation de loyer et de modification d'une autre condition du bail", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_806_E.pdf" },
    { label: "Avis d'augmentation de loyer – Bail avec services personnels", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_819_E.pdf" },
    { label: "Avis d'éviction pour subdivision, agrandissement ou changement d'affectation", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_815_E.pdf" },
    { label: "Avis de reprise de logement", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_809_E.pdf" },
    { label: "Écrit constatant les modifications au bail pour sa reconduction", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_816_E.pdf" },
    { label: "Réponse à un avis de cession de bail (à compter du 21 février 2024)", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_828_E.pdf" },
  ]},
  { cat: "Avis d'un locataire au locateur — Résiliation du bail", items: [
    { label: "Résiliation en raison d'un handicap", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_821_E.pdf" },
    { label: "Résiliation en raison de violence conjugale, sexuelle ou envers un enfant", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_818_E.pdf" },
    { label: "Résiliation suite à l'admission en CHSLD ou résidence privée pour aînés", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_813_E.pdf" },
    { label: "Résiliation suite à l'attribution d'un logement à loyer modique", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_812_E.pdf" },
  ]},
  { cat: "Avis d'un locataire au locateur — Modification du bail, loyer, sous-location", items: [
    { label: "Avis de cession de bail", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_802_E.pdf" },
    { label: "Avis de dépôt de loyer", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_805_E.pdf" },
    { label: "Avis de non-reconduction du bail par le locataire", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_807_E.pdf" },
    { label: "Avis de sous-location du logement", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_814_E.pdf" },
    { label: "Contrat de cession de bail", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_817_E.pdf" },
    { label: "Réponse du locataire à l'avis d'augmentation et de modification du bail", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_810_E.pdf" },
  ]},
  { cat: "Avis d'un locataire au locateur — Autres avis", items: [
    { label: "Avis d'abandon du logement", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_801_E.pdf" },
    { label: "Avis en cas de cessation de cohabitation", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_803_E.pdf" },
    { label: "Avis en cas de décès du locataire", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_804_E.pdf" },
    { label: "Dépôt de loyer (TAL-003-E)", url: "https://www.tal.gouv.qc.ca/sites/default/files/TAL_003_E.pdf" },
    { label: "Réponse à un avis d'éviction", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_826_E.pdf" },
    { label: "Réponse à un avis de reprise de logement", url: "https://www.tal.gouv.qc.ca/sites/default/files/notices/TAL_811_E.pdf" },
  ]},
];

app.get("/forms/fr", requireAuth, (req, res) => talFormsPage("fr", req, res));

app.get("/tal-forms/:file", requireAuth, (req, res) => {
  const fname = req.params.file;
  // Basic security — only allow filenames that actually exist in our known list
  const match = TAL_FORMS.find(f => f.filename === fname);
  if (!match) return res.status(404).send("Form not found.");
  const fpath = path.join(TAL_FORMS_DIR, fname);
  if (!fs.existsSync(fpath)) return res.status(404).send("File not found on disk.");
  res.download(fpath, fname);
});

// Serve the bundled sample data sheet so users can grab a template from the page.
app.get("/sample", (req, res) => {
  res.download(path.join(__dirname, "sample_data_template-2.xlsx"), "sample_data_template-2.xlsx");
});

// Spyder Holdings favicons (small, explicit routes — no static middleware on purpose).
// Filenames are unique-ish so a Cloudflare-cached 404 can never shadow them.
app.get("/favicon-spyder-16.png", (req, res) => res.sendFile(path.join(__dirname, "favicon-16.png")));
app.get("/favicon-spyder-32.png", (req, res) => res.sendFile(path.join(__dirname, "favicon-32.png")));
// Serve static files from useful/ after custom routes have priority
app.use("/useful", express.static(path.join(__dirname, "useful")));

app.listen(PORT, () => {
  console.log(`${TEMPLATE_NAME} server listening on port ${PORT}`);
});
