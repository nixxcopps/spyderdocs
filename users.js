// users.js — user accounts, stored outside the repo with scrypt-hashed passwords.
// Lives next to usage.log: $SPYDERDOCS_DATA/users.json (default ~/.spyderdocs/users.json).
// The first start seeds it from AUTH_USER/AUTH_PASS/AUTH_USERS; after that the file is
// the only source of accounts and those env passwords are ignored.
//
// Locked out? On the server, from the app folder:  node users.js reset <username>
const crypto = require("crypto");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { promisify } = require("util");
const scrypt = promisify(crypto.scrypt);

const DIR = process.env.SPYDERDOCS_DATA || path.join(os.homedir(), ".spyderdocs");
const FILE = path.join(DIR, "users.json");
const MIN_PASSWORD = 8;
const NAME_RE = /^[A-Za-z0-9][A-Za-z0-9._@-]{1,39}$/;

// A problem the admin can fix; the message is shown on the page.
class UserError extends Error {}

const encode = (salt, key) => `scrypt$${salt.toString("base64url")}$${key.toString("base64url")}`;
async function hashPassword(password) {
  const salt = crypto.randomBytes(16);
  return encode(salt, await scrypt(password, salt, 64));
}
async function checkHash(password, stored) {
  const [, salt, key] = stored.split("$");
  const want = Buffer.from(key, "base64url");
  const got = await scrypt(password, Buffer.from(salt, "base64url"), want.length);
  return crypto.timingSafeEqual(got, want);
}
// Checked for unknown usernames, so a sign-in takes the same time either way.
const DUMMY = encode(crypto.randomBytes(16), crypto.randomBytes(64));

// Read on every call, so `node users.js reset` takes effect without a restart. An
// unreadable file throws rather than quietly bringing the old env passwords back.
function load() {
  const data = JSON.parse(fs.readFileSync(FILE, "utf8"));
  if (!data || !Array.isArray(data.users)) throw new Error(`${FILE} is not a valid user list`);
  return data.users;
}
function save(users) {
  const tmp = `${FILE}.${process.pid}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify({ version: 1, users }, null, 2) + "\n", { mode: 0o600 });
  fs.renameSync(tmp, FILE); // atomic: never leaves a half-written list
}

// seed: { username: plainPassword }
function init(seed) {
  if (fs.existsSync(FILE)) {
    load();
    return false;
  }
  const names = Object.keys(seed);
  if (!names.length) throw new Error("No users configured. Set AUTH_USER/AUTH_PASS or AUTH_USERS for the first start.");
  fs.mkdirSync(DIR, { recursive: true });
  save(names.map((name) => {
    const salt = crypto.randomBytes(16);
    // An empty session stamp matches cookies issued before this file existed.
    return { name, hash: encode(salt, crypto.scryptSync(seed[name], salt, 64)), session: "" };
  }));
  return true;
}

const list = () => load();
const find = (name) => load().find((u) => u.name === name) || null;
const newSession = () => crypto.randomBytes(9).toString("base64url");

async function verify(name, password) {
  const u = find(name);
  const ok = await checkHash(password, u ? u.hash : DUMMY);
  return ok && u ? u : null;
}

function checkPassword(password) {
  if (password.length < MIN_PASSWORD) throw new UserError(`The password needs at least ${MIN_PASSWORD} characters.`);
  if (password.length > 200) throw new UserError("That password is too long.");
}
function checkName(users, name, self) {
  if (!NAME_RE.test(name)) {
    throw new UserError("Use 2 to 40 letters, numbers, dots, dashes, underscores or @ for the username, with no spaces.");
  }
  const lower = name.toLowerCase();
  if (users.some((u) => u !== self && [u.name, ...(u.formerNames || [])].some((n) => n.toLowerCase() === lower))) {
    throw new UserError(`The username "${name}" is taken, or belonged to someone who was renamed.`);
  }
}

async function add(name, password) {
  checkName(load(), name);
  checkPassword(password);
  const hash = await hashPassword(password);
  const users = load(); // re-read: the list may have changed while hashing
  checkName(users, name);
  const now = new Date().toISOString();
  users.push({ name, hash, session: newSession(), created: now, passwordChanged: now });
  save(users);
}

// changes: { name?, password? }. Either one signs the person out everywhere.
async function update(name, changes) {
  if (changes.password) checkPassword(changes.password);
  const hash = changes.password ? await hashPassword(changes.password) : null;
  const users = load();
  const u = users.find((x) => x.name === name);
  if (!u) throw new UserError("That user no longer exists.");
  if (changes.name && changes.name !== u.name) {
    checkName(users, changes.name, u);
    u.formerNames = [...(u.formerNames || []), u.name].filter((n) => n !== changes.name);
    u.name = changes.name;
    u.session = newSession();
  }
  if (hash) {
    u.hash = hash;
    u.passwordChanged = new Date().toISOString();
    u.session = newSession();
  }
  save(users);
  return u;
}

function remove(name) {
  const users = load();
  if (!users.some((u) => u.name === name)) throw new UserError("That user no longer exists.");
  save(users.filter((u) => u.name !== name));
}

// Whether a usage event is this account's own. Renamed people keep their history; a new
// account that reuses a deleted person's username does not inherit theirs.
function ownsEvent(u, event) {
  return [u.name, ...(u.formerNames || [])].includes(event.user) && (!u.created || (event.ts || "") >= u.created);
}

module.exports = { init, list, find, verify, add, update, remove, ownsEvent, UserError, MIN_PASSWORD, FILE };

if (require.main === module) {
  const [cmd, name] = process.argv.slice(2);
  if (cmd !== "reset" || !name) {
    console.error("Usage: node users.js reset <username>");
    process.exit(1);
  }
  const password = crypto.randomBytes(9).toString("base64url");
  update(name, { password }).then(
    () => console.log(`New password for ${name}: ${password}`),
    (e) => { console.error(e.message); process.exit(1); }
  );
}
