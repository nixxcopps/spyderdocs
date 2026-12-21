// admin.js — the /admin pages, where the administrator manages user accounts.
const express = require("express");
const users = require("./users");
const usage = require("./usage");

// ctx: { adminName, layout, icon, esc, currentUser(req), csrfToken(req), startSession(res, account) }
module.exports = function adminRouter({ adminName, layout, icon, esc, currentUser, csrfToken, startSession }) {
  const router = express.Router();

  router.use((req, res, next) => {
    if (currentUser(req) !== adminName) return res.status(403).send("Access denied: this section is for the administrator only.");
    if (req.method === "POST" && String(req.body?._csrf || "") !== csrfToken(req)) {
      return res.status(403).send("This page has expired. Go back, reload it and try again.");
    }
    res.setHeader("Cache-Control", "no-store");
    next();
  });

  const page = (req, title, body) => layout(currentUser(req), title, "/admin/users", body);
  const csrf = (req) => `<input type="hidden" name="_csrf" value="${csrfToken(req)}">`;
  const when = (iso) => iso
    ? new Date(iso).toLocaleString("en-CA", { timeZone: "America/Montreal", dateStyle: "medium", timeStyle: "short" })
    : "";
  const alert = (kind, text) => text ? `<div class="notice ${kind}" role="${kind === "err" ? "alert" : "status"}">${esc(text)}</div>` : "";
  const editUrl = (name) => "/admin/users/edit?u=" + encodeURIComponent(name);

  const passwordField = (label, hint, required) => `<div class="field">
      <label class="lbl" for="password">${label}</label>
      <div class="pw"><input type="password" id="password" name="password" minlength="${users.MIN_PASSWORD}" maxlength="200" autocomplete="new-password"${required ? " required" : ""}>
        <button type="button" class="dlbtn" data-pw="show">Show</button><button type="button" class="dlbtn" data-pw="generate">Generate</button></div>
      <div class="hint">${hint}</div>
    </div>`;
  const script = `<script>
document.querySelectorAll("[data-pw]").forEach(function (b) {
  b.addEventListener("click", function () {
    var input = document.getElementById("password"), show = document.querySelector('[data-pw="show"]');
    if (b.dataset.pw === "generate") {
      var chars = "abcdefghjkmnpqrstuvwxyzABCDEFGHJKMNPQRSTUVWXYZ23456789", out = "";
      while (out.length < 14) {
        var n = crypto.getRandomValues(new Uint8Array(1))[0];
        if (n < 256 - 256 % chars.length) out += chars[n % chars.length];
      }
      input.value = out; input.type = "text";
    } else input.type = input.type === "password" ? "text" : "password";
    show.textContent = input.type === "password" ? "Show" : "Hide";
  });
});
document.querySelectorAll("form[data-confirm]").forEach(function (f) {
  f.addEventListener("submit", function (e) { if (!confirm(f.dataset.confirm)) e.preventDefault(); });
});
</script>`;

  const DONE = {
    added: (n) => `${n} can now sign in with the password you set.`,
    saved: (n) => `Changes to ${n} are saved. They need to sign in again.`,
    own: () => "Your password is changed. Your other devices are signed out.",
    deleted: (n) => `${n} is deleted and can no longer sign in.`,
  };
  const done = (res, what, name) => res.redirect(`/admin/users?done=${what}&u=${encodeURIComponent(name)}`);

  function listPage(req, { error, name = "" } = {}) {
    const lastLogin = usage.getLastLogins();
    const message = Object.hasOwn(DONE, String(req.query.done)) ? DONE[req.query.done](String(req.query.u || "")) : "";
    const all = users.list().sort((a, b) => (b.name === adminName) - (a.name === adminName) || a.name.localeCompare(b.name));
    const rows = all.map((u) => {
      const last = [u.name, ...(u.formerNames || [])].map((n) => lastLogin[n]).filter((t) => t && (!u.created || t >= u.created)).sort().pop();
      const isAdmin = u.name === adminName;
      return `<tr>
        <td><span class="usr"><span class="avatar">${esc(u.name.slice(0, 2).toUpperCase())}</span><b>${esc(u.name)}</b>${isAdmin ? '<span class="tag tag-fail">Administrator</span>' : ""}</span></td>
        <td>${last ? when(last) : '<span class="hint">Never</span>'}</td>
        <td>${u.passwordChanged ? when(u.passwordChanged) : '<span class="hint">Original password</span>'}</td>
        <td><div class="acts"><a class="dlbtn" href="${editUrl(u.name)}">Edit</a>${isAdmin ? "" : `<form method="post" action="/admin/users/delete" data-confirm="Delete ${esc(u.name)}? They will be signed out and can no longer sign in.">${csrf(req)}<input type="hidden" name="user" value="${esc(u.name)}"><button type="submit" class="dlbtn" aria-label="Delete ${esc(u.name)}">Delete</button></form>`}</div></td>
      </tr>`;
    }).join("");
    return page(req, "Users", `<div class="page-head"><span class="eyebrow">Admin</span><h1>Users</h1><p>Everyone who can sign in to SpyderDocs.</p></div>
<div class="admin">
  ${alert("ok", message)}
  <div class="tblwrap"><table class="evt-table"><thead><tr><th>User</th><th>Last sign-in</th><th>Password changed</th><th></th></tr></thead><tbody>${rows}</tbody></table></div>
  <form class="card" method="post" action="/admin/users/add" autocomplete="off" id="add">${csrf(req)}
    <h2>Add a user</h2>
    ${alert("err", error)}
    <div class="grid2">
      <div class="field"><label class="lbl" for="name">Username</label><input id="name" name="name" value="${esc(name)}" maxlength="40" required autocomplete="off" autocapitalize="none" spellcheck="false"></div>
      ${passwordField("Password", `At least ${users.MIN_PASSWORD} characters. Give it to them yourself, it can't be viewed later.`, true)}
    </div>
    <button type="submit" class="btn-sm">Add user</button>
  </form>
</div>${script}`);
  }

  function editPage(req, u, { error, name = u.name } = {}) {
    const isAdmin = u.name === adminName;
    return page(req, "Edit user", `<div class="page-head"><span class="eyebrow">Admin</span><h1>${esc(u.name)}</h1><p>${isAdmin ? "Change your own password." : "Change this person&rsquo;s username or set a new password."}</p></div>
<div class="admin"><form class="card" method="post" action="/admin/users/edit" autocomplete="off">${csrf(req)}<input type="hidden" name="user" value="${esc(u.name)}">
  ${alert("err", error)}
  ${isAdmin
    ? '<div class="field"><label class="lbl" for="current">Current password</label><input type="password" id="current" name="current" required autocomplete="current-password"></div>'
    : `<div class="field"><label class="lbl" for="name">Username</label><input id="name" name="name" value="${esc(name)}" maxlength="40" required autocomplete="off" autocapitalize="none" spellcheck="false"><div class="hint">If you change it, their history stays with them.</div></div>`}
  ${passwordField("New password", isAdmin ? `At least ${users.MIN_PASSWORD} characters.` : `At least ${users.MIN_PASSWORD} characters. Leave empty to keep the current one.`, isAdmin)}
  <div class="acts start"><button type="submit" class="btn-sm">Save changes</button><a class="dlbtn" href="/admin/users">Cancel</a></div>
</form></div>${script}`);
  }

  const log = (req, type, target) => usage.logUsage({ type, user: currentUser(req), target });
  // Runs a change; a UserError re-renders the form with its message.
  const attempt = (change, onError) => async (req, res, next) => {
    try {
      await change(req, res);
    } catch (e) {
      if (!(e instanceof users.UserError)) return next(e);
      onError(req, res, e.message);
    }
  };
  const field = (req, key) => String(req.body[key] || "");

  router.get("/", (req, res) => res.redirect("/admin/users"));
  router.get("/users", (req, res) => res.type("html").send(listPage(req)));

  router.post("/users/add", attempt(async (req, res) => {
    const name = field(req, "name").trim();
    await users.add(name, field(req, "password"));
    log(req, "user_add", name);
    done(res, "added", name);
  }, (req, res, error) => res.status(400).type("html").send(listPage(req, { error, name: field(req, "name") }))));

  router.get("/users/edit", (req, res) => {
    const u = users.find(String(req.query.u || ""));
    if (!u) return res.redirect("/admin/users");
    res.type("html").send(editPage(req, u));
  });

  router.post("/users/edit", attempt(async (req, res) => {
    const target = field(req, "user");
    const password = field(req, "password");
    if (target === adminName) {
      if (!(await users.verify(adminName, field(req, "current")))) throw new users.UserError("Your current password is not right.");
      if (!password) throw new users.UserError("Enter a new password.");
      const account = await users.update(adminName, { password });
      log(req, "user_edit", adminName);
      startSession(res, account); // the change ended this session too, so start a new one
      return done(res, "own", adminName);
    }
    const name = field(req, "name").trim();
    if (!name) throw new users.UserError("Enter a username.");
    if (name === target && !password) return res.redirect("/admin/users");
    await users.update(target, { name, password });
    log(req, "user_edit", name === target ? target : `${target} → ${name}`);
    done(res, "saved", name);
  }, (req, res, error) => {
    const u = users.find(field(req, "user"));
    res.status(400).type("html").send(u ? editPage(req, u, { error, name: field(req, "name") }) : listPage(req, { error }));
  }));

  router.post("/users/delete", attempt(async (req, res) => {
    const target = field(req, "user");
    if (target === adminName) throw new users.UserError("The administrator account can't be deleted.");
    users.remove(target);
    log(req, "user_delete", target);
    done(res, "deleted", target);
  }, (req, res, error) => res.status(400).type("html").send(listPage(req, { error }))));

  return router;
};
