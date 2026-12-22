# Nixx-Global Renewal Template ver_1

Bilingual (FR/EN) Quebec lease-renewal / rent-increase notice generator
(C.c.Q. arts. 1942–1943), driven by a single Excel data sheet.

Two ways to run it: the original command-line script, or a small web app
(with an upload form) meant to run as a Docker container on the homelab.

## Contents

- `templates/fr.js` — French notice layout
- `templates/en.js` — English notice layout
- `lib.js` — shared merge logic (reads the data sheet, builds the .docx files) used by both entry points below
- `generate.js` — CLI entry point
- `server.js` — web UI entry point (upload form → zip download)
- `Dockerfile`, `docker-compose.yml`, `.dockerignore` — container packaging for `server.js`
- `sample_data_template-2.xlsx` — example data sheet: 6 realistic tenant rows covering FR/EN
  standard and pending-TAL branches (two sites: Le Carrefour Laval + rue Casgrain/de Gaspé Montréal).
  Dates are Excel date cells; headers may be wrapped (reader normalizes whitespace).
- `assets/` — signature images (optional, referenced per-row via the "Signature Image Path" column)

## Option A — command line

```
npm install
node generate.js your_data.xlsx output/
```

## Option B — web app (Docker, for the homelab)

**Fastest path:** use `install-renewal-generator.sh` (provided alongside this zip,
not inside it — see the Deployment script section below). Otherwise, manually:

Build and run:

```
docker compose up -d --build
```

This starts the app on **port 3210** (mapped to the container's port 3000 — edit
`docker-compose.yml` to change it). Visit `http://<host-ip>:3210` from any
browser on the LAN, or expose it further via your usual Tailscale/Cloudflare
tunnel setup, same as other self-hosted services.

Using it:
1. Fill in the sender details on the page — company, address, sender name/title, phone,
   email — and optionally upload a signature image (PNG). These apply to EVERY notice in the
   batch, so no sender columns are needed in the data sheet. The values persist for the next
   batch.
2. Upload your filled-in `.xlsx` data sheet.
3. Click **Generate Word (.docx)** or **Generate PDF** — a `renewal-notices.zip` download starts
   automatically containing one file per row in the chosen format. PDFs are converted with
   LibreOffice headless, so they are layout-identical to the Word files (first batch takes
   ~15s, subsequent ones faster).

No data is persisted on the container; each upload is processed in a temp
directory that's deleted right after the zip is sent.

To run without Docker (e.g. to test locally first):
```
npm install
node server.js
```

## Data sheet columns

Language, Pending TAL Rent Fixation (Yes/No), Increase Percent (only if Pending TAL = Yes),
Notice Date, Tenant Name, Unit Number, Address Number, Street Name, City, Province,
Postal Code, Current Lease End Date, Current Rent, New Rent,
New Term Start, New Term End, Term Length (months).

- Increase Amount and Increase Percent are auto-calculated from Current Rent / New Rent —
  no need to enter them.
- Increase Percent only needs to be filled in when Pending TAL Rent Fixation = Yes, since
  that row has no Current/New Rent to calculate from (the rent itself is still pending
  before the Tribunal — only the percentage is known).
- Pending TAL Rent Fixation = Yes: swaps the rent bullet for the pending-Tribunal wording
  (for tenants whose previous renewal is still under TAL review).
- Any field left blank/placeholder in the sheet renders as a bracketed tag (e.g. `[Tenant Name]`)
  in the output, so a partially-filled sheet still produces a readable draft.
- Sender details (company, address, name/title, phone, email) and the signature are filled on
  the site and applied to every notice. Old sheets with per-row Entity/Signatory/Contact columns
  (or a "Signature Image Path" column) still work as a fallback when no site values are provided —
  CLI behavior unchanged.

## Checks before a notice is generated

The site lists blanks (including `[Signature]`), a new rent lower than the current one, and
notice dates outside the legal period, and waits for "Generate anyway". The rules are in
`notice-check.js`: 3 to 6 months before the end of a lease of 12 months or more, 1 to 2
months for a shorter one (C.c.Q. art. 1942).

## Rent fixation calculator

`fixation.js` follows the Regulation respecting the criteria for the fixing of rent
(T-15.01, r. 2) as in force since January 1, 2026. Each January, when the TAL publishes the
new base percentage, update `BASE_PCT` and `BASE_PCT_PERIOD` there, and the years on the page
in `server.js` and in `fixation-pdf.js`.

Run the tests with `npm test`.

## User accounts

The administrator (`AUTH_USER`) manages accounts at `/admin/users`. They are stored with
hashed passwords in `users.json` in the data folder (`$SPYDERDOCS_DATA`, default
`~/.spyderdocs`), never in git.

- The first start creates `users.json` from `AUTH_USER`/`AUTH_PASS`/`AUTH_USERS`. After that,
  the passwords in those variables are ignored. Keep `AUTH_USER` and `AUTH_SECRET` set.
- Locked out? On the server, in the app folder: `node users.js reset <username>` prints a new password.
- Give a preview copy its own `SPYDERDOCS_DATA`, so it doesn't share accounts with the live site.

## Version history

- ver_1 — initial release: FR + EN renewal/rent-increase notice, pending-TAL variant,
  placeholder-safe merge fields, CLI + Dockerized web app.

## Deployment script

`install-renewal-generator.sh` (delivered as a separate file, since it runs
*before* you've unzipped anything) automates the manual steps above:

1. Put both this zip and the script in the same folder on your Unraid box
   (via Palmr, scp, or however you move files over).
2. `bash install-renewal-generator.sh`

It unzips into `/mnt/user/appdata/renewal-notice-generator` and runs
`docker compose up -d --build` for you. Safe to re-run for future versions —
just drop the new zip in the same folder first.


