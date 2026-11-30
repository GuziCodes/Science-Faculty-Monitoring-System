# Project SCI-CARE — Science Resource Inventory & Facility Risk Monitoring Tool

A simple online tool for the **JARO NHS Science Department**. Teachers encode
assets, risk checks, equipment utilization and lab requisitions on the site,
everything saves itself to a shared database, and one click produces the files
you need:

| Export button | What you get |
| --- | --- |
| **Export Form (.docx)** | The full instrument in one Word file: **Form 1** Science Laboratory Resource & Property Tracker (new DepEd columns), **Form 2** Risk Monitoring Checklist with severity legend, **Annex A** Equipment Utilization Rate (EUR) with formula + legend, **Annex B** Facility Risk Classification (classified chemicals, risk matrix, Chemical Safety Levels, OSHA sign colours), **Form 3** Sign-off Sheet. |
| **Inventory Custodian Slip (.docx)** | A separate official ICS slip (Quantity / Unit / Amount / Description / Inventory Item No. / Estimated Useful Life + signatories), modeled on the master teacher's ICS format. |
| **Export Requisition (.docx)** | The simplified Lab Requisition & Issuance form (teacher, grade & section, subject/topic, equipment rows, sign-offs). |
| **Export Excel (.xlsx)** | One workbook with 7 sheets mirroring the Word forms: `Property Tracker`, `Risk Checklist`, `Utilization (EUR)`, `Facility Risk`, `Requisitions`, `ICS`, `Dashboard`. |

No Microsoft Word or Excel is needed for the encoding — only for *opening*
the finished files.

---

## The files (and what each one is for)

```
index.html          → the page itself (6 tabs, tables, login box). No code to edit here.
styles.css          → the whole look of the site. Already built; you never edit this.
app.js              → the app: staff login, saving to the database, dashboard.
                      ⚠ The ONLY file you edit — Section 1 "CONFIG" at the very top.
export.js           → the export engine: Word forms (.docx), Excel (.xlsx), Export Settings tab.
supabase_setup.sql  → one-time database setup (run once inside Supabase).
js/vendor/          → 3 ready-made libraries the site needs (downloaded once, so the
                      site never depends on a CDN). Never edit these.
   ├─ docx.min.js       builds the Word files
   ├─ xlsx.full.min.js  builds the Excel file
   └─ supabase.min.js   talks to the database / handles login
README.md           → this file.
```

That's the whole site: **6 files you care about, 3 libraries you ignore.**

---

## One-time setup (≈15 minutes, free)

### 1. Create the database (Supabase)

1. Go to [supabase.com](https://supabase.com) and sign up (free).
2. Click **New project** → name it (e.g. `jnhs-science`) → choose a database
   password (save it) → region closest to the Philippines (Singapore) → **Create**.
3. In your project, open **SQL Editor → New query**, paste the whole contents
   of `supabase_setup.sql`, and click **Run**. It should say "Success".
   (Safe to run again later — it never deletes data.)

> **Already using the old version?** Just run the new `supabase_setup.sql`
> again — it upgrades the existing tables and keeps every row you typed.
> Nothing is lost.

### 2. Connect the website to the database

1. In Supabase, open **Project Settings → API**.
2. Copy the **Project URL** and the **anon / publishable** key.
3. Open `app.js`, scroll to **Section 1 — CONFIG** at the very top, and paste
   the two values:

   ```js
   const APP_CONFIG = {
       SUPABASE_URL: 'https://your-project.supabase.co',
       SUPABASE_ANON_KEY: 'sb_publishable_...'
   };
   ```

> Only ever use the **anon / publishable** key. NEVER paste the `service_role`
> (secret) key into any file. The anon key is meant to be visible; the rules
> in `supabase_setup.sql` are what keep the data private.

### 3. Create the staff accounts

For every teacher who will use the tool, do BOTH:

1. **Add them to the staff list** — SQL Editor:
   ```sql
   insert into public.staff (email, full_name) values ('teacher@example.com', 'Teacher Name');
   ```
2. **Create their login account** — Authentication → Users → **Add user →
   Create new user**, with the *same e-mail* and a password, and tick
   **Auto Confirm User**.

Then go to **Authentication → Sign In / Providers** and turn **OFF
"Allow new users to sign up"**, so strangers can't create accounts.

A person needs BOTH an account and a staff-list row. Remove either one to
lock them out. Forgotten password? Authentication → Users → the person →
send a password recovery.

---

## Publish it (GitHub Pages — free)

1. Create a GitHub repository (e.g. `sci-care`) and upload these files to it:
   `index.html`, `styles.css`, `app.js`, `export.js`, `supabase_setup.sql`,
   `README.md`, the hidden `.nojekyll` file, and the whole `js/` folder.
   (Drag & drop into the repo works.)
2. Repo **Settings → Pages** → under *Source* choose **Deploy from a branch**
   → branch `main` (or `master`), folder **/ (root)** → **Save**.
3. Wait a minute; your site is live at `https://<your-username>.github.io/sci-care/`.
4. In Supabase: **Authentication → URL Configuration** → add your GitHub Pages
   URL to **Site URL** and **Redirect URLs** (use `https://...` with a `/**`
   wildcard in Redirect URLs). Save.
5. Open the site and sign in with a staff account. Done.

> Want a different web host (Vercel, Netlify, a school server)? Same deal —
> upload the same files anywhere that serves static pages. There is no build
> step and nothing else to install.

### Try it on your own computer first

No server needed. Just open the folder and run:

```
python -m http.server 8000
```

then visit http://localhost:8000 and sign in. (Any static server works;
double-clicking `index.html` also works for everything except login.)

---

## The six tabs

1. **Executive KPI Dashboard** — calculated from the real entries: total
   tracked assets (counted in units), serviceable %, needs-maintenance %,
   open high risks, per-area compliance bars, the 5 most urgent actions,
   and the overall Equipment Utilization Rate.
2. **Resource & Property Tracker (COA)** — the inventory. 16 data columns:
   Article / Item, Description, **Category** (dropdown: Machinery, Apparatus,
   Science Equipment, Glassware, Learning Materials, Chemicals & Reagents),
   **Old Property No. Assigned**, **New Property No.** (typed as digits,
   shown as `0000-00-00-0000-00`), Unit of Measure, Unit Value, Qty per
   Property Card, Qty per Physical Count, Total Value (automatic), Acquisition
   Date, Physical Condition, Location, Focal Person, **Facility Risk
   Classification** (dropdown that only turns on when the Category is
   *Chemicals & Reagents*), Remarks.
3. **Facility & Risk Checklist** — area, inspection parameters, compliance
   status, severity, deficiencies, corrective action, target date, responsible.
4. **Equipment Utilization Rate** — per-row: equipment, total available,
   items utilized → **EUR% = utilized ÷ available × 100** is calculated
   automatically, with the descriptive interpretation (Very High 81–100 /
   High 61–80 / Moderate 41–60 / Low 21–40 / Very Low 0–20) and the legend.
5. **Lab Requisition** — one shared form: control no., date of request,
   requesting teacher, grade & section, subject/unit/topic, activity date,
   lab room, plus the equipment issuance rows.
6. **Export Settings** — fonts, sizes, letterhead, signatories, colours and
   column widths of the Word forms. Shared with all staff.

## How the site behaves

- **Autosave.** Typing in a cell saves when you click out of it; dropdowns and
  dates save immediately. The light in the top bar shows *Saving… / Saved*.
- **New rows** save automatically once the required cell is filled in:
  **Article / Item** for the inventory, **Area / Risk Domain** for risk
  entries, **Equipment / Article** for EUR rows, **Equipment Description**
  for requisition rows.
- **Total Value** is calculated automatically (Qty per Physical Count × Unit
  Value) — and also by the database, so nobody can tamper with it.
- Two assets cannot share the same Old Property Number.
- **Export Settings** are shared by all staff — change them once and every
  exported form matches.
- Two people editing different cells of the same row both keep their changes.
  If two people edit the *same* cell, the last save wins. Use **Refresh data**
  to see others' latest changes.
- Everything is behind the staff login; visitors without an account see
  nothing.

## Troubleshooting

| Problem | Fix |
| --- | --- |
| "Can't reach the database" | Check internet; Supabase free projects pause after ~1 week of inactivity — open your project in Supabase and click **Restore**. |
| "Wrong e-mail or password" | Reset the password (Authentication → Users). |
| "…not on the staff list" | Add the e-mail to `public.staff` (step 3 above). |
| A column says it doesn't exist | You're on the old database: run the new `supabase_setup.sql` again (keeps your data). |
| Site opens but looks unstyled | Make sure `styles.css` is uploaded next to `index.html`. |
| Export button says library missing | Make sure the `js/vendor/` folder was uploaded with its 3 files. |
| Need a data backup | Supabase → Table Editor → each table → **Export to CSV**. |

---

*COA Cir. 2020-006, COA Cir. 2022-004 (₱5,000 tagging threshold), DepEd Order
No. 44, s. 2015, Project STARS aligned. Chemical Safety Levels per the
American Chemical Society (2026); sign colours per OSHA.*
