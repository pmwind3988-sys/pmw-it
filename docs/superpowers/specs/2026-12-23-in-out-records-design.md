# In / Out records from the Power App

**Status:** approved by the user on 2026-12-23.
**Canvas:** https://claude.ai/artifact/X9FWnARyQfWrcXUb315MJn

## Intent

The "IT Inventory" Power App holds 111 IN / OUT / INDIVIDUAL REQUEST records
(Jan to Dec 2026) that the portal cannot show. IT wants that list in the portal,
simple to read and filter, without tying it to the asset inventory: many of the
items are old or were never listed there. The Power App stays in use.

## Goals

- One list, IN, OUT and Request mixed, newest first, on "Who has what".
- A **Refresh** button that brings over new and changed Power App records,
  signatures included.
- Search and filters: type, date, entity, item, position, signed, has serial, source.
- Export to a formatted Excel file, or CSV.

## Non-goals

- Writing anything to the Power App.
- Matching records to the asset register, the device list or the till.
- Saying what a person still holds. Only 19 records carry a serial, and few
  people have both a receiving record and an OUT.
- The app's other tables (Devices, SAP License Lists, IT Equipment Loan / Lend).

## Anti-goals

- These records changing any stock count, handover or dashboard figure.
- A refresh that makes duplicates, or blanks a record because one read failed.
- A missing Power App permission signing somebody out of the portal.

## Approaches

1. **Refresh button. Picked by the user.** The portal reads the app's table as the
   signed-in person and copies it to SharePoint. Signatures come too. Needs one
   Azure permission, and only people who can read the table can press it.
2. **Drop in an Excel export.** No setup, but two manual steps each time and most
   likely no signatures.
3. **Read the Power App live.** Always current, but every reader would need access
   to an environment that belongs to one person.

## The screen (decided by the user, as drawn)

- "Who has what" gets two tabs: **Holding now** (today's page, unchanged, still the
  default) and **In / Out records** (`/assets/people?view=records`).
- The records tab mixes two sources: the copied Power App records, and the
  checklists signed in the portal (`Asset Checklist Form`), read only. Each row
  says which it came from.
- Columns: type, date, person (employee no. and position beneath), entity, items,
  serial numbers, source (signed or not beneath).
- Type is an oval badge, every one 98x28px, icon and word in white: IN `#2fc411` with
  a right arrow, OUT `#ff1010` with a left arrow, Request `#8390a5` with a hand. Beneath
  it: "New joiner", "Leaving", "Individual".
- Rows are tinted so the type reads at a glance: IN pale green, OUT pale red,
  Request plain, the opened row blue. Dark theme has its own tints.
- Clicking a name opens the full record with its signature: a side panel, or a
  bottom sheet on a phone. IT's own signature shows too when there is one.
- Filters and search live in the address, as elsewhere in the portal.
- The page shows when "Refresh from Power App" last ran.

## The loading dialog (asked for by the user; its details are proposals)

- Pressing Refresh opens a dialog with a spinner, the step it is on ("Reading the
  list", "Checking record 64 of 111") and a progress bar, until the refresh ends.
- A stray click or Escape does not close it. **Stop** ends it safely: records
  already copied stay, and the next refresh does the rest.
- It finishes on "Records are up to date" with the added, updated and unchanged
  counts, and names any record or signature that failed.
- If access is refused or the read fails, the same dialog says so in plain words,
  with **Try again** and **Close**. The list behind it is unchanged.
- A second press cannot start a second refresh. With reduced motion on, the
  spinner is still and the bar carries the progress.

## Export (decided by the user)

- Two scopes: what the list shows now, or everything. Excel or CSV, from the same rows.
- Excel: a real table with filter arrows, column widths from the content, rows grown
  for wrapped text, one item or serial per line, real dates, headings and names
  frozen, A4 landscape. A CSV cannot hold widths or heights.
- Reuses the width and height rules in `devices/export/deviceWorkbook.js` and the
  CSV's protection against cells that start like a formula.

## How the Refresh works

- **Source:** Dataverse table `cr336_itassetinout` (set `cr336_itassetinouts`) on
  `org07dd3269.crm5.dynamics.com`, followed page by page.
- **Copy:** a new list, `IT In Out Records`, on the IT helpdesk site, created on the
  first refresh through `provisionSchema`. Signature images go in the existing
  `Signatures` library.
- **Matching:** by the Power App record's own id, never by name or employee no.
  (employee nos. there include `-`, `NIL` and `INTERN`). A record is rewritten only
  when its Power App version changed. One that failed is retried next time.
- **Signatures:** a failed image does not lose its record. It is reported, and
  fetched again at the next refresh.
- **Removed in the Power App:** the copy stays and is marked "No longer in Power
  App". Only a complete read may mark anything.
- **Dates:** show the day only, taken from the stored UTC date. The app stored some
  times as Malaysian clock time labelled UTC, and others correctly. The UTC date is
  the right Malaysian day in both cases for daytime entries; converting it would
  move some afternoon records to the next day.
- **Items:** IN and OUT use the ticked boxes; a request uses its three item lines
  with quantities, a blank quantity counting as 1. A request with no item reads
  "Not stated".

## Access

- Azure: the portal's app registration gains the delegated permission **Dynamics
  CRM > user_impersonation**, with admin consent. One-time, done by the user;
  steps go in `docs/in-out-records-setup.md`.
- Today only administrator-type roles in that environment can read the table (System
  Administrator, System Customizer and similar). Anyone else who should press
  Refresh needs such a role, or a small read-only role made for it.
- Reading the copied list needs only access to the IT helpdesk site.
- The Dataverse token is asked for only when Refresh is pressed, and NOT through
  `useSession().acquireToken`: that treats "consent required" as a dead session and
  would send the person to sign in again. A refusal shows a plain message instead.

## Checks

- Unit tests: reading a record, dates, items, what a refresh adds, updates, skips or
  marks, filters, and export rows.
- In the app: the tab with sample data at desktop and phone width, light and dark, and an
  Excel file opened and checked.
- The real refresh can only be tried after the Azure permission is in place. The first
  run should report 111 records or more, and a second run should add none.

## Left to the builder

File layout under `src/features/assets/records/`, wording, and the phone layout.
Test-looking rows are copied as they are; IT can delete them in the Power App.

## Added 2026-12-23: a missing OUT

Asked for by the user: some people have an IN and left without an OUT.

- **Add missing OUT** shows only to owners of the IT helpdesk site, the portal's admins.
- It lists people whose latest IN has no OUT on or after it, matched by employee no.
  when both have a real one, else by name. Most still work here, so one is chosen at a time.
- The record is dated the day they left, in the list, filters and exports. That day
  must fall between their IN and today.
- It reads "Added by IT" and "Not signed", and its panel says who added it and when, so
  it cannot be taken for a form the employee signed that day.
- An admin can remove one again. A refresh never touches them.
