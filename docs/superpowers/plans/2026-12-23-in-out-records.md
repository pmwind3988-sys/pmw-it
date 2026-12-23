# In / Out Records Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** Show the Power App's IN / OUT / Request records, mixed with the portal's own checklists, on "Who has what".

**Architecture:** Pure rules (reading a record, filters, what a refresh changes, export rows) sit in
`src/features/assets/records/` with no React and no network. A thin Dataverse reader and a SharePoint
writer carry a refresh out. The screen draws one list from the copied rows and `Asset Checklist Form`.

**Tech Stack:** React 19, MSAL, Dataverse Web API, SharePoint REST, exceljs, vitest.

**Spec:** `docs/superpowers/specs/2026-12-23-in-out-records-design.md`

## Global Constraints

- The Power App is only ever read. No stock, handover or dashboard figure changes.
- Records match on `cr336_itassetinoutid` only.
- A Dataverse refusal never reaches the session guard.
- No new packages.

## Review Focus

- A read that comes back empty, or far shorter than the copy (a role that sees only its own rows): nothing is marked removed. Pinned in `planRefresh.test.js`.
- A serial or employee no. of `-` or `NIL`: counts as none. Pinned in `recordModel.test.js`.
- A position longer than 255 characters: shortened, not refused by SharePoint. Pinned in `recordSchema.test.js`.
- A signature that fails to download: the record still saves and is fetched again. Pinned in `refreshRecords.test.js`.
- Stop pressed midway: no further records are written and nothing is marked removed. Pinned in `refreshRecords.test.js`.

## Tasks

- [x] **1. Rules.** `recordModel.js` (`fromPowerApp(row)`, `fromChecklist(item)`, `byNewest`), `recordFilters.js`
  (`readFilters(params)`, `filterRecords(records, filters)`, `typeCounts`, `filterOptions`), with tests.
- [x] **2. Refresh.** `recordSchema.js` (list `IT In Out Records`), `planRefresh.js` (`planRefresh(incoming, existing)`),
  `dataverse.js` (`readPowerAppRecords`, `readUserSignature`, `useDataverseToken`), `refreshRecords.js`, `readRecords.js`, with tests.
- [x] **3. Screen.** `useRecords.js`, `useRefresh.js`, `ui/RecordsView.jsx`, `RecordTable.jsx`, `RecordPanel.jsx`,
  `RefreshDialog.jsx`, `TypeBadge.jsx`, `styles/records.css`; tabs on `AssetPeoplePage.jsx`.
- [x] **4. Export.** `recordExport.js`; `deviceWorkbook` takes its sheet name and frozen columns from the export;
  the menu shared as `devices/ui/ExportMenu.jsx`.
- [x] **5. Check and document.** Tests, lint, build, browser with sample data, an Excel file opened;
  `docs/in-out-records-setup.md`, `AGENTS.md`.
