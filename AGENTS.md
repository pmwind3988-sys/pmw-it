# PROJECT KNOWLEDGE BASE

**Generated:** 2026-05-04
**Updated:** 2026-10-05
**Project:** PMW IT Service Portal (formerly "IT Onboarding Portal")

## OVERVIEW
React 19 + Vite 8 SPA with Azure AD MSAL authentication. Deployed on Vercel.
Forms are plain React over a small in-repo kit; SurveyJS was removed on
2026-08-23 (it took ~1.4MB of the bundle with it).

The UI is the SI CMMS shell — a branded nav column, a sticky bar, a dashboard of
stat cards over a canvas — minus everything maintenance-specific (work orders,
machines, priorities, SLA, roles). The sign-in screen is the PMW OSHE portal's
split poster/card layout, with an idle animation of its own.

## STRUCTURE
```
pmw-it/
├── src/
│   ├── components/
│   │   ├── form/             # the form kit: Field, Inputs, Choices,
│   │   │                     # RepeatRows, Wizard
│   │   ├── AppShell.jsx      # nav column + sticky bar + main; the one auth gate
│   │   ├── IdleAnimation.jsx # the sign-in screen's chip/packet animation
│   │   ├── Logo.jsx          # PMW mark (src/assets/logo-*.png)
│   │   ├── SessionDialog.jsx # what a timed-out session looks like being fixed
│   │   ├── SignInTransition.jsx # post-sign-in veil, fades into the dashboard
│   │   ├── SignatureDialog.jsx
│   │   └── ui/               # Icons, Button, Surfaces, StatCard, Badges
│   ├── features/
│   │   ├── semantic/         # ingest/ profile/ clean/ engine/ canvas/
│   │   │                     # intent/ suggest/ text/ export/ worker/
│   │   ├── devices/          # parse/ derive/ lifecycle/ map/ sharepoint/ stats/ ui/
│   │   ├── forms/            # the two forms' fields, validation and writes
│   │   ├── assets/           # scan/ draft/ handover/ people/ store/
│   │   │                     # sharepoint/ stats/ ui/
│   │   └── sharepoint/       # spClient, writePool, provision (shared plumbing)
│   ├── hooks/
│   │   ├── useRequests.js    # the one SharePoint read + row helpers + token
│   │   └── useSession.js     # session context + phases (no component here)
│   ├── pages/                # Homepage, LoginPage, DashboardPage, ListPage,
│   │                         # FormPage, AssetChecklistPage, DevicesPage,
│   │                         # AssetsPage + Scan/Batch/Detail/
│   │                         # Handover/People/Person
│   ├── styles/
│   │   ├── shell.css         # tokens, brand surface, shell, UI, dashboard
│   │   ├── auth.css          # sign-in layout + the idle animation
│   │   ├── devices.css       # the device list section
│   │   ├── assets.css        # the asset inventory section
│   │   ├── forms.css         # the form kit
│   │   └── semantic.css      # Semantic Analysis, incl. the chart series palette
│   ├── context/              # ThemeContext (dark/light), SessionContext (auto
│   │                         # re-sign-in + its dialog and entrance animation)
│   ├── services/             # sharePointService.js
│   ├── utils/                # timeout.js, initials.js, authErrors.js,
│   │                         # sessionKeys.js
│   ├── public/               # the no-sign-in page a shared checklist link opens
│   ├── App.jsx               # Router setup
│   ├── main.jsx              # MSAL bootstrap + providers + stylesheet order
│   └── authConfig.js         # Azure AD + SharePoint scopes
├── api/c/[code].js           # Vercel function: open / submit a shared checklist link
├── server/                   # what that function does (Graph, rules, a fake for tests)
├── checklist.html            # second HTML entry, for /c/<code>
├── openchecklist.html        # /asset-checklist: public form, or the portal when signed in
├── public/                   # Static assets
├── vite.config.js
├── eslint.config.js
└── package.json
```

## ROUTES
| Path | Screen |
|------|--------|
| `/` | Redirects to `/dashboard` or `/login` |
| `/login` | Sign-in poster + card |
| `/dashboard` | Stat cards, charts, latest requests |
| `/requests` | The records table; filters live in the query string |
| `/server-log` | Server Log Access: who entered the server room, when and why (`?q=`, `from`, `to`). Show form QR (copy link, print the QR page, replace the link), Add old record, Export (Excel / CSV), Open Excel file. Took the place of Requests in the menu on 2026-12-24; `/requests` and `/it-boarding-form` still open by address |
| `/log/:code` | **Public, no sign-in.** Its own page (`serverlog.html`): name and purpose; the server stamps the time in. Never shows a record |
| `/list` | Legacy alias, redirects to `/requests` (keeps the query) |
| `/it-boarding-form` | HR/manager raises an onboarding or offboarding event; several employees per submission, `?edit=<id>` opens a record |
| `/asset-checklist` | The EMPLOYEE's own signed record of what they received or handed back — IN / OUT / INDIVIDUAL REQUEST, following the supplied reference form |
| `/asset-checklist` (not signed in) | **Public, no sign-in.** The same address without a portal sign-in is the form alone (`openchecklist.html`), as often as anybody likes; `?form=1` shows it to IT too. IT's page has Show form QR: print, copy, open, pause |
| `/asset-checklist/share` | IT pre-fills a checklist, chooses per field what the employee may change, and copies a short link |
| `/asset-checklist/links` | Every shared link: waiting / signed / expired / cancelled; copy, open, change expiry, expire now, cancel, reopen, delete. Drawn as a timeline grouped by day, with a detail panel (a bottom sheet on a phone). Every choice is in the query string: `?show=waiting\|signed\|closed`, `from=till\|share`, `kind=handout\|return`, `q=` (name, item or serial), `open=<id>`; the rules are `links/linkFilter.js`. The till's "Signed checklists" button opens it at `?from=till` |
| `/asset-checklist/links/:id` | IT correcting a SIGNED checklist; the record then says "Edited by … after signing" |
| `/c/:code` | **Public, no sign-in.** A separate page (`checklist.html`), not a portal route: the employee fills and signs; afterwards the same link is the locked, printable copy |
| `/devices` | Devices. Three views: List (`register`, default), Printers (`?view=printers`: name, serial no., colour or B&W, region, location, department; four dropdown filters whose choices carry their counts; its own Export; its own `IT Printers` list, in no device count, grade or Places bar), Places (`?view=map`; ranked bars by region: regions → sites → departments → machines, each region with its own IT Stash, plus No location and Retired; `?region=`, `?location=`, `&department=`, `?place=stash\|graveyard\|nolocation`, `&region=` on a stash). The To do view was removed on 2026-12-01; an old `?view=dashboard` link opens the List. "Import scans" opens `import` (scan reports, or a masterlist .xlsx); the ⚙ menu opens `standards` (where IT sets the grading standard and colours). "Find a machine" sits above List and Places |
| `/devices/:id` | One machine: status, change owner / repair / stash / retire / bring back, owner history, spec history, every scanned field |
| `/assets` | Asset inventory: what IT owns, its figures, and the deliveries still unsaved on this device (`?category=`, `?status=`, `?condition=`, `?location=`, `?unlabelled=1`) |
| `/assets/scan` | Purchase details, then the camera. Scans become a batch on this device — nothing reaches SharePoint here |
| `/assets/batch/:id` | Review a scanned delivery and save it |
| `/assets/:id` | One item in full, editable and removable, with who holds it and its handover history |
| `/assets/handover` | Pick a person, fill a basket by search or camera, hand it over |
| `/assets/people` | Everyone currently holding something, overdue first |
| `/assets/people?view=records` | In / Out records: IN, OUT and Request paperwork from the "IT Inventory" Power App, mixed with the portal's own signed checklists. Filters in the address (`q`, `type`, `from`, `to`, `entity`, `item`, `position`, `signed`, `serial`, `source`) |
| `/assets/people/:email` | One person, everything they hold, and returning it |
| `/assets/till` | The till: stock in / hand out / take back / count on one screen (`?mode=in\|out\|back\|count`). Scan or type onto a receipt, one button to finish |
| `/semantic-analysis` | Drop a Microsoft Forms export and land on a finished screen. It reads the file name for the subject, parks the form's bookkeeping columns, charts the rest, reads the written answers with a local model, sorts them into categories (internet, SAP, digitization, paperwork…) and charts those too. Tapping any mark filters the response list below — email, submitted, department, then every answer — and a response opens in full. Nothing is uploaded and nothing is saved: no SharePoint, no IndexedDB. Charts export as PNG, responses as CSV. Lazy route; `/data-studio` redirects here. |

## WHERE TO LOOK
| Task | Location |
|------|----------|
| What a server log record is, and the rules for one | `src/features/serverlog/logRules.js` |
| The server log's Excel file: reading, writing, the export's columns | `src/features/serverlog/logFile.js` |
| Saving a visit, the "waiting" folder, the link check | `server/serverLogApi.js`; who may read or add, `server/serverLogHandler.js` |
| The server log's page, dialogs, printed QR page | `src/pages/ServerLogPage.jsx`, `src/features/serverlog/ui/`, `src/public/PublicServerLog.jsx`, `src/styles/serverlog.css` |
| Auth logic | `src/main.jsx` (MSAL init), `src/authConfig.js` |
| Auth gate for a page | `src/components/AppShell.jsx` — pages do not gate themselves |
| Timed-out session / auto sign-in | `src/context/SessionContext.jsx` |
| What counts as a dead session | `isInteractionRequired` in `src/utils/authErrors.js` |
| Any SharePoint token | `useSharePointToken()` in `src/hooks/useRequests.js` |
| Routes | `src/App.jsx` |
| Nav items | `NAV_ITEMS` in `src/components/AppShell.jsx` |
| Design tokens / layout | `src/styles/shell.css` |
| Sign-in screen | `src/pages/LoginPage.jsx`, `src/styles/auth.css` |
| SharePoint reads | `src/hooks/useRequests.js` |
| Device report parsing | `src/features/devices/parse/` |
| The scan itself (program, .bat, .ps1, README) | `scripts/device-scan/`; the program's source in `scripts/device-scan/exe/`, built by `exe/build.cmd` |
| The scan's settings (reports folder, start/close by itself) | `exe/Settings.cs`; `PMW-Device-Scan.ini` beside the program on the drive |
| Licences, Office account, joined-to, from a v2 report | `src/features/devices/derive/deriveLicensing.js`; cards in `licenceView.js`, `ui/LicencePanel.jsx` |
| Serial and part numbers of the PC and its parts | `derive/deriveHardwareIds.js`; `partsView.js`, `ui/PartsPanel.jsx` |
| Installed software, and what counts as a runtime or driver | `derive/deriveSoftware.js`; `softwareView.js`, `ui/SoftwarePanel.jsx` |
| Which scan wrote a report (v1, v2, basic) and which wins | `derive/deriveScanInfo.js` (`scanRank`), `carryV2Fields` in `sharepoint/syncDevices.js` |
| The fleet-wide facts the List and filters read | `src/features/devices/fleetFacts.js`; import summary in `scanReview.js` |
| Device derived fields and risk | `src/features/devices/derive/` |
| Drives that belong to IT, not to the machine | `src/features/devices/derive/itMedia.js` |
| What each department asks of a machine | `src/features/devices/derive/persona.js` |
| Whether a machine suits the desk it is on | `src/features/devices/derive/deviceFit.js` |
| Office licensing, graphics and server dependency | `src/features/devices/derive/officeLicense.js`, `gpuClass.js`, `serverDependency.js` |
| A form's fields, branching and validation | `src/features/forms/` |
| The form controls themselves | `src/components/form/` |
| What the checklist writes to SharePoint | `src/features/forms/toChecklistItem.js` |
| The "Employee acknowledgement" on IN / INDIVIDUAL REQUEST (wording, the required tick, where it prints) | `ACKNOWLEDGEMENT` / `needsAcknowledgement` in `src/features/forms/checklistForm.js`, `validate.js`, `components/checklist/ChecklistAcknowledgement.jsx`, `ChecklistRecord.jsx`, `server/checklistEmail.js` |
| Items the checklist does not list (a Wi-Fi adapter): named by hand on IN/OUT ("Add item") or as "Other (type it)" on a request, kept by the server (cleaned, max 80 chars, 10 others) | `cleanItemName` / `orderChecked` / `listedName` in `src/features/forms/checklistForm.js`, `components/checklist/ItemChoices.jsx`, `cleanSubmission` in `links/linkRules.js` |
| What an employee may change on a shared link, and what the server believes | `src/features/forms/links/linkRules.js` |
| The link code | `src/features/forms/links/linkCode.js` |
| The open checklist at `/asset-checklist`: portal or public form, the page, the server, its setting, IT's QR dialog | `src/public/checklistEntry.jsx`, `OpenChecklist.jsx` + `checklistParts.jsx`, `server/openChecklistApi.js`, `links/openForm.js`, `links/ui/OpenFormDialog.jsx` |
| A public form's QR, copy, open and printed page (server log and checklist) | `src/components/QrShare.jsx`; print CSS in `serverlog.css` |
| Reading and saving one value in `IT Portal Settings` | `src/features/forms/sharepoint/settingsRow.js` |
| The shared-link list's columns | `src/features/forms/links/linkSchema.js` |
| Creating / listing / cancelling links (portal side) | `src/features/forms/sharepoint/checklistLinks.js` |
| Opening and submitting a link (server side) | `server/checklistLinkApi.js`, `server/graph.js`, `api/c/[code].js` |
| The public page (always light, whatever the device's theme) | `checklist.html`, `src/public/`, `src/styles/public.css` |
| The checklist form body, shared by all three pages | `src/components/checklist/` |
| What IT may do to a link, and what an edit / reopen writes | `src/features/forms/links/linkChanges.js` |
| Entity / Department choices, live or carried by a link | `src/features/forms/formOptions.js`, `src/hooks/useOrgDirectory.js` |
| The Azure / Vercel setup the links need | `docs/checklist-links-setup.md` |
| The email sent when a checklist is signed | `server/checklistEmail.js` (what it says), `server/checklistMailer.js` (when it goes) |
| Who it goes to, and its on/off switch | `src/features/forms/links/emailSettings.js`, the `IT Portal Settings` list |
| Every email sent for a link | `src/features/forms/links/emailLog.js` (`EmailLog` column) |
| Resend / test, and who may ask | `server/mailHandler.js`, `api/checklist-email.js` |
| Adding options to an existing choice column | `mergeChoices` in `src/features/sharepoint/provision.js` |
| The machine page as a spec sheet (hero, key-specs strip, grouped spec list) and its (i) "who uses this machine" dialog | `src/pages/DeviceDetailPage.jsx`, `devices/ui/SpecList.jsx`, `ui/UsersDialog.jsx`, `lifecycle/usersOf.js` (current user is None in the stash, retired or unowned; previous = latest ended stint of someone else) |
| Which values on a device page read red or green | `src/features/devices/fieldTone.js` |
| What counts as Critical … Optimal, per part and profile | `src/features/devices/standards/defaultStandard.js`, the Standards tab, the `IT Device Standards` list |
| How one part of a machine is graded | `src/features/devices/derive/partGrades.js` |
| Whether a saved standard is usable, and what a save changed | `standards/validateStandard.js`, `standards/diffStandard.js`, `standards/previewChanges.js` |
| Grade colours | `standards/gradeColors.js`; `--grade-*` variables on `.dv-graded` |
| Any SharePoint list/column/view provisioning | `src/features/sharepoint/provision.js` |
| The SharePoint fetch wrapper and binary upload | `src/features/sharepoint/spClient.js` |
| Concurrency and retry for SharePoint writes | `src/features/sharepoint/writePool.js` |
| Which barcode on a box is the serial | `src/features/assets/scan/classifyCode.js` |
| Why a code held in frame is not counted twice | `src/features/assets/scan/scanSession.js` |
| The camera, its permissions and the decode loop | `src/features/assets/scan/useScanner.js` |
| Native vs ponyfill barcode decoding | `src/features/assets/scan/detector.js` |
| Reading the printed words off a label | `src/features/assets/scan/textReader.js`, `useTextScanner.js` |
| Which line of a label is which field | `src/features/assets/scan/classifyText.js` |
| Reading a serial off a phone screen, a printer config page or `wmic` output | `joinStackedLines` in `scan/classifyText.js` |
| Why a read value must agree twice, and what a scan may overwrite | `src/features/assets/scan/textScan.js` |
| Where the recognition engine is served from | `scripts/fetch-ocr.mjs`, `public/ocr/` |
| What makes two rows the same asset | `src/features/assets/identity.js` |
| Tracked-vs-bulk, and the category list | `src/features/assets/assetKinds.js` |
| The individual items inside a bulk line | `src/features/assets/units.js`, `ui/UnitPager.jsx` |
| What a bulk row may not hold, and where it goes instead | `units.js` — `PER_UNIT_ONLY`, `withUnitsSplitOut` |
| Why a saved photo needs the API and not the library | `src/features/assets/sharepoint/fileUrl.js`, `ui/useSharePointImage.js` |
| A delivery held offline | `src/features/assets/draft/batch.js`, `store/assetDb.js` |
| What a save writes, updates or refuses | `src/features/assets/sharepoint/planSave.js` |
| Owned vs out vs available | `src/features/assets/handover/availability.js` |
| What a handover writes or refuses | `src/features/assets/handover/planHandover.js` |
| What a return writes | `src/features/assets/handover/planReturn.js` |
| Undoing a person's last return (rows sharing their latest `ReturnedOn`) | `handover/planUndoReturn.js`, `commitUndoReturn` in `sharepoint/writeHandover.js` |
| What one scan does at the till, per mode | `src/features/assets/till/stockIn.js`, `handOut.js`, `takeBack.js` |
| Type-to-find and the desk's quick keys | `src/features/assets/till/tillSearch.js` |
| Handing out a spare machine from the IT Stash at the till | `src/features/assets/till/stashMachines.js` |
| When a register row and a device-list machine are the same computer, and what the device list does to agree | `src/features/assets/machineLink.js`, `assets/sharepoint/syncMachines.js`, `devices/ui/RegisterNote.jsx` |
| What the till camera offers to be tapped, and what it never offers | `src/features/assets/till/pickList.js`, `till/ui/TillCamera.jsx` |
| Entering the unlabelled backlog (catch-up count) | `src/features/assets/till/count.js`, `till/ui/CountPanel.jsx` |
| The till page and its sheets | `src/pages/AssetTillPage.jsx`, `src/features/assets/till/ui/`, `src/styles/till.css` |
| Finding a person in the directory | `src/features/assets/people/peopleSearch.js` |
| In / Out records: reading a record from either source | `src/features/assets/records/recordModel.js` |
| What Refresh from Power App adds, updates, marks or refuses | `records/planRefresh.js` (pure), `refreshRecords.js`; the Azure setup is `docs/in-out-records-setup.md` |
| Reading the Power App's table, and what a refusal says | `records/dataverse.js`, `useDataverseToken.js` |
| "Add missing OUT" (site owners only): who has an IN and no OUT, saving and removing one | `records/missingOut.js` (pure), `addedOut.js`, `ui/MissingOutDialog.jsx` |
| The Export menu shared by the List and the In / Out records | `src/features/devices/ui/ExportMenu.jsx`; rows in `records/recordExport.js` |
| Handover SharePoint schema | `src/features/assets/sharepoint/handoverSchema.js` |
| The handover and return writes | `src/features/assets/sharepoint/writeHandover.js` |
| Asset SharePoint schema and views | `src/features/assets/sharepoint/assetSchema.js`, `assetViews.js` |
| Editing or removing one asset | `src/features/assets/sharepoint/updateAsset.js` |
| Device SharePoint schema | `src/features/devices/sharepoint/deviceSchema.js` |
| Device SharePoint list views | `src/features/devices/sharepoint/deviceViews.js` |
| Editing or removing one device row | `src/features/devices/sharepoint/updateDevice.js` |
| Renaming a machine (anyone who can edit the list, not admin-only; from its page or the List's row menu; old name kept as a "Renamed" history line AND in the row's `PreviousNames`, which search reads and imports carry; new name held against imports) | `planRename` / `renameDevice` in `src/features/devices/sharepoint/updateDevice.js`, `previousNames.js`, `ui/RenameDialog.jsx` |
| Removing several device rows at once | `deleteDevices` in `src/features/devices/sharepoint/updateDevice.js` |
| Who may remove a device (admin = IT helpdesk site owner, Full Control) | `src/features/devices/sharepoint/deviceAdmin.js`, `useDeviceAdmin.js` |
| What the register has ticked | `src/features/devices/selection.js` |
| Device fleet statistics | `src/features/devices/stats/deviceStats.js` |
| A machine's status, and what counts in the fleet | `src/features/devices/lifecycle/status.js` |
| What a change of owner, repair, stash, retire or bring-back writes | `src/features/devices/lifecycle/planLifecycle.js`, `sharepoint/writeLifecycle.js` |
| Transferring a machine to another site or region (machine page "Transfer"): what it writes, and what the dialog offers | `ACTIONS.TRANSFER` in `lifecycle/planLifecycle.js` (location + department set by hand; an owned machine's stint ends "Transferred" and the same owner's starts; a spare just changes stash), `transferChoices` in `map/regions.js`, `ui/TransferDialog.jsx` |
| "+ Estimate" on Places: how estimates add up, where they are stored, the dialog | `map/estimates.js` (`estimatedAt`, labels), `sharepoint/estimatesStore.js` (`IT Device Estimates`, `planEstimateSave`), `useEstimates.js`, `ui/EstimateDialog.jsx`, dashed pieces in `ui/PlaceBars.jsx` |
| Places by IT's own groups (`?by=groups`): what a group holds, first-claim counting, Everything else, the editor | `map/groups.js` (`groupView`, `holds`, `overlapsOf`), `sharepoint/placeGroupsStore.js` (`placesGroups` in `IT Portal Settings`), `usePlaceGroups.js`, `ui/GroupsView.jsx`, `ui/GroupEditor.jsx` |
| Exporting the Groups view (Excel tables, CSV, print-to-PDF) | `export/groupExport.js` (every row, pure), `export/groupWorkbook.js` (`exceljs`, loaded on demand), `ui/GroupExportMenu.jsx`, `ui/GroupsPrint.jsx` + `body.pl-printing` print CSS |
| Owner history (stints) and its list | `lifecycle/stints.js`, `sharepoint/assignmentSchema.js` |
| How an import recognises a machine (serial, then name), and the review's "Saves as" choice (new machine / update another; one report per machine, later claims skipped) | `src/features/devices/lifecycle/matchIncoming.js` (`targets`, `NEW_MACHINE`, `DUPLICATE_TARGET`), `ui/ImportTarget.jsx` |
| "Is this a replacement?" during import | `lifecycle/replacements.js`, `ui/ReplacementPrompt.jsx` |
| Location out of the scan file name | `derive/deriveLocation.js`, `map/locations.js` |
| Printers: the list and its dropdown filters, a printer's region (chosen by IT, else guessed from where it stands, never whose it is: KL, Sabah/Sarawak, otherwise Perak; Winabumi is not a printer region), adding one, and reading them off the rental spreadsheet (summary sheets only; "Location / Dept" split into two; no Type column = a colour charge proves colour; a listed printer is never rewritten; a serial the sheet gives to two printers is matched on the whole row; review before saving; Remove is admin-only and recycles) | `src/features/devices/printers/printerSheet.js` (pure), `sharepoint/printersStore.js`, `usePrinters.js`, `ui/PrintersView.jsx`, `PrinterFilters.jsx`, `PrinterImport.jsx`, `PrinterDialog.jsx`; exports are `export/printerExport.js` and `ui/PrinterExportMenu.jsx`; exporting the device List to Excel asks which printers to add on their own sheet (`ui/IncludePrintersDialog.jsx`; a CSV asks nothing) |
| Exporting the List (Excel or CSV; what is in view, or everything) | `export/deviceExport.js` (typed rows, pure, and the CSV), `export/deviceWorkbook.js` (`exceljs`, on demand), `ui/DeviceExportMenu.jsx` |
| The map's numbers and layout | `map/zones.js`, `map/regions.js` (which site is in which region, the totals), `ui/PlaceBars.jsx`, `map/mapLinks.js` |
| What "needs work" means, a machine's worst part, the Security risk wording | `src/features/devices/health.js` |
| A masterlist spreadsheet as rough entries (no scan), and the (i) that marks them | `src/features/devices/masterlist/readMasterlist.js`, `importFiles.js`, `ui/RoughMark.jsx`; matching rules in `lifecycle/matchIncoming.js` (`roughMatch`) |
| The portal font | `@fontsource-variable/inter` and `jetbrains-mono`, imported in `src/main.jsx` and `src/public/checklist.jsx`; `--font-family` / `--font-mono` in `src/index.css` |
| Warranty: maker + check page per serial, main warranty, Expired / Expires soon (90 days) / In warranty / Not checked | `src/features/devices/warranty/warranty.js`, `sharepoint/warrantyStore.js` (`IT Device Warranties`, one row per DeviceId, its OWN list so an import never blanks it), `useWarranties.js` (joined in `useDevices`), `ui/WarrantyPanel.jsx` (machine page, Specs tab), `ui/WarrantyCell.jsx` (List; "Warranty" column set, `?warranty=`, sort "Warranty ending first"). No automatic lookup: Dell/HP pages block bots and their APIs need a key the user chose not to sign up for (2026-12-18), so IT opens the page and either types the dates or copies the whole page (Ctrl+A, Ctrl+C) into "Paste from page", which `warranty/readPastedPage.js` reads in the browser (names, optional start, end; start/purchase/ship dates are never an end; nothing found = says so, never guesses) |
| Employee no. of a machine's owner: read LIVE from HR's `Approval Directory` (HR site) by the machine's `DetectedEmail`, never by name; no copy on the IT site | `src/features/devices/employee/employeeDirectory.js` (lookup, `planEmployeeNo`), `sharepoint/employeeDirectoryStore.js`, `useEmployeeDirectory.js` (joined in `useDevices`), `ui/EmployeeFill.jsx` (machine page, with the warning), `ui/EmployeeCell.jsx`; `?employee=` |
| Detected email: the address Office is licensed to, or one IT typed | `src/features/devices/employee/detectedEmail.js` |
| Rental machines: ticked in the List → "Mark as rental" / "Not rental" (anyone, not admin-only), `Rental` boolean on the device row (imports never write it), the "Rental" column set (serial 2nd, brand 3rd: the real maker in capitals, OTHERS only when the scan names none), `?rental=yes\|no`, the "Rental" highlight switch (`deviceHighlightRental`) | `src/features/devices/rental.js`, `setRental` in `sharepoint/updateDevice.js`, `ui/DeviceTable.jsx` |
| A rental's order no. (one order = many machines), company (`RentalCompany`, hand-only, shown on the order heading), contract start / end and Period date: ticked rows → "Rental details…", set in bulk (a field the ticked machines disagree on is left alone unless typed into; saving marks them rental). Hand-only columns `RentalOrder` (in `HAND_ONLY`, so an import never blanks it), `RentalStart`, `RentalEnd`, `RentalPeriod`; dates at local noon; `?rentalOrder=` filter; shown in the Rental column set; the "Rental only" filter (`?rental=yes`) GROUPS the List by order no. (a heading row per order, the oldest earliest contract start first, the List's sort kept inside, machines with no order no. but a Period date grouped by that date and placed by it, Unassigned last; orders folded until clicked, Unassigned open) and shows how many are of each brand (DELL, HP, then the rest by count) above the table and on each order heading (`brandCounts`); its default status also takes in the IT Stash (`defaultStatusOf` in `deviceFilters.js`) | `groupByOrder`, `RENTAL_FIELDS` / `planRentalWrite` in `src/features/devices/rental.js`, `setRentalDetails` in `sharepoint/updateDevice.js`, `ui/RentalDialog.jsx` |
| Find a machine (name, owner, serial, AnyDesk) | `src/features/devices/finder.js`, `ui/DeviceFinder.jsx` |
| The List's column sets and + Filter menu | `src/features/devices/columnSets.js`, `filterOptions.js`, `ui/FilterMenu.jsx` |
| Which buttons spin while work runs | `src/components/ui/Button.jsx` (`loading`), `src/components/ui/Spinner.jsx` |
| Why a dashboard card opens the register at "In use or in repair" | `IN_FLEET` in `src/features/devices/deviceFilters.js`, `openRegister` in `src/pages/DevicesPage.jsx` |
| Bar and column charts | `src/components/ui/Charts.jsx` (the requests dashboard) |
| SharePoint writes | `src/services/sharePointService.js` |
| Theme | `src/context/ThemeContext.jsx`; toggle lives in the shell's bar |
| The Android app (a Trusted Web Activity over the live site), its signing key and `assetlinks.json` | `android/README.md`, `public/.well-known/assetlinks.json` |
| How an open app learns a newer deploy exists | `src/components/UpdateWatcher.jsx`, `src/utils/appVersion.js`, `appVersion` in `vite.config.js` (writes `/version.json`) |
| Spreadsheet parsing / header detection | `src/features/semantic/ingest/` |
| Column type inference and stats | `src/features/semantic/profile/` |
| The cleaning ops, proposals and apply | `src/features/semantic/clean/` |
| Columnar store, filter masks, aggregation | `src/features/semantic/engine/` |
| Chart tiles, theme, grid | `src/features/semantic/canvas/` |
| Starter chart suggestions | `src/features/semantic/suggest/suggestCharts.js` |
| PNG and CSV export | `src/features/semantic/export/exporters.js` |
| Malaysia time parsing and formatting | `src/utils/malaysiaTime.js` |
| Semantic Analysis state and worker lifetime | `src/features/semantic/SemanticContext.jsx` |
| Multi-select column detection and encoding | `profile/inferType.js` (`detectMultiSeparator`), `engine/dataset.js` (`encodeMulti`) |
| Splitting a written answer into issues | `src/features/semantic/text/splitIssues.js` |
| The analysis categories and their descriptions | `src/features/semantic/text/buckets.js` |
| The model, and where it is served from | `src/features/semantic/text/embed.js`, `scripts/fetch-model.mjs` |
| Text analysis pipeline and its worker | `text/analysis.js`, `worker/text.worker.js` |
| The user's corrections to the analysis | `src/features/semantic/text/overrides.js` |
| What the file NAME says the sheet is about | `src/features/semantic/intent/fileIntent.js` |
| Which columns are form bookkeeping | `src/features/semantic/intent/adminColumns.js` |
| The one decision taken per import | `src/features/semantic/intent/planAutopilot.js` |
| The card that discloses that decision | `src/features/semantic/intent/AutoBrief.jsx` |
| Decoding one stored cell into readable text | `src/features/semantic/engine/formatCell.js` |
| The responses behind the charts, and one in full | `engine/rows.js`, `canvas/ResponsePanel.jsx` |
| Who answered vs what they answered | `src/features/semantic/engine/responseFields.js` |
| The charts built out of the reading | `text/analysisTiles.js`, `text/chartAnalysis.js` |

## CONVENTIONS

**Page composition**: a screen renders `<AppShell title subtitle actions>` and
its own body. The bar, the nav, the theme toggle, sign-out and the sign-in gate
all belong to the shell — do not re-add per-page copies of them.

**Stylesheet order** (`src/main.jsx`): `index.css` → `App.css` → `styles/shell.css`
→ `styles/auth.css` → `styles/devices.css` → `styles/devices-page.css`, `devices-places.css`,
`devices-list.css`, `devices-machine.css` (the Oct 2026 redesign, overriding
devices.css) → `styles/semantic.css`.
shell.css re-points the older `--bg` / `--surface` /
`--border` / `--text-*` tokens at the new palette, so it must load last.
`--accent` is deliberately left alone: it fills `.ms-button`, whose text colour
is `--bg`.

**Dashboard ↔ records**: every dashboard figure links into `/requests` with a
query string (`?type=`, `?entity=`, `?department=`, `?range=`, `?equipment=`).
Both screens read the same `useRequests()` fetch, so a card and the list it opens
cannot disagree.

**Navigation**: use `window.location.replace()` instead of React Router
`navigate()` *inside `useEffect`*. WHY: navigate causes a state update →
re-render → effect runs again → infinite loop. In event handlers `navigate()` is
correct and is what the shell and pages use.

**A button that starts work shows it.** `<Button loading>` swaps the icon for
`Spinner`, keeps the label and blocks a second press; raw buttons put `<Spinner />`
in place of their icon. Only the pressed button spins, and buttons that start
nothing (Cancel, an opener, a tab) never do.

**MSAL redirect handling**: always await `handleRedirectPromise()` before
rendering. Silent `no_token_request_cache_error` is normal on fresh load.

**Session guard** (`src/context/SessionContext.jsx`): a timed-out session signs
itself back in. Two rules keep it from disturbing anyone who is still signed in:

1. Nothing is on a clock — no idle timer, no expiry watcher. A recovery starts
   only on proof (an `InteractionRequiredAuthError`, or MSAL's silent renewal
   coming back `timed_out`), or when the account has vanished from the cache on
   a page that needs one. Network failures and SharePoint errors stay errors.
2. A recovery tries `ssoSilent` first. A live Azure AD session comes back in
   about a second and nobody leaves the page; only a second refusal escalates to
   `loginRedirect`, guarded by a one-shot `sessionStorage` flag so a sign-in that
   keeps failing cannot bounce the browser in a loop.

`/login` is exempt, and sign-out clears the stored login hint *before* the
redirect — leaving it would let the guard read a deliberate sign-out as a
timeout and undo it. Sign out through `useSession().signOut()` for that reason.

**`src/features/<name>/`** is where a section with more than a handful of modules
lives — `semantic/` and `devices/` both follow it. Layering inside a feature:
`parse/` knows nothing about the domain, `derive/` knows nothing about SharePoint,
`sharepoint/` imports no React. Each layer is testable without the one above it.
Semantic Analysis layers the same way — `ingest/` → `profile/` → `clean/` → `engine/`,
each a set of pure functions over plain data, with `canvas/` the only part that
touches React. That is why `engine/aggregate.js` carries more tests than the
whole canvas does: it is the part that can be wrong without looking wrong.

**An import decides everything at once, in `intent/planAutopilot.js`.** There is
no profile screen and no cleaning checklist to park the user on: the file name is
read for the subject, the form's bookkeeping columns are set to role `ignored`,
the starter charts are ranked with the title's keywords as a nudge, and the
written answers are read in the background — always, since reading them is what
this section is for. The reading then charts ITSELF, in `text/chartAnalysis.js`:
five derived columns go onto the grid and the category, theme and severity charts
go above the rest. A later correction re-scores the analysis but leaves those
charts alone until the user asks, so nothing is rebuilt under them mid-read.
The provider carries the plan out and takes no decisions of its own, so the
whole of the behaviour is testable without React — see `intent/*.test.js`.

Everything the plan decided is disclosed by `intent/AutoBrief.jsx` at the top of
the canvas, and every part of it is reversible from there in one click. That
card is not decoration: it is the reason an autopilot that reads header names
with a lexicon is safe to ship at all.

**The device section speaks one health language: the part grade.** A machine
"needs work" when any part is Critical or Needs attention (`health.js`); the
map's rings count each machine once at its WORST part, the List sorts "Needs
work first", and a machine card names only the parts that are not fine. The
risk score keeps its job but never says "Critical" to a person -- it reads
"Security risk: High / Medium / Low" (`securityRiskOf`). Stored values are
unchanged, and `?risk=` takes a band or a stored level, so old links still work.

**Places is ranked bars, grouped by region** (the user's pick, 2026-12-01; it
replaced the mind map). One block per region, sites largest first, each bar
split into its departments; every row and every piece links one level down
(`ui/PlaceBars.jsx`, used by `WorldMap` and `LocationView`). Regions are DATA in
`map/regions.js`: every site is Perak unless a region names it (Winabumi names
`WINABUMI`), so a new site needs no change. `?region=` shows one region. A site
named like its region (`regionNamedAfter`: WINABUMI in Winabumi) is not a level
of its own: its departments are the region's rows, `?location=WINABUMI` shows
the region, and a department's breadcrumb is Map › Winabumi › department. Each
region has its OWN IT Stash: a spare machine belongs to the region of the
location it carries (none = Perak), and `?place=stash&region=` lists one. The
company total counts every region's sites and stash PLUS No location, which
belongs to no region and appears only under All regions; Retired is listed,
never counted. No grade colour anywhere on Places: colour only tells
neighbouring pieces apart. The widest bar leaves 48px for its count
(`barWidth`), or the count spills past the edge.

**Places can be read by IT's own groups, beside the regions.** "View by:
Regions · Groups" (`?by=groups`; Regions is the default). A group is a name
and a list of pieces from ANY region -- a whole region, a site, or one
department at a site (KL = Perak › KL + Winabumi › KL). Groups are read in
order and a machine or estimate counts in the FIRST group with a piece that
holds it (`holds`, `holdsEstimate`). `overlapsOf` tells two cases apart: a piece
wholly inside an earlier group (`kind: 'all'`, a warning -- it counts nothing)
and a piece earlier groups take PART of (`kind: 'part'`, a plain note: KL first,
then "Winabumi" is Winabumi minus KL). A piece can also be an ESTIMATE LABEL
(`{ label }`): it holds every "+ Estimate" with that label, wherever added, and
no machine. The view is ONE row per group, its bar split into its pieces, then
one "Everything else" row; piece rows are deliberately not shown (the user's
call, 2026-12-01). In the Groups view estimates are NOT shown apart: they are folded
into each piece's count, the laptop/PC split and the header total, with no
"+N est." and no dashed piece (also the user's call). The Regions view still
shows them apart, labelled. Whatever no group holds -- every IT Stash and No location
included -- is "Everything else", so the Groups view reaches the same total as
Regions. All groups are ONE JSON value, `placesGroups` in `IT Portal
Settings`, saved whole from "Manage groups".

**The Groups view exports three ways from ONE set of rows** (`buildGroupExport`), so
Excel, CSV and PDF cannot disagree: Summary (groups largest first, Everything
else last), Pieces (under their group), Machines (by group, piece, department,
computer) and Estimates. The workbook uses `exceljs` -- real Excel tables with
filters and a totals row, column widths from the content (`columnWidth`), row
heights grown for wrapped text (`rowHeight`; Excel does not do it on opening),
the header frozen, landscape one page wide -- imported only when Export is
pressed. A table's FIRST column carries Excel's own "Total" label, so each
sheet starts with the naming column (Group), never a number. The CSV quotes
anything starting = + - @ and starts with a byte-order mark for Excel. PDF is the
browser's print dialog over `GroupsPrint`.

**The List exports in two scopes, from ONE set of rows** (`buildDeviceExport`), as
Excel or CSV. "What the list shows now" is every page of the filtered rows, in
the order and columns on screen; "Everything" ignores the filters (spares and
retired included) and writes `ALL_COLUMNS`. Dates are moved onto the Malaysian
clock before `exceljs` sees them, because it writes a Date's UTC clock. Headers
are made unique ignoring capitals ("Drive serials" / "Drive Serials"), or Excel
"repairs" the file. Installed software and Extra Fields stay on one line; every
other column is as wide as its longest line (up to 200; 60 on a sheet of 14 columns
or fewer, which prints one page wide) and a row grows only for real line breaks.
A CSV cannot hold widths or heights, so its cells never contain a line break.

**"+ Estimate" adds machines nobody has listed, without inventing rows.** On any
layer of Places (a region heading, a site, a department, a department's own
list) IT enters laptops and PCs, with an optional label ("Company Z"). A layer
can carry several, one per label. Each one ADDS to that layer's count and
every count above it (`estimatedAt`), shown as "+N est." and as dashed pieces
at the end of the bar, one per label, the label written on it when there is one
and hidden when not. An estimate is never a machine, never a line in the List
and never a row of its own -- a department or site with only an estimate gets a
row marked "estimated only" so its number has somewhere to show. Stored in
`IT Device Estimates` (one row per layer + label; same layer and label
updates; 0 and 0 removes), provisioned on the first save. A region's IT STASH is a layer
too (`place: 'stash'`, the `Place` column): it counts in its stash and its region,
never in a site, and in the Groups view it stays with its stash in Everything
else (as the real spares do) unless a group names its label. A stash layer's
key gets `|stash`; every other key is unchanged, so older rows still match. Grades, the IT
Stash and the List never read estimates.

**A masterlist is rough entries, never a scan.** A spreadsheet dropped on
Import scans (`.xlsx`) is read by `masterlist/readMasterlist.js`: only the
department, name, PC / LAPTOP, brand, Windows, processor and remarks columns
(position and the rest are ignored). Each person is one row with their NAME as
the computer name, because a masterlist has no computer name and no serial;
`scanVersion: 'masterlist'` marks it (scan kind `rough`, ranked below every real
scan) and `RoughMark` draws the (i). "Resigned" in the remarks sends the machine
to the IT Stash with no owner. A sheet or file named Winabumi/WBSB puts its rows
at `WINABUMI`. Matching (`roughMatch`): a masterlist row never overwrites or
duplicates a machine a scan describes (by name or by owner; `ALREADY_SCANNED`,
skipped), a re-imported masterlist updates its own rough rows, and a real scan
with no serial/name match fills in the rough entry of the person it names.

**The portal ships its own font.** Inter (variable) and JetBrains Mono come from
`@fontsource-variable/*`, bundled, so no device falls back to its own font and
nothing is fetched from Google. Before 2026-12-01 the CSS named Inter and never
loaded it. Every code, serial and computer-name style uses `var(--font-mono)`;
Inter's `cv05`/`cv08` are on so l, I and 1 never read alike.

**Several filter changes go out as ONE update.** `setParam` on the devices page
takes an object for that reason: react-router's updater reads the address as
rendered, so a loop of single calls (Clear all) keeps only the last.

**The scan is run off a USB disk, and that disk is in the reports.**
`derive/itMedia.js` lists it by exact model (`WDC WD10 JPVX-60JC3T1`) and
`deriveStorage` keeps it out of the total, the drive count, the disk type and
therefore the risk score -- counted, it adds 932 GB the machine does not have,
turns an all-SSD laptop into "Mixed", and charges 10 points for a spinning disk
that is not in it. The drive is still reported, under `ignoredDrives`, so the
device page can say why the numbers are lower than the report. Match on the
exact model, never on "WDC" or on the size: a real 1 TB disk inside a desktop
has to keep counting. A version 2 report says how each drive is
connected (`Drive Serials`), so there ANY drive on USB is left out whatever its
name (`externalFlags`); a name ending "USB Device" is too. Rows already in
SharePoint are corrected as they are read (`refixStored`), with no re-import.

**Every processor lands on one scale: the Intel generation it is contemporary
with** (`cpuGenerationRank`). A Ryzen badge does not carry its age -- a Ryzen 5
7530U and a Ryzen 5 7640U are both "7000" and are three years of architecture
apart -- so `deriveCpu` reads the architecture out of the model number and
places the Zen it finds against Intel: Zen 3 with 11th gen, Zen 4 with 13th,
Core Ultra 1 and 2 continuing the count at 14 and 15. Two rules do the work, and
both matter: on 2022-and-later MOBILE parts the THIRD digit is the architecture
(7*3*30U is Zen 3, 7*8*40U is Zen 4), and mobile parts before that run one
series behind their desktop namesakes (a 3500U is Zen+ where a desktop 3600 is
Zen 2). The digit rule is mobile-only -- applied to a desktop 7950X it would
read the 5 and call a Zen 4 chip Zen 5.

AMD is more than Ryzen, and the rest of it has to be recognised too. A
Threadripper carries no tier digit; a `PRO` sits where the tier digit would be;
the Zen-based Athlons (3000G, 3050U, the Gold and Silver laptop parts) are on
the scale at Zen; and everything AMD built before Zen -- `A8-7410`, `FX-8350`,
Phenom, Sempron, Turion, `Athlon II` -- is named in `OBSOLETE_FAMILIES`
alongside Pentium and Celeron. That last list is load-bearing: without it those
parts reach the RAM-type fallback and a DDR4 board alone calls a 2014 APU
Aging. Vendor detection reads the family names as well, so a report that says
`Athlon(tm) II X2 240` and never says "AMD" is not counted as `Other`.

**A machine is graded part by part, against the desk it sits on, by a standard
IT sets.** Five parts -- CPU, RAM, Storage, Graphics, Windows -- each get their
own grade (Critical, Needs attention, Moderate, Optimal, or Unknown when the
scan did not say), and there is deliberately NO overall grade: one word for the
whole machine hid which part to fix. Each workload profile (Engineering, Desk,
Field) has its own cut-offs, and the department → profile map is part of the
same standard. A value `< criticalBelow` is Critical, `< attentionBelow` Needs
attention, `< optimalFrom` Moderate, otherwise Optimal; storage takes the worse
of disk type and size; obsolete CPU families are always Critical.

The standard is DATA: versions in the `IT Device Standards` list, append-only,
the newest valid one in force, edited on the Standards tab by whoever SharePoint
lets add items to that list. A broken newest version is skipped and named, never
silently. Grades are computed on read (`useDevices` → `regrade`) and nothing of
them is stored, so a saved standard regrades the fleet on the next render with
no re-scan. Colour in the device section only ever means a grade, and comes from
the standard's five colours through `--grade-*` CSS variables -- never a
hard-coded red. Two colours are "too alike" by colour difference (redmean RGB
distance), not by contrast: two greys can each read fine on white and still be
the same grade to the eye.

`riskScore.js` sits BESIDE part grading, unchanged and department-blind: risk
asks "is this machine dangerous?", the grades ask "is each part right for this
desk?".

The portability suggestion is a label, never a fault: a desktop in a field role
is tagged and counted, and does not on its own move a machine out of Moderate.

**A device page colours its values, and can be told not to.** `fieldTone.js`
holds the judgement -- red for what needs attention, green for what does not --
and only for fields with a settled right answer. A RAM discrepancy, a static IP
and a free memory slot stay the colour of the rest of the page on purpose:
colour that appears everywhere says nothing. The toggle sits in the page header
and is remembered per browser under `deviceValueTones`.

**Grades are hidden until asked, in the List and on a department's cards.**
"Grades: hidden / shown" in the List toolbar adds the five grade columns back,
whatever the column set; the same switch on a Places department (or stash)
list shows each card's not-fine parts and its "need work" figure. Both draw
`ui/GradeLadder.jsx`: a four-step bar in the grade's own colour (Critical one
step, Optimal four, Unknown none; `.gl` in `devices-list.css`). ONE choice for
both, remembered per browser under `deviceGradeColumns` (`gradeToggle.js`).
Sorting ("Needs work first") and the CSV still use the grades while hidden. The
solid `.pc-chip` pills on the machine page and the Standards tab are unchanged.

**A machine is known by its serial, and it has a life.** The scan script writes
`Serial Number: $((Get-CimInstance Win32_BIOS).SerialNumber)`; `matchIncoming`
matches on it first and on the computer name second, so renaming a PC on
reassignment keeps its history. BIOS filler (`Default string`, `To be filled by
O.E.M.`, `0`, one character repeated) is no serial at all -- matching on it
would merge every home-built desktop into one row. Every machine has a status
(`In use`, `In repair`, `Spare`, `Retired`; blank reads In use, no migration),
and only In use and In repair count in any figure. Who had it lives in
`IT Device Assignments`, one row per stint, tied by `DeviceId`; the device row's
owner is only the present. A machine nobody has touched since this landed has
no stints, and its first change writes the outgoing owner in "since at least"
its creation date. Every lifecycle write re-reads the machine first and goes
device row → stints → change log, so a failure leaves a status the history
cannot yet explain (retryable), never history describing a move that did not
happen. The List defaults to `In fleet` (In use or In repair), and every count that opens it uses the same filter: one default, so a count and the list it opens cannot disagree. "Everything" (`status=All`) lifts it. Rental only (`?rental=yes`) is the one exception: its default is `Not retired`, so rentals in the IT Stash are listed and counted.

**Location comes first in the file name's bracket.** `[F1 ENGINEERING] X.txt`
is location F1, department ENGINEERING; `[ENGINEERING] X.txt` still reads as it
always did. `STOCKYARDF1` and `PML GUARDHOUSE` split into location and
department. Locations are a TEXT column of upper-case codes -- built-in F1, F3,
PML plus whatever a row uses -- so a new site needs no column change. A
location typed by hand is in `ManualFields` and beats the file; an older report
with no location never clears one.

**Device report parsing keys off a known-label whitelist** (`parse/labels.js`). A
generic `^Word:` split reads `Total Slots: 2 | Used Slots: 2` and
`Y: | \\server\PMW\IT` as field names and moves those values out of the blocks they
belong to. An unknown label owns the lines beneath it, so a field the scan script
adds later surfaces in review rather than contaminating its predecessor.

**A hand-edited device field outranks the scan file.** The register lets five
fields be retyped: owner, department, device type, location and detected email. It records
which ones in `ManualFields`. `applyManualOverrides` in `syncDevices.js` then
holds those back on re-import — from the diff AND from the body, or updating
anything else would overwrite them as a side effect. Clearing a field is how
somebody hands it back to the scan file; without that it would stay frozen
against every future import for good.

**The employee no. is HR's, and changing it here changes HR's record.** HR's forms
route approvals on `Approval Directory` and match no-sign-in forms to people by
`EmployeeId`, so every write asks first, touches that one column, re-reads the row,
and refuses a number somebody else has. Remove blanks it, never deletes the
person. A person added from here is `Confirmed: false`, `Source: 'auto'`, which
HR's portal holds for review. A list that did not open reads `HR not read`, never
"Not in HR". `DetectedEmail` is the one manual field where BLANK is a decision:
a new owner, the stash and Retire clear it, and it stays clear until Office is
licensed to a different address, or the last owner's email would come back.

**A tick in the register cannot reach off screen.** The register removes several
machines at once, and `selection.js` holds the one rule that makes that safe:
everything read out of the ticked set is scoped to the rows the filters are
SHOWING, and every write back is pruned to them too. Without it, ticking three
machines and then narrowing the search would leave "Remove 3" pointing at rows
nobody could see. It is deliberately not an effect — an effect would set state
during the render that caused it, and would still have to be right about the
same thing. A row with no `id` cannot be ticked at all, because it cannot be
removed either.

**The register freezes two columns, and one of them is a single cell.** Forty-odd
scan columns wide, scrolling to the end of a row would otherwise leave somebody
pressing Remove on a machine they can no longer name. The tick box and the
computer name share ONE `.dt-identity` cell rather than two pinned side by side:
two would need the second one's `left` offset to equal the exact rendered width
of the first, which a table decides for itself. Every frozen cell also carries
its own opaque background, and each row state repeats its colour on those cells
-- a sticky cell is painted while the row slides underneath it, so a transparent
one shows both at once and a highlight breaks at the frozen edge.

**The scan has three routes and they write the SAME report.** `scripts/device-scan/`
holds `PMW-Device-Scan.exe` (C# 5 WinForms, built with the .NET 4 compiler every
Windows ships, so no Visual Studio), `PMW-Device-Scan.bat` (a batch file and a
PowerShell script in one; its batch half also holds a cmd-and-registry-only
"basic" scan for when PowerShell fails) and `PMW-Device-Scan.ps1` (a byte copy of
the .bat -- copy it again after every change). None needs admin rights or installs
anything. Every label the old scan wrote stays, in order; version 2 blocks follow
it, and `Scan Info` says which route wrote it (`Version 2`, `Version 2 exe`,
`Version 2 basic`). A new label goes into all three AND into `KNOWN_LABELS`, and
the exe's report is diffed against the PowerShell one (`--report-to <folder>
--place "<PLACE>"` runs it headless). The basic route writes `Unknown` where cmd
cannot see; the readers turn that into blank, never a value.
- A lower-ranked report (`scanRank`: full > basic > v1) never blanks what a higher
  one stored: `carryV2Fields` keeps only the stored values the incoming report left
  EMPTY, so a basic scan still brings its own licences and software.
- Plugging the drive in cannot start the scan, and nothing here may try: Windows
  has blocked USB autorun since Windows 7, and the only workaround is something
  installed on every PC, which is what USB malware does. "Start scanning by itself"
  (the program's Settings) is the closest: plug in, double-click, done.
- Office's "Valid until" is the next ONLINE CHECK-IN of the licence on that PC, not
  the end of the subscription, and the plan (Business Basic / Standard / Premium)
  is not on the PC at all. The user decided against a Microsoft 365 lookup for it
  and against code-signing the program (2026-10-26).
- The `.bat` runs the `.ps1` beside it with `-File`; building a script from its own
  text is kept only as a fallback, because antivirus heuristics dislike it.

**`Total RAM` in a scan report is usable RAM, not installed RAM.** Windows subtracts
the integrated GPU's reserved share, so a 16 GB laptop reports 15 GB and an 8 GB one
reports 7 GB. Sum `RAM Slot Info` for the real figure; ranking on the reported one
puts a 16 GB machine below an 8 GB machine.

**A scanning session is an object, not a connection.** `/assets/scan` writes
nothing to SharePoint. Codes and photos go to IndexedDB (`assets/store/assetDb.js`)
as a BATCH, and only `/assets/batch/:id` reaches the network. That is what makes
a store room with no signal a non-issue rather than a feature, and it is why
there is no retry queue: a batch that has not been saved has no half-written
state to reason about. The price is that an unsaved batch is invisible to
everybody else, which is what the undismissable banner on `/assets` is for.

**An asset is identified by `AssetKey`, never by its name.** `assets/identity.js`
derives it: `serial:<make>|<serial>` for a tracked unit, `bulk:<category>|<make>|<model>`
for a bulk line, falling back to the sticker label and then to a `local:` key that
admits it will never match again. Re-scanning a laptop updates its row; a second
bag of the same mice ADDS to the quantity. Correcting a serial number re-derives
the key, because it changed which physical thing the row claims to be.

**Two kinds of asset, decided by the category.** `assetKinds.js` maps category to
tracked-or-bulk so the question is never answered twice or differently by two
people. Tracked rows are pinned to a quantity of 1 wherever they are touched —
twenty units cannot share one serial number.

**A serial, a part number, a MAC, a label, a condition and a status describe
ONE thing, so a bulk row does not hold them.** `PER_UNIT_ONLY` in `units.js` is
the list, and `withUnitsSplitOut` is the invariant: wherever a bulk row is
written — the edit screen through `planEdit`, a delivery through `planSave` —
those six come off the row and onto its items. A row carrying one serial for
twenty items is not a record of twenty items; it is a record of one, with
nineteen hidden behind it. A row saved before the rule has them MOVED onto item
1 rather than deleted, and `unitsOf` reads them there from the moment the rule
landed, so nothing looks lost in between.

**A handover can be signed for, both ways.** `SignatureField` on the handover
and person pages draws into the existing `SignatureDialog`; the PNG goes to the
asset photo library (`sharepoint/uploadSignature.js`) and the row keeps the
path in `IssueSignature` / `ReturnSignature`. RECOMMENDED, never required: a
signature that will not upload is reported and the handover is still recorded,
because the laptop changed hands either way. A blank means nobody signed and is
never written over an existing one.

**An answer's TONE is scored beside its severity.** `text/sentiment.js` (pure,
tested) labels a fragment Positive / Neutral / Negative from a lexicon and
keeps the margin, and `buildFragments` hangs it on every fragment next to
`severityOf`. The two answer different questions: severity is how strongly
something is put, tone is which way it points -- a long emphatic "the new
scanner saved us an hour a day" scores high on severity and is not a problem.
Matched on WORD BOUNDARIES, which is the whole reason the lexicon is compiled
rather than scanned with `includes`: "hardware" contains "hard", "another"
contains "not", "badge" contains "bad". Contractions are a separate suffix
list, because `n't` can never match -- there is no boundary between the s and
the n in "doesn't". "hard" and "critical" are deliberately absent: in this data
they are a hard disk and a critical path, not opinions. Shown as a Tone column
in `IssueTable`, and it is a SIGNAL not a verdict, the same caveat severity
carries. Lifted from an abandoned Forms Insights branch, which duplicated most
of this feature with a hardcoded seven-category keyword list; only the
sentiment was worth keeping.

**Rows that are one thing bought ten times can be put back together.**
`combine.js` (pure) plans it and `sharepoint/combineAssets.js` writes it: the
oldest row survives, every other row's serial, label, condition and status
becomes an ITEM on it, the quantity is the sum, and the other rows are removed
-- survivor written first, then the handovers are repointed, then the rows go,
so a failure halfway leaves MORE record rather than less. Picked on `/assets`
behind "Combine rows". A row that is OUT WITH SOMEBODY can be combined: it
stays out. Its handover keeps the person and the serial and is moved onto the
keeper -- new key, new row id, and the item number the thing has just been
given (`planCombine().moves`, `repointFor`). The folded row's SERIAL is written onto a handover that had
none, and `itemTitle` is deliberately NOT rewritten: a tracked row handed out
kept no serial of its own, and everybody read which monitor was on whose desk
off the row's title -- fold ten of those into one line and every title becomes
the same, so unless the serial moves onto the handover the register can no
longer say which one Iskandar has. `nameOfItem` is the reader for it: the
handover's own serial, or the unit its `unitIndex` points at, or "item 3".
Item N of a row lands at
`offset + N` rather than being packed down, because a handover may name an item
nobody has written a serial on yet and then its number is all it has. The
counts move together in ONE write (`COMBINE_FIELDS` in `updateAsset.js`):
`quantityOut` is the sum, and the tracked row's `assignedTo` copies are cleared
because a bulk line never names one holder.

**Long lists are paged and long panels fold.** `components/ui/paginate.js`
(pure, tested) plus `ui/Pager.jsx` render one page at a time on the asset
register and the device register -- a thousand rows of fifty cells laid out at
once is a phone that looks hung. The page number is held together with the list
it counts (`at = { of, page }`, compared during render) rather than reset by an
effect, which would paint the wrong page first. `ui/Collapsible.jsx` folds the
filter panels and the item's Details and Delivery-order panels; the fold is
remembered per browser under `fold:<id>`, and the header ALWAYS says what is
inside while it is shut -- a hidden filter is a page lying about what it shows.
Both tables scroll in their own box, sideways and up-down, with a sticky header,
so the horizontal bar stays on screen instead of parking below the fold.

**The till is a cashier, not a new data model.** `/assets/till` puts stock in,
hand out and take back on one screen: scan or type onto a receipt, one button
to finish. Its receipts ARE the existing objects -- a delivery batch (kept in
IndexedDB, id in localStorage `tillBatchId`, so it survives a reload; a receipt emptied by hand DROPS that copy (`till/storedReceipt.js`) -- saving only non-empty ones left the last line to come back and shows
in the unsaved-deliveries banner), a handover basket, and `commitReturn`
entries -- and checkout calls the existing writers. What it adds is in
`features/assets/till/`, pure and tested: a repeat scan of a BULK line's part
number counts up (only a unit's own serial or label picks out one item); a
tracked serial already in the register is refused at stock-in rather than
re-saved from what a barcode knows; a tracked part number is "another of this
model" waiting for its serial, and the next serial-shaped code fills it; a
refusal shows on its line the moment it is scanned; a return finds its holder
and ASKS when several people hold the same bulk line. The camera takes
NOTHING on its own (2026-11-18, the user's call): `TillCamera` opens full
screen, portalled under the till's sheets (z 65; the serial run's own camera
`over` its sheet at 75), and lists what it reads on a card over the picture;
only a TAPPED code goes on the receipt. `till/pickList.js` (pure, tested)
decides the card: a code appears on its SECOND read within 1.5s (a misread is
one bad frame), a code the receipt already holds is never offered (`skip` --
a dry run of the mode's own scan rule returning "already on this receipt", so
a counting shop barcode stays tappable), a tapped one reads "Added" while in
view, and anything unseen for 4s is forgotten, which also lets the next
identical box be tapped. Frames only arrive while something is read, so the
card is cleared by a clock. The camera never opens by itself any more -- full
screen, it would hide the tabs and the receipt. `readGate.js` now only lends
`guessKind` / `looksLikeSerial`; its gate is no longer on the camera path. Checkout is held
while any delivery line needs an answer (`holdOf`). "Can't scan?" offers the
label reader, type-to-find, and (stock in only) "nothing on it", which gives a
tracked thing the next free `PMW-NNNN` (`nextTag`). The old scan, batch and
handover screens still work; the batch page is where a held delivery is
finished in detail.

**The catch-up count is how the unlabelled backlog gets in.** Fourth till mode
(`?mode=count`, `till/count.js`). Most of what IT already owns has no box, no
barcode and no label, so a count is typed, not scanned: where you are, a
category, a model (offered from what this count just used, then what the
register holds most of), then a quantity for a bulk thing or a serial for a
tracked one. Bulk is counted by model AND place -- the same mice in the same
room add to one line. A tracked thing with no serial anywhere is accepted only
when "no serial" is ticked (`noSerial`, which `needsSerial` honours), and its
remarks say so; the photo is how it will be told apart. A count is its own
batch (`tillCountId`), separate from an open delivery, with no arrival date --
nothing arrived, so none is invented. No PMW sticker labels: the user does not
want labels stuck on things.

**New stock of a counted model joins its line, and remembers its box.** A
counted line's box barcode is moved onto item 1 when saved (a part number is
per-item), so `matchRegister` also looks in a counted line's ITEMS and in its
`additionalCodes`; till drafts of a counted model put the box code in
`additionalCodes` instead (`draftRemembering`), and `planSave` UNIONS
`additionalCodes` on update rather than overwriting them. "Same as one we have"
(`linkToModel`, `ui/SameAsSearch.jsx`) turns an unknown code into a known
model and remembers its barcode, so the next box counts on sight; a box with
another barcode of a model already on the receipt counts onto that line. A
SERIAL RUN (`till/serialRun.js`, `ui/SerialRunSheet.jsx`) scans one serial per
item onto a counted line -- the count is how many were scanned, "one without a
serial" still counts, and a serial already in the run, on the receipt or in
the register is refused. The serials land as the line's items after the ones
already counted (`addSerialsTo`, `count.addCounted`, and `coalesce` now carries
a draft's own `units`). Sheets are portalled outside `.till`, so the `--till-*`
colours are declared on `.till-scrim` too.

A SHOP BARCODE (12–14 digits, `isShopCode`) names the model, never an item.
In a serial run it, or any barcode the line is already known by, is set aside
as `run.boxCodes` and lands in the line's `additionalCodes`, never as a serial.
On an unnamed stock-in line, a box's serial and shop barcode read one after the
other (either order) pair onto ONE line (`scanIn` step 1b), and a shop barcode
the register knows names the line outright. When a line becomes counted,
`asCounted` moves its row serial/label/MAC onto item 1 and its part number into
`additionalCodes` -- otherwise the first box's serial titles the whole line, is
not counted, and is dropped on save. The serial-run sheet lists the line's
existing serials first, then the run's, numbered by item. The register page
(`/assets`) no longer offers "Add by hand" or "Scan a delivery": the till does
both; `/assets/scan` still exists but nothing links to it.

**A new code at the till is named once, then its siblings are scanned.** An
unknown stock-in scan (`STOCK_RESULT.NEW`) opens `till/ui/NewItemSheet.jsx`:
type (with "Add a new type…", written to SharePoint at once via `addCategory`),
brand, model, then "more of this same product, each with its own serial?".
`nameLine` names the line (a register model picked from the chips goes through
`linkToModel` instead); "Yes" opens the serial run with `same: true`, and
`addSameModel` makes one line PER SERIAL for a tracked type (five laptops are
five rows of one model; a line still waiting for its serial takes the first)
and items on one line for a counted type. A tracked run offers no "one without
a serial" -- a laptop with nothing on it goes through "Nothing on it". A type
added here is counted, per `trackingModeFor`. Closing the sheet leaves the line
asking on the receipt as before.

**A box sweep reads the packaging, and only suggests.** `till/boxSweep.js`
(pure) turns each pass of the text reader into votes: a known make starting a
line and the model after it ("Logitech M90 Wireless Mouse" → Logitech, M90,
trimmed at the first generic word and any screen size), what kind of thing it
is from words like mouse/monitor/dock, a printed colour, and details by shape
(connection, connector, length, capacity, screen, resolution, wattage). A value
counts once per pass and is offered only at TWO passes, most-seen winning;
low-confidence lines are ignored. Colour is never guessed from artwork.
`ui/BoxSweepSheet.jsx` runs `useTextScanner` with `maxPasses: Infinity` and an
`onLines` hook, and every suggestion can be switched off; `applySweep` fills
only EMPTY make/model, appends colour and details to `specSummary`, and marks
them guessed. Offered on an unknown stock-in line and at the Count tab's model
step. No machine-learning image recognition: the user decided against it.

**A till handover can be signed on a checklist link.** At Hand out checkout
the till asks how the person signs: on the phone (as before), or a shared
checklist link -- New joiner (IN) or Individual request. Take back offers an
OUT link when every returned line came from ONE person. The handover/return is
written first with no signature; `checklistFromTill` (pure) then builds the
link's values: name and directory title (title left editable), categories
ticked or listed where the checklist has a place (`checklistItemFor`: Laptop,
Mouse, Monitor, Keyboard; Phone → Phone & Simcard; Desktop and HDMI/VGA cables
on a request only), every serial one line each in the serial box, and anything
with no box listed under its own name ("Docking Station (Dell WD19S)"), ticked
on IN/OUT or as a request line -- never in remarks, or a request of only a
Wi-Fi adapter would have no item to sign for. Employee no., entity and department stay blank
so the employee fills them. The link carries `handovers: { kind, ids }` (column
`Handovers`), from `commitHandover().handoverIds` / `commitReturn().returnedIds`,
and when the employee signs, the SERVER (`attachToHandovers` in
`checklistLinkApi.js`, `graph.signHandover`) writes that signature into the
rows' `IssueSignature` / `ReturnSignature` -- only where blank, and a failure
there is logged, never fails the signing. A link that cannot be created leaves
the handover recorded and says so on the done receipt.

**A spare machine in the IT Stash can be handed out at the till.** Hand out
lists the device list's `Spare` machines, finds one by its serial or computer
name when scanned or typed, and puts it on the receipt beside the basket
(`till/stashMachines.js`). A machine is not an asset-register row, so checkout
writes no handover for it: it does the device page's Assign (`performLifecycle`,
`expectedStatus: Spare`, so one taken meanwhile is refused and stays on the
receipt) and adds it to the checklist link as a ticked Laptop/Desktop with its
serial. A receipt of machines only has nothing a phone signature could land on,
so it is signed on a checklist link. Take back is the reverse: a machine In use
or In repair, scanned, typed or found by its owner's name, goes on the return
receipt and checkout does the device page's To stash; an OUT checklist can list
it. A machine's own page links to the till for both (`?machine=<id>` puts it on
the receipt once the device list loads). The link records the machines it covers
in `handovers.machines` so its detail panel can open each one, and a till link
is recognised by `handovers.kind` (`fromTill`), not by having handover ids --
a receipt of machines alone has none.

**A laptop in the register and a machine in the device list can be ONE computer,
and the register leads.** `machineLink.js` (pure) links them on the serial
(any category), else on the row's label being the machine's computer name, now
or before a rename (Laptop/Desktop only); a serial or name pointing at two
machines links nothing. After a handover, a return or an undo, `commitHandover`
/ `commitReturn` / `commitUndoReturn` call `syncMachines`, which does the device
page's Assign / Change owner / To stash on the linked machine -- never throwing,
because the handover is the record. "In stock" in the register moves a machine
to the stash ONLY straight after a return (`justReturned`): a counted laptop
reads In stock and may well be on a desk. A person edit is not synced -- a
spelling fix is not a change of owner. The machine page shows the linked row and
offers the move as one button (`RegisterNote`; `disagreements` still lists every
machine that disagrees, though the To do view that showed it is gone), and the till puts a picked stash machine that has a row
on the receipt AS that row, so it is not handed out twice.

**"Who has it" is one line per PERSON.** `groupHolders` in
`handover/availability.js` gathers the open handovers on an item by email:
somebody who took five cables on Monday and one more on Wednesday is two
handover rows -- correctly, they were two events -- and ONE line reading 6. The
serials, the soonest deadline and "overdue if any of them is" all survive the
gathering. The item's photographs panel now holds only the delivery order: the
whole-line picture stood in for twenty things that each have their own photo on
their own item card.

**Every removal asks first, in the app's own dialog.** `ui/useConfirm` returns
`{ ask, dialog }`; `await ask({...})` reads like `window.confirm` did and the
page renders `{dialog}`. It opens with CANCEL focused and Escape cancels, so no
keystroke destroys anything without being aimed. Guarding: a register row, a
delivery (saved or still on the phone), a review row, a scanned item, the codes
pooled off a box, and combining rows. The device table keeps its own inline
confirm bars, which already did the job.

**Categories can be added.** `categories.js` (pure) offers the built-in
`CATEGORIES` plus every category the register is actually USING -- no second
list to disagree with the rows. `ui/CategoryField.jsx` adds one, and
`sharepoint/addCategory.js` writes it into the `Category` CHOICE column on BOTH
the register and the handover list before anything else is saved, because
SharePoint refuses a choice it has never heard of and a handover would fail on
the same rule. `draftIssues` therefore accepts any named category rather than
checking membership of the shipped list.

**A bulk line knows its individual items.** One UNIT RECORD per physical thing
(`units.js`, paged one at a time by `ui/UnitPager.jsx` on `/assets/:id`, by the
arrows -- the sideways swipe was removed, it fought the text boxes on the card). They live as one JSON string in the `Units` column, SPARSE and with
blank fields dropped: only the units somebody has written on are stored, so a
box of twenty cables costs nothing until one of them is written on. The count
follows the row's quantity and lowering it only HIDES units — a quantity typed
wrong and corrected back must not take a serial number with it. The change log
gets a line per unit and field ("Unit 2 · Serial number"), never the JSON.
`planSave` carries the column across a re-scan by hand, because a draft has
none and the save writes every column; a re-scanned bulk box takes the NEXT
position (`mergeUnits`), never item 1's, because it is a different object.

**A scan may claim codes for an item, never a condition.** `PER_UNIT_CODES` is
the narrower list the review grid is allowed to move onto an item. "All new" on
a review grid is about the delivery, and writing it onto item 1 alone turns
twenty new cables into one new cable and nineteen nobody looked at — so the
condition field is not offered on a bulk draft at all.

**Anything that counts a per-item field counts ITEMS.** `perItem` /
`countPerItem` do the arithmetic once and everything else reads them: a box of
twenty with one Faulty is one faulty, not twenty and not one row. Items nobody
has spoken for are 'In stock' for a status and nothing at all for a condition —
a condition nobody recorded is not a condition. Search
(`assetFilters.haystack`) and the handover scanner both reach into the units,
or a tab could not be found by the serial on the tab in your hand.

**Which barcode is the serial is a guess, and is labelled as one.** A printed
label does not say. `scan/classifyCode.js` takes an explicit `S/N:` prefix as
fact, a colon-separated MAC as fact, a retail EAN/UPC as a PART number (every
identical monitor on the pallet carries the same one), and scores the rest by
shape. Everything it infers lands in `guessed` and renders as `guessed` in the
review grid — same contract as the device import's derived values, and the
reason a shape heuristic is safe to ship.

**A screen puts the label ABOVE its value.** A phone's About page, a printer's
configuration printout and `wmic bios get serialnumber` print "Serial number"
on one line and the value on the next, where a sticker uses one line.
`joinStackedLines` (in `classifyText.js`, before anything else reads the
lines) joins the two and rewrites each maker's wording into the forms
`classifyCodes` already knows: "Printer Serial Number" → Serial, "Product
Number" and "Model number" → P/N (a model NUMBER is a code; left alone the
`MODEL` prefix keeps "Number:" as the value), "Product Name" → Model name,
"IMEI (slot 1)" → IMEI. An IMEI loses the spaces a screen groups it with, and
one whose Luhn check digit fails is DROPPED as a misread. IMEI lines are fed to
`classifyCodes` last, because a phone shows both and the first labelled value
claims the serial slot -- the serial, not the IMEI, is what the box says.

**A code seen on TWO boxes is the part number.** The surest evidence there is,
because a serial appears on one box and one box only. In ONE-item mode a repeat
arriving while a new box is being pooled is kept (`OUTCOMES.SHARED`) instead of
refused, and `classifyCodes` files it as the part number before anything is
scored — which is what lets the second of two identical tabs keep its own
serial. A repeat arriving on an EMPTY pool is still refused: that is the box
just confirmed being carried back into frame. Shape is the fallback, and
`partScore` reads what `serialScore` cannot — `#ABU` and `/A` are vendor part
suffixes no serial scheme prints. Where it still gets it backwards, the review
grid swaps both fields in one press (`swapSerialAndPart`).

**SharePoint plumbing is shared, not per-section.** `features/sharepoint/`
holds `spClient.js`, `writePool.js` and `provision.js`. `provisionSchema` takes
`{ lists, views }` and knows nothing about what is in them; `devices/sharepoint/
provisionLists.js` and `assets/sharepoint/provisionAssets.js` are both thin
declarations over it. Every SharePoint column rule listed below lives in that one
file now.

**`Quantity` is what the company OWNS and never moves when something is handed
out.** `QuantityOut` counts what is with people, and available is the
difference (`handover/availability.js`). A box of twenty with three out reads
20 / 3 / 17, not a box of seventeen. This means a return only ever moves the
derived figure, so a handover nobody recorded cannot silently change how much
the company believes it bought. Every row saved before handovers existed reads
`quantityOut` as 0, which is correct and needed no migration.

**The handover list is the truth; the register row carries a readable copy.**
`AssignedTo`, `AssignedOn`, `DueOn` and `Status` on an asset are copies of its
open handover so a row opened in SharePoint reads without a join — and they are
only ever written on a TRACKED row, because a box of cables can be with five
people at once and there is no honest single value. On a bulk row those stay
empty and `QuantityOut` carries the answer.

**A person is identified by email, never by name.** `peopleSearch.js` uses
SharePoint's own people picker (`clientPeoplePickerSearchUser`) rather than
Graph `/users`, which would need `User.ReadBasic.All` consented by an admin
before the feature worked at all. The picker answers with a JSON STRING inside
its JSON, and email lives in three different places depending on how the
account reached the directory — `normalisePerson` handles both.

**`toUpdateItem` and `toListItem` are not interchangeable.** `toListItem` writes
EVERY column, which is right when a whole record is being saved and catastrophic
when it is not: a handover setting `quantityOut` through it would blank the
serial number, supplier and photo of every item it touched. Partial writes go
through `toUpdateItem`, in both `assetSchema.js` and `handoverSchema.js`.

**In / Out records are paperwork, tied to nothing.** The Power App is still in
use, so Refresh COPIES its records into `IT In Out Records` and can be repeated:
matched on the Power App's record id only (employee numbers there include "-" and
"INTERN"), rewritten only when its version changed. They never touch the asset
register, a stock count or the dashboard. Four rules to keep:
- The Dataverse token does NOT go through `useSession().acquireToken`: that guard
  reads "consent required" as a dead session and would sign the person out.
- A date is its UTC calendar day, kept as text. The app stored some times as
  Malaysian clock time labelled UTC; converting would move them a day.
- Only a complete read may mark a record "No longer in Power App", and not when
  most of the list is missing at once (`held`): that is a limited role, not a
  clear-out. Nothing is ever deleted.
- A signature that fails leaves the record saved with `SignaturePending`, and the
  next refresh fetches it.
- An OUT that IT adds for somebody who left without one is DATED the day they left,
  everywhere it shows, and stays marked "Added by IT", unsigned, with who added it
  and when in its panel and the export's Note. SharePoint's own `Created` is never
  rewritten. Its id starts `added:`, which a refresh skips.

**The two forms are different things.** `/it-boarding-form` is HR or a manager
raising an onboarding or offboarding EVENT — a request, feeding `IT Request
Form`, which the dashboard and `/requests` are built on. `/asset-checklist` is
the EMPLOYEE signing for what they received or handed back, feeding
`Asset Checklist Form`. They overlap in subject and in nothing else. Neither
touches the asset register, which is IT's own.

**A form's fields and rules are data; the page only draws them.**
`features/forms/checklistForm.js` declares what each mode asks,
`validate.js` says what counts as complete, and `toChecklistItem.js` builds the
SharePoint row. All three are pure and tested, which is the point: "an OUT
checklist needs a signature" and "an individual request needs at least one
item" are exactly the rules that can be wrong without looking wrong.

**A shared checklist link is the one thing in the portal with no sign-in.**
`/c/<code>` is its own HTML entry (`checklist.html` → `src/public/`), not a
route in `App.jsx`: it loads the form kit and nothing else — no MSAL, no
router, no portal page — so there is nothing on it to walk back into the
portal with, and every other address still hits the sign-in gate. Keep it
that way: importing anything from `AppShell`, `hooks/useRequests` or a page
into `src/public/` drags the portal into the anonymous bundle.

The anonymous visitor holds nothing SharePoint accepts, so two Vercel
functions (`api/c/[code].js` → `server/`) read and write under the portal's
OWN identity, through Graph with `Sites.Selected` and a client secret.
Graph and not SharePoint REST: SharePoint REST refuses an app-only token got
with a secret. The server is the part that has to be right — it re-applies
every locked value itself (`mergeSubmission`), so what the browser sends for
a field IT fixed is simply ignored; it claims the link with `If-Match` before
writing, so two taps cannot sign it twice; and it hands the link back only if
no checklist row was written. Unknown, expired and cancelled links all answer
the same 404, so trying codes tells a stranger nothing.

The signed row goes to `Asset Checklist Form` through the same
`toChecklistItem` as a portal-signed one; the link's own bookkeeping lives in
`Asset Checklist Links`. That list and everything the server writes to are
provisioned by the PORTAL when IT creates a link, because the server's
identity is granted write on the site and nothing more.

**The checklist is also open to anybody, at `/asset-checklist` itself** (the
user's call, 2026-12-24, knowing the address can be guessed and not replaced).
`checklistEntry.jsx` picks what to draw: a browser with a remembered portal user
loads the portal, any other the form alone, with no menu, link or sign-in button.
Keep it that way. A submission makes its OWN link row (`CreatedByName` "Public
form", `fromPublicForm`) and is signed through `createLinkApi`, so there is one
path that writes a signed checklist. The code comes from the browser and is kept
between tries, which is what makes a form sent twice one checklist. Its setting
(`openChecklist`: `paused`, and the Entity / Department snapshot) is refreshed
each time IT opens Show form QR; nothing saved means open. Names are unverified.

**A link carries its own Entity and Department choices.** The checklist reads
them live from HR's `Companies` / `Departments` lists on the HR site, which
neither the anonymous visitor nor the server's site-scoped identity can read.
So the builder snapshots them onto the link (`Options`, shape in
`features/forms/formOptions.js`), the public page draws its dropdowns from
that, and `cleanSubmission` refuses anything outside it. The portal also
merges every snapshot entity into the checklist's `Entity` choice column when
the link is created, because the server has no right to add a choice later.
Whoever may change the entity may change the department, and a department is
always read against the entity that STANDS — IT's if IT fixed it.

**The server log is an Excel file, not a list** (the user's call, 2026-12-24):
`IT Portal/Server Log Access.xlsx` in the helpdesk site's document library, one
real table, oldest first, rewritten whole on each save. SharePoint refuses a
save while somebody has the file open, so a visit is NEVER written there first:
it is saved as its own small file in `Server Log Access - waiting`, then
`settle()` moves it in, on that visit, the next one, or the next time IT opens
the page. A waiting file is deleted only when its `Ref` is SEEN in the workbook
on a later read, which is also what makes two simultaneous saves safe. Keep the
`Ref` column. Edit and Remove (anyone who can edit the
site; Remove asks Yes / No) are the exception: `change()` does them in the workbook
or not at all, so while the file is open they are refused and nothing changes. An
edited record says so in "Recorded by". `withRefs` gives a line typed or copied in
Excel its own `Ref`, or removing one would take its twin. Columns and sheets people add are carried across; a file whose
headings are gone is refused, never overwritten. Only the server touches the
file. `/api/server-log` takes the person's SHAREPOINT token and asks SharePoint
what they may do on the site (read: open it; add: edit items). The one public
link is `serverLogLink` in `IT Portal Settings`; replacing it stops the old QR.
It needs the same server app as the checklist links and nothing more.

**After sharing, IT can change a link — and nothing it changes is silent.**
`linkChanges.js` (pure, tested) decides what each state offers and what each
change writes; `checklistLinks.js` carries it out as the signed-in user.
- *Edit* corrects a signed checklist in place. The row gets an
  `EditedAfterSigning` note, the signed copy and its PDF print it, and the
  values as FIRST signed are kept in `OriginalSubmitted` — written on the first
  edit only, never overwritten. The signature and the form type cannot be
  edited: those are what the employee did.
- *Reopen* puts the link back to Waiting, pre-filled with what was signed, and
  keeps every field the employee could change before open to them — without
  that, their own answers would come back locked as IT's. On submit the
  server UPDATES the row the link already made (`isReopened`: it has a
  `ChecklistId`), one record per link, and the employee may keep the
  signature they gave rather than draw it again. Signing again clears the
  edit note, because the signature now covers the values as they stand.
- *Delete* recycles the link, its checklist row and the signature, link LAST
  so a half-finished delete leaves something to press again. The dialog
  warns about the record whenever one EXISTS (`checklistId`), not by state:
  a reopened or expired link can still have one.
- *Edit form* (waiting links only; beside Open, not in More) opens the share page at
  `?link=<id>` with the link's pre-filled values and "Employee can edit"
  switches, and saves them back onto the SAME link -- code, QR and dropdown
  choices unchanged. The form type CAN be switched there (`switchFormMode`
  carries ticks to request lines and back, an item IN/OUT has no box for goes
  to Other remarks; `modesForLink` keeps a till hand-out to IN/request and a
  take-back to OUT), and the server reads the type off the link (`planPresetChange`,
  `changeWaitingLink`, which re-reads the link and refuses one signed,
  cancelled, expired or mid-signing since the page loaded).
- *Expire now* is a new end date of now, so a link expired by mistake is one
  "Change expiry" away from working.

`npm run dev:links` runs both against an in-memory SharePoint with five demo
links (`server/devApi.js`), including one reopened and one edited after signing, for trying it without the app secret.

**A signed checklist emails the group IT chose -- once, when it is signed.**
The server sends it (`checklistMailer.onSigned`), right after the signing is
recorded, from the mailbox in `CHECKLIST_MAIL_FROM`, with `Mail.Send`
limited to that one mailbox by an Exchange application access policy
(`docs/checklist-links-setup.md` step 7). The group and the switch are ONE
value in `IT Portal Settings` (`checklistEmail`), saved from Shared
checklists → Email settings. "Only new ones" holds because nothing scans old
checklists: only a signing passes through `onSigned`, and only while the
switch is on. Anything older is sent by hand from its panel (`resend`), which
works while the switch is off as long as a group is saved.
- The signature is ATTACHED inline (`cid:signature`), never linked: mail
  clients cannot read SharePoint, which is why the old notification showed a
  broken image.
- Every value the employee typed is HTML-escaped in `buildChecklistEmail`;
  the form is anonymous.
- Recipients always come from the saved setting, never from a request, so a
  resend cannot be pointed elsewhere.
- `/api/checklist-email` believes a caller only when Graph accepts their token
  (`/me`) AND its claims say this tenant, the PORTAL's app (`VITE_CLIENT_ID`)
  and Graph's audience. The portal sends it via `useGraphToken()`.
- Every attempt, sent or failed, is appended to the link's `EmailLog`. A
  failed send or a failed log write NEVER fails a signing.
- Buttons in the email use `PORTAL_URL` / `VITE_REDIRECT_URI`, not the
  anonymous request's Host header. "Print / Save as PDF" opens the signed copy
  at `?print=1`, which opens the print dialog once.

**Receiving equipment means agreeing to look after it.** IN and INDIVIDUAL
REQUEST show an "Employee acknowledgement" above the signature (OUT does not):
five points, then "I have read and agree", which `validateChecklist` requires.
The tick is the EMPLOYEE's own: `cleanPreset` strips it so IT cannot pre-tick
a link, `mergeSubmission` takes it from the browser, and an IT edit after
signing (`planEdit`) keeps what was signed and never adds it. It is stored in
the link's submitted values (`acknowledged: true`), NOT as a column on
`Asset Checklist Form` -- the server cannot provision one, and a link made
before the column existed would fail to sign. The signed copy, its PDF and the
signed email print the wording only when `acknowledged` is true, so a checklist
signed before this existed claims no agreement it never had.

**What the checklist READS and what it STORES are deliberately different.** The
form says IN / OUT / INDIVIDUAL REQUEST, as the reference form does; the list
keeps `In` / `Out` / `Individual Request`, which is what every checklist ever
signed already holds. The mapping is `FORM_MODES` and lives in one place.

**Choice columns are reconciled additively, never destructively.**
`mergeChoices` in `features/sharepoint/provision.js` adds declared options that
a column is missing and removes nothing. A SharePoint row holding a value no
longer in its column's list becomes unreadable in that list, so dropping
`pmw-ss` to tidy up would damage every record that used it. `provisionSchema`
does this for the sections it owns; `reconcileChoices` in
`sharePointService.js` does it for `IT Request Form`.

**SharePoint column creation**, verified against the tenant on 2026-08-21 while
provisioning the device lists. All three of these fail silently or confusingly
if you get them wrong:

1. **Create each field as its concrete type**, not the base `SP.Field`.
   `SP.Field` does not declare `Choices`, so a choice column sent that way
   fails with *"The property 'Choices' does not exist on type 'SP.Field'"*.
   Use `SP.FieldChoice`, `SP.FieldNumber`, `SP.FieldDateTime`,
   `SP.FieldMultiLineText`.
2. **The internal name comes from the `Title` a field is CREATED with.**
   `StaticName` in the creation body does not control it. Create
   `Title: 'Device Type'` and the field is addressable only as
   `Device_x0020_Type`; every item write of `DeviceType` then fails with
   *"The property 'DeviceType' does not exist on type 'SP.Data...ListItem'"*.
   Create under the internal name, then MERGE the display `Title` on
   afterwards. This is what produced the hand-encoded `Calling_x0020_Name`
   in `sharePointService.js`.
3. **Read `InternalName`, never `StaticName`**, when checking which columns
   already exist. The two can disagree, and a column where they disagree is
   precisely the broken one.
4. **REST-created columns join no view.** A freshly provisioned list shows
   nothing but its Title until view fields are set explicitly, which is what
   `deviceViews.js` is for.
5. **`ViewQuery` is only honoured in the creation body.** A default view is
   never created, so a filter or sort declared on one has to be MERGEd on
   afterwards or it is silently dropped. Address the built-in view through
   `/defaultView`, not `getByTitle('All Items')` — that title is English-only.

`ensureAssetColumns` in `src/services/sharePointService.js` still has bug 1:
it sends `Choices` with `__metadata: SP.Field`. Its lists predate the bug, so
nothing is broken today, but the same code on a fresh site would fail.

**SharePoint scopes**: use ROOT domain only, never site paths.
- ✅ `https://pmwgroupcom.sharepoint.com/AllSites.Write`
- ❌ `https://pmwgroupcom.sharepoint.com/sites/IThelpdesk/AllSites.Write`

**Icons**: `src/components/ui/Icons.jsx`, transcribed on the 24px stroke grid.
No icon package is installed — add a glyph there rather than a dependency.

## ANTI-PATTERNS (THIS PROJECT)
- Don't name two files apart only by capitals (`openChecklist.jsx` beside
  `OpenChecklist.jsx`). On Windows they are one file and the second overwrites the first.
- Don't use `navigate()` in useEffect — causes infinite loops
- Don't put a printout's margin on `@page`. "Margins: None" in the print dialog
  (which Chrome remembers) overrides it and the PDF comes out edge to edge. Use
  `margin: 0` there and padding with `box-decoration-break: clone` on the printed
  element, as `public.css`, `devices-places.css` and `serverlog.css` do. In the
  portal, NAME the `@page`: an unnamed one applies to every other printout.
- Don't patch a Semantic Analysis profile's `columns` without re-running
  `retopProfile`. `topMeasure` and `primaryTemporal` are derived from the
  roles, and a profile patched by hand goes on naming a column that has since
  been ignored — which is how the starter dashboard opened with
  "Time taken over Timestamp" on a survey where the autopilot had parked both.
- Don't let a tile with no x axis fall through `makeXResolver`'s missing-column
  guard. "No x asked for" (a KPI) and "the x column is gone" (a stale saved
  dashboard) are different answers: the first aggregates the whole dataset as
  one group, the second draws nothing. Conflating them made every starter
  dashboard's KPI row read a confident `0` over a full sheet.
- Don't have the autopilot DELETE a column it thinks is bookkeeping. It sets
  role `ignored` and lists what it did in `AutoBrief`, because the lexicon in
  `adminColumns.js` reads header names and will eventually be wrong about
  somebody's sheet. Being wrong must cost a click, not a re-import.
- Don't start the text analysis on every import that happens to have a prose
  column. The first run pulls a 23MB model, so `planAutopilot` only sets
  `autoAnalyse` when the file TITLE says the writing is the data (a pain-point
  or feedback survey). Every other sheet gets a button.
- Don't add SharePoint scopes to loginRequest — separate request required
- Don't call `acquireTokenSilent` / `acquireTokenPopup` from a page. Use
  `useSharePointToken()`, which routes through the session guard. The popup
  fallback this replaced is where the "it just stopped loading" reports came
  from: a popup opened from an expired timer is not a user gesture, so browsers
  block it and the page waits forever on a window nobody was shown.
- Don't widen `isInteractionRequired` to catch more errors. Signing someone back
  in who never lost their session is worse than the error they were going to
  see; ambiguous codes belong on the "not a timeout" side.
- Don't use `useNavigate` for auth redirects — use window.location
- Don't add `assetsInclude: ['**/*.html']` to vite.config.js. It matches
  index.html itself, so Vite stops treating it as the HTML entry and emits it as
  an asset — `npm run build` then produces a dist/index.html containing
  `export default "/assets/index-….html"` and no bundle at all.
- Don't create a SharePoint DateTime column with `DisplayFormat: 0` when the time
  matters — that is DateOnly and silently discards it. Device columns use `1`,
  confirmed round-tripping a real instant back out of the list.
- Don't give `.bar-fill` anything but `display: block` in `shell.css`. It is a
  `<span>` inside `.bar-track`, which is a plain block, so it is not blockified
  the way a flex or grid child would be — left inline it ignores width and
  height and every dashboard bar paints as an empty track.
- Don't create a SharePoint Note column without `RichText: false`; a rich-text Note
  wraps stored values in `<div>` markup and will not round-trip.
- Don't send `Choices` on a base `SP.Field`. A property exists only on the type
  that declares it, and the tenant answers "The property 'Choices' does not exist
  on type 'SP.Field'". Choice columns go out as `SP.FieldChoice`.
- Don't create a SharePoint column under its display name. SharePoint derives the
  internal name from the `Title` a field is created with — `StaticName` in the
  creation body does not control it — so "Device Type" becomes
  `Device_x0020_Type` and every item write then fails with "The property
  'DeviceType' does not exist". Create the column under its internal name and
  MERGE the display name onto it afterwards, as `provisionLists.js` does. The
  hand-encoded `Calling_x0020_Name` in `sharePointService.js` is the same trap,
  paid the other way.
- Don't add `hour12` beside `hourCycle` in `malaysiaTime.js` — per the Intl spec an
  explicit `hour12` nullifies `hourCycle` entirely. The 24-hour path pins `h23`, the
  AM/PM path pins `h12`, and neither passes `hour12`.
- Don't "fix" the `xlsx` dependency back to a registry version. It is pinned to a
  tarball URL on `https://cdn.sheetjs.com`, and that is deliberate: the npm registry
  copy is frozen at 0.18.5 by a known registry bug, and that version carries two
  open high-severity advisories (prototype pollution GHSA-4r6h-8v6p-xvw6, ReDoS
  GHSA-5pgg-2g8v-p4x9) with no registry fix. `npm install xlsx`, or accepting a
  tooling suggestion to "resolve" the URL, silently downgrades and brings both back
  — and `npm audit` will then say nothing, because the CDN version is not in the
  registry's advisory graph at all. Upgrade by changing the version in the URL. Note
  the install therefore reaches cdn.sheetjs.com at build time; the lockfile pins an
  integrity hash so the contents are verified, but if that dependency is ever
  unacceptable, SheetJS documents vendoring the tarball into the repo instead.
- Don't import the `echarts` umbrella. It pulls in every chart type and both
  renderers — about a megabyte, most of it for charts this app never draws — and
  it does so silently, because the code still works. Import the default export
  of `src/features/semantic/canvas/echartsCore.js`, which registers exactly
  the pieces used.
- Don't shift a date-only column when a `sourceZone` is asked for. Adding eight
  hours to a value that has no time of day moves it to the wrong day, and nothing
  on screen shows that it happened. `castType` keys this off `dateOnly` and
  refuses; the section no longer exposes a zone control, but the op still takes
  the parameter and still has to be safe when something passes one.
- Don't replace the grid in state without sending it to the worker. The
  worker KEEPS the parsed grid so a re-clean costs one small plan message
  however large the sheet is -- so a main thread that rebuilds the grid
  (which is exactly what adding the text analysis does) leaves the worker
  cleaning the PREVIOUS sheet. Nothing errors: the analysis dashboard
  simply renders six tiles all reporting `Column "Severity" is not in
  this dataset`. `worker/gridSync.js` decides when to carry it, by
  identity, and the provider keeps `workerGridRef` in step.
- Don't decode a cell by checking `column.dictionary` before
  `type === 'multi'`. A multi column carries a dictionary too, so the
  dictionary branch reads its FLAT option array as one code per row and
  prints a real label from the wrong row -- a confident wrong answer, in a
  CSV somebody has already emailed on. `engine/formatCell.js` is the one
  decoder; the row table, the record card and the CSV export all read it,
  so there is one place to get this right rather than three.
- Don't give the records panel its own query. It reads `maskFor` with no
  tile id, which is the same mask the tiles read, so the list cannot
  disagree with the chart above it. A table that disagrees with its chart
  is worse than no table.
- Don't reset the records panel's page from an effect. `npm run lint`
  fails it (`react-hooks/set-state-in-effect`), and it renders one frame
  of the empty page first. The page offset is CLAMPED during render
  instead.
- Don't let Escape inside the record card reach the window. The canvas
  clears the cross-filter on Escape, so closing the card would also throw
  away the selection the user drilled in from and return them to an
  unfiltered dashboard. The card calls `stopImmediatePropagation` on the
  native event.
- Don't build the analysis dashboard by running `suggestCharts` over the
  derived columns. The suggester ranks by SHAPE because on an unknown
  sheet shape is the only evidence; here every column's meaning is known,
  and guessing would sum severity instead of averaging it -- ranking a
  category twenty people mentioned mildly above one three people are
  furious about. `text/analysisTiles.js` names the six tiles outright.
- Don't filter the tile that originated a cross-filter selection. Click "HR" on a
  department bar chart and the other tiles narrow to HR — but that chart keeps
  all its bars, or it collapses to the one bar just clicked and deletes the
  context needed to click anything else. `maskFor` in `engine/filterMask.js`
  implements it, its cache keys on whether the selection *applies* rather than on
  the tile id, and the source tile dims its unselected marks as presentation only.
- Don't write an invisible character as a literal in source. A U+00A0 or a
  zero-width space does not survive being retyped or pasted, so a test that
  claims to cover it silently becomes a no-op, and a diff cannot show the
  difference. Use ` `, `​`, `﻿`. This is not hypothetical here:
  one such swap voided a whole test in `inferType.test.js` and was only caught
  by byte-diffing the file.
- Don't let the analysis model come from anywhere but this app's own origin.
  `embed.js` sets `allowLocalModels = true`, `allowRemoteModels = false` and
  `localModelPath`. The tab tells the user nothing leaves their machine;
  those three lines are what make it true, and the first is a trap —
  `allowLocalModels` defaults to FALSE in the browser, so switching remote
  models off alone disables both and the pipeline refuses to start.
  `embed.contract.test.js` pins all of it by reading the file as text.
- Don't set `wasmPaths`. The runtime reaches its `.wasm` through
  `new URL(…, import.meta.url)`, which the bundler already rewrites to a
  hashed asset on this origin — so the default keeps the promise, and an
  override made the build ship the same 22.5MB file twice. If it ever has to
  be set, name the ONE file rather than a directory prefix: a prefix makes
  the runtime treat its loader as external too and fetch it with a dynamic
  `import()`, which Vite's dev server refuses to do for anything in `public/`,
  so the prefix form works in a build and fails in dev. The file wanted is
  `ort-wasm-simd-threaded.asyncify.wasm` — transformers.js imports
  `onnxruntime-web/webgpu` and that is what its bundled loader names. Grep
  the bundle for `ort-wasm` if it changes; guessing costs an afternoon.
- Don't point runtime code at a path under `public/` that only exists because
  somebody copied it there. `public/models` is gitignored and recreated by
  `scripts/fetch-model.mjs` (and `public/ocr` by `scripts/fetch-ocr.mjs`);
  anything else gitignored is not recreated by
  anything. A missing file does not 404 — the SPA rewrite answers with
  `index.html`, so the browser reports
  "expected magic word 00 61 73 6d, found 3c 21 64 6f", which is `<!do`.
  That cost a live bug; `embed.contract.test.js` is the guard.
- Don't re-embed on a settings change. The threshold and granularity controls
  re-score against cached fragment vectors, and bucket vectors are cached by
  prompt TEXT so renaming a bucket is free. Measured on the real survey:
  2143ms before the cache, 172ms after, against a 300ms budget for a control
  the user drags. Nothing about a regression here looks wrong in the code.
- Don't cluster by re-summing member distances on every merge. That is
  O(n^3) and took 3–10 seconds on the real survey's 134 fragments.
  `cluster.js` builds the distance matrix once and updates it with the
  Lance-Williams rule; `cluster.test.js` pins the cost.
- Don't score the priority list on how many issues were raised. It counts
  distinct PEOPLE, scaled by severity: one person writing five furious
  sentences must not outrank five people writing one each. `rankIssues.js`
  carries the test that pins it.
- Don't drop a fragment just because it starts with "no". "no issue from IT"
  is a non-answer; "No proper system exists for tracking approvals" is a
  report. `boilerplate.js` requires BOTH a leading non-answer word and a
  short body, and the pair has its own test.
- Don't gate free-text detection on the profiler's `text` verdict. The
  profiler calls any column with 50 or fewer distinct values categorical, so
  on a 42-response survey the written-answer column is never `text` and the
  whole feature would be invisible on exactly the files it was built for.
  `detectTextColumns.js` tests shape — length, fill, uniqueness — instead.
- Don't put `multi` handling after the `column.dictionary` branch in
  `aggregate.js` or `filterMask.js`. A multi column carries a dictionary too,
  so the dictionary branch catches it first and every option collapses into
  one meaningless category.
- Don't derive `dataset.rowCount` from the first column's `values.length`. A
  multi column's `values` is the flat option array and is longer than the
  grid, so every mask allocated from it would be the wrong size.
- Don't export a helper next to a component from the same file — it drops the
  file out of Fast Refresh (and eslint fails the build). `initialsOf` lives in
  `src/utils/initials.js` for exactly this reason.

- Don't let a photo failure take its row down with it. In `assets/sharepoint/
  saveBatch.js` the upload is caught per item and reported in `photoFailures`;
  the row saves without it. Losing the serial number of a laptop because the
  camera produced an odd JPEG is the wrong trade.
- Don't call `formatMYT` on a value that might not be an instant. It throws
  `RangeError: Invalid time value`, and one undated row would take a whole
  delivery's save down with it. `assetSchema.js` guards it in `readableMYT`.
- Don't block a labelled machine from being re-scanned. The tag-uniqueness check
  in `draftIssues` finds the row's OWN entry in the register, so it compares
  `owner.assetKey` against the draft's key first — without that, a labelled
  asset becomes the one kind that can never be updated.
- Don't drop the in-batch tag check and rely on the register one. Two rows in a
  single delivery can both claim `PMW-0142`, and neither is in SharePoint yet.
  `planSave` carries `claimedTags` for exactly this.
- Don't let one blocked row fail a whole delivery. A duplicate sticker label is
  one row's problem; `planSave` returns `blocked` beside `inserts`/`updates` and
  the rest still save.
- Don't re-save the rows that already landed. `remainingDrafts` leaves only what
  failed on the batch — the register would survive a re-write (the key upserts)
  but the change log would fill with phantom edits.
- Don't import the barcode ponyfill statically. `scan/detector.js` reaches it
  through `await import('barcode-detector/pure')` only when the browser has no
  native `BarcodeDetector`, which keeps 43KB of WebAssembly loader off every
  Android phone that never needs it.
- Don't set a font-size under 16px on an input in `assets.css`. iOS Safari zooms
  the whole page in on focus for anything smaller, and a zoomed viewfinder
  cannot be aimed.
- Don't write a ref during render (`handlerRef.current = onCodes`) — eslint's
  `react-hooks/refs` fails the build. `useScanner` assigns it in an effect, and
  keeps the handler in a ref at all so that a scan changing the session does not
  restart the decode loop and drop frames exactly when it is busiest.
- Don't clear per-row state from an effect on an id change. `AssetDetailPage`
  adjusts it during render against a `shownId`, because an effect paints one
  frame of the new item wearing the previous item's unsaved edits, and
  `react-hooks/set-state-in-effect` fails the build besides.
- Don't guess the photo library's folder path. A library titled "IT Asset Photos"
  does not reliably live at `/sites/…/IT Asset Photos`; `uploadPhoto.js` asks for
  `RootFolder/ServerRelativeUrl` once per save instead of 404ing on every upload.
- Don't send a Blob through `spFetch` — it JSON-stringifies the body and uploads
  the string "[object Blob]". Binary goes through `spUpload`.
- Don't put a stored photo path straight into an `<img src>`. What is saved is
  SERVER-RELATIVE (`/sites/IThelpdesk/IT Asset Photos/x.jpg`), so it resolves
  against the PORTAL's origin and asks Vercel for a file only SharePoint has —
  which is why no photograph in the register was visible until 2026-08-24. Nor
  is prefixing the host enough: the library path sends no CORS headers, so a
  cross-origin fetch fails before there is a status code, and it takes cookies
  rather than the app's token. Read the bytes through
  `/_api/web/GetFileByServerRelativeUrl('…')/$value` (`fileApiPath`), which
  does both, and keep `absoluteFileUrl` for the human-facing "open in
  SharePoint" link. Verified against the tenant on 2026-08-24: the library path
  answers `Failed to fetch`, the API path answers 401 for a bad token.

- Don't add a nav item without importing its icon. `NAV_ITEMS` in `AppShell.jsx`
  references the glyph by identifier, so a missing import is a ReferenceError
  inside the shell — which blanks EVERY page, passes `npm run build` (Vite does
  not type-check), and passes every test. Only opening the app catches it.
- Don't check a handover line's availability without first adding up the other
  lines of the same basket. Two lines of three each pass individually against a
  stock of five and hand out six; `coalesceLines` sums before the check, and
  `lineRefusal` counts sibling lines for the same reason.
- Don't clamp a return to what is out. "Two came back" and "three came back" is
  a real disagreement about what happened, and rounding it hides a miscount.
  `planReturn` refuses with the figure.
- Don't write two returns of the same box as two independent register updates.
  They have to accumulate against one row (`outByAsset` in `planReturn`), or the
  second write overwrites the first's arithmetic and half the return is lost.
- Don't clear an asset's assignment fields on a partial return. A bulk row with
  two of five still out must keep reading as partly out; only `fullyBack` clears.
- Don't write the register copies before the handover rows. The handover list is
  the truth, so a failed register update leaves an item's copied fields stale —
  recoverable. The reverse loses the record. `commitHandover` writes handovers
  first and only updates the rows whose handover actually landed.
- Don't trust the register as the screen had it when handing over. `commitHandover`
  re-reads it immediately before planning, which is what makes two people issuing
  the same laptop from two phones refuse the second one rather than both succeed.
- Don't put the overdue view on the register list. A box of cables held by three
  people has no single due date of its own, so the answer only exists per
  handover — the view lives on `IT Asset Handovers`.

- Don't parse a date-only input with `new Date('2026-09-01')`. That is UTC
  midnight, which in Malaysia is the previous day at 8am — so a date somebody
  picked stores as the day before. `parseDay` / `parseFormDate` build it at
  LOCAL noon instead.
- Don't remove an option from a SharePoint choice column, however stale it
  looks. Rows already holding that value become unreadable in their own list.
  `mergeChoices` only ever adds.
- Don't fetch a column's `Choices` per column. `existingFields` selects
  `InternalName,Title,Choices` in the ONE request it already makes; asking
  separately cost a round trip per choice column on every provisioning run,
  which `provisionLists.test.js` catches by asserting that an already-correct
  column costs nothing.
- Don't send an empty multi-choice list to SharePoint — it is rejected.
  `employeeToItem` omits the column instead.
- Don't reuse `toListItem` for a partial update; see the asset-register entry
  above. The same split exists in `features/forms/`.
- Don't clear a form's values when a submit fails. Retyping ten employees'
  details because the network blinked is the worst thing a form can do; both
  pages leave the answers on screen and offer Retry.
- Don't validate a whole multi-step form on step one. `validateChecklist` takes
  a `step`, because marking step two's fields red before somebody has reached
  them is hostile and tells them nothing they can act on yet.

## COMMANDS
```bash
npm run dev      # Start dev server on port 5173
npm run dev:links # Port 5174, shared checklist links against fake SharePoint
npm run build    # Build for production (outputs to dist/)
npm run lint     # Run ESLint
npm run preview  # Preview production build
```

## NOTES
- Vite port 5173 is for local dev; Vercel ignores this
- MSAL handles Azure AD login flow + token caching
- Forms are plain React over `src/components/form/`
- `npx eslint src` reports two pre-existing errors: `ThemeContext.jsx` (a non-component export) and `SemanticContext.jsx` (`set-state-in-effect`). `npm run lint` also scans the downloaded, git-ignored OCR engine under `public/ocr/`.
