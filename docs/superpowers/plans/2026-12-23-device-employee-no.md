# Employee numbers in the device list: Implementation Plan

**Goal:** Show, search and edit each device owner's HR employee no., looked up by a new Detected email column.

**Architecture:** `devices/employee/` holds the pure rules, `devices/sharepoint/employeeDirectoryStore.js` reads and writes HR's list, and `useDevices` joins the result onto every machine, as warranties are. Detected email is an ordinary device column with its own import rule.

**Spec:** docs/superpowers/specs/2026-12-23-device-employee-no-design.md

## Global constraints

- Match by email only, never by name. No employee no. is stored on the IT site.
- Every write to HR's list is confirmed first and touches `EmployeeId` only, except a new row, which is unconfirmed.
- No test write to HR's live list without the user's OK.

## Review focus

- A new owner must not inherit the old email or number.
- HR's list unreadable must never read as "Not in HR".
- A number already held by someone else is refused.
- A number changed in HR since the page loaded is not overwritten.
- Hand-made column names (`Employee_x0020_ID`) still read and write.

## Tasks

- [x] 1. `employee/detectedEmail.js`: `emailOf`, `withDetectedEmail(record)`, `resolveDetectedEmail(resolved, row)`; schema column, import, edit and lifecycle rules. Tests: detectedEmail.test.js.
- [x] 2. `employee/employeeDirectory.js`: `mapColumns`, `joinEmployees(devices, directory)`, `planEmployeeNo({...})`; store and hook. Tests: employeeDirectory.test.js, employeeDirectoryStore.test.js.
- [x] 3. Machine page controls and warning, List columns and cell, filter, both searches, exports.
- [x] 4. Full tests, lint, build, check in the app; AGENTS.md.
