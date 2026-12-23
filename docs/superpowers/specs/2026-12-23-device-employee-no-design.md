# Employee numbers in the device list

**Status:** approved 2026-12-23. The number lives only in HR's directory; one new
column, `Detected email`, is added to `IT Device List`.

## Intent

Show each device owner's employee no. in the device list, looked up live from
HR's directory by **email, never by name**, and let IT add, correct or remove it
there, after a warning.

The request did not say what the number is for. Assumed: telling people with
similar names apart, and matching machines to HR records.

## Goals

- One employee no., HR's. Nothing about it is stored on the IT site.
- IT can add, edit and remove it from the device list, in HR's directory itself.
- A warning names the person and the change before anything is written there.
- It shows on the machine page, in the List, in search and in the List's exports.

## Non-goals

- Changing anything else on a person's HR row: approver, department, position, active.
- Deleting a person from HR's directory.
- Filling in the asset checklist or the asset register.

## Anti-goals

- Showing one person's number against another person.
- Guessing from a name when the email finds nothing.
- Changing who approves what in HR's forms.

## What exists today

- HR's `Approval Directory` list (site `PMWHRDocs`, owned by `pmw-hrform`) has
  `PersonEmail`, `EmployeeId` and `IsActive`. HR's forms route approvals on it.
  The portal already reads `Companies` and `Departments` from the same site.
- `EmployeeId` is in use there: it ties forms filled in without sign-in to a
  person, and lets that person see them. A wrong number can show somebody
  another person's forms.
- A row with `Confirmed` = No waits for HR's review and is not used for approvals.
- A machine stores its owner as a name only. Scans often carry an email: the
  Office licence account, a signed-in work account, or an Outlook mailbox file.

## Approaches

1. **Read and edit HR's directory. Picked by the user.** One number everywhere.
   A mistake reaches HR's forms at once, hence the warning and checks below, and
   IT needs edit rights on that list.
2. **IT's own list of corrections.** HR's record stays untouched, but the two can
   disagree. Picked first, then dropped by the user.

## The owner's email (decided by the user)

One new column on `IT Device List`, **Detected email**, filled from the email the
machine's Office licence is registered to. IT can add, edit or remove it. Whatever
it holds is looked up in HR's directory.

## Design

### Detected email

- Comes from the Office licence only, not from mailboxes or signed-in accounts.
- Machines already in the list show it at once, read from the licence stored with
  their last scan. The column itself is written at the next save or changed import.
- An email IT typed is kept against later scans, unless a scan also brings a
  different owner.
- A removed email stays removed until Office is licensed to a different address.
  The machine page offers "Use Office's email" to bring it back.
- A new owner, the IT Stash and Retire clear it, because the licence may still be
  the last person's. Repair and Transfer keep it. A hand-out at the till or from
  the asset register saves the person's own email.
- HR's name for the email is shown with the number, so a mismatch with the owner
  is easy to see.

### Employee no.

| Case | What it shows |
|---|---|
| Found | The number |
| Email not in HR's list | "Not in HR's directory" |
| Listed with no number | "No number in HR" |
| Several rows for the email, with different numbers | "HR has more than one"; HR has to fix it, not editable here |
| Person switched off in HR | The number, marked "Inactive in HR" |
| No email | "No email" |

- **Edit:** changes `EmployeeId` on that person's row, and nothing else on it.
- **Remove:** blanks `EmployeeId`. The person stays in the directory.
- **Add, person listed:** fills in `EmployeeId` on their row.
- **Add, person not listed:** creates a row with name, email and number, marked
  unconfirmed (`Confirmed` = No, `Source` = `auto`) so it lands in HR's review
  list, where HR sets the approver. If the list has no `Source` or `Confirmed`
  column, the portal refuses rather than add an unmarked row.

### The warning

Shown before every write, with Cancel focused:

> **Change this in HR's directory?**
> Name (email): PC 069 → PC 096
> This changes HR's own record, not just the device list. HR's forms use this
> number to match submissions to people, so a wrong one can show someone
> another person's forms.
> [Cancel] [Change in HR's directory]

Remove and "add a new person" have their own wording; the second
says HR still has to review the person.

### Checks before writing

- The row is read again first. If the number changed since the page loaded, the
  save is refused and the current number is shown.
- A number that already belongs to somebody else is refused, naming them. Numbers
  compare ignoring spaces and capitals (`PC 069` = `pc069`).
- Emails match ignoring capitals and outer spaces.
- Column names are looked up on the list, as `pmw-hrform` does, because they may
  differ from the expected spelling.

### Where it appears

- **Machine page:** employee no. and email beside the owner, with the controls.
- **List:** "Employee no." and "Detected email" columns, in Essentials right after Owner.
- **Filter:** has a number, not in HR, no number, no email.
- **Search and Find a machine** find a machine by either; a number is found with or
  without its spaces and capitals. **Exports** include both.

### When something fails

- If HR's list cannot be opened, the device list still loads and a note says HR's
  directory could not be read. It never says "Not in HR's directory" then.
- Somebody who can read but not edit HR's list sees the numbers, and a save says
  HR has to give them edit rights.
- A failed save keeps what was typed and says why.

## Permissions

Reads and writes use the signed-in person's own SharePoint rights. Whether IT
accounts can read or edit `Approval Directory` is **untested**. Reading is checked
first; no test change is made to HR's live list without the user's OK.

## Left to the builder

Module layout, exact wording, and tests for the pure rules: which email counts,
what the number shows, and what each save writes or refuses.
