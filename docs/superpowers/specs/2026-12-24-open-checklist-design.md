# The open asset checklist — design

**Date:** 2026-12-24
**Status:** approved in chat

**Why.** Shared checklist links are for one person each. IT also wants one form
anybody can open from a printed QR code, as often as they like, with no sign-in.

**Approaches.** (1) A secret, replaceable link, as the server log has. (2) The
address `/asset-checklist` itself, open to anyone. (3) Both. The user picked
(2), knowing the address can be guessed and cannot be replaced.

**The visitor.** `/asset-checklist` shows the form and nothing else: no menu, no
sign-in button, no way to another portal page. They pick IN / OUT / INDIVIDUAL
REQUEST, fill in, sign, and get their own signed copy at `/c/<code>`.

**IT.** A browser signed in to the portal gets the portal's own page at the same
address, with **Show form QR**: print the QR page, copy the link, open the form,
pause or resume it. Every other portal address still asks for a sign-in.

**What is stored.** Each submission makes its own row in `Asset Checklist Links`
(created by "Public form") and is signed through the same code as a shared
link, so the record, email, edit, reopen and delete all work as they do today.

**Protection.** The server checks every value, limits new forms per minute, and
refuses all of them while the form is paused. Names are unverified: anybody can
type one.

**Entity and Department.** Neither the visitor nor the server can read HR's
lists, so opening the QR dialog saves a copy in `IT Portal Settings`
(`openChecklist`). Until then the built-in entities and a typed department.
