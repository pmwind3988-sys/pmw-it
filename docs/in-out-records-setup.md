# In / Out records: one-time setup

The **In / Out records** tab of "Who has what" copies the IN, OUT and Request
records of the "IT Inventory" Power App. Reading the Power App needs one
permission in Azure. Until it is there, the tab still lists the checklists signed
in the portal, and **Refresh from Power App** answers "The portal is not allowed to
read the Power App yet".

## 1. Add the permission (an Azure administrator)

Azure portal → **Microsoft Entra ID → App registrations** → the **portal's own**
app, the one people sign in with (its Application ID is `VITE_CLIENT_ID` in Vercel).
Not "PMW IT Portal — server", which the shared checklist links use.

1. **API permissions → Add a permission → Dynamics CRM** (it may be listed as
   *Dataverse*). If it is not on the first tab, search for it under **APIs my
   organization uses**.
2. **Delegated permissions → `user_impersonation`** → **Add permissions**.
3. **Grant admin consent**. The status column must turn green.

This lets the portal read the Power App *as the person pressing Refresh*. It gives
nobody any access they did not already have.

## 2. Decide who may press Refresh

The person needs two things:

- **To read the Power App's table.** The app lives in one person's own environment,
  where today only administrator-type roles can read it (System Administrator,
  System Customizer and similar). For anyone else, the environment's owner adds a
  security role with **Read, at organization level**, on the table *IT Asset In
  Outs*. At a lower level the person sees only some records, and the portal then
  refuses to mark the others as removed.
- **To edit the IT helpdesk site.** The first refresh also creates a list there,
  so whoever runs it first needs to be able to create lists.

Everybody else only needs to be able to open the IT helpdesk site to see the records.

## 3. First run

Press **Refresh from Power App**. Expect 111 records or more to be added, with
their signatures. Press it again: it should add none.

## Where things are kept

- Records: the list `IT In Out Records` on the IT helpdesk site.
- Signatures: the existing `Signatures` library, files starting `powerapp-`.
- When it last ran: `inOutRecordsRefresh` in `IT Portal Settings`.

The Power App itself is only ever read.

## If the Power App moves

Its address is `DATAVERSE_URL` in `src/features/assets/records/dataverse.js`. The
record ids must come across with it, or the next refresh copies everything again.
