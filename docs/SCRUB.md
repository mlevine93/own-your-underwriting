# Scrub a file before you share it

Want to send us (or anyone) a rent roll or T-12 that the tool got wrong? Scrub it first. The scrubbed copy
keeps every number, date, unit, floorplan, status and line name, and loses the people.

```bash
oyu-scrub rent-roll.xlsx t12.xlsx --property "Maple Court" --property "123 Main St"
```

Or on the web page (self-host and the Windows app): "Scrub a file before you share it". The hosted version
doesn't offer it, on purpose: the real file shouldn't leave your computer.

## What comes out

- Columns headed like a person: resident, tenant, name, lessee, occupant, applicant, guarantor, contact,
  email, phone, resident or lease ID, vehicle, SSN, date of birth, address, notes, comments.
  Each value becomes a stand-in: `Resident 001`, `resident001@example.com`, `555-0101`, `ID-00001`.
  The same person gets the same stand-in in every file of one run, so roommates and charge rows still line up.
  Status words in a name column (`VACANT`, `MODEL`, `DOWN UNIT`) stay, because the parser reads them.
- Anywhere else: email addresses, phone numbers and SSN-shaped numbers.
- The property name from the title rows, plus anything you pass with `--property`, becomes `Sample Property`.
- File properties (author, company), cell comments, links and page headers and footers.

## The numbers check

After scrubbing, the tool reads the scrubbed copy and compares every number it computes (units, occupancy,
rents, loss-to-lease, income, expenses, NOI ...) with the original. If anything moved, it says
"NUMBERS CHECK FAILED" and exits with an error: don't share that file, tell us instead.

## What it can't promise

No rule catches every name. A vendor named in a T-12 line ("Repairs - Joe Smith Plumbing"), a name typed into
the unit column, or an owner's name in a cover sheet will get through unless you add it with `--property`.
The tool lists the text columns it left alone. **Open the scrubbed file and look before you send it.**

PDFs aren't scrubbed: export the report to Excel or CSV from the property-management system instead.
