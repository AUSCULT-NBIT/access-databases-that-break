# 02 — MISSING reference: `Trim`, `Left`, `Format` stop compiling

File: [`02_reference_manquante.accdb`](02_reference_manquante.accdb) — exported code: [`code/`](code/)

## What is inside

A table `Contacts` (one fictitious row), a module `Mise_en_forme` that only uses built-in VBA functions, a startup form `Fiche_contact`, and a reference to a library database `Q:\Bibliotheques\OutilsCommuns.accdb` that was deleted after the reference was set.

## Symptom

On opening, on any PC (the library is absent everywhere). A first box reports a missing or broken reference to `OutilsCommuns.accdb`, then the compile error. The editor then highlights a built-in function (here `Trim` is the first one met) that is not at fault.

> Compile error: Can't find project or library

*English Access (text from our page on this error; not re-captured for this database)*

## Cause

When one reference of the VBA project is MISSING, VBA can no longer resolve any unqualified name, including `Trim`, `Left`, `Format` or `Date`. Tools › References shows “MISSING: OutilsCommuns”.

## Fix

In the VBA editor, Tools › References: untick the MISSING line if nothing uses it (the case here), or browse to the library at its new location. Then Debug › Compile. Qualifying calls (`VBA.Trim`) only hides the symptom.

## What our tool reports

Our diagnostic tool, [Auscult](https://auscult.nbit-tech.fr/en/?utm_source=github&utm_medium=bibliotheque), on 64-bit Microsoft 365 (1 December 2026; report read in French, quotes translated): found, with the default options: the finding “1 library the application needs cannot be found” (`OutilsCommuns.accdb`), high severity, and the startup form set aside “pending” with Access's exact message. **No rating**: with the library missing, nothing else can be judged.

## Learn more

- [Our page on this error](https://auscult.nbit-tech.fr/en/cant-find-project-or-library.html?utm_source=github&utm_medium=bibliotheque)

See [verification.md](../verification.md) for what our diagnostic engine reported on this database.
