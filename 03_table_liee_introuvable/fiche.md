# 03 — Linked table to a missing file: error 3044 at startup

File: [`03_table_liee_introuvable.accdb`](03_table_liee_introuvable.accdb) — exported code: [`code/`](code/)

## What is inside

A table `Clients` linked to `Q:\Gestion\Donnees_communes.accdb` (a back-end that existed while the database was built, on a temporary drive letter, then removed) and a startup form `Liste_clients` bound to it. No VBA code.

## Symptom

On opening, on any PC that has no `Q:` drive holding that file.

> 'Q:\Gestion\Donnees_communes.accdb' is not a valid path. Make sure that the path name is spelled correctly and that you are connected to the server on which the file resides.

*English Access (text from our page on this error; not re-captured for this database)*

## Cause

A linked table stores the full path of its back-end. A changed drive letter, a replaced server or a copy to another PC is enough to break it.

## Fix

External Data › Linked Table Manager: relink `Clients` to the real back-end. In code, set `TableDef.Connect` then call `RefreshLink`. Prefer a UNC path (`\\server\share\…`) to a drive letter.

## What our tool reports

Our diagnostic tool, [Auscult](https://auscult.nbit-tech.fr/en/?utm_source=github&utm_medium=bibliotheque), on 64-bit Microsoft 365 (1 December 2026; report read in French, quotes translated): found, with the default options, **but not counted as a failure**: `Donnees_communes.accdb` is listed as a *file to provide*, with the exact 3044 message; the startup form and the table `Clients` are set aside “pending”. The tool assumes the back-end exists on the user's network and asks for it, so this database gets **no rating**.

## Learn more

- [Our page on this error](https://auscult.nbit-tech.fr/en/access-error-3044.html?utm_source=github&utm_medium=bibliotheque)

See [verification.md](../verification.md) for what our diagnostic engine reported on this database.
