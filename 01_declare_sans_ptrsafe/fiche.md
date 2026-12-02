# 01 — `Declare` without `PtrSafe`: compile error on 64-bit Office

File: [`01_declare_sans_ptrsafe.accdb`](01_declare_sans_ptrsafe.accdb) — exported code: [`code/`](code/)

## What is inside

A table `Mesures` (empty), a standard module `Chrono` and a startup form `Accueil` whose `Form_Load` calls a function of the module.

## Symptom

As soon as the database opens on **64-bit Office** (the startup form runs the code). On 32-bit Office, it opens without error.

> Compile error: The code in this project must be updated for use on 64-bit systems. Please review and update Declare statements and then mark them with the PtrSafe attribute.

*English Access (text from our page on this error; not re-captured for this database)*

## Cause

`Private Declare Function GetTickCount Lib "kernel32" () As Long` was written for 32-bit Office. VBA 7 in 64-bit Office refuses any `Declare` that is not marked `PtrSafe`, and the whole module stops compiling.

## Fix

Add `PtrSafe`; use `LongPtr` for handles and pointers (not needed here: `GetTickCount` returns a `Long`). If the database must still run on very old Office (2007 and earlier), wrap both versions in `#If VBA7 Then … #Else … #End If`.

```vba
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
```

## What our tool reports

Our diagnostic tool, [Auscult](https://auscult.nbit-tech.fr/en/?utm_source=github&utm_medium=bibliotheque), on 64-bit Microsoft 365 (1 December 2026; report read in French, quotes translated): found, with the program's default options: one failure, *“Application startup — fails on 64-bit Office: the code does not compile (32-bit API declarations, to be marked PtrSafe) … module `Chrono`, compiled when the database opens”*, plus the finding “code written for 32-bit Office” (module `Chrono`, line 10, `GetTickCount`). Rating **E**.

## Learn more

- [Our page on this error](https://auscult.nbit-tech.fr/en/access-ptrsafe-64-bit-compile-error.html?utm_source=github&utm_medium=bibliotheque)

See [verification.md](../verification.md) for what our diagnostic engine reported on this database.
