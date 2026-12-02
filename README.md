# Access databases that break

*[Version française](README.fr.md)*

Small Microsoft Access databases (.accdb), **built from scratch**, each reproducing one real-world failure that
Access applications meet when they move to a new PC, a new Office or 64-bit Office. Each one comes with a short
sheet: the exact Access message, the cause, the fix.

They are meant as a **shared test set**: for trainers, consultants, people who inherit an Access application, and
authors of VBA tools (linters, exporters, diagnostic tools). Try any diagnostic tool on them, including ours,
[Auscult](https://auscult.nbit-tech.fr/en/?utm_source=github&utm_medium=bibliotheque), and see what it finds. Each sheet says what ours reports, with its limits: it reports database 03 as a missing file to
provide rather than a failure.

## The databases

| # | Failure | When it shows | Sheet |
|---|---------|---------------|-------|
| 01 | `Declare` without `PtrSafe` | compile error on 64-bit Office, at startup | [01_declare_sans_ptrsafe](01_declare_sans_ptrsafe/fiche.md) |
| 02 | MISSING VBA reference (deleted library) | “Can't find project or library” on `Trim`, at startup | [02_reference_manquante](02_reference_manquante/fiche.md) |
| 03 | Linked table to a missing back-end | error 3044 at startup | [03_table_liee_introuvable](03_table_liee_introuvable/fiche.md) |

Object names are in French (the databases were built in France); the sheets exist in English and French.
[verification.md](verification.md) records, for each database, the expected failure and what our own diagnostic
engine reported, including where it does **not** report it.

## Opening them safely

These files contain VBA code and macros, and they are meant to fail. You can read all the code without opening them:
each folder has a `code/` subfolder with the modules, forms and macros exported as text.

- The code does nothing outside Access: **no network access, no file written, read or deleted, no shell command**.
  The only Windows call is `GetTickCount` (database 01). Check it in `code/`.
- Open them from a folder that is **not** a Trusted Location. Access then opens them with code disabled and shows the
  security bar; enable content only when you want to see the failure.
- Hold **Shift** while opening to skip the startup form and the AutoExec macro.
- Databases 02 and 03 point to `Q:\…`, a drive letter used only while they were built. Do not map a `Q:` drive
  with real data to “fix” them.
- All tables are empty or hold a few fictitious rows. No object, name or code comes from a third-party application.

## Contributing

Ideas of real failures to reproduce are welcome as issues. Please describe the symptom; do not attach a real
database or real data.

## License

[MIT](LICENSE) — © 2026 NBIT. Microsoft, Access, Office and Windows are trademarks of the Microsoft group of
companies; this project is not affiliated with Microsoft.
