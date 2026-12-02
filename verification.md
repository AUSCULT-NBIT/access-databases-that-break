# Verification — expected vs. reported

*Français plus bas.*

Each database was analysed by our diagnostic engine ([Auscult](https://auscult.nbit-tech.fr/en/?utm_source=github&utm_medium=bibliotheque)),
the way the program does it on a PC: collection in Access (forms opened and buttons pressed on a copy, in the
background), then the full diagnostic rules. PC: Microsoft 365 **64-bit**, Access in French, 1 December 2026.
Collection with the engine at source revision `e0c3d50`; diagnostic re-computed on those same collections with the
engine at revision `187a48c` (the collection code did not change between the two; not a signed release). Options:
the program's defaults.

We publish what the engine reports, including its limits. Quotes are translated from the French report.

| # | Expected failure | Reported by the engine | Rating | Found? |
|---|------------------|------------------------|--------|--------|
| 01 | Compile error “must be updated for use on 64-bit systems” at startup on 64-bit Office | Failure *“Application startup — fails on 64-bit Office: the code does not compile (32-bit API declarations, to be marked PtrSafe) … module `Chrono`, compiled when the database opens”*; finding *“code written for 32-bit Office: it does not start on 64-bit Office”*, high severity, certain, module `Chrono`, line 10, `GetTickCount`. | **E** | **Yes** |
| 02 | MISSING reference, “Can't find project or library” | Finding *“1 library the application needs cannot be found”* (`OutilsCommuns.accdb`), high severity, certain. The startup form is set aside “pending”, with the exact Access message (“Projet ou bibliothèque introuvable”). | none (nothing could be judged) | **Yes** |
| 03 | Error 3044 at startup (missing back-end) | Startup form and table `Clients` set aside “pending”, with the exact 3044 message; `Donnees_communes.accdb` listed as a **file to provide**. | none | **Yes**, as a missing file to supply, **not counted as a failure** |

Summary: the cause is reported in all 3 databases. Counted as a failure in 01;
02 and 03 get no rating, because a missing library or back-end file prevents judging the rest.

---

# Vérification — attendu contre obtenu

Chaque base a été analysée par notre moteur de diagnostic, comme le fait le programme sur le poste : collecte dans
Access (écrans ouverts et boutons actionnés sur une copie, en arrière-plan), puis règles du diagnostic complet.
Poste : Microsoft 365 **64 bits**, Access en français, le 1er décembre 2026. Collecte avec le moteur à la révision
`e0c3d50` des sources ; diagnostic recalculé sur ces mêmes collectes avec le moteur à la révision `187a48c` (le code
de la collecte n'a pas changé entre les deux ; pas un exécutable signé). Options par défaut du programme.

| # | Panne attendue | Ce que dit le moteur | Note | Trouvée ? |
|---|----------------|----------------------|------|-----------|
| 01 | Erreur de compilation « doit être mis à jour pour … 64 bits » au démarrage sous Office 64 bits | Panne « Démarrage de l'application — échoue sur Office 64 bits : le code ne compile pas (déclarations d'API 32 bits, à marquer PtrSafe) … module « Chrono », compilé à l'ouverture de la base » ; constat « Le code est écrit pour un Office 32 bits : il ne démarre pas sur un Office 64 bits », élevée, certain, module `Chrono`, ligne 10, `GetTickCount`. | **E** | **Oui** |
| 02 | Référence MANQUANT, « Projet ou bibliothèque introuvable » | Constat « 1 bibliothèque dont l'application a besoin est introuvable » (`OutilsCommuns.accdb`), élevée, certain. L'écran de démarrage est mis « en attente » avec le message exact d'Access. | aucune (rien de jugeable) | **Oui** |
| 03 | Erreur 3044 au démarrage (base dorsale absente) | Écran de démarrage et table `Clients` « en attente », avec le message 3044 exact ; `Donnees_communes.accdb` demandé comme **fichier à fournir**. | aucune | **Oui**, comme fichier à fournir, **pas comptée comme panne** |

Bilan : la cause est signalée dans les 3 bases. Comptée comme panne dans la 01 ; la 02 et la 03 n'ont pas de note, car une bibliothèque ou une base dorsale absente empêche de juger le
reste.
