# Bases Access qui cassent

*[English version](README.md)*

De petites bases Microsoft Access (.accdb), **construites de zéro**, qui reproduisent chacune une panne réelle que
rencontrent les applications Access en changeant de poste, d'Office ou en passant à Office 64 bits. Chacune a sa
fiche : le message exact d'Access, la cause, la correction.

C'est un **jeu de test commun** : pour les formateurs, les consultants, ceux qui héritent d'une application Access, et
les auteurs d'outils VBA (analyseurs, exports, outils de diagnostic). Testez n'importe quel outil de diagnostic
dessus, y compris le nôtre, [Auscult](https://auscult.nbit-tech.fr/fr/?utm_source=github&utm_medium=bibliotheque), et regardez ce qu'il trouve. Chaque fiche dit ce que trouve le nôtre, avec ses limites : il signale la base 03 comme un fichier à
fournir plutôt qu'une panne.

## Les bases

| # | Panne | Quand elle se voit | Fiche |
|---|-------|--------------------|-------|
| 01 | `Declare` sans `PtrSafe` | erreur de compilation sous Office 64 bits, au démarrage | [01_declare_sans_ptrsafe](01_declare_sans_ptrsafe/fiche.fr.md) |
| 02 | Référence VBA MANQUANT (bibliothèque effacée) | « Projet ou bibliothèque introuvable » sur `Trim`, au démarrage | [02_reference_manquante](02_reference_manquante/fiche.fr.md) |
| 03 | Table liée vers une base dorsale absente | erreur 3044 au démarrage | [03_table_liee_introuvable](03_table_liee_introuvable/fiche.fr.md) |

[verification.md](verification.md) donne, pour chaque base, la panne attendue et ce qu'a dit notre propre moteur de
diagnostic, y compris quand il **ne** la signale **pas**.

## Les ouvrir sans risque

Ces fichiers contiennent du code VBA et des macros, et ils sont faits pour échouer. Tout le code se lit sans les
ouvrir : chaque dossier a un sous-dossier `code/` avec les modules, écrans et macros exportés en texte.

- Le code ne fait rien hors d'Access : **aucun accès réseau, aucun fichier écrit, lu ou supprimé, aucune commande
  système**. Le seul appel à Windows est `GetTickCount` (base 01). Vérifiez-le dans `code/`.
- Ouvrez-les depuis un dossier qui n'est **pas** un emplacement approuvé : Access les ouvre alors avec le code
  désactivé et affiche la barre de sécurité ; n'activez le contenu que pour voir la panne.
- Maintenez **Maj** à l'ouverture pour ne lancer ni l'écran de démarrage ni la macro AutoExec.
- Les bases 02 et 03 visent `Q:\…`, une lettre de lecteur utilisée seulement pendant leur construction. Ne
  connectez pas un lecteur `Q:` contenant de vraies données pour les « réparer ».
- Les tables sont vides ou contiennent quelques lignes fictives. Aucun objet, nom ni code ne vient d'une application
  tierce.

## Contribuer

Les idées de pannes réelles à reproduire sont bienvenues en « issues ». Décrivez le symptôme ; ne joignez ni base
réelle ni données réelles.

## Licence

[MIT](LICENSE) — © 2026 NBIT. Microsoft, Access, Office et Windows sont des marques du groupe Microsoft ; ce projet
n'est pas affilié à Microsoft.
