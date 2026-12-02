# 01 — `Declare` sans `PtrSafe` : erreur de compilation sous Office 64 bits

Fichier : [`01_declare_sans_ptrsafe.accdb`](01_declare_sans_ptrsafe.accdb) — code exporté : [`code/`](code/)

## Ce qu'elle contient

Une table `Mesures` (vide), un module standard `Chrono` et un écran de démarrage `Accueil` dont le `Form_Load` appelle une fonction du module.

## Symptôme

Dès l'ouverture de la base sous **Office 64 bits** (l'écran de démarrage exécute le code). Sous Office 32 bits, elle s'ouvre sans erreur.

> Erreur de compilation: Le code contenu dans ce projet doit être mis à jour pour pouvoir être utilisé sur les systèmes 64 bits. Vérifiez et mettez à jour les instructions Declare, puis marquez-les avec l'attribut PtrSafe.

*relevé dans Access pour Microsoft 365 64 bits en français, à l'ouverture de la base (boîte de l'éditeur VBA)*

## Cause

`Private Declare Function GetTickCount Lib "kernel32" () As Long` a été écrite pour Office 32 bits. VBA 7 sous Office 64 bits refuse toute instruction `Declare` non marquée `PtrSafe`, et le module entier ne compile plus.

## Correction

Ajouter `PtrSafe` ; employer `LongPtr` pour les poignées et pointeurs (inutile ici : `GetTickCount` renvoie un `Long`). Si la base doit encore tourner sur un très vieil Office (2007 et avant), encadrer les deux versions par `#If VBA7 Then … #Else … #End If`.

```vba
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
```

## Ce que dit notre outil

Notre outil de diagnostic, [Auscult](https://auscult.nbit-tech.fr/fr/?utm_source=github&utm_medium=bibliotheque), sous Microsoft 365 64 bits (1er décembre 2026) : trouvée, avec les options par défaut du programme : une panne, *« Démarrage de l'application — échoue sur Office 64 bits : le code ne compile pas (déclarations d'API 32 bits, à marquer PtrSafe) … module « Chrono », compilé à l'ouverture de la base »*, et le constat « Le code est écrit pour un Office 32 bits » (module `Chrono`, ligne 10, `GetTickCount`). Note **E**.

## Pour aller plus loin

- [Notre page sur cette erreur](https://auscult.nbit-tech.fr/fr/erreur-access-ptrsafe-64-bits.html?utm_source=github&utm_medium=bibliotheque)

Voir [verification.md](../verification.md) pour ce que notre moteur de diagnostic a dit de cette base.
