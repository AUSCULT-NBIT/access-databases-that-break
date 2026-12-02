# 02 — Référence MANQUANT : `Trim`, `Left`, `Format` ne compilent plus

Fichier : [`02_reference_manquante.accdb`](02_reference_manquante.accdb) — code exporté : [`code/`](code/)

## Ce qu'elle contient

Une table `Contacts` (une ligne fictive), un module `Mise_en_forme` qui n'emploie que des fonctions VBA intégrées, un écran de démarrage `Fiche_contact`, et une référence vers une base bibliothèque `Q:\Bibliotheques\OutilsCommuns.accdb`, effacée après la pose de la référence.

## Symptôme

À l'ouverture, sur n'importe quel poste (la bibliothèque est absente partout). L'éditeur surligne ensuite une fonction intégrée (ici `Trim`, la première rencontrée) qui n'y est pour rien.

> Votre base de données ou projet Microsoft Access contient une référence incomplète ou rompue au fichier « OutilsCommuns.accdb » […] / Erreur de compilation: Projet ou bibliothèque introuvable

*relevé dans Access pour Microsoft 365 64 bits en français par notre moteur, à l'ouverture de l'écran de démarrage (première boîte abrégée : notre moteur masque une partie des valeurs citées)*

## Cause

Quand une référence du projet VBA est MANQUANTE, VBA ne résout plus aucun nom non qualifié, y compris `Trim`, `Left`, `Format` ou `Date`. Outils › Références affiche « MANQUANT : OutilsCommuns ».

## Correction

Dans l'éditeur VBA, Outils › Références : décocher la ligne MANQUANT si rien ne s'en sert (le cas ici), ou désigner la bibliothèque à son nouvel emplacement. Puis Débogage › Compiler. Qualifier les appels (`VBA.Trim`) ne fait que masquer le symptôme.

## Ce que dit notre outil

Notre outil de diagnostic, [Auscult](https://auscult.nbit-tech.fr/fr/?utm_source=github&utm_medium=bibliotheque), sous Microsoft 365 64 bits (1er décembre 2026) : trouvée, avec les options par défaut : le constat « 1 bibliothèque dont l'application a besoin est introuvable » (`OutilsCommuns.accdb`), gravité élevée, et l'écran de démarrage mis « en attente » avec le message exact d'Access. **Pas de note** : sans la bibliothèque, rien d'autre ne peut être jugé.

## Pour aller plus loin

- [Notre page sur cette erreur](https://auscult.nbit-tech.fr/fr/erreur-projet-ou-bibliotheque-introuvable.html?utm_source=github&utm_medium=bibliotheque)

Voir [verification.md](../verification.md) pour ce que notre moteur de diagnostic a dit de cette base.
