# 03 — Table liée vers un fichier introuvable : erreur 3044 au démarrage

Fichier : [`03_table_liee_introuvable.accdb`](03_table_liee_introuvable.accdb) — code exporté : [`code/`](code/)

## Ce qu'elle contient

Une table `Clients` liée à `Q:\Gestion\Donnees_communes.accdb` (une base dorsale qui existait pendant la construction, sur une lettre de lecteur de passage, puis supprimée) et un écran de démarrage `Liste_clients` qui l'affiche. Aucun code VBA.

## Symptôme

À l'ouverture, sur tout poste qui n'a pas de lecteur `Q:` contenant ce fichier.

> « Q:\Gestion\Donnees_communes.accdb » n’est pas un chemin d’accès valide. Assurez-vous que le nom du chemin d’accès est correct et qu’une connexion est établie avec le serveur sur lequel réside le fichier.

*relevé dans Access pour Microsoft 365 64 bits en français par notre moteur, à l'ouverture de l'écran de démarrage*

## Cause

Une table liée garde le chemin complet de sa base dorsale. Une lettre de lecteur changée, un serveur remplacé ou une copie sur un autre poste suffisent à la rompre.

## Correction

Données externes › Gestionnaire de tables liées : relier `Clients` à la vraie base dorsale. En code, poser `TableDef.Connect` puis appeler `RefreshLink`. Préférer un chemin UNC (`\\serveur\partage\…`) à une lettre de lecteur.

## Ce que dit notre outil

Notre outil de diagnostic, [Auscult](https://auscult.nbit-tech.fr/fr/?utm_source=github&utm_medium=bibliotheque), sous Microsoft 365 64 bits (1er décembre 2026) : trouvée, avec les options par défaut, **mais pas comptée comme panne** : `Donnees_communes.accdb` est demandé comme *fichier à fournir*, avec le message 3044 exact ; l'écran de démarrage et la table `Clients` sont mis « en attente ». L'outil suppose que la base dorsale existe sur le réseau de l'utilisateur et la demande : cette base n'a **pas de note**.

## Pour aller plus loin

- [Notre page sur cette erreur](https://auscult.nbit-tech.fr/fr/erreur-access-3044.html?utm_source=github&utm_medium=bibliotheque)

Voir [verification.md](../verification.md) pour ce que notre moteur de diagnostic a dit de cette base.
