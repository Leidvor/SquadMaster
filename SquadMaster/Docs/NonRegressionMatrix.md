# Matrice de Non-Regression

Cette checklist couvre les fonctionnalites critiques a valider apres chaque lot de refactor.

## 1) Detection et synchronisation des fenetres

- `Rafraichir` detecte les fenetres Dofus visibles.
- Le nom de personnage est bien extrait depuis le titre.
- Les comptes existants conservent initiative/hotkey/active/selected.
- Le tri est correct: MAIN en tete, puis initiative desc, puis nom.

## 2) Invitations

- Sans MAIN: message "Aucun MAIN defini.".
- Sans cible selectionnee: message "Aucun personnage selectionne.".
- Avec MAIN + cibles: envoi de `/invite <nom>` pour chaque cible active selectionnee.
- `Re-inviter derniere selection` reapplique la selection precedente et relance les invites.

## 3) Auto-follow

- Sans MAIN: message "Aucun MAIN defini.".
- Avec MAIN: envoi de la touche auto-follow sur tous les comptes actifs hors MAIN.
- Le focus revient sur le MAIN a la fin.

## 4) Hotkeys

- Hotkeys generaux: open, refresh, reinvite, autofollow, prev, next.
- Hotkeys par personnage: activation de la fenetre cible quand UI cachee.
- Detection des conflits de raccourcis (message d'avertissement).
- Capture hotkey: combinaisons classiques + F13-F24.

## 5) Persistance INI

- Compatibilite `config.ini` existant sans migration manuelle.
- Sections attendues: `GLOBAL`, `HKGEN`, `SPEED`, `WINDOW`, `ACC_<name>`.
- Sauvegarde/lecture des comptes: initiative, hotkey, active, selected.
- Sauvegarde/lecture de la fenetre: bounds + etat maximise.

## 6) Logs et support

- Ecriture log dans `%AppData%\SquadMaster\logs`.
- Ouverture dossier logs via bouton.
- Creation paquet support: dossier horodate + zip.
- Le paquet contient `config.ini`, `logs`, `README.txt`.

## 7) Mode fenetre

- `Fermer` propose: cacher pour hotkeys, quitter, annuler.
- En mode cache, les hotkeys restent actives.
- `Ouvrir la fenetre` via hotkey restaure et active l'UI.
