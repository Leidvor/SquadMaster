# Architecture rapide

## Vue d’ensemble

- **`App/`** : point d’entrée (`Program`) et bootstrap du cycle de vie.
- **`Application/`** : orchestration fonctionnelle (coordonnateur d’équipe, hotkeys, envoi vers le jeu, fenêtres, package de support).
- **`Core/`** : modèles et état métier (`Account`, `AppState`, etc.).
- **`Infrastructure/`** : persistance (`Ini`), appels natifs Windows (`Interop`).
- **`Presentation/Wpf/`** : fenêtres et dialogues WPF (XAML + code-behind en fichiers partiels).
- **`Presentation/WinForms/`** : surfaces WinForms réutilisées ou héritées du flux existant.
- **`Utils/`** : utilitaires transverses (texte des hotkeys, helpers).
- **`Assets/Brand/`** : marque (icône app, image fenêtre, Discord) — référencées dans le `.vbproj` et en `pack://` dans le XAML.
- **Portraits de classes** : œuvres d’Ankama, **non versionnées et non distribuées**. Facultatifs, ils sont lus dans `%LOCALAPPDATA%\SquadMaster\faces` (ou `Assets/faces/` en développement local, ignoré par Git) via `Utils/FaceAssets.vb`. Sans eux, l’UI affiche des emplacements vides.
- **`tools/`** : scripts PowerShell hors runtime (ex. `Sync-FaceAssets.ps1`).
- **`My Project/`** : assembly info, ressources .resx vides/minimales, `Application.myapp` (projet VB classique conservé pour compatibilité outillage).

## MainWindow (fichiers partiels)

Les comportements sont découpés par thème dans `Presentation/Wpf/` : persistance, shell, cycle de vie, état, notifications, zone de notification, raccourcis Dofus, assignation de hotkeys, grille et modèles, workflow d’équipe, etc. Le fichier `MainWindow.xaml.vb` reste le point d’ancrage ; les handlers XAML restent privés et proches de leur contexte.

## Conventions

- Un fichier partiel par zone fonctionnelle lorsque le fichier principal dépasse une responsabilité claire.
- Le métier reste dans **`Core/`** et **`Application/`**, pas dans les vues (sauf petits adaptateurs locaux à l’écran).
- Les ressources utilisées en XAML sont déclarées explicitement dans **`SquadMaster.vbproj`** (`Resource` / `Content` selon le cas).
