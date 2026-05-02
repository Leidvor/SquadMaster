# SquadMaster

Application Windows (.NET 8, WPF + WinForms) pour coordonner des fenêtres Dofus et des raccourcis d’équipe.

## Prérequis

- [SDK .NET 8](https://dotnet.microsoft.com/download/dotnet/8.0) (workload Windows / WPF).
- Windows 10 ou ultérieur.

## Compiler

À la racine du dépôt (là où se trouve `SquadMaster.sln`) :

```powershell
dotnet build SquadMaster.sln -c Release
```

L’exécutable est produit sous `SquadMaster\bin\Release\net8.0-windows\`.

## Arborescence utile

| Dossier | Rôle |
|--------|------|
| `SquadMaster/App/` | Point d’entrée (`Program`, bootstrap). |
| `SquadMaster/Application/` | Orchestration (hotkeys, fenêtres, envoi, support). |
| `SquadMaster/Core/` | Modèles / état métier. |
| `SquadMaster/Infrastructure/` | Persistance INI, interop Win32. |
| `SquadMaster/Presentation/` | UI WPF (`Wpf/`) et WinForms (`WinForms/`). |
| `SquadMaster/Assets/` | Ressources : `Brand/` (icônes, Discord), `faces/` (portraits). |
| `SquadMaster/tools/` | Scripts de maintenance (ex. synchronisation des visages). |
| `SquadMaster/Docs/` | Architecture et checklists de non-régression. |
| `SquadMaster/My Project/` | Métadonnées assembly VB, paramètres, `Application.myapp`. |

## Documentation

- [Architecture](SquadMaster/Docs/Architecture.md) — vue d’ensemble des couches et conventions.
- [Matrice de non-régression](SquadMaster/Docs/NonRegressionMatrix.md) — scénarios à valider après refactor.

## Script visages

Depuis la racine du dépôt, après `cd SquadMaster` :

```powershell
.\tools\Sync-FaceAssets.ps1
```

Télécharge les PNG manquants dans `Assets\faces\` (voir en-tête du script pour les détails).
