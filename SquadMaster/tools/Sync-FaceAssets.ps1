#Requires -Version 5.1
<#
  Télécharge les portraits de personnages sur CETTE machine, pour un usage personnel.
  Ces images sont des œuvres d'Ankama : elles ne sont ni versionnées ni distribuées avec SquadMaster.

  Destination par défaut : %LOCALAPPDATA%\SquadMaster\faces (lu par l'application, voir Utils/FaceAssets.vb).
  Noms : {Classe}_H_{n}.png / {Classe}_F_{n}.png, racine uniquement — cohérent avec FacePicker.

  Exemple : .\tools\Sync-FaceAssets.ps1
            .\tools\Sync-FaceAssets.ps1 -Destination D:\Portraits
#>
param(
    [string]$Destination = (Join-Path (Join-Path $env:LOCALAPPDATA 'SquadMaster') 'faces')
)
$ErrorActionPreference = 'Stop'
$facesDir = $Destination
$baseUrl = 'https://static.souff.fr/Picto/UI/cosmetics/2x'
New-Item -ItemType Directory -Force -Path $facesDir | Out-Null

# breedId -> nom affichage (même logique que la grille HTML).
# Accents via [char] pour rester fiable sans BOM UTF-8 sous Windows PowerShell 5.1.
$breeds = @(
    @{ Id = 1;  Name = "F$([char]0x00E9)ca" }
    @{ Id = 2;  Name = "Osamodas" }
    @{ Id = 3;  Name = "Enutrof" }
    @{ Id = 4;  Name = "Sram" }
    @{ Id = 5;  Name = "X$([char]0x00E9)lor" }
    @{ Id = 6;  Name = "Ecaflip" }
    @{ Id = 7;  Name = "Eniripsa" }
    @{ Id = 8;  Name = "Iop" }
    @{ Id = 9;  Name = "Cr$([char]0x00E2)" }
    @{ Id = 10; Name = "Sadida" }
    @{ Id = 11; Name = "Sacrieur" }
    @{ Id = 12; Name = "Pandawa" }
    @{ Id = 13; Name = "Roublard" }
    @{ Id = 14; Name = "Zobal" }
    @{ Id = 15; Name = "Steamer" }
    @{ Id = 16; Name = "Eliotrope" }
    @{ Id = 17; Name = "Huppermage" }
    @{ Id = 18; Name = "Ouginak" }
    @{ Id = 20; Name = "Forgelance" }
)

function Test-RemoteOk([string]$Url) {
    $code = & curl.exe -s -o NUL -w '%{http_code}' --connect-timeout 2 --max-time 10 $Url 2>$null
    return ($code -eq '200')
}

$downloaded = 0
$skippedExisting = 0
$skippedRemote = 0

foreach ($b in $breeds) {
    $pairs = @(
        @{ Head = ($b.Id * 10);     Sex = 'H' }
        @{ Head = ($b.Id * 10 + 1); Sex = 'F' }
    )
    foreach ($p in $pairs) {
        $headId = $p.Head
        $sex = $p.Sex
        # 1..40 : trous + variantes tardives (ex. 121_16) sans arrêt prématuré
        for ($face = 1; $face -le 40; $face++) {
            $fileName = '{0}_{1}_{2}.png' -f $b.Name, $sex, $face
            $dest = Join-Path $facesDir $fileName
            $url = '{0}/{1}_{2}.png' -f $baseUrl, $headId, $face

            if (Test-Path -LiteralPath $dest) {
                $skippedExisting++
                continue
            }

            if (-not (Test-RemoteOk $url)) {
                $skippedRemote++
                continue
            }

            & curl.exe -s -L $url -o $dest --connect-timeout 3 --max-time 30
            if (-not (Test-Path -LiteralPath $dest) -or ((Get-Item $dest).Length -lt 100)) {
                Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
                continue
            }
            Write-Host "OK $fileName  <=  ${headId}_${face}.png"
            $downloaded++
        }
    }
}

Write-Host "Terminé. Téléchargés: $downloaded  Déjà présents (skip): $skippedExisting  Remote 404 (skip): $skippedRemote"
Write-Host "Dossier: $facesDir"
