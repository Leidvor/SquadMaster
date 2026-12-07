' File: Utils/FaceAssets.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System
Imports System.IO
Imports System.Linq

''' <summary>
''' Emplacement des portraits de personnages.
''' Les portraits sont des œuvres d'Ankama : ils ne sont ni versionnés ni distribués avec SquadMaster.
''' Chaque utilisateur peut les récupérer sur sa propre machine (tools/Sync-FaceAssets.ps1),
''' dans %LOCALAPPDATA%\SquadMaster\faces. Sans portraits, l'interface affiche des emplacements vides.
''' </summary>
Public Module FaceAssets

    ''' <summary> Dossier utilisateur (prioritaire) : %LOCALAPPDATA%\SquadMaster\faces. </summary>
    Public ReadOnly UserFacesDirectory As String =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SquadMaster", "faces")

    ''' <summary> Dossier local de développement, à côté de l'exécutable (jamais publié). </summary>
    Public ReadOnly LocalFacesDirectory As String =
        Path.Combine(AppContext.BaseDirectory, "Assets", "faces")

    ''' <summary> Premier dossier contenant au moins un PNG, sinon Nothing. </summary>
    Public Function GetFacesDirectory() As String
        For Each dir In {UserFacesDirectory, LocalFacesDirectory}
            Try
                If Directory.Exists(dir) AndAlso Directory.EnumerateFiles(dir, "*.png", SearchOption.TopDirectoryOnly).Any() Then
                    Return dir
                End If
            Catch ex As Exception
                ' Dossier illisible : on passe au suivant.
            End Try
        Next
        Return Nothing
    End Function

    ''' <summary> Chemin complet d'un portrait s'il existe localement, sinon Nothing (aucune image affichée). </summary>
    Public Function ResolveFacePath(fileName As String) As String
        If String.IsNullOrWhiteSpace(fileName) Then Return Nothing
        For Each dir In {UserFacesDirectory, LocalFacesDirectory}
            Dim candidate = Path.Combine(dir, fileName)
            If File.Exists(candidate) Then Return candidate
        Next
        Return Nothing
    End Function

End Module
