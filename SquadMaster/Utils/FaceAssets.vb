' File: Utils/FaceAssets.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq

''' <summary>
''' Emplacement des portraits de personnages.
''' Les portraits sont des visuels © Ankama Games, exclus de la licence GPL (THIRD-PARTY-NOTICES.md).
''' Ordre de recherche : %LOCALAPPDATA%\SquadMaster\faces, puis Assets/faces à côté de l'exécutable.
''' Sans portraits (par exemple s'ils doivent être retirés), l'interface affiche des emplacements vides.
''' </summary>
Public Module FaceAssets

    ''' <summary> Dossier utilisateur (prioritaire) : %LOCALAPPDATA%\SquadMaster\faces. </summary>
    Public ReadOnly UserFacesDirectory As String =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SquadMaster", "faces")

    ''' <summary> Portraits fournis avec l'application, à côté de l'exécutable. </summary>
    Public ReadOnly LocalFacesDirectory As String =
        Path.Combine(AppContext.BaseDirectory, "Assets", "faces")

    ''' <summary> Premier dossier contenant au moins un PNG, sinon Nothing. </summary>
    Public Function GetFacesDirectory() As String
        For Each folder In {UserFacesDirectory, LocalFacesDirectory}
            Try
                If Directory.Exists(folder) AndAlso Directory.EnumerateFiles(folder, "*.png", SearchOption.TopDirectoryOnly).Any() Then
                    Return folder
                End If
            Catch ex As Exception
                ' Dossier illisible : on passe au suivant.
            End Try
        Next
        Return Nothing
    End Function

    ''' <summary>
    ''' Tous les portraits disponibles : ceux du dossier utilisateur et ceux livrés avec l'application, fusionnés par nom de fichier
    ''' (le dossier utilisateur est prioritaire). Permet d'ajouter ou de mettre à jour des portraits sans masquer les autres.
    ''' </summary>
    Public Function EnumerateFaceFiles() As List(Of String)
        Dim byName As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        For Each folder In {LocalFacesDirectory, UserFacesDirectory}
            Try
                If Not Directory.Exists(folder) Then Continue For
                For Each file In Directory.EnumerateFiles(folder, "*.png", SearchOption.TopDirectoryOnly)
                    byName(Path.GetFileName(file)) = file
                Next
            Catch
                ' Dossier illisible : on ignore.
            End Try
        Next
        Return byName.Values.ToList()
    End Function

    ''' <summary> Chemin complet d'un portrait s'il existe localement, sinon Nothing (aucune image affichée). </summary>
    Public Function ResolveFacePath(fileName As String) As String
        If String.IsNullOrWhiteSpace(fileName) Then Return Nothing
        For Each folder In {UserFacesDirectory, LocalFacesDirectory}
            Dim candidate = Path.Combine(folder, fileName)
            If File.Exists(candidate) Then Return candidate
        Next
        Return Nothing
    End Function

End Module
