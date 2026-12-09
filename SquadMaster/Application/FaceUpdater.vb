' File: Application/FaceUpdater.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Net.Http
Imports System.Text.Json
Imports System.Text.RegularExpressions
Imports System.Threading.Tasks

''' <summary>
''' Met à jour les portraits de personnages : lit la liste des classes et des visages publiée par le site source,
''' puis télécharge seulement les portraits absents dans %LOCALAPPDATA%\SquadMaster\faces.
''' Les portraits sont des visuels © Ankama Games (exclus de la licence GPL) : ils ne sont jamais ajoutés au dépôt par cette fonction.
''' Une classe nouvelle est détectée sans modifier le code (les noms viennent des données de la source).
''' </summary>
Friend Module FaceUpdater

    ''' <summary> Racine « .../StreamingAssets/Content/ » de la source. Modifiable (INI) si le chemin change. </summary>
    Public SourceRoot As String = "https://static.souff.fr/StreamingAssets/Content/"

    Private _client As HttpClient

    Public Structure FaceUpdateResult
        Public Downloaded As Integer
        Public Failed As Integer
        Public Missing As Integer
        Public ErrorMessage As String
    End Structure

    Private Function GetClient() As HttpClient
        If _client Is Nothing Then
            _client = New HttpClient() With {.Timeout = TimeSpan.FromSeconds(30)}
            _client.DefaultRequestHeaders.UserAgent.ParseAdd("SquadMaster-face-sync")
        End If
        Return _client
    End Function

    ''' <summary> Racine valide : https uniquement, terminée par « / ». </summary>
    Public Sub SetSourceRoot(value As String)
        If String.IsNullOrWhiteSpace(value) Then Return
        Dim v = value.Trim()
        If Not v.StartsWith("https://", StringComparison.OrdinalIgnoreCase) Then Return
        If Not v.EndsWith("/") Then v &= "/"
        SourceRoot = v
    End Sub

    Public Async Function UpdateAsync() As Task(Of FaceUpdateResult)
        Dim result As New FaceUpdateResult With {.ErrorMessage = ""}
        Try
            Dim client = GetClient()
            Dim breedsJson = Await client.GetStringAsync(SourceRoot & "Data/breedsdataroot.json")
            Dim headsJson = Await client.GetStringAsync(SourceRoot & "Data/headsdataroot.json")

            ' id de classe -> nom (français), comme dans les noms de fichiers existants (ex. « Féca_H_1.png »).
            Dim names As New Dictionary(Of Integer, String)()
            Using doc = JsonDocument.Parse(breedsJson)
                For Each prop In doc.RootElement.GetProperty("objectsById").EnumerateObject()
                    Dim idEl As JsonElement
                    Dim nameEl As JsonElement
                    If Not prop.Value.TryGetProperty("id", idEl) Then Continue For
                    If Not prop.Value.TryGetProperty("shortNameId", nameEl) Then Continue For
                    Dim frEl As JsonElement
                    If Not nameEl.TryGetProperty("fr", frEl) Then Continue For
                    Dim fr = frEl.GetString()
                    If Not String.IsNullOrWhiteSpace(fr) Then names(idEl.GetInt32()) = fr.Trim()
                Next
            End Using

            Dim have As New HashSet(Of String)(
                FaceAssets.EnumerateFaceFiles().Select(Function(f) Path.GetFileName(f)), StringComparer.OrdinalIgnoreCase)

            ' Liste (nom de fichier, assetId) des portraits absents. Noms et identifiants validés : jamais de chemin venant de l'extérieur.
            Dim todo As New List(Of KeyValuePair(Of String, String))()
            Dim safeName As New Regex("^[\p{L}\p{N} _-]+$", RegexOptions.Compiled)
            Dim safeAsset As New Regex("^\d+_\d+$", RegexOptions.Compiled)
            Using doc = JsonDocument.Parse(headsJson)
                For Each prop In doc.RootElement.GetProperty("objectsById").EnumerateObject()
                    Dim breedEl As JsonElement
                    Dim genderEl As JsonElement
                    Dim assetEl As JsonElement
                    If Not prop.Value.TryGetProperty("breed", breedEl) Then Continue For
                    If Not prop.Value.TryGetProperty("gender", genderEl) Then Continue For
                    If Not prop.Value.TryGetProperty("assetId", assetEl) Then Continue For
                    Dim className As String = Nothing
                    If Not names.TryGetValue(breedEl.GetInt32(), className) Then Continue For
                    Dim assetId = assetEl.GetString()
                    If String.IsNullOrEmpty(assetId) OrElse Not safeAsset.IsMatch(assetId) Then Continue For
                    If Not safeName.IsMatch(className) Then Continue For
                    Dim variant = assetId.Substring(assetId.IndexOf("_"c) + 1)
                    Dim sex = If(genderEl.GetInt32() = 0, "H", "F")
                    Dim fileName = className & "_" & sex & "_" & variant & ".png"
                    If Not have.Contains(fileName) Then todo.Add(New KeyValuePair(Of String, String)(fileName, assetId))
                Next
            End Using

            result.Missing = todo.Count
            If todo.Count = 0 Then Return result

            Directory.CreateDirectory(FaceAssets.UserFacesDirectory)
            Dim consecutiveFailures = 0
            For Each item In todo
                Try
                    Dim bytes = Await client.GetByteArrayAsync(SourceRoot & "Picto/UI/cosmetics/2x/" & item.Value & ".png")
                    ' Signature PNG + taille minimale : refuse une page d'erreur ou un fichier tronqué.
                    If bytes.Length < 100 OrElse bytes(0) <> &H89 OrElse bytes(1) <> &H50 OrElse bytes(2) <> &H4E OrElse bytes(3) <> &H47 Then
                        result.Failed += 1
                        Continue For
                    End If
                    Dim dest = Path.Combine(FaceAssets.UserFacesDirectory, item.Key)
                    Dim tmp = dest & ".tmp"
                    File.WriteAllBytes(tmp, bytes)
                    File.Move(tmp, dest, True)
                    result.Downloaded += 1
                    consecutiveFailures = 0
                Catch ex As Exception
                    result.Failed += 1
                    consecutiveFailures += 1
                    If consecutiveFailures >= 5 Then
                        result.ErrorMessage = "Source injoignable après 5 échecs consécutifs."
                        Exit For
                    End If
                End Try
                Await Task.Delay(40)
            Next
        Catch ex As Exception
            result.ErrorMessage = ex.Message
        End Try
        Return result
    End Function

End Module
