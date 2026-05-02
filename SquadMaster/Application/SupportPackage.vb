' File: Application/SupportPackage.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.IO
Imports System.Text
Imports System.IO.Compression
Imports System.Diagnostics

''' <summary>
''' Crée un dossier "support-YYYYMMDD-HHMMSS" (config.ini + logs) et le compresse en .zip,
''' sans dépendre de System.IO.Compression.FileSystem (utilise ZipArchive directement).
''' </summary>
Public Module SupportPackage

    ''' <summary>
    ''' Crée le dossier de support, le remplit, le zippe et renvoie le chemin du dossier.
    ''' </summary>
    Public Function CreateSupportFolder() As String
        Dim supportDir = Ini.SupportDirectory
        Directory.CreateDirectory(supportDir)

        Dim timestamp = DateTime.Now.ToString("yyyyMMdd-HHmmss")
        Dim folder = Path.Combine(supportDir, "support-" & timestamp)
        Directory.CreateDirectory(folder)

        ' 1) Copier config.ini
        Try
            If File.Exists(Ini.ConfigPath) Then
                File.Copy(Ini.ConfigPath, Path.Combine(folder, "config.ini"), overwrite:=True)
            End If
        Catch ex As Exception
            Log.Warn("Copie de config.ini échouée: " & ex.Message)
        End Try

        ' 2) Copier les logs
        Try
            Dim logs = Log.GetLogsDirectory()
            If Directory.Exists(logs) Then
                Dim dst = Path.Combine(folder, "logs")
                Directory.CreateDirectory(dst)
                For Each f In Directory.GetFiles(logs, "*.log")
                    File.Copy(f, Path.Combine(dst, Path.GetFileName(f)), overwrite:=True)
                Next
            End If
        Catch ex As Exception
            Log.Warn("Copie des logs échouée: " & ex.Message)
        End Try

        ' 3) Créer un README
        Try
            Dim readme = Path.Combine(folder, "README.txt")
            Dim sb As New StringBuilder()
            sb.AppendLine("=== SquadMaster — Paquet de support ===")
            sb.AppendLine("Date : " & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"))
            sb.AppendLine()
            sb.AppendLine("Contenu :")
            sb.AppendLine("- config.ini")
            sb.AppendLine("- logs/")
            sb.AppendLine()
            sb.AppendLine("Envoyez le fichier ZIP à l’équipe de support.")
            File.WriteAllText(readme, sb.ToString(), Encoding.UTF8)
        Catch ex As Exception
            Log.Warn("Écriture du README échouée: " & ex.Message)
        End Try

        ' 4) Créer le ZIP via ZipArchive (pas de ZipFile)
        Dim zipPath = Path.Combine(supportDir, Path.GetFileName(folder) & ".zip")
        Try
            If File.Exists(zipPath) Then File.Delete(zipPath)
            CreateZipFromDirectory(folder, zipPath)
            Log.Info("Paquet support compressé : " & zipPath)
        Catch ex As Exception
            Log.Error("Compression du support échouée", ex)
        End Try

        ' 5) Ouvrir le dossier support
        Try
            Process.Start(New ProcessStartInfo With {.UseShellExecute = True, .FileName = supportDir})
        Catch ex As Exception
            Log.Warn("Ouverture du dossier support echouee: " & ex.Message)
        End Try

        Log.Info("Dossier de support créé : " & folder)
        Return folder
    End Function

    ''' <summary>
    ''' Crée un .zip à partir d'un dossier source en utilisant ZipArchive (récursif).
    ''' </summary>
    Private Sub CreateZipFromDirectory(sourceDir As String, zipPath As String)
        Using fs As New FileStream(zipPath, FileMode.Create, FileAccess.Write, FileShare.None)
            Using zip As New ZipArchive(fs, ZipArchiveMode.Create, leaveOpen:=False)
                Dim baseLen As Integer = sourceDir.Length
                If Not sourceDir.EndsWith(Path.DirectorySeparatorChar) AndAlso Not sourceDir.EndsWith(Path.AltDirectorySeparatorChar) Then
                    baseLen += 1
                End If

                ' Ajouter les fichiers
                For Each file In Directory.GetFiles(sourceDir, "*", SearchOption.AllDirectories)
                    Dim relPath = file.Substring(baseLen).Replace(Path.DirectorySeparatorChar, "/"c)
                    Dim entry = zip.CreateEntry(relPath, CompressionLevel.Optimal)
                    Using sIn As New FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read)
                        Using sOut = entry.Open()
                            sIn.CopyTo(sOut)
                        End Using
                    End Using
                Next

                ' Ajouter les répertoires vides (facultatif)
                For Each d In Directory.GetDirectories(sourceDir, "*", SearchOption.AllDirectories)
                    If Directory.GetFiles(d, "*", SearchOption.TopDirectoryOnly).Length = 0 AndAlso
                       Directory.GetDirectories(d, "*", SearchOption.TopDirectoryOnly).Length = 0 Then
                        Dim relDir = d.Substring(baseLen).Replace(Path.DirectorySeparatorChar, "/"c)
                        zip.CreateEntry(relDir & "/")
                    End If
                Next
            End Using
        End Using
    End Sub

End Module
