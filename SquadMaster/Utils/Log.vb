' File: Utils/Log.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.IO
Imports System.Text
Imports System.Diagnostics

''' <summary>
''' Journal minimal : écrit dans %AppData%\SquadMaster\logs\squadmaster.log
''' • Thread-safe, rotation simple (>1 Mo)
''' • Méthodes Info/Warn/Error
''' • Expose les chemins (dossier/log) pour l’export.
''' </summary>
Public Module Log

    Private ReadOnly _logsDir As String = Ini.LogsDirectory
    Private ReadOnly _logPath As String = Path.Combine(_logsDir, "squadmaster.log")
    Private ReadOnly _sync As New Object()

    ''' <summary>Chemin du dossier des logs.</summary>
    Public Function GetLogsDirectory() As String
        Return _logsDir
    End Function

    ''' <summary>Chemin du fichier de log courant.</summary>
    Public Function GetCurrentLogPath() As String
        Return _logPath
    End Function

    ''' <summary>Ouvre le dossier des logs dans l’explorateur.</summary>
    Public Sub OpenLogsFolder()
        Try
            Process.Start(New ProcessStartInfo With {.UseShellExecute = True, .FileName = _logsDir})
        Catch ex As Exception
            Debug.WriteLine("OpenLogsFolder failed: " & ex.Message)
        End Try
    End Sub

    Public Sub Info(message As String)
        Write("INFO ", message, Nothing)
    End Sub

    Public Sub Warn(message As String)
        Write("WARN ", message, Nothing)
    End Sub

    Public Sub [Error](message As String, Optional ex As Exception = Nothing)
        Write("ERROR", message, ex)
    End Sub

    Private Sub Write(level As String, message As String, ex As Exception)
        Dim line As New StringBuilder()
        line.Append(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff")).Append(" [").Append(level).Append("] ").Append(message)
        If ex IsNot Nothing Then
            line.Append(" :: ").Append(ex.GetType().Name).Append(": ").Append(ex.Message).
                 AppendLine().Append(ex.StackTrace)
        End If

        SyncLock _sync
            RotateIfNeeded()
            Dim text = line.ToString() & Environment.NewLine
            For attempt = 1 To 3
                Try
                    File.AppendAllText(_logPath, text, Encoding.UTF8)
                    Exit For
                Catch ioEx As IOException
                    ' Fichier momentanément utilisé (autre instance) : on réessaie, puis on abandonne sans planter l'application.
                    If attempt = 3 Then Exit For
                    System.Threading.Thread.Sleep(20)
                End Try
            Next
        End SyncLock

        System.Diagnostics.Debug.WriteLine(line.ToString())
    End Sub

    Private Sub RotateIfNeeded()
        Try
            Dim fi = New FileInfo(_logPath)
            If fi.Exists AndAlso fi.Length > 1_000_000 Then
                Dim archived = Path.Combine(_logsDir, $"squadmaster-{DateTime.Now:yyyyMMdd-HHmmss}.log")
                File.Move(_logPath, archived)
            End If
        Catch ex As Exception
            Debug.WriteLine("RotateIfNeeded failed: " & ex.Message)
        End Try
    End Sub

End Module
