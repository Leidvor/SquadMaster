' File: Presentation/Wpf/MainWindow.Shell.vb — affichage fenêtre, version, export support.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Diagnostics
Imports System.Linq
Imports System.Windows
Imports System.Windows.Controls

Partial Public Class MainWindow

    Private Sub OpenGui()
        Show()
        Activate()
        Topmost = True
    End Sub

    Private Shared Function SpeedLabels() As Object()
        Return AppState.SpeedProfileLabels().Select(Function(s) CObj(s)).ToArray()
    End Function

    Private Shared Function GetVersion() As String
        Return "1.2.0"
    End Function

    Private Sub BtnSupportTop_Click(sender As Object, e As RoutedEventArgs)
        Try
            Dim folder = SupportPackage.CreateSupportFolder()
            ShowInfo("Dossier créé : " & folder, "Export support")
        Catch ex As Exception
            ShowError("Créer un paquet de support", ex)
        End Try
    End Sub

End Class
