' File: Presentation/Wpf/MainWindow.Shell.vb — affichage fenêtre, version, export support.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Diagnostics
Imports System.Linq
Imports System.Reflection
Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Interop

Partial Public Class MainWindow

    ''' <summary>
    ''' Réaffiche la fenêtre (zone de notification, hotkey, 2e instance / clic barre des tâches).
    ''' Restaure si minimisée (Show() seul ne le fait pas), force le premier plan, puis rafraîchit
    ''' la détection si la fenêtre était masquée ou réduite (de nouveaux clients ont pu s'ouvrir entre-temps).
    ''' </summary>
    Private Sub OpenGui()
        ' Rafraîchir sauf si la fenêtre est déjà visible, non minimisée et active (rien n'a pu changer à l'écran).
        Dim alreadyActive = IsVisible AndAlso WindowState <> WindowState.Minimized AndAlso IsActive
        If Not IsVisible Then Show()
        Topmost = True
        Dim hwnd = New WindowInteropHelper(Me).Handle
        If hwnd <> IntPtr.Zero Then Global.SquadMaster.Foreground.ShowAndActivate(hwnd)
        Activate()
        Log.Info("OpenGui — alreadyActive=" & alreadyActive.ToString() & " ready=" & _preferencesReady.ToString())
        If Not alreadyActive AndAlso _preferencesReady Then RefreshAll()
    End Sub

    Private Shared Function SpeedLabels() As Object()
        Return AppState.SpeedProfileLabels().Select(Function(s) CObj(s)).ToArray()
    End Function

    Private Shared Function GetVersion() As String
        Dim v = Assembly.GetExecutingAssembly().GetName().Version
        Return If(v Is Nothing, "0.0.0", v.ToString(3))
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
