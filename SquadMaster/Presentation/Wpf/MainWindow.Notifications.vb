' File: Presentation/Wpf/MainWindow.Notifications.vb — toasts, statut, confirmations sensibles, infobulles tray (icône créée dans Tray.vb).
Option Strict On
Option Explicit On
Option Infer On

Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Media
Imports System.Windows.Threading
Imports MahApps.Metro.IconPacks
Imports WF = System.Windows.Forms

Partial Public Class MainWindow

    Private Sub ShowError(context As String, ex As Exception)
        Try : Log.Error("UI Error — " & context, ex) : Catch : End Try
        SetStatus("Erreur: " & context, StatusKind.Error)
        Dim dlg As New ErrorDialog(context, ex) With {.Owner = Me}
        dlg.ShowDialog()
    End Sub

    Private Sub ShowInfo(message As String, title As String)
        If _s.NotificationsEnabled Then
            SetStatus(message, StatusKind.Info)
            ShowTrayTipIfNeeded(title, message, WF.ToolTipIcon.Info)
        Else
            HideToast()
        End If
    End Sub

    Private Sub SetStatus(message As String, Optional kind As StatusKind = StatusKind.Auto)
        Dim resolved = ResolveStatusKind(kind, message)
        If _s.NotificationsEnabled Then
            ShowToast(message, resolved)
        Else
            HideToast()
        End If
    End Sub

    Private Function ResolveStatusKind(kind As StatusKind, message As String) As StatusKind
        Dim resolved = kind
        If resolved = StatusKind.Auto Then
            Dim lower = If(message, "").ToLowerInvariant()
            If lower.Contains("erreur") OrElse lower.Contains("impossible") OrElse lower.Contains("introuvable") OrElse lower.Contains("aucun personnage prêt") Then
                resolved = StatusKind.Error
            ElseIf lower.Contains("doublon") Then
                resolved = StatusKind.Warning
            ElseIf lower.Contains("annul") Then
                resolved = StatusKind.Info
            ElseIf lower.Contains("envoy") OrElse lower.Contains("activ") OrElse lower.Contains("importé") OrElse lower.Contains("mis à jour") Then
                resolved = StatusKind.Success
            Else
                resolved = StatusKind.Info
            End If
        End If
        Return resolved
    End Function

    Private Sub ShowToast(message As String, kind As StatusKind)
        If ToastHost Is Nothing OrElse ToastMessage Is Nothing OrElse ToastGlyphIcon Is Nothing OrElse ToastGlyphViewbox Is Nothing OrElse ToastAccent Is Nothing OrElse ToastIconBadge Is Nothing Then Return
        ToastMessage.Text = message
        Dim iconCutoutBrush As Brush = CType(FindResource("BgBrush"), Brush)
        Select Case kind
            Case StatusKind.Success
                ToastGlyphIcon.Kind = PackIconMaterialKind.CheckCircle
                ToastGlyphIcon.Foreground = iconCutoutBrush
                ToastAccent.Background = CType(FindResource("AccentGreenBrush"), Brush)
                ToastIconBadge.Background = CType(FindResource("AccentGreenBrush"), Brush)
            Case StatusKind.Warning
                ToastGlyphIcon.Kind = PackIconMaterialKind.AlertCircle
                ToastGlyphIcon.Foreground = iconCutoutBrush
                ToastAccent.Background = CType(FindResource("AccentOrangeBrush"), Brush)
                ToastIconBadge.Background = CType(FindResource("AccentOrangeBrush"), Brush)
            Case StatusKind.Error
                ToastGlyphIcon.Kind = PackIconMaterialKind.CloseCircle
                ToastGlyphIcon.Foreground = iconCutoutBrush
                ToastAccent.Background = CType(FindResource("AccentRedBrush"), Brush)
                ToastIconBadge.Background = CType(FindResource("AccentRedBrush"), Brush)
            Case StatusKind.Info, StatusKind.Auto
                ToastGlyphIcon.Kind = PackIconMaterialKind.InformationSlabCircle
                ToastGlyphIcon.Foreground = iconCutoutBrush
                ToastAccent.Background = CType(FindResource("TextBrush"), Brush)
                ToastIconBadge.Background = CType(FindResource("TextBrush"), Brush)
        End Select

        ToastGlyphViewbox.Width = 16
        ToastGlyphViewbox.Height = 16

        ToastHost.Visibility = Visibility.Visible

        If _toastTimer Is Nothing Then
            _toastTimer = New DispatcherTimer With {.Interval = TimeSpan.FromSeconds(3.2)}
            AddHandler _toastTimer.Tick, AddressOf ToastTimer_Tick
        End If
        _toastTimer.Stop()
        _toastTimer.Start()
    End Sub

    Private Sub ToastTimer_Tick(sender As Object, e As EventArgs)
        If _toastTimer IsNot Nothing Then _toastTimer.Stop()
        HideToast()
    End Sub

    Private Sub ToastClose_Click(sender As Object, e As RoutedEventArgs)
        If _toastTimer IsNot Nothing Then _toastTimer.Stop()
        HideToast()
    End Sub

    Private Sub HideToast()
        If ToastHost Is Nothing Then Return
        ToastHost.Visibility = Visibility.Collapsed
    End Sub

    Private Function ConfirmSensitiveAction(actionLabel As String, details As String) As Boolean
        If Not _s.ConfirmSensitiveActions Then Return True
        Dim dlg As New ConfirmActionDialog(actionLabel, details, "Oui", "Non") With {
            .Owner = Me
        }
        Dim result = dlg.ShowDialog()
        Return result.GetValueOrDefault(False) AndAlso dlg.UserConfirmed
    End Function

    Private Sub ShowTrayTipIfNeeded(title As String, message As String, icon As WF.ToolTipIcon, Optional forceWhenVisible As Boolean = False)
        If Not _s.NotificationsEnabled Then Return
        If Not forceWhenVisible AndAlso IsVisible Then Return
        Try
            EnsureNotifyIcon()
            If _notifyIcon Is Nothing Then Return
            _notifyIcon.BalloonTipTitle = title
            _notifyIcon.BalloonTipText = message
            _notifyIcon.BalloonTipIcon = icon
            _notifyIcon.Visible = True
            _notifyIcon.ShowBalloonTip(2200)
        Catch
        End Try
    End Sub

End Class
