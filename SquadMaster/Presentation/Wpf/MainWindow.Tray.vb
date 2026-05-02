' File: Presentation/Wpf/MainWindow.Tray.vb — fermeture vers la zone de notification, icône tray, menu contextuel, aide.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Diagnostics
Imports System.Windows
Imports System.Windows.Threading
Imports WF = System.Windows.Forms

Partial Public Class MainWindow

    Private Sub AskClose()
        If _askingClose Then Return
        _askingClose = True
        Try
            Dim dlg As New CloseBehaviorDialog() With {
                .Owner = Me
            }
            dlg.ShowDialog()
            Dim r = dlg.UserChoice
            If r = MessageBoxResult.Yes Then
                PersistAllAccounts()
                EnsureNotifyIcon()
                Hide()
                _notifyIcon.Visible = True
                BindAllHotkeys()
                SetStatus("Raccourcis activés — SquadMaster dans la zone de notification (clic droit sur l'icône pour rouvrir ou quitter).", StatusKind.Success)
                ShowTrayTipIfNeeded("SquadMaster", "L'application continue en arrière-plan.", WF.ToolTipIcon.Info)
                Log.Info("Close behavior: hide to tray")
            ElseIf r = MessageBoxResult.No Then
                If Not ConfirmSensitiveAction("Quitter SquadMaster", "Cette action ferme complètement l'application et désactive les raccourcis globaux. Continuer ?") Then
                    SetStatus("Fermeture annulée.", StatusKind.Info)
                    Log.Warn("Close behavior: quit cancelled by user")
                    Return
                End If
                _allowClose = True
                DisposeNotifyIcon()
                Application.Current.Shutdown()
                Log.Info("Close behavior: full quit")
            End If
        Finally
            _askingClose = False
        End Try
    End Sub

    Private Sub EnsureNotifyIcon()
        If _notifyIcon IsNot Nothing Then Return
        _notifyIcon = New WF.NotifyIcon()
        Try
            Dim path = Process.GetCurrentProcess().MainModule?.FileName
            If Not String.IsNullOrWhiteSpace(path) Then
                Dim extracted = System.Drawing.Icon.ExtractAssociatedIcon(path)
                If extracted IsNot Nothing Then
                    _notifyIcon.Icon = CType(extracted.Clone(), System.Drawing.Icon)
                    extracted.Dispose()
                End If
            End If
        Catch
        End Try
        If _notifyIcon.Icon Is Nothing Then _notifyIcon.Icon = CType(System.Drawing.SystemIcons.Application.Clone(), System.Drawing.Icon)
        _notifyIcon.Text = "SquadMaster"
        AddHandler _notifyIcon.DoubleClick, AddressOf NotifyIcon_DoubleClick
        Dim cm As New WF.ContextMenuStrip()
        Dim miShow As New WF.ToolStripMenuItem("Afficher SquadMaster")
        AddHandler miShow.Click, AddressOf TrayMenuShow_Click
        cm.Items.Add(miShow)
        cm.Items.Add(New WF.ToolStripSeparator())
        Dim miReInvite As New WF.ToolStripMenuItem("Ré-inviter la dernière sélection")
        AddHandler miReInvite.Click, AddressOf TrayMenuReInvite_Click
        cm.Items.Add(miReInvite)
        Dim miRefresh As New WF.ToolStripMenuItem("Rafraîchir")
        AddHandler miRefresh.Click, AddressOf TrayMenuRefresh_Click
        cm.Items.Add(miRefresh)
        cm.Items.Add(New WF.ToolStripSeparator())
        Dim miExit As New WF.ToolStripMenuItem("Quitter")
        AddHandler miExit.Click, AddressOf TrayMenuQuit_Click
        cm.Items.Add(miExit)
        _notifyIcon.ContextMenuStrip = cm
    End Sub

    Private Sub DisposeNotifyIcon()
        If _notifyIcon Is Nothing Then Return
        Try
            RemoveHandler _notifyIcon.DoubleClick, AddressOf NotifyIcon_DoubleClick
        Catch
        End Try
        _notifyIcon.Visible = False
        _notifyIcon.Dispose()
        _notifyIcon = Nothing
    End Sub

    Private Sub NotifyIcon_DoubleClick(sender As Object, e As EventArgs)
        Log.Info("Tray icon double-click — restoring window")
        Dispatcher.Invoke(Sub() OpenGuiFromTray())
    End Sub

    Private Sub TrayMenuShow_Click(sender As Object, e As EventArgs)
        Log.Info("Tray menu 'Afficher SquadMaster' clicked")
        Dispatcher.Invoke(Sub() OpenGuiFromTray())
    End Sub

    Private Sub TrayMenuReInvite_Click(sender As Object, e As EventArgs)
        Log.Info("Tray menu 'Ré-inviter la dernière sélection' clicked")
        Dispatcher.Invoke(Sub() DoReInviteLast())
    End Sub

    Private Sub TrayMenuRefresh_Click(sender As Object, e As EventArgs)
        Log.Info("Tray menu 'Rafraîchir' clicked")
        Dispatcher.Invoke(Sub() RefreshAll())
    End Sub

    Private Sub TrayMenuQuit_Click(sender As Object, e As EventArgs)
        Dispatcher.Invoke(Sub()
                              If Not ConfirmSensitiveAction("Quitter SquadMaster", "Cette action ferme complètement l'application et désactive les raccourcis globaux. Continuer ?") Then
                                  SetStatus("Fermeture annulée.", StatusKind.Info)
                                  Log.Warn("Tray quit cancelled by user")
                                  Return
                              End If
                              Log.Info("Tray menu 'Quitter' confirmed")
                              _allowClose = True
                              DisposeNotifyIcon()
                              Application.Current.Shutdown()
                          End Sub)
    End Sub

    Private Sub OpenGuiFromTray()
        OpenGui()
    End Sub

    Friend Sub RestoreFromExternalActivation()
        OpenGui()
    End Sub

    Private Sub ShowHelp()
        Dim dlg As New HelpDialog() With {
            .Owner = Me
        }
        dlg.ShowDialog()
    End Sub

End Class
