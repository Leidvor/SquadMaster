' File: Presentation/Wpf/MainWindow.Persistence.vb — INI, préférences, persistance comptes, initiative, taille fenêtre.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Controls.Primitives
Imports System.Windows.Data
Imports System.Windows.Media
Imports Microsoft.Win32
Imports WF = System.Windows.Forms

Partial Public Class MainWindow
    Private Sub BindSpeedCombos()
        Dim labels = SpeedLabels()
        CbSpeedInv.ItemsSource = labels
        CbSpeedInvBottom.ItemsSource = labels
        AddHandler CbSpeedInv.SelectionChanged, AddressOf SpeedInvChanged
        AddHandler CbSpeedInvBottom.SelectionChanged, AddressOf SpeedInvBottomChanged
    End Sub

    Private Sub SpeedInvChanged(sender As Object, e As RoutedEventArgs)
        If CbSpeedInv.SelectedItem Is Nothing Then Return
        _s.SpeedInvites = CbSpeedInv.SelectedItem.ToString()
        Ini.Write("SPEED", "invites", _s.SpeedInvites)
        If CbSpeedInvBottom.SelectedItem Is Nothing OrElse CbSpeedInvBottom.SelectedItem.ToString() <> _s.SpeedInvites Then
            CbSpeedInvBottom.SelectedItem = _s.SpeedInvites
        End If
    End Sub

    Private Sub SpeedInvBottomChanged(sender As Object, e As RoutedEventArgs)
        If CbSpeedInvBottom.SelectedItem Is Nothing Then Return
        _s.SpeedInvites = CbSpeedInvBottom.SelectedItem.ToString()
        Ini.Write("SPEED", "invites", _s.SpeedInvites)
        If CbSpeedInv.SelectedItem Is Nothing OrElse CbSpeedInv.SelectedItem.ToString() <> _s.SpeedInvites Then
            CbSpeedInv.SelectedItem = _s.SpeedInvites
        End If
    End Sub

    Private Sub LoadFromIni()
        Dim rawSp = Ini.Read("SPEED", "invites", AppState.DefaultSpeedProfileLabel)
        _s.SpeedInvites = AppState.NormalizeStoredSpeedLabel(rawSp)
        If Not String.Equals(_s.SpeedInvites, rawSp, StringComparison.Ordinal) Then
            Ini.Write("SPEED", "invites", _s.SpeedInvites)
        End If
        _s.ChatOpenRaw = Ini.Read("GLOBAL", "chat_open", _s.ChatOpenRaw)
        _s.ChatSendable = HotkeyText.ToSendable(_s.ChatOpenRaw)
        _s.DofusClientKind = DofusClientKindIni.Parse(Ini.Read("GLOBAL", "dofus_client", "unity"))
        _s.DofusBindingsPath = Ini.Read("GLOBAL", "dofus_bindings_path", GetDefaultDofusBindingsPath(_s.DofusClientKind))
        _s.HK_Open = Ini.Read("HKGEN", "open", _s.HK_Open)
        _s.HK_Refresh = Ini.Read("HKGEN", "refresh", _s.HK_Refresh)
        _s.HK_ReInvite = Ini.Read("HKGEN", "reinvite", _s.HK_ReInvite)
        _s.HK_PrevTeam1 = Ini.Read("HKGEN", "prev_team1", Ini.Read("HKGEN", "prev", _s.HK_PrevTeam1))
        _s.HK_NextTeam1 = Ini.Read("HKGEN", "next_team1", Ini.Read("HKGEN", "next", _s.HK_NextTeam1))
        _s.HK_PrevTeam2 = Ini.Read("HKGEN", "prev_team2", _s.HK_PrevTeam2)
        _s.HK_NextTeam2 = Ini.Read("HKGEN", "next_team2", _s.HK_NextTeam2)
        _s.CurrentMain = Ini.Read("GLOBAL", "main", "")
        Dim activeTeamRaw = Ini.Read("GLOBAL", "active_team", "1")
        Dim activeTeamParsed As Integer
        If Integer.TryParse(activeTeamRaw, activeTeamParsed) AndAlso (activeTeamParsed = 1 OrElse activeTeamParsed = 2) Then
            _s.ActiveTeam = activeTeamParsed
        Else
            _s.ActiveTeam = 1
        End If
        _s.StartWithWindows = ParseIniBool(Ini.Read("GLOBAL", "pref_start_with_windows", If(_s.StartWithWindows, "1", "0")), False)
        Dim notificationsRaw = Ini.Read("GLOBAL", "pref_notifications", If(_s.NotificationsEnabled, "1", "0"))
        _s.NotificationsEnabled = ParseIniBool(notificationsRaw, True)
        Dim confirmSensitiveRaw = Ini.Read("GLOBAL", "pref_confirm_sensitive_actions", If(_s.ConfirmSensitiveActions, "1", "0"))
        _s.ConfirmSensitiveActions = ParseIniBool(confirmSensitiveRaw, True)
        If String.IsNullOrWhiteSpace(confirmSensitiveRaw) Then
            Ini.Write("GLOBAL", "pref_confirm_sensitive_actions", "1")
        End If
        _s.BackgroundThrottleEnabled = ParseIniBool(Ini.Read("GLOBAL", "pref_bg_throttle", "0"), False)
        Dim bgLevel As Integer
        If Not Integer.TryParse(Ini.Read("GLOBAL", "pref_bg_level", "0"), bgLevel) Then bgLevel = 0
        _s.BackgroundThrottleLevel = If(bgLevel >= 1, 1, 0)
        _s.AutoUpdateFaces = ParseIniBool(Ini.Read("GLOBAL", "pref_auto_faces", "0"), False)

        CbSpeedInv.SelectedItem = _s.SpeedInvites
        CbSpeedInvBottom.SelectedItem = _s.SpeedInvites
        ApplyDofusClientUi()
        UpdateActiveTeamUi()
        ApplyPreferencesUi()
        ApplyStartupRegistrationSetting(updateStatus:=False)
        Log.Info("Settings loaded — startWithWindows=" & _s.StartWithWindows.ToString() &
                 " notifications=" & _s.NotificationsEnabled.ToString() &
                 " confirmSensitive=" & _s.ConfirmSensitiveActions.ToString() &
                 " activeTeam=" & _s.ActiveTeam.ToString())
    End Sub

    Private Shared Function ParseIniBool(raw As String, defaultValue As Boolean) As Boolean
        If String.IsNullOrWhiteSpace(raw) Then Return defaultValue
        Select Case raw.Trim().ToLowerInvariant()
            Case "1", "true", "yes", "on"
                Return True
            Case "0", "false", "no", "off"
                Return False
            Case Else
                Return defaultValue
        End Select
    End Function

    Private Sub SavePreferencesToIni()
        Ini.Write("GLOBAL", "pref_start_with_windows", If(_s.StartWithWindows, "1", "0"))
        Ini.Write("GLOBAL", "pref_notifications", If(_s.NotificationsEnabled, "1", "0"))
        Ini.Write("GLOBAL", "pref_confirm_sensitive_actions", If(_s.ConfirmSensitiveActions, "1", "0"))
        Ini.Write("GLOBAL", "pref_bg_throttle", If(_s.BackgroundThrottleEnabled, "1", "0"))
        Ini.Write("GLOBAL", "pref_bg_level", _s.BackgroundThrottleLevel.ToString())
        Ini.Write("GLOBAL", "pref_auto_faces", If(_s.AutoUpdateFaces, "1", "0"))
    End Sub

    Private Sub ApplyPreferencesUi()
        _applyingPreferencesUi = True
        Try
            If TgStartWithWindows IsNot Nothing Then TgStartWithWindows.IsChecked = _s.StartWithWindows
            If TgNotifications IsNot Nothing Then TgNotifications.IsChecked = _s.NotificationsEnabled
            If TgConfirmSensitiveAction IsNot Nothing Then TgConfirmSensitiveAction.IsChecked = _s.ConfirmSensitiveActions
            If TgBackgroundThrottle IsNot Nothing Then TgBackgroundThrottle.IsChecked = _s.BackgroundThrottleEnabled
            If CbBgThrottleLevel IsNot Nothing Then CbBgThrottleLevel.SelectedIndex = _s.BackgroundThrottleLevel
            If TgAutoUpdateFaces IsNot Nothing Then TgAutoUpdateFaces.IsChecked = _s.AutoUpdateFaces
        Finally
            _applyingPreferencesUi = False
        End Try
    End Sub

    Private Sub PreferencesToggle_Changed(sender As Object, e As RoutedEventArgs)
        If _applyingPreferencesUi OrElse Not _preferencesReady Then Return
        Dim previousStartWithWindows = _s.StartWithWindows
        Dim previousNotificationsEnabled = _s.NotificationsEnabled
        Dim previousConfirmSensitiveActions = _s.ConfirmSensitiveActions

        _s.StartWithWindows = (TgStartWithWindows IsNot Nothing AndAlso TgStartWithWindows.IsChecked.GetValueOrDefault(False))
        _s.NotificationsEnabled = (TgNotifications IsNot Nothing AndAlso TgNotifications.IsChecked.GetValueOrDefault(False))
        _s.ConfirmSensitiveActions = (TgConfirmSensitiveAction IsNot Nothing AndAlso TgConfirmSensitiveAction.IsChecked.GetValueOrDefault(False))
        _s.BackgroundThrottleEnabled = (TgBackgroundThrottle IsNot Nothing AndAlso TgBackgroundThrottle.IsChecked.GetValueOrDefault(False))
        If Not _s.BackgroundThrottleEnabled Then BackgroundPriority.RestoreAll()
        _s.AutoUpdateFaces = (TgAutoUpdateFaces IsNot Nothing AndAlso TgAutoUpdateFaces.IsChecked.GetValueOrDefault(False))
        Log.Info("Preferences toggle changed — startWithWindows=" & _s.StartWithWindows.ToString() &
                 " notifications=" & _s.NotificationsEnabled.ToString() &
                 " confirmSensitive=" & _s.ConfirmSensitiveActions.ToString() &
                 " bgThrottle=" & _s.BackgroundThrottleEnabled.ToString())

        If previousStartWithWindows <> _s.StartWithWindows Then
            If Not ConfirmSensitiveAction("Démarrage Windows", "Modifier le démarrage automatique impacte l'ouverture de session Windows. Continuer ?") Then
                _s.StartWithWindows = previousStartWithWindows
                _s.NotificationsEnabled = previousNotificationsEnabled
                _s.ConfirmSensitiveActions = previousConfirmSensitiveActions
                ApplyPreferencesUi()
                SetStatus("Modification des préférences annulée.", StatusKind.Info)
                Return
            End If
        End If

        SavePreferencesToIni()
        ApplyStartupRegistrationSetting(updateStatus:=True)
        Dim notificationsText = If(_s.NotificationsEnabled, "activées", "désactivées")
        Dim confirmText = If(_s.ConfirmSensitiveActions, "activées", "désactivées")
        SetStatus("Préférences mises à jour (notifications " & notificationsText & ", confirmations " & confirmText & ").", StatusKind.Success)
        ShowTrayTipIfNeeded("Préférences", "Préférences sauvegardées.", WF.ToolTipIcon.Info, forceWhenVisible:=False)
    End Sub

    Private Function GetStartupCommand() As String
        Dim exePath = Process.GetCurrentProcess().MainModule?.FileName
        If String.IsNullOrWhiteSpace(exePath) Then Return ""
        Return """" & exePath & """"
    End Function

    Private Sub ApplyStartupRegistrationSetting(updateStatus As Boolean)
        Try
            Dim command = GetStartupCommand()
            If String.IsNullOrWhiteSpace(command) Then Return

            Using key = Registry.CurrentUser.OpenSubKey(StartupRunKeyPath, writable:=True)
                If key Is Nothing Then Return

                If _s.StartWithWindows Then
                    key.SetValue(StartupRunValueName, command, RegistryValueKind.String)
                    If updateStatus Then SetStatus("Démarrage Windows activé.", StatusKind.Success)
                    Log.Info("Startup registration enabled in HKCU\\Run")
                Else
                    If key.GetValue(StartupRunValueName) IsNot Nothing Then
                        key.DeleteValue(StartupRunValueName, throwOnMissingValue:=False)
                    End If
                    If updateStatus Then SetStatus("Démarrage Windows désactivé.", StatusKind.Info)
                    Log.Info("Startup registration disabled in HKCU\\Run")
                End If
            End Using
        Catch ex As Exception
            ShowError("Préférence démarrage Windows", ex)
        End Try
    End Sub

    Private Shared Function GetDefaultDofusBindingsPath(clientKind As DofusClientKind) As String
        If clientKind = DofusClientKind.Retro Then Return ""
        Dim baseDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "AppData", "LocalLow", "Ankama", "Dofus", "RELEASE", "Shared")
        Return Path.Combine(baseDir, "dofus.json")
    End Function

    Private Shared Function SanitizeBindingsPath(raw As String) As String
        If String.IsNullOrWhiteSpace(raw) Then Return ""
        Dim value = raw.Trim()
        Dim atIdx = value.IndexOf("@"c)
        If atIdx >= 0 Then
            Dim leftPart = value.Substring(0, atIdx).Trim()
            Dim rightPart = value.Substring(atIdx + 1).Trim()
            If rightPart.Contains(":\") Then
                value = rightPart
            ElseIf leftPart.Contains(":\") Then
                value = leftPart
            End If
        End If
        Return value.Trim(""""c)
    End Function

    Private Sub SaveDofusBindingsPath(rawPath As String)
        _s.DofusBindingsPath = SanitizeBindingsPath(rawPath)
        Ini.Write("GLOBAL", "dofus_bindings_path", _s.DofusBindingsPath)
        ApplyBindingsPathUi()
        Log.Info("Dofus bindings path saved: " & _s.DofusBindingsPath)
    End Sub

    Private Sub ApplyBindingsPathUi()
        If TxtDofusBindingsPath Is Nothing Then Return
        TxtDofusBindingsPath.Text = _s.DofusBindingsPath
        TxtDofusBindingsPath.ToolTip = _s.DofusBindingsPath
    End Sub

    Private _applyingDofusClientUi As Boolean

    Private Sub ApplyDofusClientUi()
        If CbDofusClient Is Nothing Then Return
        _applyingDofusClientUi = True
        Try
            CbDofusClient.Items.Clear()
            CbDofusClient.Items.Add(DofusClientKindIni.DisplayLabel(DofusClientKind.Unity))
            CbDofusClient.Items.Add(DofusClientKindIni.DisplayLabel(DofusClientKind.Retro))
            CbDofusClient.SelectedIndex = If(_s.DofusClientKind = DofusClientKind.Retro, 1, 0)
        Finally
            _applyingDofusClientUi = False
        End Try
    End Sub

    Private Sub CbDofusClient_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _applyingDofusClientUi OrElse CbDofusClient Is Nothing OrElse CbDofusClient.SelectedIndex < 0 Then Return
        Dim newKind = If(CbDofusClient.SelectedIndex = 1, DofusClientKind.Retro, DofusClientKind.Unity)
        If newKind = _s.DofusClientKind Then Return
        _s.DofusClientKind = newKind
        Ini.Write("GLOBAL", "dofus_client", DofusClientKindIni.ToIniValue(newKind))
        Log.Info("dofus_client -> " & DofusClientKindIni.ToIniValue(newKind))
        SetStatus("Client : " & DofusClientKindIni.DisplayLabel(newKind) & " — fenêtres re-détectées.", StatusKind.Info)
        RefreshAll()
    End Sub

    Private Sub SaveAccount(a As Account)
        Ini.DeleteAccountSectionsForWrite(a.Name)
        Dim sec = Ini.SecKey(a.Name)
        Ini.Write(sec, "initiative", a.Initiative.ToString())
        Ini.Write(sec, "hotkey", a.Hotkey)
        Ini.Write(sec, "team", If(a.Team = 2, "2", "1"))
        Ini.Write(sec, "selected", If(a.Selected, "1", "0"))
        Ini.Write(sec, "face_icon", a.FaceIcon)
    End Sub

    Private Sub PersistAllAccounts()
        FlushPendingInitiativeEdits(persistIni:=True, doReorder:=True)
        For Each a In _s.Accounts.ToList()
            SaveAccount(a)
        Next
        Log.Info("PersistAllAccounts — count=" & _s.Accounts.Count.ToString(CultureInfo.InvariantCulture))
    End Sub

    ''' <summary> Valide les TextBox initiative (liaison LostFocus) puis enregistre chaque compte dans l'INI. </summary>
    Private Sub FlushPendingInitiativeEdits(Optional persistIni As Boolean = True, Optional doReorder As Boolean = True)
        If GridAccounts Is Nothing Then Return
        Try
            GridAccounts.CommitEdit(DataGridEditingUnit.Cell, True)
        Catch
        End Try
        Try
            GridAccounts.CommitEdit(DataGridEditingUnit.Row, True)
        Catch
        End Try
        For Each tb In CollectVisualChildren(Of TextBox)(GridAccounts)
            If Not IsInitiativeBoundTextBox(tb) Then Continue For
            TryCommitInitiativeFromTextBox(tb, persistIni, doReorder)
        Next
    End Sub

    Private Shared Function IsInitiativeBoundTextBox(tb As TextBox) As Boolean
        Dim be = BindingOperations.GetBindingExpression(tb, TextBox.TextProperty)
        If be Is Nothing OrElse be.ParentBinding Is Nothing Then Return False
        Dim pp = be.ParentBinding.Path
        If pp Is Nothing Then Return False
        Dim pathStr = TryCast(pp.Path, String)
        Return pathStr IsNot Nothing AndAlso pathStr.Equals("Initiative", StringComparison.Ordinal)
    End Function

    Private Shared Function CollectVisualChildren(Of T As Class)(root As DependencyObject) As List(Of T)
        Dim acc As New List(Of T)()
        CollectVisualChildrenRecursive(root, acc)
        Return acc
    End Function

    Private Shared Sub CollectVisualChildrenRecursive(Of T As Class)(root As DependencyObject, acc As List(Of T))
        If root Is Nothing Then Return
        Dim count = VisualTreeHelper.GetChildrenCount(root)
        For i = 0 To count - 1
            Dim c = VisualTreeHelper.GetChild(root, i)
            Dim match = TryCast(c, T)
            If match IsNot Nothing Then acc.Add(match)
            CollectVisualChildrenRecursive(c, acc)
        Next
    End Sub

    ''' <summary> Applique le texte saisi à <see cref="Account.Initiative"/> (même logique que la perte de focus clavier). </summary>
    Private Function TryCommitInitiativeFromTextBox(tb As TextBox, persistIni As Boolean, doReorder As Boolean) As Boolean
        If tb Is Nothing Then Return False
        Dim item = TryCast(tb.DataContext, AccountItem)
        If item Is Nothing OrElse item.IsPlaceholderWindow Then Return False

        Dim oldValue = TryCast(tb.Tag, String)
        If oldValue Is Nothing Then oldValue = ""

        Dim raw = tb.Text.Trim()
        If raw = "" Then
            tb.Text = oldValue
            Return False
        End If

        Dim parsed As Integer
        If Not Integer.TryParse(raw, parsed) Then
            tb.Text = oldValue
            Return False
        End If

        tb.Text = parsed.ToString(CultureInfo.InvariantCulture)
        If item.Ref.Initiative = parsed Then Return True

        item.Ref.Initiative = parsed
        item.Initiative = parsed
        If persistIni Then SaveAccount(item.Ref)
        If doReorder Then
            SortAccounts()
            RebuildRows()
        End If
        Return True
    End Function

    ''' <summary>Fenêtre client sans perso : pas d'action groupe, pas de chef, pas de raccourci perso, initiative 0.</summary>
    Private Sub ApplyPlaceholderAccountDefaults(a As Account)
        If a Is Nothing Then Return
        a.Initiative = 0
        a.Hotkey = ""
        a.Selected = False
        a.IsMain = False
        If String.Equals(_s.CurrentMain, a.Name, StringComparison.OrdinalIgnoreCase) Then
            _s.CurrentMain = ""
            Ini.Write("GLOBAL", "main", "")
        End If
        SaveAccount(a)
    End Sub

    Private Sub LoadWindowBounds()
        Try
            Dim sL = Ini.Read("WINDOW", "left", "")
            Dim sT = Ini.Read("WINDOW", "top", "")
            Dim sW = Ini.Read("WINDOW", "width", "")
            Dim sH = Ini.Read("WINDOW", "height", "")
            Dim sMax = Ini.Read("WINDOW", "max", "")
            Dim l As Integer, t As Integer, w As Integer, h As Integer
            If Integer.TryParse(sL, l) AndAlso Integer.TryParse(sT, t) AndAlso Integer.TryParse(sW, w) AndAlso Integer.TryParse(sH, h) Then
                Left = l : Top = t : Width = Math.Max(900, w) : Height = Math.Max(650, h)
            End If
            If sMax = "1" Then WindowState = WindowState.Maximized
        Catch
        End Try
    End Sub

    Private Sub SaveWindowBounds()
        Try
            Dim r = If(WindowState = WindowState.Normal, New Rect(Left, Top, Width, Height), RestoreBounds)
            Ini.Write("WINDOW", "left", CInt(r.Left).ToString())
            Ini.Write("WINDOW", "top", CInt(r.Top).ToString())
            Ini.Write("WINDOW", "width", CInt(r.Width).ToString())
            Ini.Write("WINDOW", "height", CInt(r.Height).ToString())
            Ini.Write("WINDOW", "max", If(WindowState = WindowState.Maximized, "1", "0"))
        Catch
        End Try
    End Sub
End Class
