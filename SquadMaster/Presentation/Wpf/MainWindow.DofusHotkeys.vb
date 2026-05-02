' File: Presentation/Wpf/MainWindow.DofusHotkeys.vb — import dofus.json, libellés boutons, capture raccourci, conflits UI.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.Json
Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Input
Imports System.Windows.Media
Imports System.Windows.Threading
Imports Microsoft.Win32
Imports MahApps.Metro.IconPacks
Imports WF = System.Windows.Forms

Partial Public Class MainWindow
    Private Sub ApplyGenButtonsText()
        BtnHkOpen.Content = HotkeyText.Pretty(_s.HK_Open)
        BtnHkRefresh.Content = HotkeyText.Pretty(_s.HK_Refresh)
        BtnHkRe.Content = HotkeyText.Pretty(_s.HK_ReInvite)
        BtnHkPrevTeam1.Content = HotkeyText.Pretty(_s.HK_PrevTeam1)
        BtnHkNextTeam1.Content = HotkeyText.Pretty(_s.HK_NextTeam1)
        BtnHkPrevTeam2.Content = HotkeyText.Pretty(_s.HK_PrevTeam2)
        BtnHkNextTeam2.Content = HotkeyText.Pretty(_s.HK_NextTeam2)
        RefreshHotkeyConflicts()
    End Sub

    Private Sub ApplyGameButtonsText()
        BtnChatKey.Content = If(String.IsNullOrWhiteSpace(_s.ChatOpenRaw), "—", HotkeyText.Pretty(HotkeyText.Normalize(_s.ChatOpenRaw)))
    End Sub

    Private Sub BtnPickDofusBindingsPath_Click(sender As Object, e As RoutedEventArgs)
        Dim picker As New OpenFileDialog With {
            .Title = "Choisir le fichier de bindings Dofus",
            .Filter = "Fichier JSON|*.json|Tous les fichiers|*.*",
            .CheckFileExists = False,
            .CheckPathExists = True
        }
        If Not String.IsNullOrWhiteSpace(_s.DofusBindingsPath) Then
            Try
                picker.InitialDirectory = Path.GetDirectoryName(_s.DofusBindingsPath)
                picker.FileName = Path.GetFileName(_s.DofusBindingsPath)
            Catch
            End Try
        End If
        If picker.ShowDialog() <> True Then Return
        SaveDofusBindingsPath(picker.FileName)
    End Sub

    Private Sub TxtDofusBindingsPath_LostKeyboardFocus(sender As Object, e As KeyboardFocusChangedEventArgs)
        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing Then Return
        SaveDofusBindingsPath(tb.Text)
    End Sub

    Private Sub BtnImportDofusBindings_Click(sender As Object, e As RoutedEventArgs)
        If Not ConfirmSensitiveAction("Importer les bindings", "Cette action peut remplacer des raccourcis existants. Continuer ?") Then
            SetStatus("Import des bindings annulé.", StatusKind.Info)
            Log.Warn("Import bindings cancelled by user")
            Return
        End If
        Log.Info("Import bindings requested by user")
        ImportDofusBindings(overwriteExisting:=True, updateStatus:=True)
    End Sub

    Private Sub ImportDofusBindings(overwriteExisting As Boolean, updateStatus As Boolean)
        Dim path = SanitizeBindingsPath(_s.DofusBindingsPath)
        If String.IsNullOrWhiteSpace(path) Then
            Dim def = GetDefaultDofusBindingsPath(_s.DofusClientKind)
            If Not String.IsNullOrWhiteSpace(def) Then
                path = def
                SaveDofusBindingsPath(path)
            End If
        End If

        If String.IsNullOrWhiteSpace(path) OrElse Not File.Exists(path) Then
            If updateStatus Then
                SetStatus("Le fichier de bindings Dofus est introuvable. Vérifie le chemin.", StatusKind.Error)
            End If
            Log.Warn("Import bindings aborted: file not found at " & path)
            Return
        End If

        Dim importedCount As Integer = 0
        Try
            Log.Info("Import bindings started from " & path)
            Using doc = JsonDocument.Parse(File.ReadAllText(path, Encoding.UTF8))
                importedCount += ImportGeneralBinding(doc.RootElement, "open", overwriteExisting, {"open", "window_open", "squadmaster_open", "show_window"})
                importedCount += ImportGeneralBinding(doc.RootElement, "refresh", overwriteExisting, {"refresh", "reload", "squadmaster_refresh"})
                importedCount += ImportGeneralBinding(doc.RootElement, "reinvite", overwriteExisting, {"reinvite", "re_invite", "invite_again"})
                importedCount += ImportGeneralBinding(doc.RootElement, "prev_team1", overwriteExisting, {"prev_team1", "previous_team1", "team1_previous", "prev_t1"})
                importedCount += ImportGeneralBinding(doc.RootElement, "next_team1", overwriteExisting, {"next_team1", "team1_next", "next_t1"})
                importedCount += ImportGeneralBinding(doc.RootElement, "prev_team2", overwriteExisting, {"prev_team2", "previous_team2", "team2_previous", "prev_t2"})
                importedCount += ImportGeneralBinding(doc.RootElement, "next_team2", overwriteExisting, {"next_team2", "team2_next", "next_t2"})
                importedCount += ImportChatBinding(doc.RootElement, overwriteExisting, {"chat_open", "open_chat", "chat_focus", "Chat/focusChat", "focusChat"})
            End Using
        Catch ex As Exception
            If updateStatus Then
                SetStatus("Impossible de lire dofus.json (format invalide).", StatusKind.Error)
            End If
            Log.Error("Import bindings failed (invalid JSON)", ex)
            Return
        End Try

        ApplyGenButtonsText()
        ApplyGameButtonsText()
        BindAllHotkeys()
        If updateStatus Then
            Dim importStatus = If(importedCount = 1,
                                  "1 raccourci importé depuis dofus.json.",
                                  importedCount.ToString(CultureInfo.InvariantCulture) & " raccourcis importés depuis dofus.json.")
            SetStatus(importStatus, StatusKind.Success)
            ShowTrayTipIfNeeded("Import des bindings", importStatus, WF.ToolTipIcon.Info, forceWhenVisible:=False)
            Log.Info("Import bindings completed — importedCount=" & importedCount.ToString(CultureInfo.InvariantCulture))
        End If
    End Sub

    Private Function ImportGeneralBinding(root As JsonElement, targetId As String, overwriteExisting As Boolean, aliases As IEnumerable(Of String)) As Integer
        Dim current = GetGenValue(targetId)
        If Not overwriteExisting AndAlso Not String.IsNullOrWhiteSpace(current) Then Return 0

        Dim found As String = Nothing
        If Not TryFindBindingValue(root, aliases, found) Then Return 0

        Dim normalized = HotkeyText.Normalize(found)
        If String.IsNullOrWhiteSpace(normalized) Then Return 0

        SetGenValue(targetId, normalized)
        Return 1
    End Function

    Private Function ImportChatBinding(root As JsonElement, overwriteExisting As Boolean, aliases As IEnumerable(Of String)) As Integer
        If Not overwriteExisting AndAlso Not String.IsNullOrWhiteSpace(_s.ChatOpenRaw) Then Return 0

        Dim found As String = Nothing
        If Not TryFindBindingValue(root, aliases, found) Then Return 0

        Dim normalized = HotkeyText.Normalize(ExtractHotkeyFromBindingPath(found))
        If String.IsNullOrWhiteSpace(normalized) Then Return 0

        _s.ChatOpenRaw = normalized
        _s.ChatSendable = HotkeyText.ToSendable(normalized)
        Ini.Write("GLOBAL", "chat_open", _s.ChatOpenRaw)
        Return 1
    End Function

    Private Shared Function ExtractHotkeyFromBindingPath(raw As String) As String
        If String.IsNullOrWhiteSpace(raw) Then Return raw
        Dim value = raw.Trim()
        If String.Equals(value, "DontShowBinding", StringComparison.OrdinalIgnoreCase) Then Return ""
        If value.StartsWith("<", StringComparison.Ordinal) AndAlso value.Contains(">/") Then
            Dim slash = value.LastIndexOf("/"c)
            If slash >= 0 AndAlso slash < value.Length - 1 Then
                Return value.Substring(slash + 1)
            End If
        End If
        Return value
    End Function

    Private Shared Function TryFindBindingValue(root As JsonElement, aliases As IEnumerable(Of String), ByRef value As String) As Boolean
        Dim normalizedAliases = New HashSet(Of String)(aliases.Select(Function(x) NormalizeJsonKey(x)), StringComparer.OrdinalIgnoreCase)
        Dim stack As New Stack(Of JsonElement)()
        stack.Push(root)

        While stack.Count > 0
            Dim current = stack.Pop()
            Select Case current.ValueKind
                Case JsonValueKind.Object
                    Dim props = New Dictionary(Of String, JsonElement)(StringComparer.OrdinalIgnoreCase)
                    For Each p In current.EnumerateObject()
                        props(NormalizeJsonKey(p.Name)) = p.Value
                    Next

                    For Each kv In props
                        If normalizedAliases.Contains(kv.Key) AndAlso kv.Value.ValueKind = JsonValueKind.String Then
                            Dim candidate = kv.Value.GetString()
                            If Not String.IsNullOrWhiteSpace(candidate) AndAlso
                               Not String.Equals(candidate.Trim(), "DontShowBinding", StringComparison.OrdinalIgnoreCase) Then
                                value = candidate
                                Return True
                            End If
                        End If
                    Next

                    Dim actionName As String = Nothing
                    For Each key In {"action", "name", "id", "command"}
                        Dim v As JsonElement
                        If props.TryGetValue(key, v) AndAlso v.ValueKind = JsonValueKind.String Then
                            actionName = NormalizeJsonKey(v.GetString())
                            Exit For
                        End If
                    Next
                    If actionName IsNot Nothing AndAlso normalizedAliases.Contains(actionName) Then
                        For Each key In {"hotkey", "shortcut", "binding", "key", "value", "primary", "path"}
                            Dim v As JsonElement
                            If props.TryGetValue(key, v) AndAlso v.ValueKind = JsonValueKind.String Then
                                Dim candidate = v.GetString()
                                If Not String.IsNullOrWhiteSpace(candidate) AndAlso
                                   Not String.Equals(candidate.Trim(), "DontShowBinding", StringComparison.OrdinalIgnoreCase) Then
                                    value = candidate
                                    Return True
                                End If
                            End If
                        Next
                    End If

                    For Each p In current.EnumerateObject()
                        If p.Value.ValueKind = JsonValueKind.String Then
                            Dim s = p.Value.GetString()
                            If Not String.IsNullOrWhiteSpace(s) Then
                                Dim t = s.Trim()
                                If (t.StartsWith("{", StringComparison.Ordinal) AndAlso t.EndsWith("}", StringComparison.Ordinal)) OrElse
                                   (t.StartsWith("[", StringComparison.Ordinal) AndAlso t.EndsWith("]", StringComparison.Ordinal)) Then
                                    Try
                                        Using nestedDoc = JsonDocument.Parse(t)
                                            stack.Push(nestedDoc.RootElement.Clone())
                                        End Using
                                    Catch
                                        ' ignore malformed nested JSON strings
                                    End Try
                                End If
                            End If
                        End If
                        stack.Push(p.Value)
                    Next

                Case JsonValueKind.Array
                    For Each item In current.EnumerateArray()
                        stack.Push(item)
                    Next
            End Select
        End While

        value = Nothing
        Return False
    End Function

    Private Shared Function NormalizeJsonKey(raw As String) As String
        If String.IsNullOrWhiteSpace(raw) Then Return ""
        Dim sb As New StringBuilder(raw.Length)
        For Each c In raw.ToLowerInvariant()
            If Char.IsLetterOrDigit(c) Then
                sb.Append(c)
            End If
        Next
        Return sb.ToString()
    End Function

    Private Sub SetGen(id As String)
        Dim cur = GetGenValue(id)
        Dim picked = PromptHotkey(cur)
        If picked Is Nothing Then Return
        Dim normalized = HotkeyText.Normalize(picked)
        If Not ResolveHotkeyAssignmentConflict("Général — " & GeneralHotkeyLabel(id), normalized, "gen", id, Nothing) Then Return
        SetGenValue(id, normalized)
        ApplyGenButtonsText()
        BindAllHotkeys()
        WarnConflict(GetGenValue(id))
    End Sub

    Private Function GetGenValue(id As String) As String
        Select Case id
            Case "open" : Return _s.HK_Open
            Case "refresh" : Return _s.HK_Refresh
            Case "reinvite" : Return _s.HK_ReInvite
            Case "prev_team1" : Return _s.HK_PrevTeam1
            Case "next_team1" : Return _s.HK_NextTeam1
            Case "prev_team2" : Return _s.HK_PrevTeam2
            Case "next_team2" : Return _s.HK_NextTeam2
            Case "chat_open" : Return _s.ChatOpenRaw
        End Select
        Return ""
    End Function

    Private Sub SetGenValue(id As String, v As String)
        Select Case id
            Case "open" : _s.HK_Open = v
            Case "refresh" : _s.HK_Refresh = v
            Case "reinvite" : _s.HK_ReInvite = v
            Case "prev_team1" : _s.HK_PrevTeam1 = v
            Case "next_team1" : _s.HK_NextTeam1 = v
            Case "prev_team2" : _s.HK_PrevTeam2 = v
            Case "next_team2" : _s.HK_NextTeam2 = v
            Case "chat_open"
                _s.ChatOpenRaw = v
                _s.ChatSendable = HotkeyText.ToSendable(v)
                Ini.Write("GLOBAL", "chat_open", _s.ChatOpenRaw)
                Return
        End Select
        Ini.Write("HKGEN", id, v)
    End Sub

    Private Sub PickChat()
        SetGen("chat_open")
        ApplyGameButtonsText()
    End Sub

    Private Function PromptHotkey(initial As String) As String
        Return PromptHotkeyInline(initial)
    End Function

    Private Function PromptHotkeyInline(initial As String) As String
        _hotkeyCaptureCurrent = HotkeyText.Normalize(If(initial, ""))
        If String.IsNullOrWhiteSpace(_hotkeyCaptureCurrent) Then _hotkeyCaptureCurrent = ""
        _hotkeyCaptureResult = ""
        _hotkeyCaptureActive = True
        _hotkeyCaptureListening = False
        Try
            _hk.Clear()
        Catch
        End Try
        UpdateHotkeyCaptureDisplay()
        UpdateHotkeyCaptureListeningVisual()
        HotkeyCaptureOverlay.Visibility = Visibility.Visible
        HotkeyCaptureOverlay.Focusable = True

        _hotkeyCaptureFrame = New Threading.DispatcherFrame()
        Threading.Dispatcher.PushFrame(_hotkeyCaptureFrame)
        Return _hotkeyCaptureResult
    End Function

    Private Sub UpdateHotkeyCaptureDisplay()
        If TxtHotkeyCaptureCurrent Is Nothing Then Return
        TxtHotkeyCaptureCurrent.Text = "Raccourci : " & If(String.IsNullOrWhiteSpace(_hotkeyCaptureCurrent), "—", HotkeyText.Pretty(_hotkeyCaptureCurrent))
        If TxtHotkeyCaptureHint Is Nothing Then Return
        If _hotkeyCaptureListening Then
            TxtHotkeyCaptureHint.Text = "En écoute... Appuie sur la combinaison, ou Esc pour quitter l'écoute."
            TxtHotkeyCaptureHint.Foreground = New SolidColorBrush(Color.FromRgb(&HE5, &HEC, &HF8))
            If TxtHotkeyCaptureRec IsNot Nothing Then TxtHotkeyCaptureRec.Foreground = New SolidColorBrush(Color.FromRgb(&HFF, &H88, &H88))
            If HotkeyCaptureRecDot IsNot Nothing Then HotkeyCaptureRecDot.Fill = New SolidColorBrush(Color.FromRgb(&HFF, &H62, &H62))
            If HotkeyCaptureRecBadge IsNot Nothing Then
                HotkeyCaptureRecBadge.BorderBrush = New SolidColorBrush(Color.FromRgb(&HCF, &HA1, &H2A))
                HotkeyCaptureRecBadge.Background = New SolidColorBrush(Color.FromRgb(&H31, &H29, &H1B))
                HotkeyCaptureRecBadge.Effect = New System.Windows.Media.Effects.DropShadowEffect With {
                    .BlurRadius = 10,
                    .ShadowDepth = 0,
                    .Color = Color.FromRgb(&HFF, &H73, &H73),
                    .Opacity = 0.7
                }
            End If
        Else
            TxtHotkeyCaptureHint.Text = "Clique dans le champ ou appuie sur une touche pour commencer."
            TxtHotkeyCaptureHint.Foreground = New SolidColorBrush(Color.FromRgb(&HC2, &HCC, &HD9))
            If TxtHotkeyCaptureRec IsNot Nothing Then TxtHotkeyCaptureRec.Foreground = New SolidColorBrush(Color.FromRgb(&H9A, &HA8, &HBC))
            If HotkeyCaptureRecDot IsNot Nothing Then HotkeyCaptureRecDot.Fill = New SolidColorBrush(Color.FromRgb(&H7B, &H87, &H99))
            If HotkeyCaptureRecBadge IsNot Nothing Then
                HotkeyCaptureRecBadge.BorderBrush = New SolidColorBrush(Color.FromRgb(&H3A, &H45, &H58))
                HotkeyCaptureRecBadge.Background = New SolidColorBrush(Color.FromRgb(&H25, &H2C, &H39))
                HotkeyCaptureRecBadge.Effect = Nothing
            End If
        End If
    End Sub

    Private Sub UpdateHotkeyCaptureListeningVisual()
        If HotkeyCaptureField Is Nothing Then Return

        If _hotkeyCaptureListening Then
            HotkeyCaptureField.BorderBrush = TryCast(FindResource("AccentGoldBrush"), Brush)
            HotkeyCaptureField.Effect = New System.Windows.Media.Effects.DropShadowEffect With {
                .BlurRadius = 26,
                .ShadowDepth = 0,
                .Color = Color.FromRgb(&HE7, &HBD, &H52),
                .Opacity = 1.0
            }
        Else
            HotkeyCaptureField.BorderBrush = Brushes.Transparent
            HotkeyCaptureField.Background = New SolidColorBrush(Color.FromRgb(&H20, &H26, &H2E))
            HotkeyCaptureField.Effect = Nothing
        End If
    End Sub

    Private Sub ActivateHotkeyCaptureListening()
        If Not _hotkeyCaptureActive OrElse _hotkeyCaptureListening Then Return
        _hotkeyCaptureListening = True
        UpdateHotkeyCaptureListeningVisual()
        UpdateHotkeyCaptureDisplay()
        HotkeyCaptureOverlay.Focus()
    End Sub

    Private Sub CloseHotkeyCapture(accepted As Boolean)
        _hotkeyCaptureResult = If(accepted, _hotkeyCaptureCurrent, "")
        _hotkeyCaptureActive = False
        _hotkeyCaptureListening = False
        UpdateHotkeyCaptureListeningVisual()
        HotkeyCaptureOverlay.Visibility = Visibility.Collapsed
        Try
            BindAllHotkeys()
        Catch
        End Try
        If _hotkeyCaptureFrame IsNot Nothing Then
            _hotkeyCaptureFrame.Continue = False
            _hotkeyCaptureFrame = Nothing
        End If
    End Sub

    Private Sub HotkeyCaptureOk_Click(sender As Object, e As RoutedEventArgs)
        CloseHotkeyCapture(True)
    End Sub

    Private Sub HotkeyCaptureCancel_Click(sender As Object, e As RoutedEventArgs)
        CloseHotkeyCapture(False)
    End Sub

    Private Sub HotkeyCaptureClear_Click(sender As Object, e As RoutedEventArgs)
        ActivateHotkeyCaptureListening()
        _hotkeyCaptureCurrent = ""
        UpdateHotkeyCaptureDisplay()
    End Sub

    Private Sub HotkeyCaptureFKey_Click(sender As Object, e As RoutedEventArgs)
        ActivateHotkeyCaptureListening()
        Dim b = TryCast(sender, Button)
        If b Is Nothing Then Return
        Dim v = TryCast(b.Tag, String)
        If String.IsNullOrWhiteSpace(v) Then Return
        _hotkeyCaptureCurrent = HotkeyText.Normalize(v)
        UpdateHotkeyCaptureDisplay()
    End Sub

    Private Sub HotkeyCaptureField_Click(sender As Object, e As MouseButtonEventArgs)
        If Not _hotkeyCaptureActive Then Return
        ActivateHotkeyCaptureListening()
        e.Handled = True
    End Sub

    Private Sub HotkeyCapture_PreviewKeyDown(sender As Object, e As KeyEventArgs)
        If Not _hotkeyCaptureActive AndAlso TryToastPreviewHotkeys(e) Then Return
        If Not _hotkeyCaptureActive Then Return
        If e Is Nothing Then Return

        Dim k = If(e.Key = Key.System, e.SystemKey, e.Key)
        If k = Key.Escape AndAlso Not _hotkeyCaptureListening Then
            CloseHotkeyCapture(False)
            e.Handled = True
            Return
        End If
        If Not _hotkeyCaptureListening Then ActivateHotkeyCaptureListening()
        If k = Key.Escape Then
            _hotkeyCaptureListening = False
            UpdateHotkeyCaptureListeningVisual()
            UpdateHotkeyCaptureDisplay()
            e.Handled = True
            Return
        End If
        If k = Key.Enter Then
            CloseHotkeyCapture(True)
            e.Handled = True
            Return
        End If

        If k = Key.LeftCtrl OrElse k = Key.RightCtrl OrElse
           k = Key.LeftAlt OrElse k = Key.RightAlt OrElse
           k = Key.LeftShift OrElse k = Key.RightShift OrElse
           k = Key.LWin OrElse k = Key.RWin Then
            e.Handled = True
            Return
        End If

        Dim token = KeyToHotkeyToken(k)
        If String.IsNullOrWhiteSpace(token) Then Return

        Dim parts As New List(Of String)
        If (Keyboard.Modifiers And ModifierKeys.Control) <> 0 Then parts.Add("Ctrl")
        If (Keyboard.Modifiers And ModifierKeys.Alt) <> 0 Then parts.Add("Alt")
        If (Keyboard.Modifiers And ModifierKeys.Shift) <> 0 Then parts.Add("Shift")
        If (Keyboard.Modifiers And ModifierKeys.Windows) <> 0 Then parts.Add("Win")
        parts.Add(token)

        _hotkeyCaptureCurrent = HotkeyText.Normalize(String.Join("+", parts))
        UpdateHotkeyCaptureDisplay()
        e.Handled = True
    End Sub

#If DEBUG Then
    ''' <summary> Aperçu des toasts : Ctrl+Maj+1 (info), 2 (succès), 3 (avertissement), 4 (erreur). Uniquement en build Debug. </summary>
    Private Function TryToastPreviewHotkeys(e As KeyEventArgs) As Boolean
        If e Is Nothing Then Return False
        If (Keyboard.Modifiers And (ModifierKeys.Control Or ModifierKeys.Shift)) <> (ModifierKeys.Control Or ModifierKeys.Shift) Then Return False
        Dim k = If(e.Key = Key.System, e.SystemKey, e.Key)
        Select Case k
            Case Key.D1
                ShowToast("Aperçu — info.", StatusKind.Info)
            Case Key.D2
                ShowToast("Aperçu — succès.", StatusKind.Success)
            Case Key.D3
                ShowToast("Aperçu — avertissement.", StatusKind.Warning)
            Case Key.D4
                ShowToast("Aperçu — erreur.", StatusKind.Error)
            Case Else
                Return False
        End Select
        e.Handled = True
        Return True
    End Function
#Else
    Private Shared Function TryToastPreviewHotkeys(e As KeyEventArgs) As Boolean
        Return False
    End Function
#End If

    Private Shared Function KeyToHotkeyToken(k As Key) As String
        If k >= Key.A AndAlso k <= Key.Z Then Return k.ToString().ToUpperInvariant()
        If k >= Key.D0 AndAlso k <= Key.D9 Then Return (CInt(k) - CInt(Key.D0)).ToString()
        If k >= Key.NumPad0 AndAlso k <= Key.NumPad9 Then Return (CInt(k) - CInt(Key.NumPad0)).ToString()
        If k >= Key.F1 AndAlso k <= Key.F24 Then Return k.ToString().ToUpperInvariant()

        Select Case k
            Case Key.Back : Return "Backspace"
            Case Key.Enter : Return "Enter"
            Case Key.Escape : Return "Esc"
            Case Key.Space : Return "Space"
            Case Key.Tab : Return "Tab"
        End Select
        Return ""
    End Function

    Private Sub WarnConflict(normKey As String)
        RefreshHotkeyConflicts(showStatus:=True)
        If String.IsNullOrWhiteSpace(normKey) Then Return
        Dim unused = normKey
    End Sub

    Private Sub RefreshHotkeyConflicts(Optional showStatus As Boolean = False)
        Dim usage = BuildHotkeyUsageMap()
        Dim duplicateKeys = usage.
            Where(Function(kv) kv.Value.Count >= 2).
            Select(Function(kv) kv.Key).
            ToHashSet(StringComparer.OrdinalIgnoreCase)

        UpdateGeneralHotkeyConflictIndicators(duplicateKeys, usage)

        For Each item In _rows
            Dim key = HotkeyText.Normalize(item.EffectiveHotkey)
            item.IsHotkeyConflict = Not String.IsNullOrWhiteSpace(key) AndAlso duplicateKeys.Contains(key)
        Next

        If showStatus AndAlso duplicateKeys.Count > 0 Then
            SetStatus("Certains raccourcis sont utilisés plusieurs fois. Survole l'icône warning pour voir où.", StatusKind.Warning)
        End If
    End Sub

    Private Function BuildHotkeyUsageMap() As Dictionary(Of String, List(Of String))
        Dim usage = New Dictionary(Of String, List(Of String))(StringComparer.OrdinalIgnoreCase)
        Dim add = Sub(raw As String, label As String)
                      Dim key = HotkeyText.Normalize(raw)
                      If String.IsNullOrWhiteSpace(key) Then Return
                      If Not usage.ContainsKey(key) Then usage(key) = New List(Of String)
                      usage(key).Add(label)
                  End Sub

        add(_s.HK_Open, "Général — Afficher SquadMaster")
        add(_s.HK_Refresh, "Général — Rafraîchir")
        add(_s.HK_ReInvite, "Général — Ré-inviter")
        add(_s.HK_PrevTeam1, "Switch — Précédent Team 1")
        add(_s.HK_NextTeam1, "Switch — Suivant Team 1")
        add(_s.HK_PrevTeam2, "Switch — Précédent Team 2")
        add(_s.HK_NextTeam2, "Switch — Suivant Team 2")

        For i = 0 To _s.Accounts.Count - 1
            Dim a = _s.Accounts(i)
            If Not WindowService.IsLikelyCharacterConnected(a.Name) Then Continue For
            add(ResolveAccountHotkey(a, i), "Perso — " & a.Name)
        Next

        Return usage
    End Function

    Private Sub UpdateGeneralHotkeyConflictIndicators(duplicateKeys As HashSet(Of String), usage As Dictionary(Of String, List(Of String)))
        SetConflictIndicator(BtnHkOpen, WarnHkOpen, _s.HK_Open, "Général — Afficher SquadMaster", duplicateKeys, usage)
        SetConflictIndicator(BtnHkRefresh, WarnHkRefresh, _s.HK_Refresh, "Général — Rafraîchir", duplicateKeys, usage)
        SetConflictIndicator(BtnHkRe, WarnHkRe, _s.HK_ReInvite, "Général — Ré-inviter", duplicateKeys, usage)
        SetConflictIndicator(BtnHkPrevTeam1, WarnHkPrevTeam1, _s.HK_PrevTeam1, "Switch — Précédent Team 1", duplicateKeys, usage)
        SetConflictIndicator(BtnHkNextTeam1, WarnHkNextTeam1, _s.HK_NextTeam1, "Switch — Suivant Team 1", duplicateKeys, usage)
        SetConflictIndicator(BtnHkPrevTeam2, WarnHkPrevTeam2, _s.HK_PrevTeam2, "Switch — Précédent Team 2", duplicateKeys, usage)
        SetConflictIndicator(BtnHkNextTeam2, WarnHkNextTeam2, _s.HK_NextTeam2, "Switch — Suivant Team 2", duplicateKeys, usage)
    End Sub

    Private Sub SetConflictIndicator(targetButton As Button,
                                     indicator As FrameworkElement,
                                     hotkeyValue As String,
                                     currentLabel As String,
                                     duplicateKeys As HashSet(Of String),
                                     usage As Dictionary(Of String, List(Of String)))
        If indicator Is Nothing OrElse targetButton Is Nothing Then Return

        Dim defaultBorder = TryCast(FindResource("BorderBrush"), Brush)
        Dim conflictBorder = TryCast(FindResource("AccentRedBrush"), Brush)
        Dim normalized = HotkeyText.Normalize(hotkeyValue)
        If String.IsNullOrWhiteSpace(normalized) OrElse Not duplicateKeys.Contains(normalized) Then
            indicator.Visibility = Visibility.Collapsed
            targetButton.BorderBrush = defaultBorder
            Return
        End If

        indicator.Visibility = Visibility.Visible
        targetButton.BorderBrush = If(conflictBorder, defaultBorder)
        targetButton.BorderThickness = New Thickness(1)
        Dim labels As List(Of String) = Nothing
        If usage.TryGetValue(normalized, labels) AndAlso labels IsNot Nothing AndAlso labels.Count > 0 Then
            Dim otherLabels = labels.
                Where(Function(x) Not String.Equals(x, currentLabel, StringComparison.OrdinalIgnoreCase)).
                Distinct(StringComparer.OrdinalIgnoreCase).
                ToList()
            Dim usedBy = If(otherLabels.Count > 0, otherLabels, labels)
            indicator.ToolTip = "Utilisé par " & String.Join(", ", usedBy)
        Else
            indicator.ToolTip = "Utilisé par une autre action"
        End If
    End Sub

End Class
