' File: Presentation/WinForms/SquadMasterForm.Core.vb — INI, détection, actions, hotkeys, capture, persistance fenêtre.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Text
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Diagnostics
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading.Tasks
Partial Public Class SquadMasterForm


#Region "INI / persistence"

    Private Sub LoadFromIni()
        Dim rawInv = Ini.Read("SPEED", "invites", AppState.DefaultSpeedProfileLabel)
        _s.SpeedInvites = AppState.NormalizeStoredSpeedLabel(rawInv)
        If Not String.Equals(_s.SpeedInvites, rawInv, StringComparison.Ordinal) Then Ini.Write("SPEED", "invites", _s.SpeedInvites)
        Dim rawAf = Ini.Read("SPEED", "autofollow", AppState.DefaultSpeedProfileLabel)
        _s.SpeedAutoFollow = AppState.NormalizeStoredSpeedLabel(rawAf)
        If Not String.Equals(_s.SpeedAutoFollow, rawAf, StringComparison.Ordinal) Then Ini.Write("SPEED", "autofollow", _s.SpeedAutoFollow)
        _cbSpeedInv.Text = _s.SpeedInvites
        _cbSpeedAF.Text = _s.SpeedAutoFollow

        _s.ChatOpenRaw = Ini.Read("GLOBAL", "chat_open", _s.ChatOpenRaw)
        _s.AutoFollowRaw = Ini.Read("GLOBAL", "autofollow_key", _s.AutoFollowRaw)
        _s.ChatSendable = If(String.IsNullOrWhiteSpace(_s.ChatOpenRaw), "{Backspace}", ToSendable(_s.ChatOpenRaw))
        _s.AutoFollowSendable = If(String.IsNullOrWhiteSpace(_s.AutoFollowRaw), "^w", ToSendable(_s.AutoFollowRaw))

        _s.HK_Open = Ini.Read("HKGEN", "open", _s.HK_Open)
        _s.HK_Refresh = Ini.Read("HKGEN", "refresh", _s.HK_Refresh)
        _s.HK_ReInvite = Ini.Read("HKGEN", "reinvite", _s.HK_ReInvite)
        _s.HK_AutoFollow = Ini.Read("HKGEN", "autofollow", _s.HK_AutoFollow)
        _s.HK_Prev = Ini.Read("HKGEN", "prev", _s.HK_Prev)
        _s.HK_Next = Ini.Read("HKGEN", "next", _s.HK_Next)

        _s.CurrentMain = Ini.Read("GLOBAL", "main", "")
        _s.DofusClientKind = DofusClientKindIni.Parse(Ini.Read("GLOBAL", "dofus_client", "unity"))
        _lblMain.Text = If(String.IsNullOrWhiteSpace(_s.CurrentMain), "—", "★ " & _s.CurrentMain)
    End Sub

    Private Sub SaveAccount(acc As Account)
        _coordinator.SaveAccount(acc)
    End Sub

#End Region

#Region "Detect / sort"

    Private Sub DetectWindows()
        _coordinator.DetectWindows()
    End Sub

    Private Sub SortAccounts()
        _coordinator.SortAccounts()
    End Sub

#End Region

#Region "Actions"

    Private Sub RefreshAll()
        Try
            _lblStatus.Text = "Rafraîchissement…"
            DetectWindows()
            _lblMain.Text = If(String.IsNullOrWhiteSpace(_s.CurrentMain), "—", "★ " & _s.CurrentMain)
            BuildRows()
            _lblStatus.Text = "Fenêtres détectées : " & _s.Accounts.Count.ToString()
            UnbindAccountHotkeys()
        Catch ex As Exception
            ShowError("RefreshAll()", ex)
        End Try
    End Sub

    Private Async Sub DoInviteFromSelection()
        Try
            Dim wasTop = Me.TopMost
            Me.TopMost = False
            Try
                Dim result = Await _coordinator.InviteFromSelectionAsync(Me.Handle)
                If Not result.Success Then
                    MessageBox.Show(result.UserMessage, "Inviter")
                    Return
                End If

                _lblStatus.Text = "Invites envoyees (" & result.AffectedCount.ToString() & ")"
            Finally
                Me.TopMost = wasTop
            End Try
        Catch ex As Exception
            ShowError("Inviter", ex)
        End Try
    End Sub

    Private Async Sub DoReInviteLast()
        Try
            Dim wasTop = Me.TopMost
            Me.TopMost = False
            Try
                Dim result = Await _coordinator.ReInviteLastAsync(Me.Handle)
                If Not result.Success Then
                    MessageBox.Show(result.UserMessage, "Re-inviter")
                    Return
                End If

                BuildRows()
                _lblStatus.Text = "Re-invites envoyees (" & result.AffectedCount.ToString() & ")"
            Finally
                Me.TopMost = wasTop
            End Try
        Catch ex As Exception
            ShowError("Ré-inviter dernière sélection", ex)
        End Try
    End Sub

    Private Sub DoAutoFollow()
        Try
            Dim result = _coordinator.AutoFollow()
            If Not result.Success Then
                MessageBox.Show(result.UserMessage, "Auto-follow")
                Return
            End If
            _lblStatus.Text = "Auto-follow envoye (" & result.AffectedCount.ToString() & ")"
        Catch ex As Exception
            ShowError("Auto-follow", ex)
        End Try
    End Sub

    Private Sub SetMain(a As Account)
        _coordinator.SetMain(a)
        _lblMain.Text = "★ " & _s.CurrentMain
        SortAccounts()
        BuildRows()
        _lblStatus.Text = "Main → " & _s.CurrentMain
    End Sub

    Private Sub ToggleSelectAll()
        Dim needCheck = _s.Accounts.Any(Function(ac) Not ac.Selected)
        For Each a In _s.Accounts
            a.Selected = needCheck
            SaveAccount(a)
        Next
        BuildRows()
    End Sub

    Private Sub ToggleAllActive()
        Dim allOn = _s.Accounts.All(Function(ac) ac.Active)
        For Each a In _s.Accounts
            a.Active = Not allOn
            SaveAccount(a)
        Next
        BuildRows()
    End Sub

#End Region

#Region "Hotkeys"

    Private Sub BindAllHotkeys()
        _hk.Clear()
        _hk.Register(_s.HK_Open, Sub() OpenGuiFromHotkey())
        _hk.Register(_s.HK_Refresh, Sub() SafeRun(AddressOf RefreshAll, "RefreshAll (hotkey)"))
        _hk.Register(_s.HK_ReInvite, Sub() SafeRun(Sub() DoReInviteLast(), "ReInvite (hotkey)"))
        _hk.Register(_s.HK_AutoFollow, Sub() SafeRun(AddressOf DoAutoFollow, "AutoFollow (hotkey)"))

        _hk.Register(_s.HK_Prev,
                     Sub()
                         WindowService.FocusPrevInHandleOrder(OrderedActiveHandles(), _s.DofusClientKind)
                     End Sub)
        _hk.Register(_s.HK_Next,
                     Sub()
                         WindowService.FocusNextInHandleOrder(OrderedActiveHandles(), _s.DofusClientKind)
                     End Sub)

        For Each a In _s.Accounts
            If String.IsNullOrWhiteSpace(a.Hotkey) Then Continue For
            Dim name = a.Name
            _hk.Register(a.Hotkey, Sub() ActivateByName(name))
        Next
        Log.Info("Hotkeys enregistrés.")
    End Sub

    Private Sub UnbindAccountHotkeys()
        ' généraux conservés
    End Sub

    Private Sub ActivateByName(name As String)
        If Visible Then Return
        Dim a = _s.Accounts.FirstOrDefault(Function(x) x.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
        If a Is Nothing Then Return
        WindowService.BringToFront(a.Hwnd)
    End Sub

#End Region

#Region "Hotkey capture / Pretty helpers"

    Private Function PromptHotkey(initial As String) As String
        Using dlg As New HotkeyCaptureForm()
            If Not String.IsNullOrWhiteSpace(initial) Then
                dlg.ResultCombo = initial
            End If
            Dim dr = dlg.ShowDialog(Me)
            If dr = DialogResult.OK Then
                Return dlg.ResultCombo
            End If
            Return ""
        End Using
    End Function

    Private Sub SetGen(id As String)
        Dim cur = GetGenValue(id)
        Dim picked = PromptHotkey(cur)
        If picked Is Nothing Then Return
        SetGenValue(id, Normalize(picked))
        ApplyGenButtonsText()
        BindAllHotkeys()
        WarnConflict(GetGenValue(id))
    End Sub

    Private Sub PickChat()
        Dim picked = PromptHotkey(_s.ChatOpenRaw)
        If picked Is Nothing Then Return
        _s.ChatOpenRaw = picked
        _s.ChatSendable = ToSendable(picked)
        Ini.Write("GLOBAL", "chat_open", _s.ChatOpenRaw)
        ApplyGameButtonsText()
    End Sub

    Private Sub PickAF()
        Dim picked = PromptHotkey(_s.AutoFollowRaw)
        If picked Is Nothing Then Return
        _s.AutoFollowRaw = picked
        _s.AutoFollowSendable = ToSendable(_s.AutoFollowRaw)
        Ini.Write("GLOBAL", "autofollow_key", _s.AutoFollowRaw)
        ApplyGameButtonsText()
    End Sub

    Private Sub ApplyGenButtonsText()
        _btnOpen.Text = Pretty(_s.HK_Open)
        _btnRefresh.Text = Pretty(_s.HK_Refresh)
        _btnRe.Text = Pretty(_s.HK_ReInvite)
        _btnAF.Text = Pretty(_s.HK_AutoFollow)
        _btnPrev.Text = Pretty(_s.HK_Prev)
        _btnNext.Text = Pretty(_s.HK_Next)
    End Sub

    Private Sub ApplyGameButtonsText()
        _btnChat.Text = If(String.IsNullOrWhiteSpace(_s.ChatOpenRaw),
                           Pretty("{Backspace}"),
                           Pretty(Normalize(_s.ChatOpenRaw)))
        _btnAFKey.Text = If(String.IsNullOrWhiteSpace(_s.AutoFollowRaw),
                            Pretty("^w"),
                            Pretty(Normalize(_s.AutoFollowRaw)))
    End Sub

    Private Function GetGenValue(id As String) As String
        Select Case id
            Case "open" : Return _s.HK_Open
            Case "refresh" : Return _s.HK_Refresh
            Case "reinvite" : Return _s.HK_ReInvite
            Case "autofollow" : Return _s.HK_AutoFollow
            Case "prev" : Return _s.HK_Prev
            Case "next" : Return _s.HK_Next
        End Select
        Return ""
    End Function

    Private Sub SetGenValue(id As String, v As String)
        Select Case id
            Case "open" : _s.HK_Open = v
            Case "refresh" : _s.HK_Refresh = v
            Case "reinvite" : _s.HK_ReInvite = v
            Case "autofollow" : _s.HK_AutoFollow = v
            Case "prev" : _s.HK_Prev = v
            Case "next" : _s.HK_Next = v
        End Select
        Ini.Write("HKGEN", id, v)
    End Sub

    Private Shared Function Normalize(hk As String) As String
        Return HotkeyText.Normalize(hk)
    End Function

    Private Shared Function Pretty(hk As String) As String
        Return HotkeyText.Pretty(hk)
    End Function

    Private Shared Function ToSendable(raw As String) As String
        Return HotkeyText.ToSendable(raw)
    End Function

    Private Sub WarnConflict(normKey As String)
        Dim all = New Dictionary(Of String, List(Of String))(StringComparer.OrdinalIgnoreCase)
        Dim add = Sub(k As String, label As String)
                      If String.IsNullOrWhiteSpace(k) Then Return
                      If Not all.ContainsKey(k) Then all(k) = New List(Of String)
                      all(k).Add(label)
                  End Sub

        add(_s.HK_Open, "Général — Afficher SquadMaster")
        add(_s.HK_Refresh, "Général — Rafraîchir")
        add(_s.HK_ReInvite, "Général — Ré-inviter")
        add(_s.HK_AutoFollow, "Général — Auto-follow")
        add(_s.HK_Prev, "Général — Précédent")
        add(_s.HK_Next, "Général — Suivant")
        For Each a In _s.Accounts : add(a.Hotkey, "Perso — " & a.Name) : Next

        Dim dups = all.Where(Function(kv) kv.Value.Count >= 2).ToList()
        If dups.Count > 0 Then
            Dim msg = "⚠️ Doublon(s) de raccourcis :" & vbCrLf & vbCrLf &
                      String.Join(vbCrLf, dups.Select(Function(kv) "  " & Pretty(kv.Key) & " → " & String.Join(", ", kv.Value)))
            MessageBox.Show(msg, "Conflits de hotkeys", MessageBoxButtons.OK, MessageBoxIcon.Warning)
        End If
    End Sub

#End Region

#Region "Help / Close / Lifecycle"

    Private Sub ShowHelp()
        Dim sb As New StringBuilder()
        sb.AppendLine("🪄 UTILISATION GÉNÉRALE").
            AppendLine("• Fenêtres détectées automatiquement ; une ligne = un personnage ; hotkeys par perso.")
        sb.AppendLine().
            AppendLine("🌟 LE MAIN").
            AppendLine("• Clique sur ★/☆ ou le nom pour définir le MAIN.")
        sb.AppendLine().
            AppendLine("✅ SÉLECTION & ACTIVATION").
            AppendLine("• ✓ cible l’invite ; Actif = participe aux actions. En-têtes pour (dé)cocher tout.")
        sb.AppendLine().
            AppendLine("💬 INVITER").
            AppendLine("• Le MAIN envoie /invite aux ✓ Actifs (hors MAIN).")
        sb.AppendLine().
            AppendLine("🧭 AUTO-FOLLOW").
            AppendLine("• Envoie la touche d’auto-follow à tous les Actifs hors MAIN.")
        sb.AppendLine().
            AppendLine("🧰 SUPPORT").
            AppendLine("• Utilise « Créer un paquet de support » pour générer un dossier/zip à envoyer.")
        MessageBox.Show(sb.ToString(), "Aide — SquadMaster")
    End Sub

    Private Sub AskClose()
        Dim r = MessageBox.Show(
            "Fermer la fenêtre pour activer les raccourcis, ou quitter complètement ?" & vbCrLf & vbCrLf &
            "Oui = Activer (fermer la fenêtre)" & vbCrLf &
            "Non = Quitter" & vbCrLf &
            "Annuler = Rester ouvert",
            "Fermer SquadMaster",
            MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question)

        If r = DialogResult.Yes Then
            Hide()
            BindAllHotkeys()
            _lblStatus.Text = "Raccourcis activés — fenêtre fermée."
        ElseIf r = DialogResult.No Then
            Application.Exit()
        End If
    End Sub

    Protected Overrides Sub WndProc(ByRef m As Message)
        If _hk IsNot Nothing AndAlso _hk.WndProcTranslate(m) Then
            MyBase.WndProc(m) : Return
        End If
        MyBase.WndProc(m)
    End Sub

    Protected Overrides Sub OnShown(e As EventArgs)
        MyBase.OnShown(e)
        BindAllHotkeys()
        EnsureAtLeastMinimum()
    End Sub

    Protected Overrides Sub OnFormClosed(e As FormClosedEventArgs)
        Try
            If _hk IsNot Nothing Then _hk.Clear()
        Finally
            _hk = Nothing
            SaveWindowBounds()
            MyBase.OnFormClosed(e)
        End Try
    End Sub

#End Region

#Region "Open GUI"

    Private Sub OpenGui()
        If Not Visible Then Show()
        Me.TopMost = True
        Foreground.ShowAndActivate(Me.Handle)
    End Sub

    Private Sub OpenGuiFromHotkey()
        If Me.InvokeRequired Then
            BeginInvoke(CType(Sub() OpenGui(), MethodInvoker))
        Else
            OpenGui()
        End If
    End Sub

#End Region

#Region "Persist window bounds"

    Private Sub LoadWindowBounds()
        Try
            Dim sL = Ini.Read(INI_SEC_WINDOW, "left", "")
            Dim sT = Ini.Read(INI_SEC_WINDOW, "top", "")
            Dim sW = Ini.Read(INI_SEC_WINDOW, "width", "")
            Dim sH = Ini.Read(INI_SEC_WINDOW, "height", "")
            Dim sMax = Ini.Read(INI_SEC_WINDOW, "max", "")
            Dim l As Integer, t As Integer, w As Integer, h As Integer
            If Integer.TryParse(sL, l) AndAlso Integer.TryParse(sT, t) AndAlso Integer.TryParse(sW, w) AndAlso Integer.TryParse(sH, h) Then
                Dim rect = New Rectangle(l, t, Math.Max(600, w), Math.Max(500, h))
                Dim anyVisible = Screen.AllScreens.Any(Function(sc) sc.WorkingArea.IntersectsWith(rect))
                If anyVisible Then
                    Me.StartPosition = FormStartPosition.Manual
                    Me.Bounds = rect
                End If
            End If
            If sMax = "1" Then Me.WindowState = FormWindowState.Maximized
        Catch ex As Exception
            Log.Warn("Chargement bounds fenetre echoue: " & ex.Message)
        End Try
    End Sub

    Private Sub SaveWindowBounds()
        Try
            Dim r As Rectangle = If(Me.WindowState = FormWindowState.Normal, Me.Bounds, Me.RestoreBounds)
            Ini.Write(INI_SEC_WINDOW, "left", r.Left.ToString())
            Ini.Write(INI_SEC_WINDOW, "top", r.Top.ToString())
            Ini.Write(INI_SEC_WINDOW, "width", r.Width.ToString())
            Ini.Write(INI_SEC_WINDOW, "height", r.Height.ToString())
            Ini.Write(INI_SEC_WINDOW, "max", If(Me.WindowState = FormWindowState.Maximized, "1", "0"))
        Catch ex As Exception
            Log.Warn("Sauvegarde bounds fenetre echoue: " & ex.Message)
        End Try
    End Sub

#End Region

#Region "Export support"

    ''' <summary>Crée un dossier de support et affiche un message.</summary>
    Private Sub OnExportSupport()
        Try
            Dim folder = SupportPackage.CreateSupportFolder()
            MessageBox.Show("Dossier créé : " & folder, "Export support", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            ShowError("Création du paquet de support", ex)
        End Try
    End Sub

#End Region
End Class

