' File: Presentation/Wpf/MainWindow.SquadWorkflow.vb — détection fenêtres Dofus, grille, invite, enregistrement hotkeys globaux.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Diagnostics
Imports System.Globalization
Imports System.Linq
Imports System.Threading.Tasks
Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Interop
Imports System.Windows.Media
Imports System.Windows.Threading
Imports WF = System.Windows.Forms

Partial Public Class MainWindow
    Private Sub DetectWindows()
        ' Saisie initiative en cours : le modèle n'est pas à jour tant que le focus ne quitte pas la cellule.
        FlushPendingInitiativeEdits(persistIni:=True, doReorder:=False)

        Dim prev = _s.Accounts.ToDictionary(Function(x) x.Name.ToLowerInvariant())
        _s.Accounts.Clear()
        _windowOrderByName.Clear()
        Dim usedNames As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim orderIndex As Integer = 0

        For Each w In WindowService.ListDofusWindows(_s.DofusClientKind)
            Dim baseName = WindowService.ExtractNameFromTitle(w.title)
            If String.IsNullOrWhiteSpace(baseName) Then Continue For
            Dim nm = MakeUniqueWindowName(baseName, usedNames)

            Dim matchedPrev As Boolean = prev.ContainsKey(nm.ToLowerInvariant())
            Dim a As Account
            If matchedPrev Then
                Dim p = prev(nm.ToLowerInvariant())
                a = New Account With {
                    .Name = p.Name,
                    .Initiative = p.Initiative,
                    .Hotkey = p.Hotkey,
                    .FaceIcon = p.FaceIcon,
                    .Team = If(p.Team = 2, 2, 1),
                    .Selected = p.Selected,
                    .IsMain = (p.Name = _s.CurrentMain)
                }
            Else
                a = New Account With {.Name = nm, .Team = 1, .IsMain = (nm = _s.CurrentMain)}
            End If

            a.Hwnd = w.h
            Dim iniI = Ini.ReadAccountIni(a.Name, "initiative", "")
            ' Ne pas écraser l'état mémoire (saisie / flush) par une valeur INI plus ancienne pour un perso déjà suivi.
            If iniI <> "" AndAlso Not matchedPrev Then a.Initiative = Integer.Parse(iniI)
            Dim hk = Ini.ReadAccountIni(a.Name, "hotkey", "")
            If hk <> "" Then a.Hotkey = hk
            Dim faceIcon = Ini.ReadAccountIni(a.Name, "face_icon", "")
            If Not String.IsNullOrWhiteSpace(faceIcon) Then
                a.FaceIcon = faceIcon.Trim()
            End If
            Dim teamRaw = Ini.ReadAccountIni(a.Name, "team", "")
            If String.IsNullOrWhiteSpace(teamRaw) Then
                a.Team = If(Ini.ReadAccountIni(a.Name, "active", "1") = "1", 1, 2)
            Else
                Dim teamParsed As Integer
                If Integer.TryParse(teamRaw, teamParsed) AndAlso (teamParsed = 1 OrElse teamParsed = 2) Then
                    a.Team = teamParsed
                Else
                    a.Team = 1
                End If
            End If
            a.Selected = (Ini.ReadAccountIni(a.Name, "selected", If(a.Selected, "1", "0")) = "1")
            If Not WindowService.IsLikelyCharacterConnected(a.Name) Then
                ApplyPlaceholderAccountDefaults(a)
            End If
            _s.Accounts.Add(a)
            _windowOrderByName(nm) = orderIndex
            orderIndex += 1
        Next
        SortAccounts()
        Dim connected = _s.Accounts.Where(Function(a) WindowService.IsLikelyCharacterConnected(a.Name)).Count()
        Log.Info("DetectWindows completed — total=" & _s.Accounts.Count.ToString() & " connected=" & connected.ToString())
    End Sub

    Private Sub SortAccounts()
        Dim all = _s.Accounts.ToList()
        Dim hasDetected = all.Any(Function(a) WindowService.IsLikelyCharacterConnected(a.Name))
        Dim ordered = Function(src As List(Of Account)) src.
            OrderByDescending(Function(a) a.Initiative).
            ThenBy(Function(a) GetAccountWindowOrder(a)).
            ThenBy(Function(a) a.Name).
            ToList()
        If hasDetected Then
            Dim detected = ordered(all.Where(Function(a) WindowService.IsLikelyCharacterConnected(a.Name)).ToList())
            Dim undetected = ordered(all.Where(Function(a) Not WindowService.IsLikelyCharacterConnected(a.Name)).ToList())
            _s.Accounts = detected.Concat(undetected).ToList()
        Else
            _s.Accounts = ordered(all)
        End If
    End Sub

    Private Shared Function MakeUniqueWindowName(baseName As String, usedNames As HashSet(Of String)) As String
        Dim candidate = baseName.Trim()
        If usedNames.Add(candidate) Then Return candidate
        Dim suffix As Integer = 2
        Do
            candidate = baseName.Trim() & " (" & suffix.ToString() & ")"
            If usedNames.Add(candidate) Then Return candidate
            suffix += 1
        Loop
    End Function

    Private Function GetAccountWindowOrder(a As Account) As Integer
        If a Is Nothing Then Return Integer.MaxValue
        If a.Initiative > 0 Then Return Integer.MaxValue
        Dim idx As Integer
        If _windowOrderByName.TryGetValue(a.Name, idx) Then Return idx
        Return Integer.MaxValue
    End Function

    Private Shared Function FormatFenetresDetectees(count As Integer) As String
        Select Case count
            Case 0
                Return "Aucune fenêtre détectée"
            Case 1
                Return "1 fenêtre détectée"
            Case Else
                Return count.ToString() & " fenêtres détectées"
        End Select
    End Function

    Private Sub ApplyDetectStatusDot(windowCount As Integer)
        If DetectStatusDot Is Nothing Then Return
        If windowCount <= 0 Then
            DetectStatusDot.Fill = TryCast(FindResource("AccentRedBrush"), Brush)
        Else
            DetectStatusDot.Fill = TryCast(FindResource("AccentGreenBrush"), Brush)
        End If
    End Sub

    Private Shared Function FormatPersonnagesPrets(count As Integer) As String
        Select Case count
            Case 0
                Return "Aucun personnage prêt."
            Case 1
                Return "1 personnage prêt."
            Case Else
                Return count.ToString() & " personnages prêts."
        End Select
    End Function

    Private Sub RefreshAll()
        Try
            SetStatus("Rafraîchissement...", StatusKind.Info)
            Log.Info("RefreshAll started")
            DetectWindows()

            ' Par défaut : sélectionner uniquement les fenêtres avec un personnage détecté.
            For Each a In _s.Accounts
                a.Selected = WindowService.IsLikelyCharacterConnected(a.Name)
            Next

            RebuildRows()
            TxtDetect.Text = FormatFenetresDetectees(_s.Accounts.Count)
            ApplyDetectStatusDot(_s.Accounts.Count)
            UpdateLowAccountsHint()
            Dim ready = _s.Accounts.Where(Function(x) WindowService.IsLikelyCharacterConnected(x.Name)).Count()
            Dim readyStatus = FormatPersonnagesPrets(ready)
            SetStatus(readyStatus, StatusKind.Auto)
            ShowTrayTipIfNeeded("SquadMaster", readyStatus, WF.ToolTipIcon.Info, forceWhenVisible:=False)
            BindAllHotkeys()
            Log.Info("RefreshAll completed — status=""" & readyStatus & """")
        Catch ex As Exception
            ShowError("RefreshAll()", ex)
        End Try
    End Sub

    Private Sub UpdateLowAccountsHint()
        If LowAccountsHintBanner Is Nothing Then Return

        Dim count = _s.Accounts.Where(Function(x) WindowService.IsLikelyCharacterConnected(x.Name)).Count()
        If count >= 4 Then
            _lowAccountsHintDismissed = False
            LowAccountsHintBanner.Visibility = Visibility.Collapsed
            Return
        End If

        If SettingsPage IsNot Nothing AndAlso SettingsPage.Visibility = Visibility.Visible Then
            LowAccountsHintBanner.Visibility = Visibility.Collapsed
            Return
        End If

        If _lowAccountsHintDismissed Then
            LowAccountsHintBanner.Visibility = Visibility.Collapsed
            Return
        End If

        If TxtLowAccountsHintTitle IsNot Nothing Then
            TxtLowAccountsHintTitle.Text = count.ToString() & " fenêtre" & If(count > 1, "s", "") & " détectée" & If(count > 1, "s", "")
        End If
        LowAccountsHintBanner.Visibility = Visibility.Visible
    End Sub

    Private Sub DismissLowAccountsHint_Click(sender As Object, e As RoutedEventArgs)
        _lowAccountsHintDismissed = True
        UpdateLowAccountsHint()
    End Sub

    Private Sub RebuildRows()
        _rows.Clear()
        For i = 0 To _s.Accounts.Count - 1
            Dim a = _s.Accounts(i)
            Dim item = New AccountItem(a, GetDefaultAccountHotkeyByIndex(i))
            AddHandler item.PropertyChanged, AddressOf AccountItemChanged
            _rows.Add(item)
        Next
        RefreshHotkeyConflicts()
    End Sub

    Private Sub AccountItemChanged(sender As Object, e As PropertyChangedEventArgs)
        Dim item = TryCast(sender, AccountItem)
        If item Is Nothing Then Return
        If e.PropertyName = NameOf(AccountItem.Selected) OrElse e.PropertyName = NameOf(AccountItem.Team) Then
            SaveAccount(item.Ref)
            Return
        End If
        If e.PropertyName = NameOf(AccountItem.Initiative) Then
            SaveAccount(item.Ref)
            Return
        End If
    End Sub

    Private Async Sub DoInviteFromSelection(Optional actionLabel As String = "Inviter")
        Try
            Dim main = _s.Accounts.FirstOrDefault(Function(a) a.IsMain)
            If main Is Nothing OrElse main.Hwnd = IntPtr.Zero Then
                ShowInfo("Aucun MAIN défini.", actionLabel)
                Return
            End If
            Dim targets = _s.Accounts.Where(Function(a) a.Selected AndAlso a IsNot main).ToList()
            If targets.Count = 0 Then
                ShowInfo("Aucun personnage sélectionné.", actionLabel)
                Return
            End If
            Dim targetCountLabel = If(targets.Count = 1, "1 personnage", targets.Count.ToString(CultureInfo.InvariantCulture) & " personnages")
            If Not ConfirmSensitiveAction(actionLabel, "Cette action va envoyer des commandes en jeu à " & targetCountLabel & ". Continuer ?") Then
                SetStatus(actionLabel & " annulé.", StatusKind.Info)
                Log.Warn(actionLabel & " annulé par l'utilisateur")
                Return
            End If
            ' Topmost empêcherait le client Dofus du chef de prendre le vrai premier plan pour SendKeys.
            Dim wasTopmost = Topmost
            Topmost = False
            Try
                Log.Info(actionLabel & " started — main=" & main.Name & " targets=" & String.Join(", ", targets.Select(Function(t) t.Name)))
                Log.Info(actionLabel & " vitesse — profil='" & _s.SpeedInvites & "' facteur=x" & AppState.ParseSpeedFactor(_s.SpeedInvites).ToString("0.00", CultureInfo.InvariantCulture) &
                         " (pause de base 280 ms -> " & AppState.ApplySpeed(280, _s.SpeedInvites).ToString(CultureInfo.InvariantCulture) & " ms)")
                Dim swTotal = Stopwatch.StartNew()
                Dim squadHwnd = New WindowInteropHelper(Me).Handle
                Await Dispatcher.InvokeAsync(New Action(Sub()
                                                        End Sub), DispatcherPriority.ApplicationIdle)
                WindowService.BringToFront(main.Hwnd)
                Await WindowService.WaitUntilForegroundAsync(main.Hwnd, 900)
                Await SendOps.DelayAsync(420, _s.SpeedInvites)
                SendOps.SendChatOpenToGame(main.Hwnd, _s.ChatSendable)
                Await SendOps.DelayAsync(380, _s.SpeedInvites)
                For Each t In targets
                    Dim swTarget = Stopwatch.StartNew()
                    Await SendOps.DelayAsync(280, _s.SpeedInvites)
                    ' Réactiver le chef avant chaque /invite : après plusieurs commandes le focus peut quitter le client Unity
                    ' (toast, autre fenêtre) et le dernier collage part alors au mauvais endroit.
                    WindowService.BringToFront(main.Hwnd)
                    Await WindowService.WaitUntilForegroundAsync(main.Hwnd, 550)
                    SendOps.PasteTextToForeground("/invite " & t.Name.Trim(), main.Hwnd, _s.SpeedInvites)
                    Await SendOps.DelayAsync(200, _s.SpeedInvites)
                    WF.SendKeys.SendWait("{ENTER}")
                    Await SendOps.DelayAsync(320, _s.SpeedInvites)
                    Log.Info(actionLabel & " — " & t.Name & " traité en " & swTarget.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture) & " ms")
                Next
                Log.Info(actionLabel & " — total " & swTotal.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture) & " ms")
                If squadHwnd <> IntPtr.Zero Then
                    Await SendOps.DelayAsync(280, _s.SpeedInvites)
                    WindowService.BringToFront(squadHwnd)
                    Await WindowService.WaitUntilForegroundAsync(squadHwnd, 600)
                End If
                _lastInvite = targets.Select(Function(a) a.Name).ToList()
                SetStatus("Invitations envoyées.", StatusKind.Success)
                ShowTrayTipIfNeeded("SquadMaster", "Invitations envoyées pour " & targets.Count.ToString(CultureInfo.InvariantCulture) & " personnage(s).", WF.ToolTipIcon.Info)
                Log.Info(actionLabel & " completed — targetsCount=" & targets.Count.ToString(CultureInfo.InvariantCulture))
            Finally
                Topmost = wasTopmost
            End Try
        Catch ex As Exception
            ShowError("Inviter", ex)
        End Try
    End Sub

    Private Sub DoReInviteLast()
        If _lastInvite Is Nothing OrElse _lastInvite.Count = 0 Then
            ShowInfo("Aucune sélection précédente.", "Ré-inviter")
            Log.Warn("Re-invite requested but last selection is empty")
            Return
        End If
        Log.Info("Re-invite started — restoring " & _lastInvite.Count.ToString() & " targets")
        Dim setNames = New HashSet(Of String)(_lastInvite, StringComparer.OrdinalIgnoreCase)
        For Each a In _s.Accounts
            a.Selected = setNames.Contains(a.Name)
            SaveAccount(a)
        Next
        RebuildRows()
        DoInviteFromSelection("Ré-inviter")
    End Sub

    Private Sub SetMain(a As Account)
        If a Is Nothing OrElse Not WindowService.IsLikelyCharacterConnected(a.Name) Then Return
        For Each x In _s.Accounts
            x.IsMain = False
        Next
        a.IsMain = True
        _s.CurrentMain = a.Name
        Ini.Write("GLOBAL", "main", _s.CurrentMain)
        ' Conserver l'ordre visuel actuel des lignes lors du changement de MAIN.
        RebuildRows()
        SetStatus("Main -> " & _s.CurrentMain, StatusKind.Success)
        Log.Info("Main account set to " & _s.CurrentMain)
    End Sub

    Private Sub BindAllHotkeys()
        If _hk Is Nothing Then Return
        _hk.Clear()
        _hk.Register(_s.HK_Open, Sub() Dispatcher.BeginInvoke(Sub() OpenGui()))
        _hk.Register(_s.HK_Refresh, Sub() Dispatcher.BeginInvoke(Sub() RefreshAll()))
        _hk.Register(_s.HK_ReInvite, Sub() Dispatcher.BeginInvoke(Sub() DoReInviteLast()))
        Dim ck = _s.DofusClientKind
        _hk.Register(_s.HK_PrevTeam1, Sub() WindowService.FocusPrevInHandleOrder(OrderedTeamHandles(1), ck))
        _hk.Register(_s.HK_NextTeam1, Sub() WindowService.FocusNextInHandleOrder(OrderedTeamHandles(1), ck))
        _hk.Register(_s.HK_PrevTeam2, Sub() WindowService.FocusPrevInHandleOrder(OrderedTeamHandles(2), ck))
        _hk.Register(_s.HK_NextTeam2, Sub() WindowService.FocusNextInHandleOrder(OrderedTeamHandles(2), ck))
        For i = 0 To _s.Accounts.Count - 1
            Dim a = _s.Accounts(i)
            Dim hk = ResolveAccountHotkey(a, i)
            If String.IsNullOrWhiteSpace(hk) Then Continue For
            Dim nm = a.Name
            _hk.Register(hk, Sub() ActivateByName(nm))
        Next
        Log.Info("BindAllHotkeys: " & _s.Accounts.Count.ToString(CultureInfo.InvariantCulture) & " compte(s)")
    End Sub

    Private Shared Function GetDefaultAccountHotkeyByIndex(index As Integer) As String
        ' Valeurs par défaut: F5, F6, ... (jusqu'à F24).
        Dim n = 5 + index
        If n <= 24 Then Return "F" & n.ToString()
        Return ""
    End Function

    Private Shared Function ResolveAccountHotkey(a As Account, index As Integer) As String
        If a Is Nothing Then Return ""
        If Not WindowService.IsLikelyCharacterConnected(a.Name) Then Return ""
        If Not String.IsNullOrWhiteSpace(a.Hotkey) Then Return a.Hotkey.Trim()
        Return GetDefaultAccountHotkeyByIndex(index)
    End Function

    Private Sub ActivateByName(name As String)
        ' Les raccourcis restent actifs même quand SquadMaster est au premier plan ;
        ' seule la saisie d'un nouveau raccourci les suspend (sinon la touche pressée activerait un client).
        If _hotkeyCaptureActive Then Return
        Dim a = _s.Accounts.FirstOrDefault(Function(x) x.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
        If a Is Nothing Then Return
        WindowService.BringToFront(a.Hwnd)
    End Sub

    ''' <summary>HWND des persos d’une équipe, tri initiative (même ordre que la grille) pour Préc./Suiv.</summary>
    Private Function OrderedTeamHandles(team As Integer, Optional excludeMain As Boolean = False) As List(Of IntPtr)
        Dim normalizedTeam = If(team = 2, 2, 1)
        Dim q = _s.Accounts.Where(Function(a) a.Team = normalizedTeam AndAlso a.Hwnd <> IntPtr.Zero AndAlso WindowService.IsLikelyCharacterConnected(a.Name))
        If excludeMain Then q = q.Where(Function(a) Not a.IsMain)
        Return q.OrderByDescending(Function(a) a.Initiative).ThenBy(Function(a) a.Name, StringComparer.OrdinalIgnoreCase).Select(Function(a) a.Hwnd).ToList()
    End Function

    Private Sub SelectActiveTeam(team As Integer)
        If team <> 1 AndAlso team <> 2 Then Return
        If _s.ActiveTeam = team Then Return
        _s.ActiveTeam = team
        Ini.Write("GLOBAL", "active_team", _s.ActiveTeam.ToString())
        UpdateActiveTeamUi()
        SetStatus("Équipe active (raccourcis) : Team " & _s.ActiveTeam.ToString() & " — Préc./Suiv. filtrés sur cette équipe.", StatusKind.Info)
    End Sub

    Private Sub UpdateActiveTeamUi()
        If BtnActiveTeamSwitch IsNot Nothing Then BtnActiveTeamSwitch.IsChecked = (_s.ActiveTeam = 2)
    End Sub
End Class
