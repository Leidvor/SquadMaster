' File: Application/SquadCoordinator.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Linq
Imports System.Threading.Tasks
Imports System.Windows.Forms

''' <summary>
''' Orchestration metier principale: detection, invites, auto-follow, MAIN, toggles.
''' Cette classe garde le comportement existant tout en retirant la logique de la Form.
''' </summary>
Public NotInheritable Class SquadCoordinator
    Private ReadOnly _state As AppState
    Private ReadOnly _lastInvite As List(Of String)

    Public Sub New(state As AppState)
        _state = state
        _lastInvite = New List(Of String)()
    End Sub

    Public Sub DetectWindows()
        Log.Info("Detection des fenetres Dofus...")

        Dim prev = _state.Accounts.ToDictionary(Function(x) x.Name.ToLowerInvariant())
        _state.Accounts.Clear()

        Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For Each w In WindowService.ListDofusWindows(_state.DofusClientKind)
            Dim nm = WindowService.ExtractNameFromTitle(w.title)
            If String.IsNullOrWhiteSpace(nm) Then Continue For
            If seen.Contains(nm) Then Continue For
            seen.Add(nm)

            Dim a As Account
            If prev.ContainsKey(nm.ToLowerInvariant()) Then
                Dim p = prev(nm.ToLowerInvariant())
                a = New Account With {
                    .Name = p.Name,
                    .Initiative = p.Initiative,
                    .Hotkey = p.Hotkey,
                    .Active = p.Active,
                    .Selected = p.Selected,
                    .IsMain = (p.Name = _state.CurrentMain)
                }
            Else
                a = New Account With {
                    .Name = nm,
                    .Active = True,
                    .IsMain = (nm = _state.CurrentMain)
                }
            End If

            a.Hwnd = w.h
            _state.Accounts.Add(a)

            Dim iniI = Ini.ReadAccountIni(a.Name, "initiative", "")
            If iniI <> "" Then a.Initiative = Integer.Parse(iniI)
            Dim hk = Ini.ReadAccountIni(a.Name, "hotkey", "")
            If hk <> "" Then a.Hotkey = hk
            a.Active = (Ini.ReadAccountIni(a.Name, "active", If(a.Active, "1", "0")) = "1")
            a.Selected = (Ini.ReadAccountIni(a.Name, "selected", If(a.Selected, "1", "0")) = "1")
        Next

        SortAccounts()
        Log.Info("Fenetres detectees : " & _state.Accounts.Count.ToString())
    End Sub

    Public Sub SortAccounts()
        _state.Accounts = _state.Accounts.
            OrderByDescending(Function(a) a.Initiative).
            ThenBy(Function(a) a.Name).
            ToList()
    End Sub

    Public Sub SaveAccount(acc As Account)
        Ini.DeleteAccountSectionsForWrite(acc.Name)
        Dim sec = Ini.SecKey(acc.Name)
        Ini.Write(sec, "initiative", acc.Initiative.ToString())
        Ini.Write(sec, "hotkey", acc.Hotkey)
        Ini.Write(sec, "active", If(acc.Active, "1", "0"))
        Ini.Write(sec, "selected", If(acc.Selected, "1", "0"))
    End Sub

    ''' <param name="restoreForegroundHwnd">Fenêtre SquadMaster à réactiver après les invites (ex. handle de la form).</param>
    Public Async Function InviteFromSelectionAsync(Optional restoreForegroundHwnd As IntPtr = Nothing) As Task(Of WorkflowResult)
        Dim main = _state.Accounts.FirstOrDefault(Function(a) a.IsMain)
        If main Is Nothing OrElse main.Hwnd = IntPtr.Zero Then
            Return WorkflowResult.Fail("Aucun MAIN defini.")
        End If

        Dim targets = _state.Accounts.Where(Function(a) a.Selected AndAlso a.Active AndAlso a IsNot main).ToList()
        If targets.Count = 0 Then
            Return WorkflowResult.Fail("Aucun personnage selectionne.")
        End If

        Log.Info("Invite depuis MAIN '" & main.Name & "' -> " & targets.Count.ToString() & " cible(s)")
        WindowService.BringToFront(main.Hwnd)
        Await WindowService.WaitUntilForegroundAsync(main.Hwnd, 900)
        Await SendOps.DelayAsync(420, _state.SpeedInvites)
        SendOps.SendChatOpenToGame(main.Hwnd, _state.ChatSendable)
        Await SendOps.DelayAsync(380, _state.SpeedInvites)
        For Each t In targets
            Await SendOps.DelayAsync(280, _state.SpeedInvites)
            WindowService.BringToFront(main.Hwnd)
            Await WindowService.WaitUntilForegroundAsync(main.Hwnd, 550)
            SendOps.PasteTextToForeground("/invite " & t.Name.Trim(), main.Hwnd, _state.SpeedInvites)
            Await SendOps.DelayAsync(200, _state.SpeedInvites)
            SendKeys.SendWait("{ENTER}")
            Await SendOps.DelayAsync(320, _state.SpeedInvites)
        Next

        If restoreForegroundHwnd <> IntPtr.Zero Then
            Await SendOps.DelayAsync(280, _state.SpeedInvites)
            WindowService.BringToFront(restoreForegroundHwnd)
            Await WindowService.WaitUntilForegroundAsync(restoreForegroundHwnd, 600)
        End If

        _lastInvite.Clear()
        _lastInvite.AddRange(targets.Select(Function(a) a.Name))
        Return WorkflowResult.Ok("Invites envoyees", targets.Count)
    End Function

    Public Async Function ReInviteLastAsync(Optional restoreForegroundHwnd As IntPtr = Nothing) As Task(Of WorkflowResult)
        If _lastInvite.Count = 0 Then
            Return WorkflowResult.Fail("Aucune selection precedente.")
        End If

        Dim setNames = New HashSet(Of String)(_lastInvite, StringComparer.OrdinalIgnoreCase)
        For Each a In _state.Accounts
            a.Selected = setNames.Contains(a.Name)
            SaveAccount(a)
        Next

        Return Await InviteFromSelectionAsync(restoreForegroundHwnd)
    End Function

    Public Function AutoFollow() As WorkflowResult
        Dim main = _state.Accounts.FirstOrDefault(Function(a) a.IsMain)
        If main Is Nothing Then
            Return WorkflowResult.Fail("Aucun MAIN defini.")
        End If

        Dim affected As Integer = 0
        Log.Info("Auto-follow...")
        For Each a In _state.Accounts
            If Not a.Active OrElse a.IsMain Then Continue For
            WindowService.BringToFront(a.Hwnd)
            SendOps.Delay(80, _state.SpeedAutoFollow)
            SendOps.SendToActive(_state.AutoFollowSendable)
            SendOps.Delay(120, _state.SpeedAutoFollow)
            affected += 1
        Next

        WindowService.BringToFront(main.Hwnd)
        Return WorkflowResult.Ok("Auto-follow envoye", affected)
    End Function

    Public Sub SetMain(a As Account)
        For Each x In _state.Accounts
            x.IsMain = False
        Next
        a.IsMain = True
        _state.CurrentMain = a.Name
        Ini.Write("GLOBAL", "main", _state.CurrentMain)
        SortAccounts()
        Log.Info("MAIN = " & _state.CurrentMain)
    End Sub
End Class
