' File: Application/WindowService.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Diagnostics
Imports System.Linq
Imports System.Threading.Tasks

''' <summary>
''' Services liés aux fenêtres du client Dofus (Unity ou Retro) : énumération, extraction de nom, focus/cyclage.
''' </summary>
Public Module WindowService

    Public Structure WinInfo
        Public h As IntPtr
        Public title As String
        Public name As String
    End Structure

    Private Const UnityClassName As String = "UnityWndClass"
    Private Const RetroElectronClassName As String = "Chrome_WidgetWin_1"

    ''' <summary>
    ''' Enumère les fenêtres Dofus visibles pour le client choisi.
    ''' Unity : UnityWndClass + processus dofus*.exe / dofusunity.exe.
    ''' Retro : Chrome_WidgetWin_1 + Dofus.exe (Electron), titres type lanceur exclus.
    ''' </summary>
    Public Function ListDofusWindows(Optional clientKind As DofusClientKind = DofusClientKind.Unity) As List(Of WinInfo)
        Dim results As New List(Of WinInfo)()

        Native.EnumWindows(Function(h, p)
                               If Not Native.IsWindowVisible(h) Then Return True

                               Dim cls As String = GetClass(h)
                               Select Case clientKind
                                   Case DofusClientKind.Retro
                                       If Not String.Equals(cls, RetroElectronClassName, StringComparison.Ordinal) Then Return True
                                   Case Else
                                       If Not String.Equals(cls, UnityClassName, StringComparison.Ordinal) Then Return True
                               End Select

                               Dim owner = Native.GetWindow(h, 4UI) ' GW_OWNER
                               If owner <> IntPtr.Zero Then Return True

                               Dim ex As Integer = GetExStyle(h)
                               If (ex And &H80) <> 0 Then Return True ' WS_EX_TOOLWINDOW

                               Dim pn = GetProcessName(h)
                               Select Case clientKind
                                   Case DofusClientKind.Retro
                                       If Not pn.Equals("dofus.exe", StringComparison.OrdinalIgnoreCase) Then Return True
                                   Case Else
                                       If Not Regex.IsMatch(pn, "^(dofus[^\.]*\.exe|dofusunity\.exe)$", RegexOptions.IgnoreCase) Then Return True
                               End Select

                               Dim title = GetTitle(h)
                               If clientKind = DofusClientKind.Retro AndAlso IsRetroNoiseTitle(title) Then Return True

                               Dim name = ExtractNameFromTitle(title)
                               If String.IsNullOrWhiteSpace(name) Then Return True

                               Dim key = name.Trim()
                               results.Add(New WinInfo With {.h = h, .title = title, .name = key})
                               Return True
                           End Function, IntPtr.Zero)

        Return results
    End Function

    ''' <summary>Fenêtres Electron hors jeu (lanceur, etc.).</summary>
    Private Function IsRetroNoiseTitle(title As String) As Boolean
        If String.IsNullOrWhiteSpace(title) Then Return True
        If title.IndexOf("launcher", StringComparison.OrdinalIgnoreCase) >= 0 Then Return True
        If title.StartsWith("Ankama ", StringComparison.OrdinalIgnoreCase) Then Return True
        Return False
    End Function

    Public Function ExtractNameFromTitle(title As String) As String
        If String.IsNullOrWhiteSpace(title) Then Return ""
        Dim t = title.Replace(vbCr, "").Replace(vbLf, "").Trim()

        Dim pos = t.IndexOf(" - ", StringComparison.Ordinal)
        If pos > 0 Then Return t.Substring(0, pos).Trim()

        Dim m = Regex.Match(t, "^(.+?)\s+-\s+.+?\s+-\s+\d+(?:\.\d+){1,3}\s*(?:-\s*Release)?$", RegexOptions.IgnoreCase)
        If m.Success Then Return m.Groups(1).Value.Trim()

        m = Regex.Match(t, "^(.+?)\s+-\s+.+?$", RegexOptions.IgnoreCase)
        If m.Success Then Return m.Groups(1).Value.Trim()

        Dim parts = t.Split(New String() {" - "}, StringSplitOptions.None)
        If parts.Length > 0 Then Return parts(0).Trim()
        Return ""
    End Function

    ''' <summary>
    ''' Vrai si le nom affiché correspond probablement à un personnage connecté
    ''' (exclut les titres type client « Dofus 3.x… » sans perso).
    ''' </summary>
    Public Function IsLikelyCharacterConnected(displayName As String) As Boolean
        If String.IsNullOrWhiteSpace(displayName) Then Return False
        Dim n = displayName.Trim()
        If n.StartsWith("Dofus", StringComparison.OrdinalIgnoreCase) Then Return False
        Return True
    End Function

    Public Sub BringToFront(h As IntPtr)
        Foreground.ShowAndActivate(h)
    End Sub

    ''' <summary> Attend que la fenêtre soit au premier plan (async pour ne pas bloquer la pompe UI). </summary>
    Public Async Function WaitUntilForegroundAsync(h As IntPtr, Optional timeoutMs As Integer = 800) As Task(Of Boolean)
        If h = IntPtr.Zero Then Return False
        Dim deadline = Environment.TickCount + timeoutMs
        Do
            If Native.GetForegroundWindow() = h Then Return True
            Await Task.Delay(20)
        Loop While Environment.TickCount < deadline
        Return Native.GetForegroundWindow() = h
    End Function

    ''' <summary>Précédent : cycle le focus selon <paramref name="handlesOrdered"/> (ex. initiative), fenêtres fermées ignorées.</summary>
    Public Sub FocusPrevInHandleOrder(handlesOrdered As IList(Of IntPtr), clientKind As DofusClientKind)
        CycleFocusInHandleOrder(-1, handlesOrdered, clientKind)
    End Sub

    ''' <summary>Suivant : même logique que <see cref="FocusPrevInHandleOrder"/>.</summary>
    Public Sub FocusNextInHandleOrder(handlesOrdered As IList(Of IntPtr), clientKind As DofusClientKind)
        CycleFocusInHandleOrder(1, handlesOrdered, clientKind)
    End Sub

    ''' <summary>Compat : ordre non garanti (EnumWindows). Préférer <see cref="FocusPrevInHandleOrder"/>.</summary>
    Public Sub FocusPrevActiveHandles(allowed As HashSet(Of IntPtr), clientKind As DofusClientKind)
        Dim wins = ListDofusWindows(clientKind)
        If wins Is Nothing Then Return
        Dim ordered = wins.Where(Function(w) allowed Is Nothing OrElse allowed.Contains(w.h)).Select(Function(w) w.h).ToList()
        FocusPrevInHandleOrder(ordered, clientKind)
    End Sub

    ''' <summary>Compat : ordre non garanti. Préférer <see cref="FocusNextInHandleOrder"/>.</summary>
    Public Sub FocusNextActiveHandles(allowed As HashSet(Of IntPtr), clientKind As DofusClientKind)
        Dim wins = ListDofusWindows(clientKind)
        If wins Is Nothing Then Return
        Dim ordered = wins.Where(Function(w) allowed Is Nothing OrElse allowed.Contains(w.h)).Select(Function(w) w.h).ToList()
        FocusNextInHandleOrder(ordered, clientKind)
    End Sub

    Private Sub CycleFocusInHandleOrder(stepDir As Integer, handlesOrdered As IList(Of IntPtr), clientKind As DofusClientKind)
        If handlesOrdered Is Nothing OrElse handlesOrdered.Count <= 1 Then Return
        Dim live As New HashSet(Of IntPtr)(ListDofusWindows(clientKind).Select(Function(w) w.h))
        Dim chain = handlesOrdered.Where(Function(h) h <> IntPtr.Zero AndAlso live.Contains(h)).Distinct().ToList()
        If chain.Count <= 1 Then Return

        Dim fg = Native.GetForegroundWindow()
        Dim idx = chain.FindIndex(Function(h) h = fg)
        If idx < 0 Then
            BringToFront(If(stepDir > 0, chain(0), chain(chain.Count - 1)))
            Return
        End If

        Dim nextIdx = (idx + stepDir) Mod chain.Count
        If nextIdx < 0 Then nextIdx += chain.Count
        BringToFront(chain(nextIdx))
    End Sub

    Private Function GetTitle(h As IntPtr) As String
        Dim sb As New StringBuilder(512)
        Dim n = Native.GetWindowText(h, sb, sb.Capacity)
        If n <= 0 Then Return String.Empty
        Return sb.ToString(0, n)
    End Function

    Private Function GetClass(h As IntPtr) As String
        Dim sb As New StringBuilder(256)
        Dim n = Native.GetClassName(h, sb, sb.Capacity)
        If n <= 0 Then Return String.Empty
        Return sb.ToString(0, n)
    End Function

    Private Function GetProcessName(h As IntPtr) As String
        Dim pid As UInteger = 0UI
        Native.GetWindowThreadProcessId(h, pid)
        If pid <> 0UI Then
            Try
                Return Process.GetProcessById(CInt(pid)).ProcessName & ".exe"
            Catch ex As Exception
                Log.Warn("GetProcessName echoue pour pid=" & pid.ToString() & ": " & ex.Message)
            End Try
        End If
        Return ""
    End Function

    Private Function GetExStyle(hWnd As IntPtr) As Integer
        If IntPtr.Size = 8 Then
            Dim ptr = GetWindowLongPtrW(hWnd, -20) ' GWL_EXSTYLE
            Return CInt(ptr.ToInt64())
        Else
            Return GetWindowLongW(hWnd, -20)
        End If
    End Function

    <Runtime.InteropServices.DllImport("user32.dll", EntryPoint:="GetWindowLongPtrW", SetLastError:=True)>
    Private Function GetWindowLongPtrW(hWnd As IntPtr, nIndex As Integer) As IntPtr
    End Function

    <Runtime.InteropServices.DllImport("user32.dll", EntryPoint:="GetWindowLongW", SetLastError:=True)>
    Private Function GetWindowLongW(hWnd As IntPtr, nIndex As Integer) As Integer
    End Function

End Module
