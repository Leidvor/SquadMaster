' File: Services/WindowService.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Diagnostics
Imports System.Linq

''' <summary>
''' Services liés aux fenêtres du client Dofus (Unity) : énumération, extraction de nom, focus/cyclage.
''' </summary>
Public Module WindowService

    Public Structure WinInfo
        Public h As IntPtr
        Public title As String
        Public name As String
    End Structure

    Private Const UnityClassName As String = "UnityWndClass"

    ''' <summary>
    ''' Enumère les fenêtres Dofus plausibles (Unity) visibles.
    ''' Filtre : visible, classe UnityWndClass, pas owner/toolwindow, process dofus* ou dofusunity.
    ''' </summary>
    Public Function ListDofusWindows() As List(Of WinInfo)
        Dim results As New List(Of WinInfo)()
        Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        Native.EnumWindows(Function(h, p)
                               If Not Native.IsWindowVisible(h) Then Return True

                               Dim cls As String = GetClass(h)
                               If Not String.Equals(cls, UnityClassName, StringComparison.Ordinal) Then Return True

                               Dim owner = Native.GetWindow(h, 4UI) ' GW_OWNER
                               If owner <> IntPtr.Zero Then Return True

                               Dim ex As Integer = GetExStyle(h)
                               If (ex And &H80) <> 0 Then Return True ' WS_EX_TOOLWINDOW

                               Dim pn = GetProcessName(h)
                               If Not Regex.IsMatch(pn, "^(dofus[^\.]*\.exe|dofusunity\.exe)$", RegexOptions.IgnoreCase) Then Return True

                               Dim title = GetTitle(h)
                               Dim name = ExtractNameFromTitle(title)
                               If String.IsNullOrWhiteSpace(name) Then Return True

                               Dim key = name.Trim()
                               If seen.Add(key) Then
                                   results.Add(New WinInfo With {.h = h, .title = title, .name = key})
                               End If
                               Return True
                           End Function, IntPtr.Zero)

        Return results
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

    Public Sub BringToFront(h As IntPtr)
        Foreground.ShowAndActivate(h)
    End Sub

    Public Sub FocusPrevActiveHandles(allowed As HashSet(Of IntPtr))
        CycleFilteredHandles(-1, allowed)
    End Sub

    Public Sub FocusNextActiveHandles(allowed As HashSet(Of IntPtr))
        CycleFilteredHandles(+1, allowed)
    End Sub

    Private Sub CycleFilteredHandles(stepDir As Integer, allowed As HashSet(Of IntPtr))
        Dim wins = ListDofusWindows()
        If wins Is Nothing Then Exit Sub

        wins = wins.Where(Function(w) allowed Is Nothing OrElse allowed.Contains(w.h)).ToList()
        If wins.Count <= 1 Then Exit Sub

        Dim fg As IntPtr = Native.GetForegroundWindow()
        Dim idx As Integer = wins.FindIndex(Function(w) w.h = fg)
        If idx < 0 Then idx = 0

        Dim nextIdx As Integer = (idx + stepDir) Mod wins.Count
        If nextIdx < 0 Then nextIdx += wins.Count

        BringToFront(wins(nextIdx).h)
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
            Catch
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
