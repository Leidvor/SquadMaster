' File: Presentation/WinForms/HotkeyCaptureForm.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Drawing
Imports System.Net.Http
Imports System.Runtime.InteropServices
Imports System.Windows.Forms

''' <summary>
''' Boîte de dialogue modale permettant de capturer une combinaison de touches
''' (Ctrl/Alt/Shift/Win + touche) ou une touche de fonction F13–F24.
''' </summary>
Public NotInheritable Class HotkeyCaptureForm
    Inherits Form

#Region "Public result"
    ''' <summary>Combinaison choisie (ex. "Ctrl+Alt+F", "F13", "Backspace").</summary>
    Public Property ResultCombo As String = String.Empty
#End Region

#Region "Win32 hook state"
    ' Low-level keyboard hook
    Private Const WH_KEYBOARD_LL As Integer = 13
    Private Const WM_KEYDOWN As Integer = &H100
    Private Const WM_SYSKEYDOWN As Integer = &H104

    ' Modifiers (GetKeyState)
    Private Const VK_SHIFT As Integer = &H10
    Private Const VK_CONTROL As Integer = &H11
    Private Const VK_MENU As Integer = &H12   ' Alt
    Private Const VK_LWIN As Integer = &H5B
    Private Const VK_RWIN As Integer = &H5C

    <StructLayout(LayoutKind.Sequential)>
    Private Structure KBDLLHOOKSTRUCT
        Public vkCode As UInteger
        Public scanCode As UInteger
        Public flags As UInteger
        Public time As UInteger
        Public dwExtraInfo As IntPtr
    End Structure

    Private Delegate Function LowLevelKeyboardProc(nCode As Integer, wParam As IntPtr, lParam As IntPtr) As IntPtr

    <DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function SetWindowsHookEx(idHook As Integer, lpfn As LowLevelKeyboardProc, hMod As IntPtr, dwThreadId As UInteger) As IntPtr
    End Function

    <DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function UnhookWindowsHookEx(hhk As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function CallNextHookEx(hhk As IntPtr, nCode As Integer, wParam As IntPtr, lParam As IntPtr) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Shared Function GetKeyState(vKey As Integer) As Short
    End Function

    <DllImport("kernel32.dll", CharSet:=CharSet.Auto, SetLastError:=True)>
    Private Shared Function GetModuleHandle(lpModuleName As String) As IntPtr
    End Function

    Private _hookHandle As IntPtr = IntPtr.Zero
    Private ReadOnly _hookProc As LowLevelKeyboardProc = AddressOf KeyboardHookCallback
#End Region

#Region "UI fields"
    Private WithEvents _btnOK As New Button()
    Private WithEvents _btnClear As New Button()
    Private WithEvents _btnCancel As New Button()
    Private ReadOnly _lblTitle As New Label()
    Private ReadOnly _lblHint As New Label()
    Private ReadOnly _lblValue As New Label()
#End Region

    Public Sub New()
        ' Window
        Text = "Définir un raccourci"
        StartPosition = FormStartPosition.CenterParent
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False : MinimizeBox = False
        AutoScaleMode = AutoScaleMode.Dpi
        Width = 500 : Height = 290
        BackColor = Color.FromArgb(250, 250, 250)

        ' Title
        _lblTitle.Text = "Appuie sur la combinaison souhaitée (Ctrl/Alt/Maj/Win + touche)."
        _lblTitle.AutoSize = True
        _lblTitle.Font = New Font("Segoe UI", 10.5!, FontStyle.Bold)
        _lblTitle.Left = 12 : _lblTitle.Top = 12

        ' Hint
        _lblHint.Text = "Si F13–F24 ne s'affichent pas, utilise les boutons ci-dessous."
        _lblHint.AutoSize = True
        _lblHint.ForeColor = Color.DimGray
        _lblHint.Font = New Font("Segoe UI", 9.0!, FontStyle.Italic)
        _lblHint.Left = 12 : _lblHint.Top = 36

        ' Current value
        _lblValue.Text = "Raccourci : Aucun"
        _lblValue.Font = New Font("Consolas", 13.5!)
        _lblValue.TextAlign = ContentAlignment.MiddleLeft
        _lblValue.BackColor = Color.White
        _lblValue.BorderStyle = BorderStyle.FixedSingle
        _lblValue.SetBounds(15, 62, 310, 36)
        _lblValue.Padding = New Padding(10, 6, 10, 6)

        ' Clear
        _btnClear.Text = "Effacer"
        _btnClear.SetBounds(335, 62, 140, 36)

        ' F13–F24 group
        Dim grpFx As New GroupBox With {.Text = "F13–F24"}
        grpFx.SetBounds(15, 110, 460, 100)

        Dim col As Integer = 0, row As Integer = 0
        For f As Integer = 13 To 24
            Dim b As New Button With {
                .Text = $"F{f}",
                .Tag = $"F{f}",
                .Width = 60,
                .Height = 28,
                .Left = 10 + col * 70,
                .Top = 20 + row * 34
            }
            AddHandler b.Click,
                Sub(sender, e)
                    Dim keyLabel = CStr(DirectCast(sender, Button).Tag)
                    ResultCombo = BuildComboWithCurrentModifiers(keyLabel)
                    PaintCurrentValue()
                End Sub
            grpFx.Controls.Add(b)

            col += 1
            If col = 6 Then col = 0 : row += 1
        Next

        ' OK/Cancel
        _btnOK.Text = "OK"
        _btnOK.SetBounds(260, 220, 100, 30)

        _btnCancel.Text = "Annuler"
        _btnCancel.SetBounds(375, 220, 100, 30)

        Controls.AddRange({_lblTitle, _lblHint, _lblValue, _btnClear, grpFx, _btnOK, _btnCancel})

        AcceptButton = _btnOK
        CancelButton = _btnCancel
        KeyPreview = False ' le hook capte tout
    End Sub

#Region "Lifecycle"
    Protected Overrides Sub OnShown(e As EventArgs)
        MyBase.OnShown(e)
        ' Installe le hook global le temps de la boîte de dialogue
        _hookHandle = SetWindowsHookEx(WH_KEYBOARD_LL, _hookProc, GetModuleHandle(Nothing), 0UI)
    End Sub

    Protected Overrides Sub OnFormClosed(e As FormClosedEventArgs)
        Try
            If _hookHandle <> IntPtr.Zero Then UnhookWindowsHookEx(_hookHandle)
        Finally
            _hookHandle = IntPtr.Zero
            MyBase.OnFormClosed(e)
        End Try
    End Sub
#End Region

#Region "Hook callback"
    Private Function KeyboardHookCallback(nCode As Integer, wParam As IntPtr, lParam As IntPtr) As IntPtr
        If nCode >= 0 AndAlso (wParam = CType(WM_KEYDOWN, IntPtr) OrElse wParam = CType(WM_SYSKEYDOWN, IntPtr)) Then
            Dim data = Marshal.PtrToStructure(Of KBDLLHOOKSTRUCT)(lParam)
            Dim vk As Integer = CInt(data.vkCode)

            ' Ignore pression d'un pur modificateur (Ctrl/Alt/Shift/Win seuls)
            If vk = VK_CONTROL OrElse vk = VK_MENU OrElse vk = VK_SHIFT OrElse vk = VK_LWIN OrElse vk = VK_RWIN Then
                Return CallNextHookEx(_hookHandle, nCode, wParam, lParam)
            End If

            Dim keyStr = KeysHelper.VkToReadable(vk)
            If keyStr.Length > 0 Then
                ResultCombo = ComposeWithCurrentModifiers(keyStr)
                PaintCurrentValue()
            End If
        End If

        Return CallNextHookEx(_hookHandle, nCode, wParam, lParam)
    End Function
#End Region

#Region "Helpers"
    Private Sub PaintCurrentValue()
        _lblValue.Text = "Raccourci : " & If(String.IsNullOrWhiteSpace(ResultCombo), "Aucun", ResultCombo)
        _lblValue.BackColor = If(String.IsNullOrWhiteSpace(ResultCombo),
                                 Color.White,
                                 Color.FromArgb(240, 248, 255))
    End Sub

    ''' <summary>Construit "Ctrl+Shift+K" à partir de l’état courant des modificateurs.</summary>
    Private Function BuildComboWithCurrentModifiers(keyLabel As String) As String
        Return ComposeWithCurrentModifiers(keyLabel)
    End Function

    Private Function ComposeWithCurrentModifiers(keyLabel As String) As String
        Dim parts As New List(Of String)

        ' Control.ModifierKeys couvre Ctrl/Alt/Shift…
        Dim mk = Control.ModifierKeys
        If (mk And Keys.Control) <> 0 Then parts.Add("Ctrl")
        If (mk And Keys.Alt) <> 0 Then parts.Add("Alt")
        If (mk And Keys.Shift) <> 0 Then parts.Add("Shift")

        ' … mais pas Win. On lit l’état global :
        If (GetKeyState(VK_LWIN) And &H8000S) <> 0S OrElse (GetKeyState(VK_RWIN) And &H8000S) <> 0S Then parts.Add("Win")

        parts.Add(keyLabel)
        Return String.Join("+", parts)
    End Function
#End Region

#Region "Buttons"
    Private Sub _btnOK_Click(sender As Object, e As EventArgs) Handles _btnOK.Click
        If String.IsNullOrWhiteSpace(ResultCombo) Then
            MessageBox.Show("Aucune touche détectée. Appuie sur une combinaison ou choisis F13–F24.",
                            "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If
        DialogResult = DialogResult.OK
        Close()
    End Sub

    Private Sub _btnCancel_Click(sender As Object, e As EventArgs) Handles _btnCancel.Click
        DialogResult = DialogResult.Cancel
        Close()
    End Sub

    Private Sub _btnClear_Click(sender As Object, e As EventArgs) Handles _btnClear.Click
        ResultCombo = String.Empty
        PaintCurrentValue()
    End Sub
#End Region

End Class
