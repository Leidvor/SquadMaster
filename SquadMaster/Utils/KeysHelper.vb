' File: Utils/KeysHelper.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Windows.Forms

''' <summary>
''' Aides pour transformer des touches en libellés lisibles (UI / logs).
''' </summary>
Public Module KeysHelper

    ''' <summary>
    ''' Convertit un virtual-key en libellé lisible (F1–F24, Backspace, Enter, flèches, Numpad…).
    ''' </summary>
    Public Function VkToReadable(vk As Integer) As String
        Dim key = CType(vk, Keys)

        If key >= Keys.F1 AndAlso key <= Keys.F24 Then
            Return "F" & (vk - Keys.F1 + 1).ToString()
        End If

        Select Case key
            Case Keys.Back : Return "Backspace"
            Case Keys.Return : Return "Enter"
            Case Keys.Escape : Return "Esc"
            Case Keys.Space : Return "Space"
            Case Keys.Delete : Return "Del"
            Case Keys.Tab : Return "Tab"
            Case Keys.Up : Return "↑"
            Case Keys.Down : Return "↓"
            Case Keys.Left : Return "←"
            Case Keys.Right : Return "→"
        End Select

        If key >= Keys.NumPad0 AndAlso key <= Keys.NumPad9 Then
            Return "Numpad " & (vk - Keys.NumPad0).ToString()
        End If

        Dim s = key.ToString()
        If s.StartsWith("D"c) AndAlso s.Length = 2 AndAlso Char.IsDigit(s(1)) Then
            s = s(1).ToString()
        End If
        Return s
    End Function

End Module
