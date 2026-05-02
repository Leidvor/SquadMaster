' File: Utils/HotkeyText.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System

''' <summary> Transformation des chaînes de raccourcis (affichage UI et envoi SendKeys). </summary>
Public Module HotkeyText

    ''' <summary> Libellé unifié (Control/MAJ/Maj, Backspace/Enter/Esc, espaces). </summary>
    Public Function Normalize(hk As String) As String
        If String.IsNullOrWhiteSpace(hk) Then Return String.Empty
        Dim s = hk.Trim().
            Replace("Control", "Ctrl").
            Replace("CONTROL", "Ctrl").
            Replace("Maj", "Shift").
            Replace("MAJ", "Shift").
            Replace("  ", " ")

        If String.Equals(s, "backspace", StringComparison.OrdinalIgnoreCase) OrElse
           String.Equals(s, "{backspace}", StringComparison.OrdinalIgnoreCase) Then
            Return "Backspace"
        End If
        If String.Equals(s, "enter", StringComparison.OrdinalIgnoreCase) OrElse
           String.Equals(s, "{enter}", StringComparison.OrdinalIgnoreCase) Then
            Return "Enter"
        End If
        If String.Equals(s, "esc", StringComparison.OrdinalIgnoreCase) OrElse
           String.Equals(s, "escape", StringComparison.OrdinalIgnoreCase) OrElse
           String.Equals(s, "{esc}", StringComparison.OrdinalIgnoreCase) Then
            Return "Esc"
        End If

        Return s
    End Function

    ''' <summary> Affichage UI ; notation SendKeys (^ ! #) convertie seulement si présente. </summary>
    Public Function Pretty(hk As String) As String
        If String.IsNullOrWhiteSpace(hk) Then Return "—"
        Dim s = hk.Trim().
            Replace("BACKSPACE", "Backspace").
            Replace("{Backspace}", "Backspace").
            Replace("{Enter}", "Enter")

        If s.Contains("^"c) OrElse s.Contains("!"c) OrElse s.Contains("#"c) Then
            s = s.Replace("^", "Ctrl+").Replace("!", "Alt+").Replace("#", "Win+")
        End If

        Return s
    End Function

    ''' <summary> Saisie utilisateur / binding → séquence SendKeys. </summary>
    Public Function ToSendable(raw As String) As String
        If String.IsNullOrWhiteSpace(raw) Then Return "{Backspace}"
        Dim u = raw.Trim().ToUpperInvariant()
        If u = "BACKSPACE" OrElse u = "{BACKSPACE}" Then Return "{Backspace}"
        If u = "ENTER" OrElse u = "{ENTER}" Then Return "{Enter}"
        If u = "ESC" OrElse u = "ESCAPE" OrElse u = "{ESC}" Then Return "{Esc}"
        If u.StartsWith("F"c) AndAlso Integer.TryParse(u.Substring(1), Nothing) Then Return "{" & u & "}"
        If u.Length = 1 Then Return u.ToLowerInvariant()
        Return "{" & u & "}"
    End Function

End Module
