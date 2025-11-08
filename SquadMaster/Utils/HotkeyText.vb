' File: Utils/HotkeyText.vb
Option Strict On
Option Explicit On
Option Infer On

''' <summary>
''' Helpers de transformation de chaînes de raccourcis clavier (affichage et envoi).
''' </summary>
Public Module HotkeyText

    ''' <summary>
    ''' Normalise un libellé de hotkey lisible (ex: "Control+MAJ+K" → "Ctrl+Shift+K").
    ''' </summary>
    Public Function Normalize(hk As String) As String
        If String.IsNullOrWhiteSpace(hk) Then Return String.Empty
        Dim s = hk.Trim().
            Replace("CONTROL", "Ctrl").
            Replace("Control", "Ctrl").
            Replace("MAJ", "Shift").
            Replace("  ", " ")
        Return s
    End Function

    ''' <summary>
    ''' Convertit une chaîne "sendable" en libellé lisible pour l’UI.
    ''' Ex: "^"→"Ctrl+", "!"→"Alt+", "+"→"Shift+", "#"→"Win+", "{Backspace}"→"Backspace".
    ''' </summary>
    Public Function Pretty(hk As String) As String
        If String.IsNullOrWhiteSpace(hk) Then Return "—"
        Dim s = hk.Trim().
            Replace("^", "Ctrl+").
            Replace("!", "Alt+").
            Replace("+", "Shift+").
            Replace("#", "Win+").
            Replace("BACKSPACE", "Backspace").
            Replace("{Backspace}", "Backspace").
            Replace("{Enter}", "Enter")
        Return s
    End Function

    ''' <summary>
    ''' Transforme une saisie "raw" utilisateur en séquence SendKeys envoyable.
    ''' Gère F-keys, lettres, Backspace/Enter/Esc.
    ''' </summary>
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
