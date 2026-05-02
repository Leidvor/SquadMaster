' File: Core/DofusClientKind.vb
Option Strict On
Option Explicit On
Option Infer On

''' <summary>Variante du client Dofus pour la détection de fenêtres et le chemin par défaut des bindings.</summary>
Public Enum DofusClientKind
    ''' <summary>Dofus 2.x (Unity).</summary>
    Unity = 0
    ''' <summary>Dofus Retro (client Electron).</summary>
    Retro = 1
End Enum

''' <summary>Chaînes INI et libellés pour <see cref="DofusClientKind"/>.</summary>
Public NotInheritable Class DofusClientKindIni
    Private Sub New()
    End Sub

    Public Shared Function Parse(raw As String) As DofusClientKind
        If String.IsNullOrWhiteSpace(raw) Then Return DofusClientKind.Unity
        Select Case raw.Trim().ToLowerInvariant()
            Case "retro", "dofus retro", "dofus_retro"
                Return DofusClientKind.Retro
            Case Else
                Return DofusClientKind.Unity
        End Select
    End Function

    Public Shared Function ToIniValue(kind As DofusClientKind) As String
        If kind = DofusClientKind.Retro Then Return "retro"
        Return "unity"
    End Function

    Public Shared Function DisplayLabel(kind As DofusClientKind) As String
        If kind = DofusClientKind.Retro Then Return "Dofus Retro"
        Return "Dofus 2 (Unity)"
    End Function
End Class
