' File: Core/Account.vb
Option Strict On
Option Explicit On
Option Infer On

''' <summary> Compte Dofus détecté : nom, fenêtre, initiative, hotkey, équipe, MAIN, icône. </summary>
Public NotInheritable Class Account
    Implements IEquatable(Of Account)

    ''' <summary>Nom exact du personnage (clé fonctionnelle affichée dans l'UI).</summary>
    Public Property Name As String = String.Empty

    ''' <summary>Handle de la fenêtre associée (IntPtr.Zero si indispo/non résolu).</summary>
    Public Property Hwnd As IntPtr = IntPtr.Zero

    ''' <summary>Initiative (sert au tri descendant hors MAIN).</summary>
    Public Property Initiative As Integer = 0

    ''' <summary>Raccourci dédié à ce personnage (ex: "F14" ou "Ctrl+Alt+K"). Chaîne normalisée.</summary>
    Public Property Hotkey As String = String.Empty

    ''' <summary>Équipe du compte (1 = Bleu, 2 = Vert).</summary>
    Public Property Team As Integer = 1

    ''' <summary>Alias de compatibilité : actif = Team 1.</summary>
    Public Property Active As Boolean
        Get
            Return Team = 1
        End Get
        Set(value As Boolean)
            Team = If(value, 1, 2)
        End Set
    End Property

    ''' <summary>Sélectionné pour l’action courante (invite, etc.).</summary>
    Public Property Selected As Boolean = False

    ''' <summary>Désigne le chef de groupe (MAIN) pour invites / affichage ; l'ordre en grille suit le tri initiative / fenêtres.</summary>
    Public Property IsMain As Boolean = False

    ''' <summary>Nom de fichier de l'icône de personnage (dans Assets/faces).</summary>
    Public Property FaceIcon As String = "Crâ_H_1.png"

    ''' <summary>Vrai si un hotkey individuel est défini.</summary>
    Public ReadOnly Property HasHotkey As Boolean
        Get
            Return Not String.IsNullOrWhiteSpace(Hotkey)
        End Get
    End Property

    ''' <summary>Chaîne lisible pour affichage (Nom + indicateurs).</summary>
    Public Overrides Function ToString() As String
        Dim flags As New List(Of String)
        If IsMain Then flags.Add("★MAIN")
        flags.Add("Team " & Team.ToString())
        If Selected Then flags.Add("✓")
        Dim suffix = If(flags.Count > 0, " [" & String.Join(", ", flags) & "]", String.Empty)
        Return $"{Name}{suffix}"
    End Function

    ''' <summary>Égalité logique par <see cref="Name"/> (OrdinalIgnoreCase).</summary>
    Public Overloads Function Equals(other As Account) As Boolean Implements IEquatable(Of Account).Equals
        If other Is Nothing Then Return False
        Return String.Equals(Me.Name, other.Name, StringComparison.OrdinalIgnoreCase)
    End Function

    Public Overrides Function Equals(obj As Object) As Boolean
        If obj Is Nothing Then Return False
        If ReferenceEquals(Me, obj) Then Return True
        Dim o = TryCast(obj, Account)
        Return Equals(o)
    End Function

    Public Overrides Function GetHashCode() As Integer
        Return StringComparer.OrdinalIgnoreCase.GetHashCode(Name)
    End Function
End Class
