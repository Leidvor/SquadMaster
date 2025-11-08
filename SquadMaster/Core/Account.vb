' File: Models/Account.vb
Option Strict On
Option Explicit On
Option Infer On

''' <summary>
''' Représente un compte/personnage Dofus détecté par SquadMaster.
''' Porte l'état d'activation, le hotkey, l'initiative et le handle de fenêtre associé.
''' </summary>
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

    ''' <summary>Le compte participe aux actions (invite, auto-follow…).</summary>
    Public Property Active As Boolean = True

    ''' <summary>Sélectionné pour l’action courante (invite, etc.).</summary>
    Public Property Selected As Boolean = False

    ''' <summary>Désigne le personnage MAIN (mis en tête de liste).</summary>
    Public Property IsMain As Boolean = False

    ' --------- Helpers ---------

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
        If Active Then flags.Add("Actif")
        If Selected Then flags.Add("✓")
        Dim suffix = If(flags.Count > 0, " [" & String.Join(", ", flags) & "]", String.Empty)
        Return $"{Name}{suffix}"
    End Function

    ' --------- Equality (par Nom, insensible à la casse) ---------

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
