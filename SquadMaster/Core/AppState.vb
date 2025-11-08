' File: Core/AppState.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System
Imports System.Collections.Generic

''' <summary>
''' État applicatif en mémoire pour SquadMaster :
''' comptes détectés, hotkeys généraux, options (vitesses), touches du jeu et MAIN courant.
''' </summary>
Public NotInheritable Class AppState

    ' ========= Comptes =========

    ''' <summary>Liste des comptes/personnages détectés et manipulés par l'UI.</summary>
    Public Property Accounts As List(Of Account) = New List(Of Account)()

    ''' <summary>Nom du personnage MAIN (si défini).</summary>
    Public Property CurrentMain As String = String.Empty


    ' ========= Vitesses / profils (stockées sous forme de libellés UI) =========
    ' On conserve des labels lisibles, pour compat avec la GUI et l'INI.
    ' Le parsing du facteur (×N) peut être fait côté Services/SendOps si besoin.

    ''' <summary>Profil de vitesse utilisé pour les invites (libellé UI).</summary>
    Public Property SpeedInvites As String = "Iop concentré (×1.00)"

    ''' <summary>Profil de vitesse utilisé pour l’auto-follow (libellé UI).</summary>
    Public Property SpeedAutoFollow As String = "Iop concentré (×1.00)"


    ' ========= Hotkeys généraux (chaînes normalisées lisibles) =========
    ' Exemple: "Ctrl+Alt+F", "F14", etc. (laisser vide si non configuré)

    ''' <summary>HK: ouvrir/afficher la fenêtre SquadMaster.</summary>
    Public Property HK_Open As String = String.Empty

    ''' <summary>HK: rafraîchir la liste des fenêtres/comptes.</summary>
    Public Property HK_Refresh As String = String.Empty

    ''' <summary>HK: ré-inviter la dernière sélection.</summary>
    Public Property HK_ReInvite As String = String.Empty

    ''' <summary>HK: lancer l’auto-follow (envoi de la touche dédiée à chaque compte actif).</summary>
    Public Property HK_AutoFollow As String = String.Empty

    ''' <summary>HK: focus précédent parmi les fenêtres actives connues.</summary>
    Public Property HK_Prev As String = String.Empty

    ''' <summary>HK: focus suivant parmi les fenêtres actives connues.</summary>
    Public Property HK_Next As String = String.Empty


    ' ========= Touches du jeu (raw + format "sendable") =========
    ' Raw = ce que l’utilisateur choisit (ex: "F14", "Ctrl+W", "Backspace")
    ' Sendable = ce qui est envoyé par SendKeys (ex: "{Backspace}", "^w")

    ''' <summary>Touche pour ouvrir le chat (raw, telle que saisie par l’utilisateur).</summary>
    Public Property ChatOpenRaw As String = String.Empty

    ''' <summary>Touche pour l’auto-follow (raw, telle que saisie par l’utilisateur).</summary>
    Public Property AutoFollowRaw As String = String.Empty

    ''' <summary>Représentation envoyable pour ouvrir le chat (par défaut: Backspace).</summary>
    Public Property ChatSendable As String = "{Backspace}"

    ''' <summary>Représentation envoyable pour l’auto-follow (par défaut: Ctrl+W → ^w).</summary>
    Public Property AutoFollowSendable As String = "^w"


    ' ========= Utilitaires =========

    ''' <summary>
    ''' Extrait un facteur numérique depuis un libellé de vitesse de type
    ''' "Nom (×1.50)". Retourne 1.0 si non parsable.
    ''' </summary>
    Public Shared Function ParseSpeedFactor(label As String) As Double
        If String.IsNullOrWhiteSpace(label) Then Return 1.0
        ' Cherche le pattern ×X.XX entre parenthèses
        Dim i As Integer = label.IndexOf("×"c)
        If i < 0 Then Return 1.0
        Dim j As Integer = label.IndexOf(")", i)
        If j < 0 Then Return 1.0
        Dim num = label.Substring(i + 1, j - (i + 1)).Trim()
        Dim f As Double
        If Double.TryParse(num, Globalization.NumberStyles.Float, Globalization.CultureInfo.InvariantCulture, f) Then
            Return f
        End If
        ' Essai culture fr (virgule)
        If Double.TryParse(num, Globalization.NumberStyles.Float, Globalization.CultureInfo.GetCultureInfo("fr-FR"), f) Then
            Return f
        End If
        Return 1.0
    End Function

    ''' <summary>
    ''' Calcule une temporisation (en millisecondes) en appliquant un libellé de vitesse.
    ''' Exemple: BaseDelayMs=120, label "Crâ vif (×1.50)" → 180 ms.
    ''' </summary>
    Public Shared Function ApplySpeed(BaseDelayMs As Integer, speedLabel As String) As Integer
        Dim factor = ParseSpeedFactor(speedLabel)
        Dim v As Double = BaseDelayMs * factor
        If v < 0 Then v = 0
        ' Clamp raisonnable (0..5000ms) pour éviter des valeurs aberrantes
        If v > 5000 Then v = 5000
        Return CInt(Math.Round(v))
    End Function

End Class
