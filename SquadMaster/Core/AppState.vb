' File: Core/AppState.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq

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

    ''' <summary>Équipe actuellement active pour le switch/les actions (1 ou 2).</summary>
    Public Property ActiveTeam As Integer = 1


    ' ========= Vitesses / profils (stockées sous forme de libellés UI) =========
    ' Libellés avec facteur ×N : N est un multiplicateur de vitesse (plus N est grand, plus c’est rapide → délais plus courts).

    ''' <summary>Profil par défaut : ×2 = vitesse de base (référence « normale »).</summary>
    Public Const DefaultSpeedProfileLabel As String = "Crâ vif (×2.00)"

    ''' <summary>Profil de vitesse utilisé pour les invites (libellé UI).</summary>
    Public Property SpeedInvites As String = DefaultSpeedProfileLabel

    ''' <summary>Profil de vitesse utilisé pour l’auto-follow (libellé UI).</summary>
    Public Property SpeedAutoFollow As String = DefaultSpeedProfileLabel

    ''' <summary>Liste unique des profils proposés (WPF + WinForms).</summary>
    Public Shared Function SpeedProfileLabels() As String()
        Return {
            "Féca posé (×0.50)",
            "Iop concentré (×1.00)",
            "Crâ vif (×2.00)",
            "Ouginak en chasse (×5.00)"
        }
    End Function

    ''' <summary> Corrige « x »→« × » ou remplace un libellé inconnu par le défaut. </summary>
    Public Shared Function NormalizeStoredSpeedLabel(stored As String) As String
        If String.IsNullOrWhiteSpace(stored) Then Return DefaultSpeedProfileLabel
        Dim arr = SpeedProfileLabels()
        If arr.Contains(stored) Then Return stored
        Dim alt = stored.Replace("x"c, "×"c).Replace("X"c, "×"c)
        If arr.Contains(alt) Then Return alt
        Return DefaultSpeedProfileLabel
    End Function


    ' ========= Hotkeys généraux (chaînes normalisées lisibles) =========
    ' Exemple: "Ctrl+Alt+F", "F14", etc. (laisser vide si non configuré)

    ''' <summary>HK: afficher SquadMaster et le remettre au premier plan.</summary>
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

    ''' <summary>HK: focus précédent dans Team 1.</summary>
    Public Property HK_PrevTeam1 As String = String.Empty

    ''' <summary>HK: focus suivant dans Team 1.</summary>
    Public Property HK_NextTeam1 As String = String.Empty

    ''' <summary>HK: focus précédent dans Team 2.</summary>
    Public Property HK_PrevTeam2 As String = String.Empty

    ''' <summary>HK: focus suivant dans Team 2.</summary>
    Public Property HK_NextTeam2 As String = String.Empty


    ' ========= Touches du jeu (raw + format "sendable") =========
    ' Raw = ce que l’utilisateur choisit (ex: "F14", "Ctrl+W", "Backspace")
    ' Sendable = ce qui est envoyé par SendKeys (ex: "{Backspace}", "^w")

    ''' <summary>Touche pour ouvrir le chat (raw, telle que saisie par l’utilisateur).</summary>
    Public Property ChatOpenRaw As String = String.Empty

    ''' <summary>Touche pour l’auto-follow (raw, telle que saisie par l’utilisateur).</summary>
    Public Property AutoFollowRaw As String = String.Empty

    ''' <summary>Client cible pour la détection des fenêtres (Unity vs Retro).</summary>
    Public Property DofusClientKind As DofusClientKind = DofusClientKind.Unity

    ''' <summary>Chemin du fichier de bindings Dofus (dofus.json) utilisé pour l'import automatique des touches.</summary>
    Public Property DofusBindingsPath As String = String.Empty

    ''' <summary>Représentation envoyable pour ouvrir le chat (vide = aucune touche).</summary>
    Public Property ChatSendable As String = String.Empty

    ''' <summary>Représentation envoyable pour l’auto-follow (par défaut: Ctrl+W → ^w).</summary>
    Public Property AutoFollowSendable As String = "^w"

    ' ========= Préférences UI =========

    ''' <summary>Démarre automatiquement SquadMaster à l'ouverture de session Windows.</summary>
    Public Property StartWithWindows As Boolean = False

    ''' <summary>Active ou désactive l'affichage des notifications in-app.</summary>
    Public Property NotificationsEnabled As Boolean = True

    ''' <summary>Demande une confirmation avant les actions potentiellement risquées (ex: envoi groupé).</summary>
    Public Property ConfirmSensitiveActions As Boolean = True

    ''' <summary>Alléger les clients Dofus en arrière-plan (priorité sous la normale + mode économie Windows). Désactivé par défaut.</summary>
    Public Property BackgroundThrottleEnabled As Boolean = False

    ''' <summary>Niveau d'allègement : 0 = sous la normale (léger), 1 = inactive (fort).</summary>
    Public Property BackgroundThrottleLevel As Integer = 0

    ''' <summary>Télécharge automatiquement les portraits manquants (une vérification par jour au plus). Désactivé par défaut.</summary>
    Public Property AutoUpdateFaces As Boolean = False


    ' ========= Utilitaires =========

    ''' <summary>
    ''' Extrait le multiplicateur de vitesse N depuis un libellé « … (×N) » (plus N est grand, plus l’action est rapide).
    ''' Retourne 1.0 si non parsable.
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
    ''' Délai en ms après application du profil : <c>délai = base / N</c> (×5 → 5× plus rapide, ×0,5 → 2× plus lent).
    ''' </summary>
    Public Shared Function ApplySpeed(BaseDelayMs As Integer, speedLabel As String) As Integer
        Dim factor = ParseSpeedFactor(speedLabel)
        If factor <= 0.0R Then factor = 1.0R
        Dim v As Double = BaseDelayMs / factor
        If v < 0 Then v = 0
        If v > 5000 Then v = 5000
        Return CInt(Math.Round(v))
    End Function

End Class
