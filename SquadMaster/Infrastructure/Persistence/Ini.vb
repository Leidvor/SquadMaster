' File: Infrastructure/Persistence/Ini.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.IO
Imports System.Text

''' <summary>
''' Accès simple au fichier INI de SquadMaster (basé sur Get/WritePrivateProfileString).
''' </summary>
Public Module Ini

    ''' <summary>Répertoire de base %AppData%\SquadMaster (créé au besoin).</summary>
    Public ReadOnly Property BaseDirectory As String
        Get
            Dim p = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SquadMaster")
            If Not Directory.Exists(p) Then
                Directory.CreateDirectory(p)
            End If
            Return p
        End Get
    End Property

    ''' <summary>Chemin complet du fichier de configuration INI.</summary>
    Public ReadOnly Property ConfigPath As String
        Get
            Return Path.Combine(BaseDirectory, "config.ini")
        End Get
    End Property

    ''' <summary>Dossier pour exports/logs de support.</summary>
    Public ReadOnly Property SupportDirectory As String
        Get
            Dim d = Path.Combine(BaseDirectory, "support")
            If Not Directory.Exists(d) Then Directory.CreateDirectory(d)
            Return d
        End Get
    End Property

    ''' <summary>Dossier des logs de l’application.</summary>
    Public ReadOnly Property LogsDirectory As String
        Get
            Dim d = Path.Combine(BaseDirectory, "logs")
            If Not Directory.Exists(d) Then Directory.CreateDirectory(d)
            Return d
        End Get
    End Property

    ''' <summary> Section INI d’un perso ; <c>[</c>/<c>]</c>/<c>%</c> dans le nom sont échappés (sections Windows INI). </summary>
    Public Function SecKey(name As String) As String
        If name Is Nothing Then Return "ACC_"
        Return "ACC_" & EscapeAccountNameForIniSection(name)
    End Function

    Friend Function EscapeAccountNameForIniSection(name As String) As String
        Dim sb As New StringBuilder(Math.Max(8, name.Length * 3))
        For Each ch In name
            Select Case ch
                Case "%"c
                    sb.Append("%25")
                Case "["c
                    sb.Append("%5B")
                Case "]"c
                    sb.Append("%5D")
                Case Else
                    sb.Append(ch)
            End Select
        Next
        Return sb.ToString()
    End Function

    Friend Function AccountNameUsedLegacyIniSection(name As String) As Boolean
        If String.IsNullOrEmpty(name) Then Return False
        Return name.IndexOfAny(New Char() {"["c, "]"c}) >= 0
    End Function

    ''' <summary> Lit une clé perso (section échappée, puis repli section brute si migration). </summary>
    Public Function ReadAccountIni(name As String, key As String, defaultValue As String) As String
        Dim secSafe = SecKey(name)
        Dim v = Read(secSafe, key, "")
        If v <> "" Then Return v
        If AccountNameUsedLegacyIniSection(name) Then
            Return Read("ACC_" & name, key, defaultValue)
        End If
        Return defaultValue
    End Function

    ''' <summary> Supprime les sections perso (brute + échappée) avant réécriture. </summary>
    Public Sub DeleteAccountSectionsForWrite(name As String)
        If String.IsNullOrEmpty(name) Then Return
        If AccountNameUsedLegacyIniSection(name) Then
            DeleteSection("ACC_" & name)
        End If
        DeleteSection(SecKey(name))
    End Sub

    ''' <summary>Lit une valeur (retourne defaultValue si absente).</summary>
    Public Function Read(section As String, key As String, defaultValue As String) As String
        EnsureBaseDir()
        Dim sb As New StringBuilder(1024)
        Native.GetPrivateProfileString(section, key, defaultValue, sb, sb.Capacity, ConfigPath)
        Return sb.ToString()
    End Function

    ''' <summary>Écrit une valeur (ou supprime la clé si value = Nothing).</summary>
    Public Sub Write(section As String, key As String, value As String)
        EnsureBaseDir()
        Native.WritePrivateProfileString(section, key, value, ConfigPath)
    End Sub

    ''' <summary>Supprime une section complète.</summary>
    Public Sub DeleteSection(section As String)
        EnsureBaseDir()
        Native.WritePrivateProfileString(section, Nothing, Nothing, ConfigPath)
    End Sub

    Private Sub EnsureBaseDir()
        Dim dummy = BaseDirectory
    End Sub

End Module
