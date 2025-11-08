' File: Utils/Ini.vb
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

    ''' <summary>Clé de section pour un compte donné.</summary>
    Public Function SecKey(name As String) As String
        Return "ACC_" & name
    End Function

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
