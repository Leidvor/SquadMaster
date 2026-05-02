' File: Presentation/WinForms/SquadMasterForm.vb — champs + constructeur (Chrome, UiRows, Footer, Core, Tail).
Option Strict On
Option Explicit On
Option Infer On

Imports System.Reflection
Imports System.Text
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Diagnostics
Imports System.Linq
Imports System.Runtime.InteropServices   ' <-- pour DllImport (drag de la titlebar)
Imports System.Threading.Tasks

''' <summary>
''' Fenêtre principale de SquadMaster — UI responsive (cartes)
''' + barre de titre personnalisée (vert/or) à la place de la barre Windows.
''' - Titres au-dessus des sections
''' - Footer (Discord / version / auteur) toujours visible
''' - Boutons bas-droite sans chevauchement
''' - MinimumSize dynamique en fonction du contenu
''' - Gestion d'erreurs centralisée + logs
''' </summary>
Public NotInheritable Partial Class SquadMasterForm
    Inherits Form

#Region "Fields / state"

    Private ReadOnly _s As New AppState()
    Private ReadOnly _coordinator As SquadCoordinator
    Private _hk As Hotkeys

    ' Palette sombre (neutre + doré / vert discrets).
    Private ReadOnly _clrBg As Color = Color.FromArgb(15, 17, 21)
    Private ReadOnly _clrCard As Color = Color.FromArgb(23, 26, 33)
    Private ReadOnly _clrElevated As Color = Color.FromArgb(30, 35, 45)
    Private ReadOnly _clrAccent As Color = Color.FromArgb(200, 162, 71)
    Private ReadOnly _clrSuccess As Color = Color.FromArgb(34, 160, 107)
    Private ReadOnly _clrText As Color = Color.FromArgb(232, 236, 241)
    Private ReadOnly _clrSubtle As Color = Color.FromArgb(170, 179, 194)
    Private ReadOnly _clrBorder As Color = Color.FromArgb(43, 51, 64)
    Private ReadOnly _fontUi As New Font("Segoe UI", 9.0F, FontStyle.Regular, GraphicsUnit.Point)

    ' ROOT (layout principal)
    Private _root As TableLayoutPanel                    ' 3 lignes: Header / Rows / Footer
    Private _header As TableLayoutPanel
    Private _rowsCard As Panel
    Private _footerCard As Panel

    ' HEADER content
    Private _lblMain As Label
    Private _settingsHost As Panel
    Private _btnSettingsToggle As Button
    Private _cbSpeedInv As ComboBox, _cbSpeedAF As ComboBox
    Private _btnOpen As Button, _btnRefresh As Button, _btnRe As Button, _btnAF As Button, _btnPrev As Button, _btnNext As Button
    Private _btnChat As Button, _btnAFKey As Button

    ' ROWS
    Private _gridHeader As TableLayoutPanel
    Private _hdrChk As Button, _hdrAct As Button, _hdrSel As Label
    Private _rowsHost As Panel
    Private _rowTable As TableLayoutPanel
    Private _rows As New List(Of Row)

    ' FOOTER
    Private _lblWarn As Label
    Private _buttonsLeft As FlowLayoutPanel
    Private _buttonsRight As FlowLayoutPanel
    Private _btnDoRefresh As Button, _btnInvite As Button, _btnReInvite As Button, _btnAutoFollowAction As Button
    Private _btnClose As Button, _btnHelp As Button, _btnLogs As Button, _btnExport As Button
    Private _lblStatus As Label, _lnkDiscord As LinkLabel, _lblCopy As Label, _lblVer As Label

    ' Min-size dynamique
    Private _computedMinClientW As Integer = 900
    Private _computedMinClientH As Integer = 640

    ' === Chrome custom ===
    Private _chromeHost As Panel
    Private _contentHost As Panel
    Private _titleBar As Panel
    ' Prefix tb* for TitleBar buttons to avoid clash with footer _btnClose
    Private _tbBtnMin As Button, _tbBtnMax As Button, _tbBtnClose As Button, _lblCaption As Label
    Private Const USE_CUSTOM_TITLEBAR As Boolean = True
    ' Titlebar : style Win11 dans le thème
    Private ReadOnly TB_Fill As Color = Color.FromArgb(18, 21, 28)
    Private ReadOnly TB_Text As Color = Color.FromArgb(232, 236, 241)
    Private ReadOnly TB_Border As Color = Color.FromArgb(43, 51, 64)
    Private ReadOnly TB_Hover As Color = Color.FromArgb(34, 39, 50)
    Private ReadOnly TB_CloseHover As Color = Color.FromArgb(196, 54, 40)   ' rouge Win11-like

    Private Const INI_SEC_WINDOW As String = "WINDOW"

#End Region

#Region "Ctor / Version"

    Public Sub New()
        Text = "SquadMaster"
        StartPosition = FormStartPosition.CenterScreen
        KeyPreview = True
        AutoScaleMode = AutoScaleMode.Dpi
        BackColor = _clrBg
        ForeColor = _clrText
        Font = _fontUi
        TopMost = True

        _coordinator = New SquadCoordinator(_s)

        Try
            Dim icoPath = System.IO.Path.Combine(AppContext.BaseDirectory, "SquadMaster.ico")
            If System.IO.File.Exists(icoPath) Then Me.Icon = New Icon(icoPath)
        Catch ex As Exception
            Log.Warn("Chargement icone echoue: " & ex.Message)
        End Try

        _hk = New Hotkeys(Me.Handle)

        ' === IMPORTANT : installer le chrome custom avant de construire l'UI ===
        SetupCustomChrome()

        BuildUi()
    End Sub

    Private Shared Function GetVersion() As String
        Dim v = Assembly.GetExecutingAssembly().GetName().Version
        Return If(v Is Nothing, "0.0.0", v.ToString(3))
    End Function

#End Region
End Class

