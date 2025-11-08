' File: Forms/SquadMasterForm.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Text
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Diagnostics
Imports System.Linq

''' <summary>
''' Fenêtre principale de SquadMaster — UI responsive (cartes) :
''' - Titres au-dessus des sections
''' - Footer (Discord / version / auteur) toujours visible
''' - Boutons bas-droite sans chevauchement
''' - MinimumSize dynamique en fonction du contenu
''' - Gestion d'erreurs centralisée + logs
''' </summary>
Public NotInheritable Class SquadMasterForm
    Inherits Form

#Region "Fields / state"
    Private ReadOnly _s As New AppState()
    Private _hk As Hotkeys

    ' THEME
    Private ReadOnly _clrBg As Color = Color.FromArgb(248, 249, 251)
    Private ReadOnly _clrCard As Color = Color.White
    Private ReadOnly _clrAccent As Color = Color.FromArgb(210, 36, 45)
    Private ReadOnly _clrText As Color = Color.FromArgb(33, 37, 41)
    Private ReadOnly _clrSubtle As Color = Color.FromArgb(108, 117, 125)
    Private ReadOnly _clrBorder As Color = Color.FromArgb(222, 226, 230)
    Private ReadOnly _fontUi As New Font("Segoe UI", 9.0F, FontStyle.Regular, GraphicsUnit.Point)

    ' ROOT
    Private _root As TableLayoutPanel                    ' 3 lignes: Header / Rows / Footer
    Private _header As TableLayoutPanel
    Private _rowsCard As Panel
    Private _footerCard As Panel

    ' HEADER content
    Private _lblMain As Label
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
    Private _btnDoRefresh As Button, _btnInvite As Button, _btnReInvite As Button
    Private _btnClose As Button, _btnHelp As Button, _btnLogs As Button, _btnExport As Button
    Private _lblStatus As Label, _lnkDiscord As LinkLabel, _lblCopy As Label, _lblVer As Label

    Private _lastInvite As List(Of String) = New List(Of String)

    ' Min-size dynamique
    Private _computedMinClientW As Integer = 900
    Private _computedMinClientH As Integer = 640

    Private Const INI_SEC_WINDOW As String = "WINDOW"
#End Region

#Region "Ctor / Version"
    Public Sub New()
        Text = "SquadMaster — v" & GetVersion()
        StartPosition = FormStartPosition.CenterScreen
        KeyPreview = True
        AutoScaleMode = AutoScaleMode.Dpi
        BackColor = _clrBg
        ForeColor = _clrText
        Font = _fontUi

        Try
            Dim icoPath = System.IO.Path.Combine(Application.StartupPath, "SquadMaster.ico")
            If System.IO.File.Exists(icoPath) Then Me.Icon = New Icon(icoPath)
        Catch
        End Try

        _hk = New Hotkeys(Me.Handle)
        BuildUi()
    End Sub

    Private Shared Function GetVersion() As String
        Return "1.2.0"
    End Function
#End Region

#Region "UI build"
    Private Sub BuildUi()
        _root = New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .Padding = New Padding(12),
            .ColumnCount = 1,
            .RowCount = 3
        }
        _root.RowStyles.Add(New RowStyle(SizeType.AutoSize))            ' Header (AutoSize)
        _root.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))     ' Rows (s'étire)
        _root.RowStyles.Add(New RowStyle(SizeType.AutoSize))            ' Footer (AutoSize)
        Controls.Add(_root)

        BuildHeader()
        BuildRowsCard()
        BuildFooterCard()

        _root.Controls.Add(_header, 0, 0)
        _root.Controls.Add(_rowsCard, 0, 1)
        _root.Controls.Add(_footerCard, 0, 2)

        LoadWindowBounds()
        LoadFromIni()
        ApplyGenButtonsText()
        ApplyGameButtonsText()
        RefreshAll()

        ' Recalcule le min-size une fois l'UI en place
        RecomputeMinimumSize()
        ' Empêche de démarrer en-dessous du mini
        EnsureAtLeastMinimum()
        ' Recalcule à chaque changement de taille de contenu/forme
        AddHandler Me.ResizeEnd, Sub() RecomputeMinimumSize()
        AddHandler Me.SizeChanged, Sub() EnsureAtLeastMinimum()
    End Sub

    Private Sub BuildHeader()
        _header = New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 1, .RowCount = 3}
        _header.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        _header.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        _header.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        ' SECTION 1 — Main & Profils
        Dim g0 = MakeGrid4Cols(2)
        g0.Controls.Add(MakeLabel("Main :"), 0, 0)
        _lblMain = New Label With {.Dock = DockStyle.Fill, .AutoSize = True, .Font = New Font("Segoe UI Semibold", 10.0F, FontStyle.Bold), .Text = "—", .TextAlign = ContentAlignment.MiddleLeft}
        g0.Controls.Add(_lblMain, 1, 0)

        g0.Controls.Add(MakeLabel("Profil vitesse (invites) :"), 0, 1)
        _cbSpeedInv = New ComboBox With {.Dock = DockStyle.Fill, .DropDownStyle = ComboBoxStyle.DropDownList}
        _cbSpeedInv.Items.AddRange(SpeedLabels())
        AddHandler _cbSpeedInv.SelectedIndexChanged, Sub(sender As Object, e As EventArgs)
                                                         _s.SpeedInvites = _cbSpeedInv.Text
                                                         Ini.Write("SPEED", "invites", _s.SpeedInvites)
                                                     End Sub
        g0.Controls.Add(_cbSpeedInv, 1, 1)

        g0.Controls.Add(MakeLabel("Profil de vitesse (auto-follow) :"), 2, 1)
        _cbSpeedAF = New ComboBox With {.Dock = DockStyle.Fill, .DropDownStyle = ComboBoxStyle.DropDownList}
        _cbSpeedAF.Items.AddRange(SpeedLabels())
        AddHandler _cbSpeedAF.SelectedIndexChanged, Sub(sender As Object, e As EventArgs)
                                                        _s.SpeedAutoFollow = _cbSpeedAF.Text
                                                        Ini.Write("SPEED", "autofollow", _s.SpeedAutoFollow)
                                                    End Sub
        g0.Controls.Add(_cbSpeedAF, 3, 1)

        _header.Controls.Add(MakeSection("Main • Profils de vitesse", g0))

        ' SECTION 2 — Raccourcis généraux
        Dim g1 = MakeGrid4Cols(3)
        g1.Controls.Add(MakeLabel("Rafraîchir :"), 0, 0)
        _btnRefresh = MakePickButton(Sub() SetGen("refresh")) : _btnRefresh.Dock = DockStyle.Fill
        g1.Controls.Add(_btnRefresh, 1, 0)

        g1.Controls.Add(MakeLabel("Auto-follow :"), 2, 0)
        _btnAF = MakePickButton(Sub() SetGen("autofollow")) : _btnAF.Dock = DockStyle.Fill
        g1.Controls.Add(_btnAF, 3, 0)

        g1.Controls.Add(MakeLabel("Ouvrir la fenêtre :"), 0, 1)
        _btnOpen = MakePickButton(Sub() SetGen("open")) : _btnOpen.Dock = DockStyle.Fill
        g1.Controls.Add(_btnOpen, 1, 1)

        g1.Controls.Add(MakeLabel("Focus précédent :"), 2, 1)
        _btnPrev = MakePickButton(Sub() SetGen("prev")) : _btnPrev.Dock = DockStyle.Fill
        g1.Controls.Add(_btnPrev, 3, 1)

        g1.Controls.Add(MakeLabel("Ré-inviter :"), 0, 2)
        _btnRe = MakePickButton(Sub() SetGen("reinvite")) : _btnRe.Dock = DockStyle.Fill
        g1.Controls.Add(_btnRe, 1, 2)

        g1.Controls.Add(MakeLabel("Focus suivant :"), 2, 2)
        _btnNext = MakePickButton(Sub() SetGen("next")) : _btnNext.Dock = DockStyle.Fill
        g1.Controls.Add(_btnNext, 3, 2)

        _header.Controls.Add(MakeSection("Raccourcis généraux", g1))

        ' SECTION 3 — Touches du jeu
        Dim g2 = MakeGrid4Cols(1)
        g2.Controls.Add(MakeLabel("Touche du chat :"), 0, 0)
        _btnChat = MakePickButton(Sub() PickChat()) : _btnChat.Dock = DockStyle.Fill
        g2.Controls.Add(_btnChat, 1, 0)

        g2.Controls.Add(MakeLabel("Touche auto-follow :"), 2, 0)
        _btnAFKey = MakePickButton(Sub() PickAF()) : _btnAFKey.Dock = DockStyle.Fill
        g2.Controls.Add(_btnAFKey, 3, 0)

        _header.Controls.Add(MakeSection("Touches du jeu", g2))
    End Sub

    Private Function MakeSection(title As String, content As Control) As Panel
        Dim card As New Panel With {
        .BackColor = _clrCard,
        .Dock = DockStyle.Top,
        .Padding = New Padding(14),
        .AutoSize = True
    }
        card.Margin = New Padding(0, 0, 0, 10)

        ' 1) contenu (ajouté en premier) → restera sous le header
        content.Dock = DockStyle.Top
        card.Controls.Add(content)

        ' 2) header (ajouté en dernier) → se place au-dessus (DockStyle.Top)
        Dim head As New TableLayoutPanel With {
        .Dock = DockStyle.Top,
        .AutoSize = True,
        .ColumnCount = 1, .RowCount = 2
    }
        head.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        head.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        Dim lbl As New Label With {
        .Text = title,
        .AutoSize = True,
        .Font = New Font("Segoe UI Semibold", 10.0F, FontStyle.Bold),
        .ForeColor = _clrText,
        .Dock = DockStyle.Top,
        .Margin = New Padding(0, 0, 0, 8)
    }
        Dim hr As New Panel With {
        .Height = 1, .Dock = DockStyle.Top,
        .BackColor = _clrBorder, .Margin = New Padding(0, 0, 0, 12)
    }
        head.Controls.Add(lbl, 0, 0)
        head.Controls.Add(hr, 0, 1)

        card.Controls.Add(head) ' ← ajouté en dernier = tout en haut
        Return card
    End Function

    Private Function MakeGrid4Cols(nbRows As Integer) As TableLayoutPanel
        Dim g As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 4, .RowCount = nbRows}
        g.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        g.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        g.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        g.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        For i = 0 To nbRows - 1
            g.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        Next
        g.Margin = New Padding(0)
        Return g
    End Function

    Private Function MakeLabel(txt As String) As Label
        Return New Label With {.Text = txt, .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft, .AutoSize = True}
    End Function
#End Region

#Region "Rows card"
    Private NotInheritable Class Row
        Public chk As CheckBox
        Public lblName As Label
        Public txtInit As TextBox
        Public btnHK As Button
        Public chkActive As CheckBox
        Public btnMain As Button
    End Class

    Private Sub BuildRowsCard()
        _rowsCard = New Panel With {.BackColor = _clrCard, .Dock = DockStyle.Fill, .Padding = New Padding(12)}

        Dim vertical As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 1, .RowCount = 3}
        vertical.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        vertical.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
        vertical.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        ' En-têtes
        _gridHeader = New TableLayoutPanel With {.Dock = DockStyle.Top, .ColumnCount = 6, .AutoSize = True}
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 28))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 120))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 160))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 70))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 60))

        _hdrChk = New Button With {.Text = "✓", .AutoSize = True, .Margin = New Padding(0, 2, 8, 2)}
        AddHandler _hdrChk.Click, Sub() ToggleSelectAll()
        _hdrSel = New Label With {.Text = "Personnage", .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft}
        AddHandler _hdrSel.Click, Sub() ToggleSelectAll()
        Dim lblInit As New Label With {.Text = "🎯 Initiative", .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleRight}
        Dim lblHK As New Label With {.Text = "⌨ Raccourci", .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleRight}
        _hdrAct = New Button With {.Text = "Actif", .AutoSize = True}
        AddHandler _hdrAct.Click, Sub() ToggleAllActive()
        Dim lblMain As New Label With {.Text = "Main", .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleCenter}

        _gridHeader.Controls.Add(_hdrChk, 0, 0)
        _gridHeader.Controls.Add(_hdrSel, 1, 0)
        _gridHeader.Controls.Add(lblInit, 2, 0)
        _gridHeader.Controls.Add(lblHK, 3, 0)
        _gridHeader.Controls.Add(_hdrAct, 4, 0)
        _gridHeader.Controls.Add(lblMain, 5, 0)

        ' Lignes
        _rowsHost = New Panel With {.Dock = DockStyle.Fill, .AutoScroll = True, .MinimumSize = New Size(0, 120)}
        _rowTable = New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink, .ColumnCount = 6}
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 28))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 120))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 160))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 70))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 60))
        _rowsHost.Controls.Add(_rowTable)

        _lblWarn = New Label With {.Text = "⚠️ Les raccourcis ne fonctionnent que lorsque cette fenêtre est fermée.", .Dock = DockStyle.Top, .ForeColor = _clrSubtle, .Margin = New Padding(0, 8, 0, 0)}

        vertical.Controls.Add(_gridHeader, 0, 0)
        vertical.Controls.Add(_rowsHost, 0, 1)
        vertical.Controls.Add(_lblWarn, 0, 2)
        _rowsCard.Controls.Add(vertical)
    End Sub

    Private Sub BuildRows()
        _rowTable.SuspendLayout()
        _rowTable.Controls.Clear()
        _rowTable.RowStyles.Clear()
        _rowTable.RowCount = 0
        _rows.Clear()

        For Each a In _s.Accounts
            _rowTable.RowCount += 1
            _rowTable.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            Dim r As New Row()

            r.chk = New CheckBox With {.Checked = a.Selected, .Margin = New Padding(0, 3, 0, 3)}
            Dim thisRow = r
            AddHandler r.chk.CheckedChanged,
                Sub(sender As Object, e As EventArgs)
                    a.Selected = thisRow.chk.Checked
                    SaveAccount(a)
                    Dim idx As Integer = _rows.IndexOf(thisRow)
                    If idx >= 0 Then UpdateRowColors(idx)
                End Sub
            _rowTable.Controls.Add(r.chk, 0, _rowTable.RowCount - 1)

            r.lblName = New Label With {.Text = a.Name, .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft, .AutoEllipsis = True}
            AddHandler r.lblName.Click, Sub() SetMain(a)
            _rowTable.Controls.Add(r.lblName, 1, _rowTable.RowCount - 1)

            r.txtInit = New TextBox With {.Text = a.Initiative.ToString(), .Dock = DockStyle.Fill, .Margin = New Padding(6, 0, 6, 0)}
            AddHandler r.txtInit.Leave,
                Sub()
                    Dim v As Integer
                    If Integer.TryParse(r.txtInit.Text.Trim(), v) Then
                        If v <> a.Initiative Then
                            a.Initiative = v
                            SaveAccount(a)
                            SortAccounts()
                            BuildRows()
                        End If
                    Else
                        r.txtInit.Text = a.Initiative.ToString()
                    End If
                End Sub
            _rowTable.Controls.Add(r.txtInit, 2, _rowTable.RowCount - 1)

            r.btnHK = New Button With {.Text = If(String.IsNullOrWhiteSpace(a.Hotkey), "(définir)", Pretty(a.Hotkey)), .Dock = DockStyle.Fill, .Margin = New Padding(6, 0, 6, 0)}
            AddHandler r.btnHK.Click,
                Sub()
                    Dim picked = PromptHotkey(a.Hotkey)
                    If picked Is Nothing Then Return
                    If picked <> "" Then
                        a.Hotkey = Normalize(picked)
                        SaveAccount(a)
                        r.btnHK.Text = Pretty(a.Hotkey)
                        BindAllHotkeys()
                    End If
                    WarnConflict(a.Hotkey)
                End Sub
            _rowTable.Controls.Add(r.btnHK, 3, _rowTable.RowCount - 1)

            r.chkActive = New CheckBox With {.Checked = a.Active, .Anchor = AnchorStyles.None}
            AddHandler r.chkActive.CheckedChanged,
                Sub(sender As Object, e As EventArgs)
                    a.Active = r.chkActive.Checked
                    SaveAccount(a)
                End Sub
            _rowTable.Controls.Add(r.chkActive, 4, _rowTable.RowCount - 1)

            r.btnMain = New Button With {.Text = If(a.IsMain, "★", "☆"), .AutoSize = True, .Anchor = AnchorStyles.None}
            AddHandler r.btnMain.Click, Sub() SetMain(a)
            _rowTable.Controls.Add(r.btnMain, 5, _rowTable.RowCount - 1)

            _rows.Add(r)
            UpdateRowColors(_rows.Count - 1)
        Next
        _rowTable.ResumeLayout()

        ' nouvelle taille mini après rendu des lignes
        RecomputeMinimumSize()
    End Sub

    Private Sub UpdateRowColors(idx As Integer)
        Dim a = _s.Accounts(idx) : Dim r = _rows(idx)
        If a.IsMain Then
            r.lblName.ForeColor = Color.DarkGreen
        ElseIf a.Selected Then
            r.lblName.ForeColor = Color.SeaGreen
        Else
            r.lblName.ForeColor = _clrText
        End If
        r.btnHK.ForeColor = If(a.Selected, Color.SeaGreen, _clrText)
        r.btnMain.Text = If(a.IsMain, "★", "☆")
    End Sub
#End Region

#Region "Footer"
    Private Sub BuildFooterCard()
        _footerCard = New Panel With {.BackColor = _clrCard, .Dock = DockStyle.Bottom, .Padding = New Padding(12)}

        Dim outer As New TableLayoutPanel With {.Dock = DockStyle.Fill, .AutoSize = True, .ColumnCount = 1, .RowCount = 2}
        outer.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        outer.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        ' Ligne de boutons : [gauche] [spacer %] [droite]
        Dim line As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 3, .Margin = New Padding(0)}
        line.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        line.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F)) ' espace extensible
        line.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))

        _buttonsLeft = New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.LeftToRight, .WrapContents = True, .Margin = New Padding(0)}
        _btnDoRefresh = MakeActionButton("Rafraîchir")
        AddHandler _btnDoRefresh.Click, Sub() SafeRun(AddressOf RefreshAll, "RefreshAll()")
        _btnInvite = MakeActionButton("Inviter")
        AddHandler _btnInvite.Click, Sub() SafeRun(AddressOf DoInviteFromSelection, "Inviter")
        _btnReInvite = MakeActionButton("Ré-inviter dernière sélection")
        AddHandler _btnReInvite.Click, Sub() SafeRun(AddressOf DoReInviteLast, "Ré-inviter dernière sélection")
        _buttonsLeft.Controls.AddRange(New Control() {_btnDoRefresh, _btnInvite, _btnReInvite})
        line.Controls.Add(_buttonsLeft, 0, 0)

        line.Controls.Add(New Panel With {.Dock = DockStyle.Fill}, 1, 0) ' spacer

        _buttonsRight = New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.LeftToRight, .WrapContents = True, .Margin = New Padding(0)}
        _btnClose = MakeActionButton("Fermer")
        AddHandler _btnClose.Click, Sub() AskClose()
        _btnHelp = MakeActionButton("Aide")
        AddHandler _btnHelp.Click, Sub() ShowHelp()
        _btnLogs = MakeActionButton("Logs")
        AddHandler _btnLogs.Click, Sub() Log.OpenLogsFolder()
        _btnExport = MakePrimaryButton("Créer un paquet de support")
        AddHandler _btnExport.Click, Sub() SafeRun(AddressOf OnExportSupport, "Créer un paquet de support")
        _buttonsRight.Controls.AddRange(New Control() {_btnClose, _btnHelp, _btnLogs, _btnExport})
        line.Controls.Add(_buttonsRight, 2, 0)

        ' Status bar
        Dim status As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 3, .Margin = New Padding(0, 8, 0, 0)}
        status.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 60.0F))
        status.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 20.0F))
        status.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 20.0F))

        _lblStatus = New Label With {.Text = "—", .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft}
        _lnkDiscord = New LinkLabel With {.Text = "Rejoindre le Discord", .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft}
        AddHandler _lnkDiscord.LinkClicked, Sub() Process.Start(New ProcessStartInfo With {.UseShellExecute = True, .FileName = "https://discord.gg/T8g77e93"})
        Dim right As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2}
        right.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        right.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        _lblVer = New Label With {.Text = "v" & GetVersion(), .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleRight}
        _lblCopy = New Label With {.Text = "© 2025 Leidvør", .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleRight}
        right.Controls.Add(_lblVer, 0, 0)
        right.Controls.Add(_lblCopy, 1, 0)

        status.Controls.Add(_lblStatus, 0, 0)
        status.Controls.Add(_lnkDiscord, 1, 0)
        status.Controls.Add(right, 2, 0)

        outer.Controls.Add(line, 0, 0)
        outer.Controls.Add(status, 0, 1)
        _footerCard.Controls.Add(outer)
    End Sub

    Private Function MakePickButton(onClick As Action) As Button
        Dim b As New Button With {.Text = "(définir)", .AutoSize = False, .Margin = New Padding(6, 0, 6, 0)}
        AddHandler b.Click, Sub() onClick()
        Return b
    End Function

    Private Function MakeActionButton(text As String) As Button
        Return New Button With {.Text = text, .AutoSize = True, .Margin = New Padding(0, 0, 8, 0)}
    End Function

    Private Function MakePrimaryButton(text As String) As Button
        Dim b As New Button With {.Text = text, .AutoSize = True, .BackColor = _clrAccent, .ForeColor = Color.White, .FlatStyle = FlatStyle.Flat}
        b.FlatAppearance.BorderSize = 0
        b.Margin = New Padding(8, 0, 0, 0)
        Return b
    End Function
#End Region

#Region "INI / persistence"
    Private Sub LoadFromIni()
        _s.SpeedInvites = If(Ini.Read("SPEED", "invites", _s.SpeedInvites), _s.SpeedInvites)
        _s.SpeedAutoFollow = If(Ini.Read("SPEED", "autofollow", _s.SpeedAutoFollow), _s.SpeedAutoFollow)
        _cbSpeedInv.Text = _s.SpeedInvites
        _cbSpeedAF.Text = _s.SpeedAutoFollow

        _s.ChatOpenRaw = Ini.Read("GLOBAL", "chat_open", _s.ChatOpenRaw)
        _s.AutoFollowRaw = Ini.Read("GLOBAL", "autofollow_key", _s.AutoFollowRaw)
        _s.ChatSendable = If(String.IsNullOrWhiteSpace(_s.ChatOpenRaw), "{Backspace}", ToSendable(_s.ChatOpenRaw))
        _s.AutoFollowSendable = If(String.IsNullOrWhiteSpace(_s.AutoFollowRaw), "^w", ToSendable(_s.AutoFollowRaw))

        _s.HK_Open = Ini.Read("HKGEN", "open", _s.HK_Open)
        _s.HK_Refresh = Ini.Read("HKGEN", "refresh", _s.HK_Refresh)
        _s.HK_ReInvite = Ini.Read("HKGEN", "reinvite", _s.HK_ReInvite)
        _s.HK_AutoFollow = Ini.Read("HKGEN", "autofollow", _s.HK_AutoFollow)
        _s.HK_Prev = Ini.Read("HKGEN", "prev", _s.HK_Prev)
        _s.HK_Next = Ini.Read("HKGEN", "next", _s.HK_Next)

        _s.CurrentMain = Ini.Read("GLOBAL", "main", "")
        _lblMain.Text = If(String.IsNullOrWhiteSpace(_s.CurrentMain), "—", "★ " & _s.CurrentMain)
    End Sub

    Private Sub SaveAccount(acc As Account)
        Dim sec = Ini.SecKey(acc.Name)
        Ini.DeleteSection(sec)
        Ini.Write(sec, "initiative", acc.Initiative.ToString())
        Ini.Write(sec, "hotkey", acc.Hotkey)
        Ini.Write(sec, "active", If(acc.Active, "1", "0"))
        Ini.Write(sec, "selected", If(acc.Selected, "1", "0"))
    End Sub
#End Region

#Region "Detect / sort"
    Private Sub DetectWindows()
        Log.Info("Détection des fenêtres Dofus…")

        Dim prev = _s.Accounts.ToDictionary(Function(x) x.Name.ToLowerInvariant())
        _s.Accounts.Clear()

        Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For Each w In WindowService.ListDofusWindows()
            Dim nm = WindowService.ExtractNameFromTitle(w.title)
            If String.IsNullOrWhiteSpace(nm) Then Continue For
            If seen.Contains(nm) Then Continue For
            seen.Add(nm)

            Dim a As Account
            If prev.ContainsKey(nm.ToLowerInvariant()) Then
                Dim p = prev(nm.ToLowerInvariant())
                a = New Account With {
                    .Name = p.Name, .Initiative = p.Initiative, .Hotkey = p.Hotkey,
                    .Active = p.Active, .Selected = p.Selected, .IsMain = (p.Name = _s.CurrentMain)
                }
            Else
                a = New Account With {.Name = nm, .Active = True, .IsMain = (nm = _s.CurrentMain)}
            End If

            a.Hwnd = w.h
            _s.Accounts.Add(a)

            Dim sec = Ini.SecKey(a.Name)
            Dim iniI = Ini.Read(sec, "initiative", "")
            If iniI <> "" Then a.Initiative = Integer.Parse(iniI)
            Dim hk = Ini.Read(sec, "hotkey", "")
            If hk <> "" Then a.Hotkey = hk
            a.Active = (Ini.Read(sec, "active", If(a.Active, "1", "0")) = "1")
            a.Selected = (Ini.Read(sec, "selected", If(a.Selected, "1", "0")) = "1")
        Next

        SortAccounts()
        Log.Info("Fenêtres détectées : " & _s.Accounts.Count.ToString())
    End Sub

    Private Sub SortAccounts()
        Dim mains = _s.Accounts.Where(Function(a) a.IsMain).ToList()
        Dim rest = _s.Accounts.Where(Function(a) Not a.IsMain).OrderByDescending(Function(a) a.Initiative).ThenBy(Function(a) a.Name).ToList()
        _s.Accounts = mains.Concat(rest).ToList()
    End Sub
#End Region

#Region "Actions"
    Private Sub RefreshAll()
        Try
            _lblStatus.Text = "Rafraîchissement…"
            DetectWindows()
            _lblMain.Text = If(String.IsNullOrWhiteSpace(_s.CurrentMain), "—", "★ " & _s.CurrentMain)
            BuildRows()
            _lblStatus.Text = "Fenêtres détectées : " & _s.Accounts.Count.ToString()
            UnbindAccountHotkeys()
        Catch ex As Exception
            ShowError("RefreshAll()", ex)
        End Try
    End Sub

    Private Sub DoInviteFromSelection()
        Try
            Dim main = _s.Accounts.FirstOrDefault(Function(a) a.IsMain)
            If main Is Nothing OrElse main.Hwnd = IntPtr.Zero Then
                MessageBox.Show("Aucun MAIN défini.", "Inviter")
                Return
            End If

            Dim targets = _s.Accounts.Where(Function(a) a.Selected AndAlso a.Active AndAlso a IsNot main).ToList()
            If targets.Count = 0 Then
                MessageBox.Show("Aucun personnage sélectionné.", "Inviter")
                Return
            End If

            Log.Info("Invite depuis MAIN '" & main.Name & "' → " & targets.Count.ToString() & " cible(s)")
            WindowService.BringToFront(main.Hwnd)
            For Each t In targets
                SendOps.Delay(120, _s.SpeedInvites)
                SendOps.SendToActive(_s.ChatSendable)
                SendOps.Delay(120, _s.SpeedInvites)
                SendKeys.SendWait("/invite " & t.Name)
                SendOps.Delay(120, _s.SpeedInvites)
                SendKeys.SendWait("{ENTER}")
                SendOps.Delay(200, _s.SpeedInvites)
            Next

            _lastInvite = targets.Select(Function(a) a.Name).ToList()
            _lblStatus.Text = "Invites envoyées (" & targets.Count.ToString() & ")"
        Catch ex As Exception
            ShowError("Inviter", ex)
        End Try
    End Sub

    Private Sub DoReInviteLast()
        Try
            If _lastInvite Is Nothing OrElse _lastInvite.Count = 0 Then
                MessageBox.Show("Aucune sélection précédente.", "Ré-inviter")
                Return
            End If

            Dim setNames = New HashSet(Of String)(_lastInvite, StringComparer.OrdinalIgnoreCase)
            For Each a In _s.Accounts
                a.Selected = setNames.Contains(a.Name)
                SaveAccount(a)
            Next

            BuildRows()
            DoInviteFromSelection()
        Catch ex As Exception
            ShowError("Ré-inviter dernière sélection", ex)
        End Try
    End Sub

    Private Sub DoAutoFollow()
        Try
            Dim main = _s.Accounts.FirstOrDefault(Function(a) a.IsMain)
            If main Is Nothing Then
                MessageBox.Show("Aucun MAIN défini.", "Auto-follow")
                Return
            End If

            Log.Info("Auto-follow…")
            For Each a In _s.Accounts
                If Not a.Active OrElse a.IsMain Then Continue For
                WindowService.BringToFront(a.Hwnd)
                SendOps.Delay(80, _s.SpeedAutoFollow)
                SendOps.SendToActive(_s.AutoFollowSendable)
                SendOps.Delay(120, _s.SpeedAutoFollow)
            Next
            WindowService.BringToFront(main.Hwnd)
        Catch ex As Exception
            ShowError("Auto-follow", ex)
        End Try
    End Sub

    Private Sub SetMain(a As Account)
        For Each x In _s.Accounts
            x.IsMain = False
        Next
        a.IsMain = True
        _s.CurrentMain = a.Name
        Ini.Write("GLOBAL", "main", _s.CurrentMain)
        _lblMain.Text = "★ " & _s.CurrentMain
        SortAccounts()
        BuildRows()
        _lblStatus.Text = "Main → " & _s.CurrentMain
        Log.Info("MAIN = " & _s.CurrentMain)
    End Sub

    Private Sub ToggleSelectAll()
        Dim needCheck = _s.Accounts.Any(Function(ac) Not ac.Selected)
        For Each a In _s.Accounts
            a.Selected = needCheck
            SaveAccount(a)
        Next
        BuildRows()
    End Sub

    Private Sub ToggleAllActive()
        Dim allOn = _s.Accounts.All(Function(ac) ac.Active)
        For Each a In _s.Accounts
            a.Active = Not allOn
            SaveAccount(a)
        Next
        BuildRows()
    End Sub
#End Region

#Region "Hotkeys"
    Private Sub BindAllHotkeys()
        _hk.Clear()
        _hk.Register(_s.HK_Open, Sub() OpenGuiFromHotkey())
        _hk.Register(_s.HK_Refresh, Sub() SafeRun(AddressOf RefreshAll, "RefreshAll (hotkey)"))
        _hk.Register(_s.HK_ReInvite, Sub() SafeRun(AddressOf DoReInviteLast, "ReInvite (hotkey)"))
        _hk.Register(_s.HK_AutoFollow, Sub() SafeRun(AddressOf DoAutoFollow, "AutoFollow (hotkey)"))

        _hk.Register(_s.HK_Prev, Sub()
                                     If Not Visible Then WindowService.FocusPrevActiveHandles(ActiveHandleSet())
                                 End Sub)
        _hk.Register(_s.HK_Next, Sub()
                                     If Not Visible Then WindowService.FocusNextActiveHandles(ActiveHandleSet())
                                 End Sub)

        For Each a In _s.Accounts
            If String.IsNullOrWhiteSpace(a.Hotkey) Then Continue For
            Dim name = a.Name
            _hk.Register(a.Hotkey, Sub() ActivateByName(name))
        Next
        Log.Info("Hotkeys enregistrés.")
    End Sub

    Private Sub UnbindAccountHotkeys()
        ' généraux conservés
    End Sub

    Private Sub ActivateByName(name As String)
        If Visible Then Return
        Dim a = _s.Accounts.FirstOrDefault(Function(x) x.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
        If a Is Nothing Then Return
        WindowService.BringToFront(a.Hwnd)
    End Sub
#End Region

#Region "Hotkey capture / Pretty helpers"
    Private Function PromptHotkey(initial As String) As String
        Using dlg As New HotkeyCaptureForm()
            If Not String.IsNullOrWhiteSpace(initial) Then
                dlg.ResultCombo = initial
            End If
            Dim dr = dlg.ShowDialog(Me)
            If dr = DialogResult.OK Then
                Return dlg.ResultCombo
            End If
            Return ""
        End Using
    End Function

    Private Sub SetGen(id As String)
        Dim cur = GetGenValue(id)
        Dim picked = PromptHotkey(cur)
        If picked Is Nothing Then Return
        SetGenValue(id, Normalize(picked))
        ApplyGenButtonsText()
        BindAllHotkeys()
        WarnConflict(GetGenValue(id))
    End Sub

    Private Sub PickChat()
        Dim picked = PromptHotkey(_s.ChatOpenRaw)
        If picked Is Nothing Then Return
        _s.ChatOpenRaw = picked
        _s.ChatSendable = ToSendable(picked)
        Ini.Write("GLOBAL", "chat_open", _s.ChatOpenRaw)
        ApplyGameButtonsText()
    End Sub

    Private Sub PickAF()
        Dim picked = PromptHotkey(_s.AutoFollowRaw)
        If picked Is Nothing Then Return
        _s.AutoFollowRaw = picked
        _s.AutoFollowSendable = ToSendable(_s.AutoFollowRaw)
        Ini.Write("GLOBAL", "autofollow_key", _s.AutoFollowRaw)
        ApplyGameButtonsText()
    End Sub

    Private Sub ApplyGenButtonsText()
        _btnOpen.Text = Pretty(_s.HK_Open)
        _btnRefresh.Text = Pretty(_s.HK_Refresh)
        _btnRe.Text = Pretty(_s.HK_ReInvite)
        _btnAF.Text = Pretty(_s.HK_AutoFollow)
        _btnPrev.Text = Pretty(_s.HK_Prev)
        _btnNext.Text = Pretty(_s.HK_Next)
    End Sub

    Private Sub ApplyGameButtonsText()
        _btnChat.Text = If(String.IsNullOrWhiteSpace(_s.ChatOpenRaw), Pretty("{Backspace}"), Pretty(Normalize(_s.ChatOpenRaw)))
        _btnAFKey.Text = If(String.IsNullOrWhiteSpace(_s.AutoFollowRaw), Pretty("^w"), Pretty(Normalize(_s.AutoFollowRaw)))
    End Sub

    Private Function GetGenValue(id As String) As String
        Select Case id
            Case "open" : Return _s.HK_Open
            Case "refresh" : Return _s.HK_Refresh
            Case "reinvite" : Return _s.HK_ReInvite
            Case "autofollow" : Return _s.HK_AutoFollow
            Case "prev" : Return _s.HK_Prev
            Case "next" : Return _s.HK_Next
        End Select
        Return ""
    End Function

    Private Sub SetGenValue(id As String, v As String)
        Select Case id
            Case "open" : _s.HK_Open = v
            Case "refresh" : _s.HK_Refresh = v
            Case "reinvite" : _s.HK_ReInvite = v
            Case "autofollow" : _s.HK_AutoFollow = v
            Case "prev" : _s.HK_Prev = v
            Case "next" : _s.HK_Next = v
        End Select
        Ini.Write("HKGEN", id, v)
    End Sub

    Private Shared Function Normalize(hk As String) As String
        Return hk.Trim().
            Replace("Control", "Ctrl").
            Replace("CONTROL", "Ctrl").
            Replace("Maj", "Shift").
            Replace("MAJ", "Shift").
            Replace("  ", " ")
    End Function

    Private Shared Function Pretty(hk As String) As String
        If String.IsNullOrWhiteSpace(hk) Then Return "—"
        Return hk.Trim().
            Replace("^", "Ctrl+").
            Replace("!", "Alt+").
            Replace("+", "Shift+").
            Replace("#", "Win+").
            Replace("BACKSPACE", "Backspace").
            Replace("{Backspace}", "Backspace").
            Replace("{Enter}", "Enter")
    End Function

    Private Shared Function ToSendable(raw As String) As String
        If String.IsNullOrWhiteSpace(raw) Then Return "{Backspace}"
        Dim u = raw.Trim().ToUpperInvariant()
        If u = "BACKSPACE" OrElse u = "{BACKSPACE}" Then Return "{Backspace}"
        If u = "ENTER" OrElse u = "{ENTER}" Then Return "{Enter}"
        If u = "ESC" OrElse u = "ESCAPE" OrElse u = "{ESC}" Then Return "{Esc}"
        If u.StartsWith("F"c) AndAlso Integer.TryParse(u.Substring(1), Nothing) Then Return "{" & u & "}"
        If u.Length = 1 Then Return u.ToLowerInvariant()
        Return "{" & u & "}"
    End Function

    Private Sub WarnConflict(normKey As String)
        Dim all = New Dictionary(Of String, List(Of String))(StringComparer.OrdinalIgnoreCase)
        Dim add = Sub(k As String, label As String)
                      If String.IsNullOrWhiteSpace(k) Then Return
                      If Not all.ContainsKey(k) Then all(k) = New List(Of String)
                      all(k).Add(label)
                  End Sub

        add(_s.HK_Open, "Général — Ouvrir")
        add(_s.HK_Refresh, "Général — Rafraîchir")
        add(_s.HK_ReInvite, "Général — Ré-inviter")
        add(_s.HK_AutoFollow, "Général — Auto-follow")
        add(_s.HK_Prev, "Général — Précédent")
        add(_s.HK_Next, "Général — Suivant")
        For Each a In _s.Accounts : add(a.Hotkey, "Perso — " & a.Name) : Next

        Dim dups = all.Where(Function(kv) kv.Value.Count >= 2).ToList()
        If dups.Count > 0 Then
            Dim msg = "⚠️ Doublon(s) de raccourcis :" & vbCrLf & vbCrLf &
                      String.Join(vbCrLf, dups.Select(Function(kv) "  " & Pretty(kv.Key) & " → " & String.Join(", ", kv.Value)))
            MessageBox.Show(msg, "Conflits de hotkeys", MessageBoxButtons.OK, MessageBoxIcon.Warning)
        End If
    End Sub
#End Region

#Region "Help / Close / Lifecycle"
    Private Sub ShowHelp()
        Dim sb As New StringBuilder()
        sb.AppendLine("🪄 UTILISATION GÉNÉRALE").AppendLine("• Fenêtres détectées automatiquement ; une ligne = un personnage ; hotkeys par perso.")
        sb.AppendLine().AppendLine("🌟 LE MAIN").AppendLine("• Clique sur ★/☆ ou le nom pour définir le MAIN.")
        sb.AppendLine().AppendLine("✅ SÉLECTION & ACTIVATION").AppendLine("• ✓ cible l’invite ; Actif = participe aux actions. En-têtes pour (dé)cocher tout.")
        sb.AppendLine().AppendLine("💬 INVITER").AppendLine("• Le MAIN envoie /invite aux ✓ Actifs (hors MAIN).")
        sb.AppendLine().AppendLine("🧭 AUTO-FOLLOW").AppendLine("• Envoie la touche d’auto-follow à tous les Actifs hors MAIN.")
        sb.AppendLine().AppendLine("🧰 SUPPORT").AppendLine("• Utilise « Créer un paquet de support » pour générer un dossier/zip à envoyer.")
        MessageBox.Show(sb.ToString(), "Aide — SquadMaster")
    End Sub

    Private Sub AskClose()
        Dim r = MessageBox.Show("Fermer la fenêtre pour activer les raccourcis, ou quitter complètement ?" & vbCrLf & vbCrLf &
                                "Oui = Activer (fermer la fenêtre)" & vbCrLf & "Non = Quitter" & vbCrLf & "Annuler = Rester ouvert",
                                "Fermer SquadMaster", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question)
        If r = DialogResult.Yes Then
            Hide()
            BindAllHotkeys()
            _lblStatus.Text = "Raccourcis activés — fenêtre fermée."
        ElseIf r = DialogResult.No Then
            Application.Exit()
        End If
    End Sub

    Protected Overrides Sub WndProc(ByRef m As Message)
        If _hk IsNot Nothing AndAlso _hk.WndProcTranslate(m) Then
            MyBase.WndProc(m) : Return
        End If
        MyBase.WndProc(m)
    End Sub

    Protected Overrides Sub OnShown(e As EventArgs)
        MyBase.OnShown(e)
        BindAllHotkeys()
        EnsureAtLeastMinimum()
    End Sub

    Protected Overrides Sub OnFormClosed(e As FormClosedEventArgs)
        Try
            If _hk IsNot Nothing Then _hk.Clear()
        Finally
            _hk = Nothing
            SaveWindowBounds()
            MyBase.OnFormClosed(e)
        End Try
    End Sub
#End Region

#Region "Open GUI"
    Private Sub OpenGui()
        If Not Visible Then Show()
        Me.TopMost = True : Me.TopMost = False
        Foreground.ShowAndActivate(Me.Handle)
    End Sub

    Private Sub OpenGuiFromHotkey()
        If Me.InvokeRequired Then
            BeginInvoke(CType(Sub() OpenGui(), MethodInvoker))
        Else
            OpenGui()
        End If
    End Sub
#End Region

#Region "Persist window bounds"
    Private Sub LoadWindowBounds()
        Try
            Dim sL = Ini.Read(INI_SEC_WINDOW, "left", "")
            Dim sT = Ini.Read(INI_SEC_WINDOW, "top", "")
            Dim sW = Ini.Read(INI_SEC_WINDOW, "width", "")
            Dim sH = Ini.Read(INI_SEC_WINDOW, "height", "")
            Dim sMax = Ini.Read(INI_SEC_WINDOW, "max", "")
            Dim l As Integer, t As Integer, w As Integer, h As Integer
            If Integer.TryParse(sL, l) AndAlso Integer.TryParse(sT, t) AndAlso Integer.TryParse(sW, w) AndAlso Integer.TryParse(sH, h) Then
                Dim rect = New Rectangle(l, t, Math.Max(600, w), Math.Max(500, h))
                Dim anyVisible = Screen.AllScreens.Any(Function(sc) sc.WorkingArea.IntersectsWith(rect))
                If anyVisible Then
                    Me.StartPosition = FormStartPosition.Manual
                    Me.Bounds = rect
                End If
            End If
            If sMax = "1" Then Me.WindowState = FormWindowState.Maximized
        Catch
        End Try
    End Sub

    Private Sub SaveWindowBounds()
        Try
            Dim r As Rectangle = If(Me.WindowState = FormWindowState.Normal, Me.Bounds, Me.RestoreBounds)
            Ini.Write(INI_SEC_WINDOW, "left", r.Left.ToString())
            Ini.Write(INI_SEC_WINDOW, "top", r.Top.ToString())
            Ini.Write(INI_SEC_WINDOW, "width", r.Width.ToString())
            Ini.Write(INI_SEC_WINDOW, "height", r.Height.ToString())
            Ini.Write(INI_SEC_WINDOW, "max", If(Me.WindowState = FormWindowState.Maximized, "1", "0"))
        Catch
        End Try
    End Sub
#End Region

#Region "Export support"
    ''' <summary>Crée un dossier de support et affiche un message.</summary>
    Private Sub OnExportSupport()
        Try
            Dim folder = SupportPackage.CreateSupportFolder()
            MessageBox.Show("Dossier créé : " & folder, "Export support", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            ShowError("Création du paquet de support", ex)
        End Try
    End Sub
#End Region

#Region "Errors helpers"
    ''' <summary>Affiche un message d’erreur convivial et loggue l’exception.</summary>
    Private Sub ShowError(context As String, ex As Exception)
        Try
            Log.[Error]("UI Error — " & context, ex)
        Catch
        End Try
        MessageBox.Show("Une erreur est survenue." & Environment.NewLine &
                        "Action : " & context & Environment.NewLine &
                        ex.Message,
                        "Erreur", MessageBoxButtons.OK, MessageBoxIcon.[Error])
    End Sub

    ''' <summary>Exécute une action avec gestion d’erreur standard.</summary>
    Private Sub SafeRun(action As Action, context As String)
        Try
            action()
        Catch ex As Exception
            ShowError(context, ex)
        End Try
    End Sub
#End Region

#Region "Min size dynamique"
    ''' <summary>
    ''' Calcule une MinimumSize en fonction des tailles préférées des sections
    ''' (header + un minimum pour la zone des lignes + footer).
    ''' </summary>
    Private Sub RecomputeMinimumSize()
        ' Mesures "préférées"
        Dim headerH As Integer = _header.PreferredSize.Height
        Dim rowsHeaderH As Integer = _gridHeader.PreferredSize.Height
        Dim warnH As Integer = _lblWarn.PreferredSize.Height

        ' Hauteur minimale pour la zone scrollable (au moins 1-2 lignes visibles)
        Dim minRowsH As Integer = rowsHeaderH + warnH + 120

        Dim footerH As Integer = _footerCard.PreferredSize.Height

        ' Padding racine + marges de cartes
        Dim pad As Integer = _root.Padding.Vertical + 10   ' marge de sécu

        _computedMinClientH = headerH + minRowsH + footerH + pad

        ' Largeur minimale : ce qu'il faut pour les grilles + footer
        Dim w1 As Integer = _header.PreferredSize.Width
        Dim w2 As Integer = Math.Max(_rowsCard.PreferredSize.Width, 820)
        Dim w3 As Integer = _footerCard.PreferredSize.Width
        _computedMinClientW = Math.Max(Math.Max(w1, w2), w3) + _root.Padding.Horizontal

        ' Convertit en MinimumSize (fenêtre avec bordures)
        Dim borderW As Integer = Me.Width - Me.ClientSize.Width
        Dim borderH As Integer = Me.Height - Me.ClientSize.Height
        Me.MinimumSize = New Size(_computedMinClientW + borderW, _computedMinClientH + borderH)
    End Sub

    ''' <summary>Si la fenêtre est plus petite que le minimum, on la remonte au minimum.</summary>
    Private Sub EnsureAtLeastMinimum()
        Dim borderW As Integer = Me.Width - Me.ClientSize.Width
        Dim borderH As Integer = Me.Height - Me.ClientSize.Height
        Dim needW As Integer = _computedMinClientW + borderW
        Dim needH As Integer = _computedMinClientH + borderH
        Dim w As Integer = Math.Max(Me.Width, needW)
        Dim h As Integer = Math.Max(Me.Height, needH)
        If w <> Me.Width OrElse h <> Me.Height Then
            Me.Size = New Size(w, h)
        End If
    End Sub
#End Region

#Region "Misc"
    Private Shared Function SpeedLabels() As Object()
        Return {
            "Craqueleur immobile (×0.10)", "Bouftou engourdi (×0.20)", "Pandawa placide (×0.35)",
            "Féca posé (×0.50)", "Eniripsa prudent (×0.75)", "Iop concentré (×1.00)",
            "Crâ vif (×1.50)", "Xélor accéléré (×3.00)", "Ouginak en chasse (×5.00)"
        }
    End Function

    Private Function ActiveHandleSet(Optional excludeMain As Boolean = False) As HashSet(Of IntPtr)
        Dim q = _s.Accounts.Where(Function(a) a.Active AndAlso a.Hwnd <> IntPtr.Zero)
        If excludeMain Then q = q.Where(Function(a) Not a.IsMain)
        Return New HashSet(Of IntPtr)(q.Select(Function(a) a.Hwnd))
    End Function
#End Region

End Class
