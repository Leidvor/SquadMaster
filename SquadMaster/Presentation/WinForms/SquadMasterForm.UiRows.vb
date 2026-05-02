' File: Presentation/WinForms/SquadMasterForm.UiRows.vb — construction UI, header, grille des persos.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Text
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Diagnostics
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading.Tasks
Partial Public Class SquadMasterForm


#Region "UI build"

    Private Sub BuildUi()
        _root = New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .Padding = New Padding(12),
            .ColumnCount = 1,
            .RowCount = 3,
            .BackColor = _clrBg
        }
        _root.RowStyles.Add(New RowStyle(SizeType.AutoSize))            ' Header (AutoSize)
        _root.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))     ' Rows (s'étire)
        _root.RowStyles.Add(New RowStyle(SizeType.AutoSize))            ' Footer (AutoSize)

        ' >>> IMPORTANT : on place le layout dans _contentHost (chrome custom)
        _contentHost.Controls.Add(_root)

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
        EnsureAtLeastMinimum()
        AddHandler Me.ResizeEnd, Sub() RecomputeMinimumSize()
        AddHandler Me.SizeChanged, Sub() EnsureAtLeastMinimum()
    End Sub

    Private Sub BuildHeader()
        _header = New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .ColumnCount = 1,
            .RowCount = 2
        }
        _header.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        _header.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        Dim topGrid As New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .ColumnCount = 2,
            .RowCount = 1
        }
        topGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 58.0F))
        topGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 42.0F))
        topGrid.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        Dim detectHost As New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .AutoSize = True,
            .ColumnCount = 3,
            .RowCount = 2
        }
        detectHost.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        detectHost.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        detectHost.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        detectHost.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        detectHost.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        detectHost.Controls.Add(MakeLabel("Main :"), 0, 0)
        _lblMain = New Label With {
            .Dock = DockStyle.Fill,
            .AutoSize = True,
            .Font = New Font("Segoe UI Semibold", 10.0F, FontStyle.Bold),
            .Text = "—",
            .TextAlign = ContentAlignment.MiddleLeft,
            .ForeColor = _clrText
        }
        detectHost.Controls.Add(_lblMain, 1, 0)
        detectHost.SetColumnSpan(_lblMain, 2)

        _btnDoRefresh = MakeActionButton("Rafraîchir")
        AddHandler _btnDoRefresh.Click, Sub() SafeRun(AddressOf RefreshAll, "RefreshAll()")
        detectHost.Controls.Add(MakeLabel("Détection Dofus :"), 0, 1)
        detectHost.Controls.Add(_btnDoRefresh, 2, 1)

        Dim tools As New FlowLayoutPanel With {
            .AutoSize = True,
            .FlowDirection = FlowDirection.LeftToRight,
            .WrapContents = False,
            .Dock = DockStyle.Fill,
            .Anchor = AnchorStyles.Right
        }
        _btnHelp = MakeActionButton("Aide")
        AddHandler _btnHelp.Click, Sub() ShowHelp()
        _btnLogs = MakeActionButton("Logs")
        AddHandler _btnLogs.Click, Sub() Log.OpenLogsFolder()
        _btnSettingsToggle = MakeActionButton("Paramètres")
        AddHandler _btnSettingsToggle.Click, Sub() ToggleSettingsPanel()
        _btnExport = MakePrimaryButton("Paquet support")
        AddHandler _btnExport.Click, Sub() SafeRun(AddressOf OnExportSupport, "Créer un paquet de support")
        tools.Controls.AddRange(New Control() {_btnHelp, _btnLogs, _btnSettingsToggle, _btnExport})

        topGrid.Controls.Add(detectHost, 0, 0)
        topGrid.Controls.Add(tools, 1, 0)

        _cbSpeedInv = New ComboBox With {
            .Dock = DockStyle.Fill,
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .BackColor = _clrElevated,
            .ForeColor = _clrText,
            .FlatStyle = FlatStyle.Flat
        }
        _cbSpeedInv.Items.AddRange(SpeedLabels())
        AddHandler _cbSpeedInv.SelectedIndexChanged,
            Sub(sender As Object, e As EventArgs)
                _s.SpeedInvites = _cbSpeedInv.Text
                Ini.Write("SPEED", "invites", _s.SpeedInvites)
            End Sub

        _cbSpeedAF = New ComboBox With {
            .Dock = DockStyle.Fill,
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .BackColor = _clrElevated,
            .ForeColor = _clrText,
            .FlatStyle = FlatStyle.Flat
        }
        _cbSpeedAF.Items.AddRange(SpeedLabels())
        AddHandler _cbSpeedAF.SelectedIndexChanged,
            Sub(sender As Object, e As EventArgs)
                _s.SpeedAutoFollow = _cbSpeedAF.Text
                Ini.Write("SPEED", "autofollow", _s.SpeedAutoFollow)
            End Sub

        Dim detectPanel As New Panel With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(0)}
        detectPanel.Controls.Add(topGrid)
        _header.Controls.Add(MakeSection("Détection et actions", detectPanel))

        Dim g1 = MakeGrid4Cols(3)
        g1.Controls.Add(MakeLabel("Rafraîchir :"), 0, 0)
        _btnRefresh = MakePickButton(Sub() SetGen("refresh")) : _btnRefresh.Dock = DockStyle.Fill
        g1.Controls.Add(_btnRefresh, 1, 0)
        g1.Controls.Add(MakeLabel("Auto-follow :"), 2, 0)
        _btnAF = MakePickButton(Sub() SetGen("autofollow")) : _btnAF.Dock = DockStyle.Fill
        g1.Controls.Add(_btnAF, 3, 0)
        g1.Controls.Add(MakeLabel("Afficher SquadMaster au premier plan :"), 0, 1)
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

        Dim g2 = MakeGrid4Cols(1)
        g2.Controls.Add(MakeLabel("Touche du chat :"), 0, 0)
        _btnChat = MakePickButton(Sub() PickChat()) : _btnChat.Dock = DockStyle.Fill
        g2.Controls.Add(_btnChat, 1, 0)
        g2.Controls.Add(MakeLabel("Touche auto-follow :"), 2, 0)
        _btnAFKey = MakePickButton(Sub() PickAF()) : _btnAFKey.Dock = DockStyle.Fill
        g2.Controls.Add(_btnAFKey, 3, 0)

        _settingsHost = New Panel With {.Dock = DockStyle.Top, .AutoSize = True, .Visible = False}
        _settingsHost.Controls.Add(MakeSection("Touches du jeu", g2))
        _settingsHost.Controls.Add(MakeSection("Raccourcis globaux", g1))
        _header.Controls.Add(_settingsHost)
    End Sub

    Private Sub ToggleSettingsPanel()
        If _settingsHost Is Nothing Then Return
        _settingsHost.Visible = Not _settingsHost.Visible
        If _btnSettingsToggle IsNot Nothing Then
            _btnSettingsToggle.Text = If(_settingsHost.Visible, "Masquer paramètres", "Paramètres")
        End If
        RecomputeMinimumSize()
        EnsureAtLeastMinimum()
    End Sub

    Private Function MakeSection(title As String, content As Control) As Panel
        Dim card As New Panel With {
            .BackColor = _clrCard,
            .Dock = DockStyle.Top,
            .Padding = New Padding(14),
            .AutoSize = True,
            .Margin = New Padding(0, 0, 0, 10)
        }

        content.Dock = DockStyle.Top
        card.Controls.Add(content)

        Dim head As New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .ColumnCount = 1,
            .RowCount = 2
        }
        head.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        head.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        Dim lbl As New Label With {
            .Text = title,
            .AutoSize = True,
            .Font = New Font("Segoe UI Semibold", 10.0F, FontStyle.Bold),
            .ForeColor = _clrSubtle,
            .Dock = DockStyle.Top,
            .Margin = New Padding(0, 0, 0, 8)
        }
        Dim hr As New Panel With {
            .Height = 1,
            .Dock = DockStyle.Top,
            .BackColor = _clrBorder,
            .Margin = New Padding(0, 0, 0, 12)
        }
        head.Controls.Add(lbl, 0, 0)
        head.Controls.Add(hr, 0, 1)

        card.Controls.Add(head)
        card.Controls.SetChildIndex(head, 0)

        Return card
    End Function

    Private Function MakeGrid4Cols(nbRows As Integer) As TableLayoutPanel
        Dim g As New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .ColumnCount = 4,
            .RowCount = nbRows,
            .Margin = New Padding(0)
        }
        g.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        g.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        g.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        g.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        For i = 0 To nbRows - 1
            g.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        Next
        Return g
    End Function

    Private Function MakeLabel(txt As String) As Label
        Return New Label With {
            .Text = txt,
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleLeft,
            .AutoSize = True,
            .ForeColor = _clrText,
            .Margin = New Padding(0, 3, 8, 3)
        }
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
        _rowsCard = New Panel With {
            .BackColor = _clrCard,
            .Dock = DockStyle.Fill,
            .Padding = New Padding(12)
        }

        Dim vertical As New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .ColumnCount = 1,
            .RowCount = 3
        }
        vertical.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        vertical.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
        vertical.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        ' En-têtes
        _gridHeader = New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .ColumnCount = 6,
            .AutoSize = True
        }
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 28))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 120))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 160))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 70))
        _gridHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 60))

        _hdrChk = New Button With {
            .Text = "✓",
            .AutoSize = True,
            .Margin = New Padding(0, 2, 8, 2),
            .FlatStyle = FlatStyle.Flat,
            .BackColor = Color.Transparent,
            .ForeColor = _clrText
        }
        _hdrChk.FlatAppearance.BorderSize = 0
        AddHandler _hdrChk.Click, Sub() ToggleSelectAll()

        _hdrSel = New Label With {
            .Text = "Personnage",
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleLeft,
            .ForeColor = _clrText
        }
        AddHandler _hdrSel.Click, Sub() ToggleSelectAll()

        Dim lblInit As New Label With {
            .Text = "🎯 Initiative",
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleRight,
            .ForeColor = _clrSubtle
        }
        Dim lblHK As New Label With {
            .Text = "⌨ Raccourci",
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleRight,
            .ForeColor = _clrSubtle
        }
        _hdrAct = New Button With {
            .Text = "Actif",
            .AutoSize = True,
            .FlatStyle = FlatStyle.Flat,
            .BackColor = Color.Transparent,
            .ForeColor = _clrText
        }
        _hdrAct.FlatAppearance.BorderSize = 1
        _hdrAct.FlatAppearance.BorderColor = _clrBorder
        AddHandler _hdrAct.Click, Sub() ToggleAllActive()

        Dim lblMain As New Label With {
            .Text = "Main",
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleCenter,
            .ForeColor = _clrSubtle
        }

        _gridHeader.Controls.Add(_hdrChk, 0, 0)
        _gridHeader.Controls.Add(_hdrSel, 1, 0)
        _gridHeader.Controls.Add(lblInit, 2, 0)
        _gridHeader.Controls.Add(lblHK, 3, 0)
        _gridHeader.Controls.Add(_hdrAct, 4, 0)
        _gridHeader.Controls.Add(lblMain, 5, 0)

        ' Lignes
        _rowsHost = New Panel With {
            .Dock = DockStyle.Fill,
            .AutoScroll = True,
            .MinimumSize = New Size(0, 120),
            .BackColor = _clrCard
        }
        _rowTable = New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .ColumnCount = 6
        }
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 28))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 120))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 160))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 70))
        _rowTable.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 60))
        _rowsHost.Controls.Add(_rowTable)

        _lblWarn = New Label With {
            .Text = "Les raccourcis globaux fonctionnent lorsque la fenêtre est fermée.",
            .Dock = DockStyle.Top,
            .ForeColor = _clrSubtle,
            .Margin = New Padding(0, 8, 0, 0)
        }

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

            r.chk = New CheckBox With {
                .Checked = a.Selected,
                .Margin = New Padding(0, 3, 0, 3),
                .ForeColor = _clrText
            }
            Dim thisRow = r
            AddHandler r.chk.CheckedChanged,
                Sub(sender As Object, e As EventArgs)
                    a.Selected = thisRow.chk.Checked
                    SaveAccount(a)
                    Dim idx As Integer = _rows.IndexOf(thisRow)
                    If idx >= 0 Then UpdateRowColors(idx)
                End Sub
            _rowTable.Controls.Add(r.chk, 0, _rowTable.RowCount - 1)

            r.lblName = New Label With {
                .Text = a.Name,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft,
                .AutoEllipsis = True,
                .ForeColor = _clrText
            }
            AddHandler r.lblName.Click, Sub() SetMain(a)
            _rowTable.Controls.Add(r.lblName, 1, _rowTable.RowCount - 1)

            r.txtInit = New TextBox With {
                .Text = a.Initiative.ToString(),
                .Dock = DockStyle.Fill,
                .Margin = New Padding(6, 0, 6, 0),
                .BackColor = _clrCard,
                .ForeColor = _clrText,
                .BorderStyle = BorderStyle.FixedSingle
            }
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

            r.btnHK = New Button With {
                .Text = If(String.IsNullOrWhiteSpace(a.Hotkey), "(définir)", Pretty(a.Hotkey)),
                .Dock = DockStyle.Fill,
                .Margin = New Padding(6, 0, 6, 0),
                .BackColor = _clrCard,
                .ForeColor = _clrText,
                .FlatStyle = FlatStyle.Flat
            }
            r.btnHK.FlatAppearance.BorderColor = _clrBorder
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

            r.chkActive = New CheckBox With {
                .Checked = a.Active,
                .Anchor = AnchorStyles.None,
                .ForeColor = _clrText
            }
            AddHandler r.chkActive.CheckedChanged,
                Sub(sender As Object, e As EventArgs)
                    a.Active = r.chkActive.Checked
                    SaveAccount(a)
                End Sub
            _rowTable.Controls.Add(r.chkActive, 4, _rowTable.RowCount - 1)

            r.btnMain = New Button With {
                .Text = If(a.IsMain, "★", "☆"),
                .AutoSize = True,
                .Anchor = AnchorStyles.None,
                .BackColor = _clrCard,
                .ForeColor = _clrText,
                .FlatStyle = FlatStyle.Flat
            }
            r.btnMain.FlatAppearance.BorderColor = _clrBorder
            AddHandler r.btnMain.Click, Sub() SetMain(a)
            _rowTable.Controls.Add(r.btnMain, 5, _rowTable.RowCount - 1)

            _rows.Add(r)
            UpdateRowColors(_rows.Count - 1)
        Next
        _rowTable.ResumeLayout()

        RecomputeMinimumSize()
    End Sub

    Private Sub UpdateRowColors(idx As Integer)
        Dim a = _s.Accounts(idx)
        Dim r = _rows(idx)

        Dim colMain As Color = _clrAccent
        Dim colSelected As Color = _clrSuccess
        Dim colNormal As Color = _clrText

        If a.IsMain Then
            r.lblName.ForeColor = colMain
        ElseIf a.Selected Then
            r.lblName.ForeColor = colSelected
        Else
            r.lblName.ForeColor = colNormal
        End If

        r.btnHK.ForeColor = If(a.Selected, colSelected, colNormal)
        r.btnMain.Text = If(a.IsMain, "★", "☆")
    End Sub

#End Region
End Class

