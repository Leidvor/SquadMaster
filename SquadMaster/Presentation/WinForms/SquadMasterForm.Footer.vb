' File: Presentation/WinForms/SquadMasterForm.Footer.vb — pied de page, actions, statut.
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


#Region "Footer"

    Private Sub BuildFooterCard()
        _footerCard = New Panel With {
            .BackColor = _clrCard,
            .Dock = DockStyle.Bottom,
            .Padding = New Padding(12)
        }

        Dim outer As New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .AutoSize = True,
            .ColumnCount = 1,
            .RowCount = 2
        }
        outer.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        outer.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        Dim actionRow As New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .ColumnCount = 3,
            .Margin = New Padding(0)
        }
        actionRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 52.0F))
        actionRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 48.0F))
        actionRow.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))

        _buttonsLeft = New FlowLayoutPanel With {
            .AutoSize = True,
            .FlowDirection = FlowDirection.LeftToRight,
            .WrapContents = True,
            .Margin = New Padding(0)
        }
        _btnInvite = MakePrimaryButton("Inviter")
        AddHandler _btnInvite.Click, Sub() SafeRun(Sub() DoInviteFromSelection(), "Inviter")
        _btnReInvite = MakeActionButton("Ré-inviter dernière sélection")
        AddHandler _btnReInvite.Click, Sub() SafeRun(Sub() DoReInviteLast(), "Ré-inviter dernière sélection")
        _btnAutoFollowAction = MakeActionButton("Auto-follow")
        AddHandler _btnAutoFollowAction.Click, Sub() SafeRun(AddressOf DoAutoFollow, "Auto-follow")
        _buttonsLeft.Controls.AddRange(New Control() {_btnInvite, _btnReInvite, _btnAutoFollowAction})
        actionRow.Controls.Add(MakeSection("Actions", _buttonsLeft), 0, 0)

        Dim profiles As New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .ColumnCount = 4,
            .RowCount = 1
        }
        profiles.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        profiles.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        profiles.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        profiles.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        profiles.Controls.Add(MakeLabel("Invites"), 0, 0)
        profiles.Controls.Add(_cbSpeedInv, 1, 0)
        profiles.Controls.Add(MakeLabel("Auto-follow"), 2, 0)
        profiles.Controls.Add(_cbSpeedAF, 3, 0)
        actionRow.Controls.Add(MakeSection("Profils de vitesse", profiles), 1, 0)

        _buttonsRight = New FlowLayoutPanel With {
            .AutoSize = True,
            .FlowDirection = FlowDirection.LeftToRight,
            .WrapContents = True,
            .Margin = New Padding(0)
        }
        _btnClose = MakeActionButton("Fermer")
        AddHandler _btnClose.Click, Sub() AskClose()
        _buttonsRight.Controls.Add(_btnClose)
        actionRow.Controls.Add(_buttonsRight, 2, 0)

        ' Status bar
        Dim status As New TableLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .ColumnCount = 3,
            .Margin = New Padding(0, 8, 0, 0)
        }
        status.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 60.0F))
        status.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 20.0F))
        status.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 20.0F))

        _lblStatus = New Label With {
            .Text = "—",
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleLeft,
            .ForeColor = _clrText
        }

        _lnkDiscord = New LinkLabel With {
            .Text = "Rejoindre le Discord",
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleLeft,
            .LinkColor = _clrAccent,
            .ActiveLinkColor = Color.White,
            .VisitedLinkColor = _clrAccent,
            .ForeColor = _clrAccent,
            .Margin = New Padding(0, 0, 0, 0)
        }
        AddHandler _lnkDiscord.LinkClicked,
            Sub()
                Process.Start(New ProcessStartInfo With {
                    .UseShellExecute = True,
                    .FileName = "https://discord.gg/9C4y6Tyuex"
                })
            End Sub

        Dim right As New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .ColumnCount = 2
        }
        right.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        right.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
        _lblVer = New Label With {
            .Text = "v" & GetVersion(),
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleRight,
            .ForeColor = _clrSubtle
        }
        _lblCopy = New Label With {
            .Text = "© 2025 Leidvør",
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleRight,
            .ForeColor = _clrSubtle
        }
        right.Controls.Add(_lblVer, 0, 0)
        right.Controls.Add(_lblCopy, 1, 0)

        status.Controls.Add(_lblStatus, 0, 0)
        status.Controls.Add(_lnkDiscord, 1, 0)
        status.Controls.Add(right, 2, 0)

        outer.Controls.Add(actionRow, 0, 0)
        outer.Controls.Add(status, 0, 1)
        _footerCard.Controls.Add(outer)
    End Sub

    Private Function MakePickButton(onClick As Action) As Button
        Dim b As New Button With {
            .Text = "(définir)",
            .AutoSize = False,
            .Margin = New Padding(6, 0, 6, 0),
            .BackColor = _clrCard,
            .ForeColor = _clrText,
            .FlatStyle = FlatStyle.Flat
        }
        b.FlatAppearance.BorderColor = _clrBorder
        AddHandler b.MouseEnter, Sub() b.BackColor = _clrElevated
        AddHandler b.MouseLeave, Sub() b.BackColor = _clrCard
        AddHandler b.Click, Sub() onClick()
        Return b
    End Function

    Private Function MakeActionButton(text As String) As Button
        Dim b As New Button With {
            .Text = text,
            .AutoSize = True,
            .Margin = New Padding(0, 0, 8, 0),
            .BackColor = _clrCard,
            .ForeColor = _clrText,
            .FlatStyle = FlatStyle.Flat
        }
        b.FlatAppearance.BorderColor = _clrBorder
        AddHandler b.MouseEnter, Sub() b.BackColor = _clrElevated
        AddHandler b.MouseLeave, Sub() b.BackColor = _clrCard
        Return b
    End Function

    Private Function MakePrimaryButton(text As String) As Button
        Dim b As New Button With {
            .Text = text,
            .AutoSize = True,
            .BackColor = _clrAccent,
            .ForeColor = Color.FromArgb(27, 36, 48),
            .FlatStyle = FlatStyle.Flat
        }
        b.FlatAppearance.BorderSize = 0
        b.Margin = New Padding(8, 0, 0, 0)
        AddHandler b.MouseEnter, Sub() b.BackColor = Color.FromArgb(220, 186, 102)
        AddHandler b.MouseLeave, Sub() b.BackColor = _clrAccent
        Return b
    End Function

#End Region
End Class

