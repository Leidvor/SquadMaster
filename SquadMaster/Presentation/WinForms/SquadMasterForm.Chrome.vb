' File: Presentation/WinForms/SquadMasterForm.Chrome.vb — barre titre Win11, drag, maximise.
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


#Region "Custom Titlebar (Win11-like)"

    <DllImport("user32.dll")>
    Private Shared Sub ReleaseCapture()
    End Sub

    <DllImport("user32.dll")>
    Private Shared Function SendMessage(hWnd As IntPtr, Msg As Integer, wParam As Integer, lParam As Integer) As Integer
    End Function

    Private Const WM_NCLBUTTONDOWN As Integer = &HA1
    Private Const HTCAPTION As Integer = 2

    Private Sub SetupCustomChrome()
        If Not USE_CUSTOM_TITLEBAR Then
            ' Mode normal : on crée un host simple pour rester compatible avec BuildUi().
            _contentHost = New Panel With {.Dock = DockStyle.Fill, .BackColor = _clrBg}
            Controls.Add(_contentHost)
            Return
        End If

        ' 1) Supprimer la barre Windows et tracer une bordure fine "or"
        Me.FormBorderStyle = FormBorderStyle.None
        Me.Padding = New Padding(1)
        Me.BackColor = TB_Border

        ' 2) Hôte global
        _chromeHost = New Panel With {.Dock = DockStyle.Fill, .BackColor = _clrBg}
        Controls.Add(_chromeHost)

        ' 3) TitleBar custom
        _titleBar = New Panel With {.Dock = DockStyle.Top, .Height = 36, .BackColor = TB_Fill}
        AddHandler _titleBar.MouseDown, Sub() DragFromTitlebar()

        ' Icône
        Dim ico As New PictureBox With {.Dock = DockStyle.Left, .Width = 34, .SizeMode = PictureBoxSizeMode.CenterImage}
        Try
            ico.Image = If(Me.Icon IsNot Nothing, Me.Icon.ToBitmap(), Nothing)
        Catch
        End Try
        _titleBar.Controls.Add(ico)

        ' Titre
        _lblCaption = New Label With {
            .Text = Me.Text,
            .ForeColor = TB_Text,
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleLeft,
            .Padding = New Padding(4, 0, 0, 0)
        }
        AddHandler _lblCaption.MouseDown, Sub() DragFromTitlebar()
        AddHandler _titleBar.DoubleClick, Sub() ToggleMaximize()
        _titleBar.Controls.Add(_lblCaption)

        ' Boutons façon Win11 : plats, alignés à droite
        Dim makeBtn As Func(Of String, Button) =
            Function(txt As String) As Button
                Dim b As New Button With {
                    .Text = txt,
                    .ForeColor = TB_Text,
                    .FlatStyle = FlatStyle.Flat,
                    .Dock = DockStyle.Right,
                    .Width = 46,
                    .TabStop = False,
                    .BackColor = Color.Transparent
                }
                b.FlatAppearance.BorderSize = 0
                AddHandler b.MouseEnter, Sub()
                                             b.BackColor = If(b Is _tbBtnClose, TB_CloseHover, TB_Hover)
                                         End Sub
                AddHandler b.MouseLeave, Sub()
                                             b.BackColor = Color.Transparent
                                         End Sub
                Return b
            End Function

        _tbBtnClose = makeBtn("✕")
        AddHandler _tbBtnClose.Click, Sub() Close()
        _titleBar.Controls.Add(_tbBtnClose)

        _tbBtnMax = makeBtn("□")
        AddHandler _tbBtnMax.Click, Sub() ToggleMaximize()
        _titleBar.Controls.Add(_tbBtnMax)

        _tbBtnMin = makeBtn("—")
        AddHandler _tbBtnMin.Click, Sub() WindowState = FormWindowState.Minimized
        _titleBar.Controls.Add(_tbBtnMin)

        _chromeHost.Controls.Add(_titleBar)

        ' 4) Zone de contenu pour ton UI
        _contentHost = New Panel With {.Dock = DockStyle.Fill, .BackColor = _clrBg}
        _chromeHost.Controls.Add(_contentHost)

        UpdateMaxGlyph()
    End Sub

    Private Sub DragFromTitlebar()
        ReleaseCapture()
        SendMessage(Me.Handle, WM_NCLBUTTONDOWN, HTCAPTION, 0)
    End Sub

    Private Sub ToggleMaximize()
        If WindowState = FormWindowState.Maximized Then
            WindowState = FormWindowState.Normal
        Else
            WindowState = FormWindowState.Maximized
        End If
        UpdateMaxGlyph()
    End Sub

    Private Sub UpdateMaxGlyph()
        If _tbBtnMax Is Nothing Then Return
        _tbBtnMax.Text = If(Me.WindowState = FormWindowState.Maximized, "❐", "□")
    End Sub

    Protected Overrides Sub OnTextChanged(e As EventArgs)
        MyBase.OnTextChanged(e)
        If _lblCaption IsNot Nothing Then _lblCaption.Text = Me.Text
    End Sub

    Protected Overrides Sub OnResize(e As EventArgs)
        MyBase.OnResize(e)
        UpdateMaxGlyph()
    End Sub

#End Region
End Class

