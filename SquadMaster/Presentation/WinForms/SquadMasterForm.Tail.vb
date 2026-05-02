' File: Presentation/WinForms/SquadMasterForm.Tail.vb — erreurs, taille min, helpers divers.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Text
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Diagnostics
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading.Tasks
Partial Public Class SquadMasterForm


#Region "Errors helpers"

    ''' <summary>Affiche un message d’erreur convivial et loggue l’exception.</summary>
    Private Sub ShowError(context As String, ex As Exception)
        Log.[Error]("UI Error — " & context, ex)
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
        Dim headerH As Integer = _header.PreferredSize.Height
        Dim rowsHeaderH As Integer = _gridHeader.PreferredSize.Height
        Dim warnH As Integer = _lblWarn.PreferredSize.Height

        Dim minRowsH As Integer = rowsHeaderH + warnH + 120

        Dim footerH As Integer = _footerCard.PreferredSize.Height

        Dim pad As Integer = _root.Padding.Vertical + 10

        _computedMinClientH = headerH + minRowsH + footerH + pad

        Dim w1 As Integer = _header.PreferredSize.Width
        Dim w2 As Integer = Math.Max(_rowsCard.PreferredSize.Width, 820)
        Dim w3 As Integer = _footerCard.PreferredSize.Width
        _computedMinClientW = Math.Max(Math.Max(w1, w2), w3) + _root.Padding.Horizontal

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
        Return AppState.SpeedProfileLabels().Select(Function(s) CObj(s)).ToArray()
    End Function

    Private Function OrderedActiveHandles(Optional excludeMain As Boolean = False) As List(Of IntPtr)
        Dim q = _s.Accounts.Where(Function(a) a.Active AndAlso a.Hwnd <> IntPtr.Zero AndAlso WindowService.IsLikelyCharacterConnected(a.Name))
        If excludeMain Then q = q.Where(Function(a) Not a.IsMain)
        Return q.OrderByDescending(Function(a) a.Initiative).ThenBy(Function(a) a.Name, StringComparer.OrdinalIgnoreCase).Select(Function(a) a.Hwnd).ToList()
    End Function

#End Region
End Class

