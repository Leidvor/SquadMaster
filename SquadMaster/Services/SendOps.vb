' File: Services/SendOps.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Threading
Imports System.Windows.Forms

''' <summary>
''' Opérations d'envoi (temporisations dépendantes d'un profil de vitesse + SendKeys).
''' </summary>
Public Module SendOps

    Private ReadOnly _rnd As New Random()

    ''' <summary>
    ''' Attend en appliquant le facteur du profil + un petit "jitter" (±15ms par défaut) pour éviter des timings trop robotisés.
    ''' </summary>
    Public Sub Delay(baseMs As Integer, speedLabel As String, Optional jitterMs As Integer = 15)
        Dim ms = AppState.ApplySpeed(baseMs, speedLabel)
        If jitterMs > 0 Then
            Dim delta = _rnd.Next(-jitterMs, jitterMs + 1)
            ms = Math.Max(0, ms + delta)
        End If
        If ms > 0 Then Thread.Sleep(ms)
    End Sub

    ''' <summary>Envoie une séquence SendKeys à la fenêtre active.</summary>
    Public Sub SendToActive(sendable As String)
        If String.IsNullOrWhiteSpace(sendable) Then Return
        Try
            SendKeys.SendWait(sendable)
        Catch ex As Exception
            Log.[Error]($"SendKeys.SendWait failed for '{sendable}'", ex)
        End Try
    End Sub

End Module
