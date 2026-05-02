Option Strict On
Option Explicit On
Option Infer On

Imports System
Imports System.Windows

Public Partial Class ErrorDialog
    Inherits Window

    Public Sub New(context As String, ex As Exception)
        InitializeComponent()
        TxtContext.Text = "Action : " & context
        If ex IsNot Nothing Then
            TxtDetails.Text = ex.GetType().Name & ": " & ex.Message & Environment.NewLine & Environment.NewLine & ex.StackTrace
        Else
            TxtDetails.Text = "Aucun détail supplémentaire."
        End If
    End Sub

    Private Sub Close_Click(sender As Object, e As RoutedEventArgs)
        DialogResult = True
        Close()
    End Sub
End Class
