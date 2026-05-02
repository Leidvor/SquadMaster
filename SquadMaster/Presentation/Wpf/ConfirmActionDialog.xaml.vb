Option Strict On
Option Explicit On
Option Infer On

Imports System.Windows

Public Partial Class ConfirmActionDialog
    Inherits Window

    Public Property UserConfirmed As Boolean

    Public Sub New(title As String, message As String, Optional yesText As String = "Oui", Optional noText As String = "Non")
        InitializeComponent()
        TxtTitle.Text = If(String.IsNullOrWhiteSpace(title), "Confirmation", title.Trim())
        TxtMessage.Text = If(String.IsNullOrWhiteSpace(message), "Continuer ?", message.Trim())
        BtnYes.Content = If(String.IsNullOrWhiteSpace(yesText), "Oui", yesText.Trim())
        BtnNo.Content = If(String.IsNullOrWhiteSpace(noText), "Non", noText.Trim())
    End Sub

    Private Sub Yes_Click(sender As Object, e As RoutedEventArgs)
        UserConfirmed = True
        DialogResult = True
        Close()
    End Sub

    Private Sub No_Click(sender As Object, e As RoutedEventArgs)
        UserConfirmed = False
        DialogResult = False
        Close()
    End Sub
End Class
