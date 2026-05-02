Option Strict On
Option Explicit On
Option Infer On

Imports System.Windows

Public Partial Class HelpDialog
    Inherits Window

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub Close_Click(sender As Object, e As RoutedEventArgs)
        Close()
    End Sub
End Class
