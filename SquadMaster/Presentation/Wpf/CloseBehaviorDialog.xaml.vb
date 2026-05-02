Option Strict On
Option Explicit On
Option Infer On

Imports System.Windows

Public Partial Class CloseBehaviorDialog
    Inherits Window

    Public Property UserChoice As MessageBoxResult = MessageBoxResult.Cancel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub HideKeepActive_Click(sender As Object, e As RoutedEventArgs)
        UserChoice = MessageBoxResult.Yes
        DialogResult = True
        Close()
    End Sub

    Private Sub Quit_Click(sender As Object, e As RoutedEventArgs)
        UserChoice = MessageBoxResult.No
        DialogResult = True
        Close()
    End Sub

    Private Sub Cancel_Click(sender As Object, e As RoutedEventArgs)
        UserChoice = MessageBoxResult.Cancel
        DialogResult = False
        Close()
    End Sub
End Class
