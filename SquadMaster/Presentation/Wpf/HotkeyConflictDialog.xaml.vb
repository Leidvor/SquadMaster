Option Strict On
Option Explicit On
Option Infer On

Imports System.Windows
Imports System.Collections.Generic
Imports System.Linq

Public Partial Class HotkeyConflictDialog
    Inherits Window

    Public Enum ConflictChoice
        Cancel = 0
        KeepExisting = 1
        ReplaceExisting = 2
    End Enum

    Public Property Choice As ConflictChoice = ConflictChoice.Cancel

    Public Sub New(newBindingLabel As String, conflictLabels As IEnumerable(Of String), hotkeyDisplay As String)
        InitializeComponent()
        Dim labels = conflictLabels.Where(Function(x) Not String.IsNullOrWhiteSpace(x)).Distinct().ToList()
        TxtMessage.Text = "Le raccourci " & hotkeyDisplay & " est déjà utilisé."
        If labels.Count = 0 Then
            TxtDetails.Text = "Choisis une action : garder l'existant ou remplacer."
        Else
            TxtDetails.Text = "Utilisé par : " & String.Join(" ; ", labels) & "." & Environment.NewLine &
                              "Nouvelle action : " & newBindingLabel & "."
        End If
    End Sub

    Private Sub Replace_Click(sender As Object, e As RoutedEventArgs)
        Choice = ConflictChoice.ReplaceExisting
        DialogResult = True
        Close()
    End Sub

    Private Sub KeepExisting_Click(sender As Object, e As RoutedEventArgs)
        Choice = ConflictChoice.KeepExisting
        DialogResult = True
        Close()
    End Sub

    Private Sub Cancel_Click(sender As Object, e As RoutedEventArgs)
        Choice = ConflictChoice.Cancel
        DialogResult = False
        Close()
    End Sub
End Class
