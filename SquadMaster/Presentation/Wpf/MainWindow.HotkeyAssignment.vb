' File: Presentation/Wpf/MainWindow.HotkeyAssignment.vb — MAIN / raccourci perso, dialogue conflit, inventaire bindings.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Linq
Imports System.Windows
Imports System.Windows.Controls

Partial Public Class MainWindow
    Private Sub MainRowButton_Click(sender As Object, e As RoutedEventArgs)
        Dim b = TryCast(sender, Button)
        Dim item = TryCast(b?.Tag, AccountItem)
        If item Is Nothing OrElse item.IsPlaceholderWindow Then Return
        SetMain(item.Ref)
    End Sub

    Private Sub HotkeyRowButton_Click(sender As Object, e As RoutedEventArgs)
        Dim b = TryCast(sender, Button)
        Dim item = TryCast(b?.Tag, AccountItem)
        If item Is Nothing OrElse item.IsPlaceholderWindow Then Return
        Dim picked = PromptHotkey(item.EffectiveHotkey)
        If picked Is Nothing Then Return
        If picked <> "" Then
            Dim normalized = HotkeyText.Normalize(picked)
            If Not ResolveHotkeyAssignmentConflict("Perso — " & item.Ref.Name, normalized, "account", Nothing, item.Ref) Then Return
            item.Ref.Hotkey = normalized
            item.HotkeyDisplay = HotkeyText.Pretty(item.Ref.Hotkey)
            SaveAccount(item.Ref)
            BindAllHotkeys()
        End If
        WarnConflict(item.Ref.Hotkey)
    End Sub

    Private Function GeneralHotkeyLabel(id As String) As String
        Select Case id
            Case "open" : Return "Afficher SquadMaster"
            Case "refresh" : Return "Rafraîchir"
            Case "reinvite" : Return "Ré-inviter"
            Case "prev_team1" : Return "Précédent Team 1"
            Case "next_team1" : Return "Suivant Team 1"
            Case "prev_team2" : Return "Précédent Team 2"
            Case "next_team2" : Return "Suivant Team 2"
            Case Else : Return id
        End Select
    End Function

    Private Function ResolveHotkeyAssignmentConflict(newLabel As String,
                                                     normalizedHotkey As String,
                                                     targetKind As String,
                                                     targetId As String,
                                                     targetAccount As Account) As Boolean
        If String.IsNullOrWhiteSpace(normalizedHotkey) Then Return True

        Dim conflicts As New List(Of HotkeyBindingRef)
        For Each binding In CollectHotkeyBindings()
            If Not String.Equals(binding.Key, normalizedHotkey, StringComparison.OrdinalIgnoreCase) Then Continue For
            If targetKind = "gen" AndAlso binding.Kind = "gen" AndAlso String.Equals(binding.Id, targetId, StringComparison.OrdinalIgnoreCase) Then Continue For
            If targetKind = "account" AndAlso binding.Kind = "account" AndAlso targetAccount IsNot Nothing AndAlso
               String.Equals(binding.Account?.Name, targetAccount.Name, StringComparison.OrdinalIgnoreCase) Then Continue For
            conflicts.Add(binding)
        Next

        If conflicts.Count = 0 Then Return True

        Dim dlg As New HotkeyConflictDialog(newLabel, conflicts.Select(Function(x) x.Label), HotkeyText.Pretty(normalizedHotkey)) With {
            .Owner = Me
        }
        Dim shown = dlg.ShowDialog()
        If Not shown.GetValueOrDefault(False) OrElse dlg.Choice = HotkeyConflictDialog.ConflictChoice.Cancel Then
            SetStatus("Attribution du raccourci annulée.", StatusKind.Info)
            Return False
        End If
        If dlg.Choice = HotkeyConflictDialog.ConflictChoice.KeepExisting Then
            SetStatus("Raccourci conservé sur l'action existante.", StatusKind.Info)
            Return False
        End If

        For Each conflict In conflicts
            If conflict.Kind = "gen" Then
                SetGenValue(conflict.Id, "")
            ElseIf conflict.Kind = "account" AndAlso conflict.Account IsNot Nothing Then
                conflict.Account.Hotkey = ""
                SaveAccount(conflict.Account)
            End If
        Next

        SetStatus("Raccourci réattribué à " & newLabel & ".", StatusKind.Success)
        Return True
    End Function

    Private Function CollectHotkeyBindings() As List(Of HotkeyBindingRef)
        Dim bindings As New List(Of HotkeyBindingRef)

        bindings.Add(New HotkeyBindingRef With {.Kind = "gen", .Id = "open", .Label = "Général — Afficher SquadMaster", .Key = HotkeyText.Normalize(_s.HK_Open)})
        bindings.Add(New HotkeyBindingRef With {.Kind = "gen", .Id = "refresh", .Label = "Général — Rafraîchir", .Key = HotkeyText.Normalize(_s.HK_Refresh)})
        bindings.Add(New HotkeyBindingRef With {.Kind = "gen", .Id = "reinvite", .Label = "Général — Ré-inviter", .Key = HotkeyText.Normalize(_s.HK_ReInvite)})
        bindings.Add(New HotkeyBindingRef With {.Kind = "gen", .Id = "prev_team1", .Label = "Switch — Précédent Team 1", .Key = HotkeyText.Normalize(_s.HK_PrevTeam1)})
        bindings.Add(New HotkeyBindingRef With {.Kind = "gen", .Id = "next_team1", .Label = "Switch — Suivant Team 1", .Key = HotkeyText.Normalize(_s.HK_NextTeam1)})
        bindings.Add(New HotkeyBindingRef With {.Kind = "gen", .Id = "prev_team2", .Label = "Switch — Précédent Team 2", .Key = HotkeyText.Normalize(_s.HK_PrevTeam2)})
        bindings.Add(New HotkeyBindingRef With {.Kind = "gen", .Id = "next_team2", .Label = "Switch — Suivant Team 2", .Key = HotkeyText.Normalize(_s.HK_NextTeam2)})

        For i = 0 To _s.Accounts.Count - 1
            Dim a = _s.Accounts(i)
            If Not WindowService.IsLikelyCharacterConnected(a.Name) Then Continue For
            bindings.Add(New HotkeyBindingRef With {
                .Kind = "account",
                .Label = "Perso — " & a.Name,
                .Account = a,
                .Key = HotkeyText.Normalize(ResolveAccountHotkey(a, i))
            })
        Next

        Return bindings.Where(Function(x) Not String.IsNullOrWhiteSpace(x.Key)).ToList()
    End Function
End Class
