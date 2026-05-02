Option Strict On
Option Explicit On
Option Infer On

Imports System
Imports System.Diagnostics
Imports System.Windows
Imports System.Windows.Input
Imports System.Windows.Controls.Primitives
Imports MahApps.Metro.IconPacks

Partial Public Class MainWindow

    Private Sub BtnRefreshTop_Click(sender As Object, e As RoutedEventArgs)
        RefreshAll()
    End Sub

    Private Sub BtnHelpTop_Click(sender As Object, e As RoutedEventArgs)
        ShowHelp()
    End Sub

    Private Sub BtnLogsTop_Click(sender As Object, e As RoutedEventArgs)
        Log.OpenLogsFolder()
    End Sub

    Private Sub BtnInvite_Click(sender As Object, e As RoutedEventArgs)
        DoInviteFromSelection()
    End Sub

    Private Sub BtnReInvite_Click(sender As Object, e As RoutedEventArgs)
        DoReInviteLast()
    End Sub

    Private Sub BtnClose_Click(sender As Object, e As RoutedEventArgs)
        AskClose()
    End Sub

    Private Sub DiscordLink_Click(sender As Object, e As RoutedEventArgs)
        Process.Start(New ProcessStartInfo With {.UseShellExecute = True, .FileName = "https://discord.gg/9C4y6Tyuex"})
    End Sub

    Private Sub BtnHkOpen_Click(sender As Object, e As RoutedEventArgs)
        SetGen("open")
    End Sub

    Private Sub BtnHkRefresh_Click(sender As Object, e As RoutedEventArgs)
        SetGen("refresh")
    End Sub

    Private Sub BtnHkRe_Click(sender As Object, e As RoutedEventArgs)
        SetGen("reinvite")
    End Sub

    Private Sub BtnHkPrevTeam1_Click(sender As Object, e As RoutedEventArgs)
        SetGen("prev_team1")
    End Sub

    Private Sub BtnHkNextTeam1_Click(sender As Object, e As RoutedEventArgs)
        SetGen("next_team1")
    End Sub

    Private Sub BtnHkPrevTeam2_Click(sender As Object, e As RoutedEventArgs)
        SetGen("prev_team2")
    End Sub

    Private Sub BtnHkNextTeam2_Click(sender As Object, e As RoutedEventArgs)
        SetGen("next_team2")
    End Sub

    Private Sub BtnChatKey_Click(sender As Object, e As RoutedEventArgs)
        PickChat()
    End Sub

    Private Sub BtnActiveTeamSwitch_Click(sender As Object, e As RoutedEventArgs)
        Dim toggle = TryCast(sender, ToggleButton)
        If toggle Is Nothing Then Return
        SelectActiveTeam(If(toggle.IsChecked = True, 2, 1))
    End Sub

    Private Sub WinMin_Click(sender As Object, e As RoutedEventArgs)
        WindowState = WindowState.Minimized
    End Sub

    Private Sub WinMax_Click(sender As Object, e As RoutedEventArgs)
        If WindowState = WindowState.Maximized Then
            WindowState = WindowState.Normal
        Else
            WindowState = WindowState.Maximized
        End If
        UpdateMaxButtonGlyph()
    End Sub

    Private Sub WinClose_Click(sender As Object, e As RoutedEventArgs)
        AskClose()
    End Sub

    Private Sub TitleBar_MouseLeftButtonDown(sender As Object, e As MouseButtonEventArgs)
        If e.ClickCount = 2 Then
            WinMax_Click(sender, e)
            Return
        End If
        DragMove()
    End Sub

    Private Sub HandleStateChanged(sender As Object, e As EventArgs)
        UpdateMaxButtonGlyph()
    End Sub

    Private Sub UpdateMaxButtonGlyph()
        If IconWinMax Is Nothing Then Return
        IconWinMax.Kind = If(WindowState = WindowState.Maximized, PackIconMaterialKind.WindowRestore, PackIconMaterialKind.WindowMaximize)
    End Sub

End Class
