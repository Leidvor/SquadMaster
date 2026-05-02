Option Strict On
Option Explicit On
Option Infer On

Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Media

Partial Public Class MainWindow

    Private Sub BtnSettingsToggle_Click(sender As Object, e As RoutedEventArgs)
        Dim opening = SettingsPage.Visibility <> Visibility.Visible

        SettingsPage.Visibility = If(opening, Visibility.Visible, Visibility.Collapsed)
        FacePickerPage.Visibility = Visibility.Collapsed

        ' Squelette commun Header/Body/Footer: on ne remplace que le body.
        MainTopArea.Visibility = Visibility.Visible
        MainAccountsArea.Visibility = If(opening, Visibility.Collapsed, Visibility.Visible)
        MainInvitesArea.Visibility = If(opening, Visibility.Collapsed, Visibility.Visible)
        MainFooterArea.Visibility = Visibility.Visible

        If opening Then
            SetSettingsTab("hk")
        End If
        UpdateTopContextCard(opening)
        UpdateLowAccountsHint()
    End Sub

    Private Sub UpdateTopContextCard(showSettingsCard As Boolean)
        If TopDetectCard IsNot Nothing Then
            TopDetectCard.Visibility = If(showSettingsCard, Visibility.Collapsed, Visibility.Visible)
        End If
        If TopSettingsCard IsNot Nothing Then
            TopSettingsCard.Visibility = If(showSettingsCard, Visibility.Visible, Visibility.Collapsed)
        End If
    End Sub

    Private Sub SetSettingsTab(tabId As String)
        _settingsTabId = tabId

        PanelHK.Visibility = If(tabId = "hk", Visibility.Visible, Visibility.Collapsed)
        PanelGameKeys.Visibility = If(tabId = "gamekeys", Visibility.Visible, Visibility.Collapsed)
        PanelPrefs.Visibility = If(tabId = "prefs", Visibility.Visible, Visibility.Collapsed)
        PanelSupport.Visibility = If(tabId = "support", Visibility.Visible, Visibility.Collapsed)

        ApplyTabVisual(TabHK, tabId = "hk")
        ApplyTabVisual(TabGameKeys, tabId = "gamekeys")
        ApplyTabVisual(TabPrefs, tabId = "prefs")
        ApplyTabVisual(TabSupport, tabId = "support")
    End Sub

    Private Sub ApplyTabVisual(btn As Button, isSelected As Boolean)
        If btn Is Nothing Then Return

        Dim gold = TryCast(FindResource("AccentGoldBrush"), Brush)
        Dim transparent = Brushes.Transparent

        If isSelected Then
            btn.Background = Brushes.Transparent
            btn.Foreground = If(gold IsNot Nothing, gold, CType(FindResource("TextBrush"), Brush))
        Else
            btn.Background = Brushes.Transparent
            btn.Foreground = CType(FindResource("SubtleBrush"), Brush)
        End If

        Dim showUnderline = isSelected AndAlso gold IsNot Nothing

        If TabUnderlineHK IsNot Nothing AndAlso ReferenceEquals(btn, TabHK) Then
            TabUnderlineHK.Background = If(showUnderline, gold, transparent)
            TabUnderlineHK.Visibility = If(showUnderline, Visibility.Visible, Visibility.Collapsed)
        End If
        If TabUnderlineGameKeys IsNot Nothing AndAlso ReferenceEquals(btn, TabGameKeys) Then
            TabUnderlineGameKeys.Background = If(showUnderline, gold, transparent)
            TabUnderlineGameKeys.Visibility = If(showUnderline, Visibility.Visible, Visibility.Collapsed)
        End If
        If TabUnderlinePrefs IsNot Nothing AndAlso ReferenceEquals(btn, TabPrefs) Then
            TabUnderlinePrefs.Background = If(showUnderline, gold, transparent)
            TabUnderlinePrefs.Visibility = If(showUnderline, Visibility.Visible, Visibility.Collapsed)
        End If
        If TabUnderlineSupport IsNot Nothing AndAlso ReferenceEquals(btn, TabSupport) Then
            TabUnderlineSupport.Background = If(showUnderline, gold, transparent)
            TabUnderlineSupport.Visibility = If(showUnderline, Visibility.Visible, Visibility.Collapsed)
        End If
    End Sub

    Private Sub SettingsTabHK_Click(sender As Object, e As RoutedEventArgs)
        SetSettingsTab("hk")
    End Sub

    Private Sub SettingsTabGameKeys_Click(sender As Object, e As RoutedEventArgs)
        SetSettingsTab("gamekeys")
    End Sub

    Private Sub SettingsTabPrefs_Click(sender As Object, e As RoutedEventArgs)
        SetSettingsTab("prefs")
    End Sub

    Private Sub SettingsTabSupport_Click(sender As Object, e As RoutedEventArgs)
        SetSettingsTab("support")
    End Sub

    Private Sub BtnSettingsTop_Click(sender As Object, e As RoutedEventArgs)
        SetSettingsTab("prefs")
    End Sub

    Private Sub BtnBackFromSettings_Click(sender As Object, e As RoutedEventArgs)
        SettingsPage.Visibility = Visibility.Collapsed

        MainTopArea.Visibility = Visibility.Visible
        MainAccountsArea.Visibility = Visibility.Visible
        MainInvitesArea.Visibility = Visibility.Visible
        MainFooterArea.Visibility = Visibility.Visible
        UpdateTopContextCard(False)

        ' On remet le focus là où l'utilisateur regarde souvent.
        GridAccounts.Focus()
        UpdateLowAccountsHint()
    End Sub

    Private Sub OpenFacePicker(item As AccountItem)
        If item Is Nothing Then Return

        _facePickerItem = item
        _facePickerSelectedFile = If(String.IsNullOrWhiteSpace(item.FaceIcon), DefaultFaceIcon, item.FaceIcon.Trim())
        EnsureFaceIconsLoaded()
        InitializeFacePickerFilters()
        ApplyFacePickerFilters()

        FacePickerPage.Visibility = Visibility.Visible
        MainTopArea.Visibility = Visibility.Collapsed
        MainAccountsArea.Visibility = Visibility.Collapsed
        MainInvitesArea.Visibility = Visibility.Collapsed
        MainFooterArea.Visibility = Visibility.Visible
        SettingsPage.Visibility = Visibility.Collapsed
        UpdateTopContextCard(False)
        UpdateLowAccountsHint()
    End Sub

    Private Sub CloseFacePicker()
        FacePickerPage.Visibility = Visibility.Collapsed
        MainTopArea.Visibility = Visibility.Visible
        MainAccountsArea.Visibility = Visibility.Visible
        MainInvitesArea.Visibility = Visibility.Visible
        MainFooterArea.Visibility = Visibility.Visible
        GridAccounts.Focus()
        UpdateLowAccountsHint()
    End Sub

End Class
