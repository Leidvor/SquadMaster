' File: Presentation/Wpf/MainWindow.BackgroundPriority.vb — option « alléger les clients en arrière-plan ».
Option Strict On
Option Explicit On
Option Infer On

Imports System.Linq
Imports System.Windows.Controls
Imports System.Windows.Threading

Partial Public Class MainWindow

    Private _bgPriorityTimer As DispatcherTimer

    Private Sub StartBackgroundPriorityTimer()
        If _bgPriorityTimer IsNot Nothing Then Return
        ' Remet à la normale les clients laissés allégés par une session précédente interrompue.
        BackgroundPriority.RecoverStale()
        ' 150 ms : un client sur lequel on clique retrouve sa priorité normale quasi immédiatement.
        _bgPriorityTimer = New DispatcherTimer With {.Interval = TimeSpan.FromMilliseconds(150)}
        AddHandler _bgPriorityTimer.Tick, AddressOf BackgroundPriorityTick
        _bgPriorityTimer.Start()
    End Sub

    Private Sub BackgroundPriorityTick(sender As Object, e As EventArgs)
        Try
            BackgroundPriority.SetLevel(_s.BackgroundThrottleLevel)
            BackgroundPriority.Update(_s.Accounts.Select(Function(a) a.Hwnd), _s.BackgroundThrottleEnabled)
        Catch ex As Exception
            Log.Warn("BackgroundPriority tick: " & ex.Message)
        End Try
    End Sub

    Private Sub CbBgThrottleLevel_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _applyingPreferencesUi OrElse Not _preferencesReady Then Return
        If CbBgThrottleLevel Is Nothing OrElse CbBgThrottleLevel.SelectedIndex < 0 Then Return
        _s.BackgroundThrottleLevel = CbBgThrottleLevel.SelectedIndex
        SavePreferencesToIni()
        Log.Info("Preferences — niveau d'allègement en arrière-plan = " & _s.BackgroundThrottleLevel.ToString())
    End Sub

End Class
