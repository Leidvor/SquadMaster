' File: Presentation/Wpf/MainWindow.BackgroundPriority.vb — option « alléger les clients en arrière-plan ».
Option Strict On
Option Explicit On
Option Infer On

Imports System.Linq
Imports System.Windows.Threading

Partial Public Class MainWindow

    Private _bgPriorityTimer As DispatcherTimer

    Private Sub StartBackgroundPriorityTimer()
        If _bgPriorityTimer IsNot Nothing Then Return
        _bgPriorityTimer = New DispatcherTimer With {.Interval = TimeSpan.FromMilliseconds(500)}
        AddHandler _bgPriorityTimer.Tick, AddressOf BackgroundPriorityTick
        _bgPriorityTimer.Start()
    End Sub

    Private Sub BackgroundPriorityTick(sender As Object, e As EventArgs)
        Try
            BackgroundPriority.Update(_s.Accounts.Select(Function(a) a.Hwnd), _s.BackgroundThrottleEnabled)
        Catch ex As Exception
            Log.Warn("BackgroundPriority tick: " & ex.Message)
        End Try
    End Sub

End Class
