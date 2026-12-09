' File: Presentation/Wpf/MainWindow.Lifecycle.vb — constructeur, chargement, hooks HWND, fermeture.
Option Strict On
Option Explicit On
Option Infer On

Imports System.ComponentModel
Imports System.Diagnostics
Imports System.Windows
Imports System.Windows.Interop
Imports System.Windows.Threading
Imports WF = System.Windows.Forms

Partial Public Class MainWindow

    Public Sub New()
        InitializeComponent()
        TxtVersion.Text = "Version " & GetVersion()
        GridAccounts.ItemsSource = _rows
        AddHandler Loaded, AddressOf OnLoaded
        AddHandler StateChanged, AddressOf HandleStateChanged
        AddHandler SourceInitialized, AddressOf HandleSourceInitialized
        AddHandler Closing, AddressOf HandleClosing
        AddHandler PreviewKeyDown, AddressOf HotkeyCapture_PreviewKeyDown
        UpdateMaxButtonGlyph()
    End Sub

    Private Sub OnLoaded(sender As Object, e As RoutedEventArgs)
        Log.Info("MainWindow loaded — initialisation UI/settings")
        BindSpeedCombos()
        LoadWindowBounds()
        LoadFromIni()
        ApplyGenButtonsText()
        ApplyGameButtonsText()
        ApplyBindingsPathUi()
        ImportDofusBindings(overwriteExisting:=False, updateStatus:=False)
        RefreshAll()
        _preferencesReady = True
        StartBackgroundPriorityTimer()
        StartFaceUpdateIfDue()
        Log.Info("MainWindow init completed")
    End Sub

    Private Sub HandleSourceInitialized(sender As Object, e As EventArgs)
        Dim hwnd = New WindowInteropHelper(Me).Handle
        _hk = New Hotkeys(hwnd)
        Dim src = HwndSource.FromHwnd(hwnd)
        If src IsNot Nothing Then
            src.AddHook(AddressOf WndProc)
        End If
        BindAllHotkeys()
        Log.Info("Hotkey hook initialized (hwnd=" & hwnd.ToString() & ")")
    End Sub

    Private Sub HandleClosing(sender As Object, e As CancelEventArgs)
        If Not _allowClose Then
            e.Cancel = True
            Dispatcher.BeginInvoke(New Action(AddressOf AskClose), DispatcherPriority.ApplicationIdle)
            Log.Info("Close intercepted — asking user choice")
            Return
        End If
        PersistAllAccounts()
        SaveWindowBounds()
        BackgroundPriority.RestoreAll()
        If _hk IsNot Nothing Then _hk.Clear()
        DisposeNotifyIcon()
        Log.Info("MainWindow closing finalized")
    End Sub

    Private Function WndProc(hwnd As IntPtr, msg As Integer, wParam As IntPtr, lParam As IntPtr, ByRef handled As Boolean) As IntPtr
        If _hk IsNot Nothing Then
            Dim wm = WF.Message.Create(hwnd, msg, wParam, lParam)
            If _hk.WndProcTranslate(wm) Then
                handled = True
            End If
        End If
        Return IntPtr.Zero
    End Function

End Class
