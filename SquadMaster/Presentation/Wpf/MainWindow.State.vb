' File: Presentation/Wpf/MainWindow.State.vb — état runtime, enum de statut UI.
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.ObjectModel
Imports System.Collections.Generic
Imports System.Windows.Threading
Imports WF = System.Windows.Forms

Partial Public Class MainWindow

    Private Enum StatusKind
        Auto
        Success
        Info
        Warning
        [Error]
    End Enum

    Private ReadOnly _s As New AppState()
    Private _hk As Hotkeys
    Private _lastInvite As List(Of String) = New List(Of String)()
    Private ReadOnly _rows As New ObservableCollection(Of AccountItem)()
    Private _hotkeyCaptureFrame As DispatcherFrame
    Private _hotkeyCaptureResult As String = ""
    Private _hotkeyCaptureCurrent As String = ""
    Private _hotkeyCaptureActive As Boolean = False
    Private _hotkeyCaptureListening As Boolean = False
    Private ReadOnly _windowOrderByName As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
    Private _lowAccountsHintDismissed As Boolean = False
    Private _settingsTabId As String = "hk"
    Private Const DefaultFaceIcon As String = "Crâ_H_1.png"
    Private ReadOnly _faceIconsAll As New List(Of FaceIconOption)()
    Private ReadOnly _faceIconsVisible As New ObservableCollection(Of FaceIconOption)()
    Private ReadOnly _faceClassOptions As New ObservableCollection(Of FaceClassOption)()
    Private _facePickerItem As AccountItem
    Private _facePickerSelectedSex As String = "M"
    Private _facePickerSelectedFile As String = DefaultFaceIcon
    Private _notifyIcon As WF.NotifyIcon
    Private _allowClose As Boolean
    Private _askingClose As Boolean
    Private _applyingPreferencesUi As Boolean
    Private _preferencesReady As Boolean
    Private _toastTimer As DispatcherTimer
    Private Const StartupRunKeyPath As String = "Software\Microsoft\Windows\CurrentVersion\Run"
    Private Const StartupRunValueName As String = "SquadMaster"

End Class
