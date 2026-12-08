' File: Infrastructure/Interop/Native.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Runtime.InteropServices
Imports System.Text

''' <summary>
''' P/Invoke centralisés pour User32/Kernel32 utilisés par SquadMaster.
''' </summary>
Friend Module Native

#Region "Win32 constants & messages"

    Public Const MOD_ALT As UInteger = &H1UI
    Public Const MOD_CONTROL As UInteger = &H2UI
    Public Const MOD_SHIFT As UInteger = &H4UI
    Public Const MOD_WIN As UInteger = &H8UI
    Public Const MOD_NOREPEAT As UInteger = &H4000UI

    Public Const WM_HOTKEY As Integer = &H312
    Public Const WM_MOUSEWHEEL As Integer = &H20A
    Public Const WM_VSCROLL As Integer = &H115
    Public Const WM_KEYDOWN As Integer = &H100
    Public Const WM_KEYUP As Integer = &H101

    Public Const KEYEVENTF_KEYUP As UInteger = &H2UI

    Public Const SW_SHOW As Integer = 5
    Public Const SW_RESTORE As Integer = 9

#End Region

#Region "user32.dll — Hotkeys"

    <DllImport("user32.dll", SetLastError:=True)>
    Public Function RegisterHotKey(hWnd As IntPtr, id As Integer, fsModifiers As UInteger, vk As UInteger) As Boolean
    End Function

    <DllImport("user32.dll", SetLastError:=True)>
    Public Function UnregisterHotKey(hWnd As IntPtr, id As Integer) As Boolean
    End Function

#End Region

#Region "user32.dll — Window helpers"

    <DllImport("user32.dll", SetLastError:=True)>
    Public Function SetForegroundWindow(hWnd As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Public Function IsWindowVisible(hWnd As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Public Function GetWindowThreadProcessId(hWnd As IntPtr, ByRef pid As UInteger) As UInteger
    End Function

    <DllImport("user32.dll", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Public Function GetWindowText(hWnd As IntPtr, sb As StringBuilder, nMaxCount As Integer) As Integer
    End Function

    <DllImport("user32.dll", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Public Function GetClassName(hWnd As IntPtr, sb As StringBuilder, nMaxCount As Integer) As Integer
    End Function

    <DllImport("user32.dll")>
    Public Function EnumWindows(cb As EnumWindowsProc, lParam As IntPtr) As Boolean
    End Function

    Public Delegate Function EnumWindowsProc(hWnd As IntPtr, lParam As IntPtr) As Boolean

    <DllImport("user32.dll")>
    Public Function GetForegroundWindow() As IntPtr
    End Function

    <DllImport("user32.dll")>
    Public Function ShowWindow(hWnd As IntPtr, nCmdShow As Integer) As Boolean
    End Function

    <DllImport("user32.dll")>
    Public Function IsIconic(hWnd As IntPtr) As Boolean
    End Function

    ''' <summary> Active une fenêtre comme Alt+Tab (restaure si minimisée, sans forcer une taille fenêtrée). </summary>
    <DllImport("user32.dll")>
    Public Sub SwitchToThisWindow(hWnd As IntPtr, fAltTab As Boolean)
    End Sub

    <DllImport("user32.dll")>
    Public Function AttachThreadInput(idAttach As UInteger, idAttachTo As UInteger, fAttach As Boolean) As Boolean
    End Function

    <DllImport("user32.dll", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Public Function PostMessageW(hWnd As IntPtr, Msg As Integer, wParam As IntPtr, lParam As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Public Function MapVirtualKey(uCode As UInteger, uMapType As UInteger) As UInteger
    End Function

    <DllImport("user32.dll")>
    Public Sub keybd_event(bVk As Byte, bScan As Byte, dwFlags As UInteger, dwExtraInfo As UIntPtr)
    End Sub

    <DllImport("user32.dll")>
    Public Function GetWindow(hWnd As IntPtr, uCmd As UInteger) As IntPtr
    End Function

#End Region

#Region "kernel32.dll — Threads"

    <DllImport("kernel32.dll")>
    Public Function GetCurrentThreadId() As UInteger
    End Function

#End Region

#Region "kernel32.dll — INI"

    <DllImport("kernel32.dll", CharSet:=CharSet.Unicode, SetLastError:=False)>
    Public Function GetPrivateProfileString(lpAppName As String, lpKeyName As String, lpDefault As String,
                                            lpReturnedString As StringBuilder, nSize As Integer, lpFileName As String) As Integer
    End Function

    <DllImport("kernel32.dll", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Public Function WritePrivateProfileString(lpAppName As String, lpKeyName As String, lpString As String, lpFileName As String) As Boolean
    End Function

#End Region

End Module
