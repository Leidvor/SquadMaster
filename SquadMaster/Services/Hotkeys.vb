' File: Services/Hotkeys.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Runtime.InteropServices
Imports System.Windows.Forms
Imports System.Threading

''' <summary>
''' Gestionnaire de hotkeys globaux (RegisterHotKey/WM_HOTKEY) avec dispatch thread-safe vers l'UI.
''' </summary>
Public NotInheritable Class Hotkeys
    Private ReadOnly _hwnd As IntPtr
    Private _nextId As Integer = 1
    Private ReadOnly _actions As New Dictionary(Of Integer, Action)
    Private ReadOnly _uiCtx As SynchronizationContext

    ''' <summary>Construit un gestionnaire lié à une fenêtre (hWnd) qui recevra WM_HOTKEY.</summary>
    Public Sub New(hwnd As IntPtr)
        _hwnd = hwnd
        _uiCtx = If(SynchronizationContext.Current, New WindowsFormsSynchronizationContext())
    End Sub

    ''' <summary>Désenregistre tous les hotkeys.</summary>
    Public Sub Clear()
        For Each id In _actions.Keys.ToList()
            Try
                Native.UnregisterHotKey(_hwnd, id)
            Catch
            End Try
        Next
        _actions.Clear()
        _nextId = 1
    End Sub

    ''' <summary>
    ''' Enregistre un hotkey.
    ''' <para>Formats acceptés : "Ctrl+Alt+K", "F14", "{F13}", "^+O", etc.</para>
    ''' </summary>
    Public Sub Register(combo As String, a As Action)
        If String.IsNullOrWhiteSpace(combo) OrElse a Is Nothing Then Return

        Dim mods As UInteger = 0UI
        Dim key As Keys = Keys.None

        Dim raw = combo.Trim()

        If raw.StartsWith("{", StringComparison.Ordinal) AndAlso raw.EndsWith("}", StringComparison.Ordinal) Then
            Dim k = raw.Substring(1, raw.Length - 2)
            [Enum].TryParse(k, True, key)
        Else
            For Each part In raw.Split({"+"c}, StringSplitOptions.RemoveEmptyEntries)
                Dim p = part.Trim().ToLowerInvariant()
                Select Case p
                    Case "ctrl", "^" : mods = mods Or Native.MOD_CONTROL
                    Case "alt", "!" : mods = mods Or Native.MOD_ALT
                    Case "shift", "+" : mods = mods Or Native.MOD_SHIFT
                    Case "win", "#" : mods = mods Or Native.MOD_WIN
                    Case Else
                        Dim tmp As Keys
                        If [Enum].TryParse(part, True, tmp) Then
                            key = tmp
                        ElseIf part.Length = 1 Then
                            key = CType(AscW(part.ToUpperInvariant()(0)), Keys)
                        End If
                End Select
            Next
        End If

        If key = Keys.None Then Return

        Dim id = _nextId : _nextId += 1
        If Native.RegisterHotKey(_hwnd, id, mods, CUInt(key)) Then
            _actions(id) = a
        End If
    End Sub

    ''' <summary>Traduit WM_HOTKEY ; retourne True si géré.</summary>
    Public Function WndProcTranslate(ByRef m As Message) As Boolean
        If m.Msg = Native.WM_HOTKEY Then
            Dim id = m.WParam.ToInt32()
            Dim act As Action = Nothing
            If _actions.TryGetValue(id, act) AndAlso act IsNot Nothing Then
                ' Post sur la file UI (ne pas exécuter dans WndProc).
                _uiCtx.Post(
                    Sub(state)
                        Try
                            act.Invoke()
                        Catch ex As Exception
                            Try : Log.[Error]("Hotkey callback failed", ex) : Catch : End Try
                        End Try
                    End Sub, Nothing)
                Return True
            End If
        End If
        Return False
    End Function
End Class
