' File: Application/BackgroundPriority.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Linq
Imports System.Runtime.InteropServices

''' <summary>
''' Réduit la charge des clients Dofus en arrière-plan : priorité « sous la normale » + mode économie Windows (EcoQoS).
''' Réglages Windows uniquement : aucune lecture de mémoire, aucune injection, rien n'est envoyé au jeu.
''' Seulement quand un client Dofus est au premier plan ; sinon (navigateur, SquadMaster…), tout est remis à la normale.
''' </summary>
Friend Module BackgroundPriority

    ' pid -> priorité d'origine, pour pouvoir restaurer exactement.
    Private ReadOnly _throttled As New Dictionary(Of Integer, ProcessPriorityClass)()
    Private ReadOnly _failedPids As New HashSet(Of Integer)()

    <StructLayout(LayoutKind.Sequential)>
    Private Structure PROCESS_POWER_THROTTLING_STATE
        Public Version As UInteger
        Public ControlMask As UInteger
        Public StateMask As UInteger
    End Structure

    Private Const ProcessPowerThrottling As Integer = 4
    Private Const PROCESS_POWER_THROTTLING_CURRENT_VERSION As UInteger = 1UI
    Private Const PROCESS_POWER_THROTTLING_EXECUTION_SPEED As UInteger = 1UI

    <DllImport("kernel32.dll", SetLastError:=True)>
    Private Function SetProcessInformation(hProcess As IntPtr, processInformationClass As Integer,
                                           ByRef processInformation As PROCESS_POWER_THROTTLING_STATE,
                                           processInformationSize As UInteger) As Boolean
    End Function

    ''' <summary>
    ''' À appeler périodiquement. <paramref name="clientHandles"/> : fenêtres des clients Dofus détectés.
    ''' </summary>
    Public Sub Update(clientHandles As IEnumerable(Of IntPtr), enabled As Boolean)
        If Not enabled Then
            RestoreAll()
            Return
        End If

        Dim handles = clientHandles.Where(Function(h) h <> IntPtr.Zero).ToList()
        Dim fg = Native.GetForegroundWindow()
        If handles.Count = 0 OrElse Not handles.Contains(fg) Then
            RestoreAll()
            Return
        End If

        For Each h In handles
            Dim pid = GetPid(h)
            If pid <= 0 Then Continue For
            If h = fg Then
                Restore(pid)
            Else
                Throttle(pid)
            End If
        Next
    End Sub

    ''' <summary> Remet à la normale tous les processus modifiés (désactivation, fermeture, focus hors jeu). </summary>
    Public Sub RestoreAll()
        If _throttled.Count = 0 Then Return
        For Each pid In _throttled.Keys.ToList()
            Restore(pid)
        Next
    End Sub

    Private Function GetPid(hwnd As IntPtr) As Integer
        Dim pid As UInteger = 0UI
        Native.GetWindowThreadProcessId(hwnd, pid)
        Return CInt(pid)
    End Function

    Private Sub Throttle(pid As Integer)
        If _throttled.ContainsKey(pid) OrElse _failedPids.Contains(pid) Then Return
        Try
            Using p = Process.GetProcessById(pid)
                Dim original = p.PriorityClass
                p.PriorityClass = ProcessPriorityClass.BelowNormal
                _throttled(pid) = original
                SetEcoQos(p, True)
                Log.Info("BackgroundPriority: pid=" & pid.ToString() & " -> sous la normale + économie (avant : " & original.ToString() & ")")
            End Using
        Catch ex As Exception
            _failedPids.Add(pid)
            Log.Warn("BackgroundPriority: impossible de réduire pid=" & pid.ToString() & " — " & ex.Message)
        End Try
    End Sub

    Private Sub Restore(pid As Integer)
        Dim original As ProcessPriorityClass
        If Not _throttled.TryGetValue(pid, original) Then Return
        _throttled.Remove(pid)
        Try
            Using p = Process.GetProcessById(pid)
                p.PriorityClass = original
                SetEcoQos(p, False)
                Log.Info("BackgroundPriority: pid=" & pid.ToString() & " restauré (" & original.ToString() & ")")
            End Using
        Catch ex As Exception
            ' Processus déjà fermé : rien à restaurer.
        End Try
    End Sub

    ''' <summary> Active/retire le mode économie. Échec silencieux : Windows 10 ancien ou droits insuffisants. </summary>
    Private Sub SetEcoQos(p As Process, enable As Boolean)
        Try
            Dim state As New PROCESS_POWER_THROTTLING_STATE With {
                .Version = PROCESS_POWER_THROTTLING_CURRENT_VERSION,
                .ControlMask = If(enable, PROCESS_POWER_THROTTLING_EXECUTION_SPEED, 0UI),
                .StateMask = If(enable, PROCESS_POWER_THROTTLING_EXECUTION_SPEED, 0UI)
            }
            SetProcessInformation(p.Handle, ProcessPowerThrottling, state, CUInt(Marshal.SizeOf(GetType(PROCESS_POWER_THROTTLING_STATE))))
        Catch
        End Try
    End Sub

End Module
