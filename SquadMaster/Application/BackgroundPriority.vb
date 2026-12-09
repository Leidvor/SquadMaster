' File: Application/BackgroundPriority.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.IO
Imports System.Linq
Imports System.Runtime.InteropServices

''' <summary>
''' Allège les clients Dofus qui ne sont pas visibles au premier plan : priorité système réduite + mode économie Windows (EcoQoS).
''' Un client est « actif » (priorité normale) s'il a le focus Windows, ou s'il est visible et au-dessus de tout le reste
''' à l'endroit de son centre (cas d'un client resté devant sur un autre écran quand on clique ailleurs).
''' Tous les autres sont allégés, y compris quand aucun client n'est actif (navigateur plein écran, etc.).
''' Réglages Windows uniquement : aucune lecture de mémoire, aucune injection, rien n'est envoyé au jeu.
''' Robustesse : l'état modifié est enregistré sur disque ; si SquadMaster est tué ou plante, le démarrage suivant
''' remet à la normale les processus encore en cours (même PID et même heure de démarrage).
''' </summary>
Friend Module BackgroundPriority

    ''' <summary> Niveau 0 : « sous la normale » (léger). Niveau 1 : « inactive » (fort). </summary>
    Private _level As Integer = 0
    Private _hooked As Boolean = False

    ' pid -> priorité d'origine (pour restaurer exactement) et heure de démarrage du processus (garde-fou anti-réutilisation de PID).
    Private ReadOnly _throttled As New Dictionary(Of Integer, ProcessPriorityClass)()
    Private ReadOnly _startTicks As New Dictionary(Of Integer, Long)()
    Private ReadOnly _failedPids As New HashSet(Of Integer)()
    ' pid -> nombre de passages consécutifs « pas devant » : évite de basculer sur un masquage d'une fraction de seconde.
    Private ReadOnly _missed As New Dictionary(Of Integer, Integer)()
    Private Const MissesBeforeThrottle As Integer = 2

    Private ReadOnly StatePath As String =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SquadMaster", "bg_priority.state")

    <StructLayout(LayoutKind.Sequential)>
    Private Structure PROCESS_POWER_THROTTLING_STATE
        Public Version As UInteger
        Public ControlMask As UInteger
        Public StateMask As UInteger
    End Structure

    <StructLayout(LayoutKind.Sequential)>
    Private Structure RECT
        Public Left As Integer
        Public Top As Integer
        Public Right As Integer
        Public Bottom As Integer
    End Structure

    <StructLayout(LayoutKind.Sequential)>
    Private Structure POINT
        Public X As Integer
        Public Y As Integer
    End Structure

    Private Const ProcessPowerThrottling As Integer = 4
    Private Const PROCESS_POWER_THROTTLING_CURRENT_VERSION As UInteger = 1UI
    Private Const PROCESS_POWER_THROTTLING_EXECUTION_SPEED As UInteger = 1UI
    Private Const PROCESS_SET_INFORMATION As UInteger = &H200UI
    Private Const GA_ROOT As UInteger = 2UI

    <DllImport("kernel32.dll", SetLastError:=True)>
    Private Function SetProcessInformation(hProcess As IntPtr, processInformationClass As Integer,
                                           ByRef processInformation As PROCESS_POWER_THROTTLING_STATE,
                                           processInformationSize As UInteger) As Boolean
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)>
    Private Function OpenProcess(dwDesiredAccess As UInteger, bInheritHandle As Boolean, dwProcessId As UInteger) As IntPtr
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)>
    Private Function CloseHandle(hObject As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function IsWindowVisible(hWnd As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function GetWindowRect(hWnd As IntPtr, ByRef lpRect As RECT) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function WindowFromPoint(pt As POINT) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Function GetAncestor(hWnd As IntPtr, gaFlags As UInteger) As IntPtr
    End Function

    ' ===================== API =====================

    ''' <summary>
    ''' À appeler une fois au démarrage : remet à la normale les processus laissés allégés par une session précédente
    ''' (SquadMaster tué ou planté) et s'assure que tout est restauré à la sortie du processus.
    ''' </summary>
    Public Sub RecoverStale()
        If Not _hooked Then
            _hooked = True
            AddHandler AppDomain.CurrentDomain.ProcessExit, Sub(sender As Object, e As EventArgs) RestoreAll()
        End If
        Try
            If Not File.Exists(StatePath) Then Return
            For Each line In File.ReadAllLines(StatePath)
                Dim parts = line.Split("|"c)
                If parts.Length <> 3 Then Continue For
                Dim pid As Integer
                Dim ticks As Long
                Dim original As ProcessPriorityClass
                If Not Integer.TryParse(parts(0), pid) Then Continue For
                If Not Long.TryParse(parts(1), ticks) Then Continue For
                If Not [Enum].TryParse(Of ProcessPriorityClass)(parts(2), original) Then Continue For
                Try
                    Using p = Process.GetProcessById(pid)
                        If p.StartTime.ToUniversalTime().Ticks = ticks Then
                            p.PriorityClass = original
                            Dim eco = SetEcoQos(pid, False)
                            Log.Info("BackgroundPriority: récupération pid=" & pid.ToString() & " remis à " & original.ToString() & " (session précédente interrompue), mode économie retiré : " & eco)
                        End If
                    End Using
                Catch
                    ' Processus disparu ou inaccessible : rien à faire.
                End Try
            Next
            File.Delete(StatePath)
        Catch ex As Exception
            Log.Warn("BackgroundPriority: récupération impossible — " & ex.Message)
        End Try
    End Sub

    ''' <summary> Change le niveau d'allègement (0 = sous la normale, 1 = inactive). Les processus déjà allégés sont réappliqués. </summary>
    Public Sub SetLevel(level As Integer)
        Dim clamped = If(level >= 1, 1, 0)
        If clamped = _level Then Return
        _level = clamped
        RestoreAll()
    End Sub

    ''' <summary>
    ''' À appeler périodiquement. <paramref name="clientHandles"/> : fenêtres des clients Dofus détectés.
    ''' </summary>
    Public Sub Update(clientHandles As IEnumerable(Of IntPtr), enabled As Boolean)
        If Not enabled Then
            RestoreAll()
            Return
        End If

        Dim hwnds = clientHandles.Where(Function(h) h <> IntPtr.Zero).Distinct().ToList()
        If hwnds.Count = 0 Then
            RestoreAll()
            Return
        End If

        Dim fg = Native.GetForegroundWindow()
        For Each h In hwnds
            Dim pid = GetPid(h)
            If pid <= 0 Then Continue For
            If h = fg OrElse IsOnTop(h) Then
                _missed.Remove(pid)
                Restore(pid)
            Else
                Dim n As Integer = 0
                _missed.TryGetValue(pid, n)
                n += 1
                _missed(pid) = n
                If n >= MissesBeforeThrottle Then Throttle(pid)
            End If
        Next
    End Sub

    ''' <summary> Remet à la normale tous les processus modifiés (désactivation, fermeture, changement de niveau). </summary>
    Public Sub RestoreAll()
        _missed.Clear()
        If _throttled.Count = 0 Then Return
        For Each pid In _throttled.Keys.ToList()
            Restore(pid)
        Next
    End Sub

    ' ===================== Détection =====================

    Private Function GetPid(hwnd As IntPtr) As Integer
        Dim pid As UInteger = 0UI
        Native.GetWindowThreadProcessId(hwnd, pid)
        Return CInt(pid)
    End Function

    ''' <summary>
    ''' Vrai si la fenêtre est visible (non minimisée) et si la fenêtre située au centre de son rectangle est elle-même :
    ''' elle est donc « devant » sur son écran, même si le focus est ailleurs (autre moniteur).
    ''' </summary>
    Private Function IsOnTop(hwnd As IntPtr) As Boolean
        Try
            If Not IsWindowVisible(hwnd) OrElse Native.IsIconic(hwnd) Then Return False
            Dim r As RECT
            If Not GetWindowRect(hwnd, r) Then Return False
            If r.Right <= r.Left OrElse r.Bottom <= r.Top Then Return False
            Dim pt As New POINT With {.X = (r.Left + r.Right) \ 2, .Y = (r.Top + r.Bottom) \ 2}
            Dim atPoint = WindowFromPoint(pt)
            If atPoint = IntPtr.Zero Then Return False
            Return GetAncestor(atPoint, GA_ROOT) = hwnd
        Catch
            Return False
        End Try
    End Function

    ' ===================== Application des réglages =====================

    Private Sub Throttle(pid As Integer)
        If _throttled.ContainsKey(pid) OrElse _failedPids.Contains(pid) Then Return
        Try
            Using p = Process.GetProcessById(pid)
                Dim original = p.PriorityClass
                Dim target = If(_level >= 1, ProcessPriorityClass.Idle, ProcessPriorityClass.BelowNormal)
                p.PriorityClass = target
                _throttled(pid) = original
                _startTicks(pid) = p.StartTime.ToUniversalTime().Ticks
                SaveState()
                Dim eco = SetEcoQos(pid, True)
                Log.Info("BackgroundPriority: pid=" & pid.ToString() & " -> " & target.ToString() & " (avant : " & original.ToString() & "), mode économie : " & eco)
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
        _startTicks.Remove(pid)
        Try
            Using p = Process.GetProcessById(pid)
                p.PriorityClass = original
                Dim eco = SetEcoQos(pid, False)
                Log.Info("BackgroundPriority: pid=" & pid.ToString() & " restauré (" & original.ToString() & "), mode économie retiré : " & eco)
            End Using
        Catch ex As Exception
            ' Processus déjà fermé : rien à restaurer.
        End Try
        SaveState()
    End Sub

    ''' <summary> Active ou retire le mode économie. Retourne "ok" ou la raison de l'échec, journalisée par l'appelant. </summary>
    Private Function SetEcoQos(pid As Integer, enable As Boolean) As String
        Try
            Dim h = OpenProcess(PROCESS_SET_INFORMATION, False, CUInt(pid))
            If h = IntPtr.Zero Then Return "OpenProcess refusé (erreur Win32 " & Marshal.GetLastWin32Error().ToString() & ")"
            Try
                Dim state As New PROCESS_POWER_THROTTLING_STATE With {
                    .Version = PROCESS_POWER_THROTTLING_CURRENT_VERSION,
                    .ControlMask = If(enable, PROCESS_POWER_THROTTLING_EXECUTION_SPEED, 0UI),
                    .StateMask = If(enable, PROCESS_POWER_THROTTLING_EXECUTION_SPEED, 0UI)
                }
                If SetProcessInformation(h, ProcessPowerThrottling, state, CUInt(Marshal.SizeOf(GetType(PROCESS_POWER_THROTTLING_STATE)))) Then
                    Return "ok"
                End If
                Return "SetProcessInformation refusé (erreur Win32 " & Marshal.GetLastWin32Error().ToString() & ")"
            Finally
                CloseHandle(h)
            End Try
        Catch ex As Exception
            Return "exception : " & ex.Message
        End Try
    End Function

    ' ===================== État persistant (anti-blocage après plantage) =====================

    Private Sub SaveState()
        Try
            If _throttled.Count = 0 Then
                If File.Exists(StatePath) Then File.Delete(StatePath)
                Return
            End If
            Dim dir = Path.GetDirectoryName(StatePath)
            If Not String.IsNullOrEmpty(dir) Then Directory.CreateDirectory(dir)
            Dim lines = _throttled.Select(Function(kv) kv.Key.ToString() & "|" & _startTicks(kv.Key).ToString() & "|" & kv.Value.ToString())
            File.WriteAllLines(StatePath, lines)
        Catch
            ' L'état est un filet de sécurité : un échec d'écriture ne doit jamais gêner le jeu.
        End Try
    End Sub

End Module
