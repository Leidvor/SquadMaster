' File: Infrastructure/Interop/ProcessMemory.vb — mémoire réellement en RAM d'un processus (lecture seule).
Option Strict On
Option Explicit On
Option Infer On

Imports System.Diagnostics
Imports System.Runtime.InteropServices

''' <summary>
''' Jeu de travail privé d'un processus : la valeur de la colonne « Mémoire (jeu de travail privé) »
''' du Gestionnaire des tâches (ce qui occupe réellement la RAM, hors pages partagées).
''' </summary>
Friend Module ProcessMemory

    <StructLayout(LayoutKind.Sequential)>
    Private Structure PROCESS_MEMORY_COUNTERS_EX2
        Public cb As UInteger
        Public PageFaultCount As UInteger
        Public PeakWorkingSetSize As UIntPtr
        Public WorkingSetSize As UIntPtr
        Public QuotaPeakPagedPoolUsage As UIntPtr
        Public QuotaPagedPoolUsage As UIntPtr
        Public QuotaPeakNonPagedPoolUsage As UIntPtr
        Public QuotaNonPagedPoolUsage As UIntPtr
        Public PagefileUsage As UIntPtr
        Public PeakPagefileUsage As UIntPtr
        Public PrivateUsage As UIntPtr
        Public PrivateWorkingSetSize As UIntPtr
        Public SharedCommitUsage As ULong
    End Structure

    <DllImport("kernel32.dll", SetLastError:=True)>
    Private Function OpenProcess(access As UInteger, inherit As Boolean, pid As UInteger) As IntPtr
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)>
    Private Function CloseHandle(h As IntPtr) As Boolean
    End Function

    <DllImport("kernel32.dll", EntryPoint:="K32GetProcessMemoryInfo", SetLastError:=True)>
    Private Function GetProcessMemoryInfo(h As IntPtr, ByRef counters As PROCESS_MEMORY_COUNTERS_EX2, cb As UInteger) As Boolean
    End Function

    Private Const PROCESS_VM_READ As UInteger = &H10UI
    Private Const PROCESS_QUERY_LIMITED_INFORMATION As UInteger = &H1000UI

    ''' <summary>Octets en RAM propres au processus ; 0 si illisible.</summary>
    Public Function GetPrivateWorkingSet(pid As UInteger) As Long
        If pid = 0UI Then Return 0
        Dim h = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION Or PROCESS_VM_READ, False, pid)
        If h <> IntPtr.Zero Then
            Try
                Dim c As New PROCESS_MEMORY_COUNTERS_EX2()
                c.cb = CUInt(Marshal.SizeOf(GetType(PROCESS_MEMORY_COUNTERS_EX2)))
                If GetProcessMemoryInfo(h, c, c.cb) Then
                    Dim v = CLng(c.PrivateWorkingSetSize.ToUInt64())
                    If v > 0 Then Return v
                End If
            Catch ex As Exception
                Log.Warn("ProcessMemory: " & ex.Message)
            Finally
                CloseHandle(h)
            End Try
        End If
        ' Repli (anciens Windows / droits insuffisants) : jeu de travail total, partagé compris.
        Try
            Using p = Process.GetProcessById(CInt(pid))
                Return p.WorkingSet64
            End Using
        Catch
            Return 0
        End Try
    End Function

End Module
