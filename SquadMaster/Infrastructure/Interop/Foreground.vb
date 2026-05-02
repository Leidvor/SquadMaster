' File: Infrastructure/Interop/Foreground.vb
Option Strict On
Option Explicit On
Option Infer On

''' <summary>
''' Utilitaires pour mettre une fenêtre au premier plan de manière fiable
''' (déminimise, attache les threads d’input si nécessaire, active).
''' </summary>
Friend Module Foreground

    ''' <summary>
    ''' Met la fenêtre au premier plan (restaure si minimisée) avec une séquence robuste.
    ''' Retourne True si l'activation a réussi.
    ''' </summary>
    Public Function ShowAndActivate(targetHandle As IntPtr) As Boolean
        If targetHandle = IntPtr.Zero Then Return False

        If Native.IsIconic(targetHandle) Then
            Native.ShowWindow(targetHandle, Native.SW_RESTORE)
        Else
            Native.ShowWindow(targetHandle, Native.SW_SHOW)
        End If

        Dim dummyPid As UInteger = 0UI
        Dim targetThread As UInteger = Native.GetWindowThreadProcessId(targetHandle, dummyPid)
        Dim currentThread As UInteger = Native.GetCurrentThreadId()

        Dim attached As Boolean = False
        Try
            If targetThread <> 0UI AndAlso targetThread <> currentThread Then
                attached = Native.AttachThreadInput(currentThread, targetThread, True)
            End If

            Dim ok = Native.SetForegroundWindow(targetHandle)
            Return ok
        Finally
            If attached Then
                Native.AttachThreadInput(currentThread, targetThread, False)
            End If
        End Try
    End Function

End Module
