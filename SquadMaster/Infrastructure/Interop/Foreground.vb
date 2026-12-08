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

        ' Pas de ShowWindow si la fenêtre n'est pas minimisée : un client Unity en plein écran
        ' interprète un SW_SHOW/SW_RESTORE comme un changement de taille et repasse en mode fenêtré.
        ' Minimisée : activation façon Alt+Tab (SwitchToThisWindow) pour que le client ré-applique son plein écran ;
        ' ShowWindow(SW_RESTORE) reste un filet de sécurité si la fenêtre est toujours réduite.
        Dim wasIconic = Native.IsIconic(targetHandle)
        If wasIconic Then
            Native.SwitchToThisWindow(targetHandle, True)
            Dim waited = 0
            While Native.IsIconic(targetHandle) AndAlso waited < 200
                System.Threading.Thread.Sleep(10)
                waited += 10
            End While
            If Native.IsIconic(targetHandle) Then Native.ShowWindow(targetHandle, Native.SW_RESTORE)
        End If
        Log.Info("ShowAndActivate hwnd=0x" & targetHandle.ToInt64().ToString("X") & " wasIconic=" & wasIconic.ToString())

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
