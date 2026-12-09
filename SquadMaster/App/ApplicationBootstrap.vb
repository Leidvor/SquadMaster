' File: App/ApplicationBootstrap.vb — démarrage WPF, instance unique, exceptions fatales.
Option Strict On
Option Explicit On
Option Infer On

Imports System
Imports System.Threading
Imports System.Windows
Imports System.Windows.Threading
Imports WF = System.Windows.Forms

Friend Module ApplicationBootstrap
    Private Const SingleInstanceMutexName As String = "Local\SquadMaster.SingleInstance"
    Private Const ActivateEventName As String = "Local\SquadMaster.ActivateExisting"
    Private _singleInstanceMutex As Mutex
    Private _activateEvent As EventWaitHandle
    Private _activateRegistration As RegisteredWaitHandle

    Friend Sub RunWpfApplication()
        WF.Application.EnableVisualStyles()
        WF.Application.SetCompatibleTextRenderingDefault(False)

        Dim createdNew As Boolean
        _singleInstanceMutex = New Mutex(initiallyOwned:=True, name:=SingleInstanceMutexName, createdNew:=createdNew)
        If Not createdNew Then
            Log.Warn("Secondary instance detected — signaling existing instance")
            SignalExistingInstance()
            Return
        End If

        AddHandler AppDomain.CurrentDomain.UnhandledException,
            Sub(sender As Object, e As UnhandledExceptionEventArgs)
                Dim ex = TryCast(e.ExceptionObject, Exception)
                Log.[Error]("Unhandled non-UI exception", ex)
                ShowFatal(ex)
            End Sub

        Try
            Log.Info("=== SquadMaster starting ===")
            Dim app As New Application()
            Dim mainWindow As New MainWindow()

            _activateEvent = New EventWaitHandle(initialState:=False, mode:=EventResetMode.AutoReset, name:=ActivateEventName)
            _activateRegistration = ThreadPool.RegisterWaitForSingleObject(
                _activateEvent,
                Sub(state As Object, timedOut As Boolean)
                    Log.Info("External activation signal received")
                    app.Dispatcher.BeginInvoke(Sub() mainWindow.RestoreFromExternalActivation())
                End Sub,
                Nothing,
                Timeout.Infinite,
                executeOnlyOnce:=False)

            AddHandler app.DispatcherUnhandledException,
                Sub(sender As Object, e As DispatcherUnhandledExceptionEventArgs)
                    Log.[Error]("Unhandled UI exception", e.Exception)
                    ShowFatal(e.Exception)
                    e.Handled = True
                End Sub
            app.Run(mainWindow)
        Catch ex As Exception
            Log.[Error]("Fatal exception during startup", ex)
            ShowFatal(ex)
        Finally
            If _activateRegistration IsNot Nothing Then _activateRegistration.Unregister(Nothing)
            If _activateEvent IsNot Nothing Then _activateEvent.Dispose()
            If _singleInstanceMutex IsNot Nothing Then
                _singleInstanceMutex.ReleaseMutex()
                _singleInstanceMutex.Dispose()
            End If
            BackgroundPriority.RestoreAll()
            Log.Info("=== SquadMaster exiting ===")
        End Try
    End Sub

    Private Sub SignalExistingInstance()
        Try
            Using activate = EventWaitHandle.OpenExisting(ActivateEventName)
                activate.Set()
            End Using
            Log.Info("Activation signal sent to existing instance")
        Catch
            Log.Warn("Unable to signal existing instance (probably starting/stopping)")
        End Try
    End Sub

    Private Sub ShowFatal(ex As Exception)
        Dim msg = "Une erreur inattendue est survenue." & Environment.NewLine &
                  "Un journal a été créé pour faciliter le diagnostic." & Environment.NewLine &
                  "Menu : Aide → Ouvrir le dossier des logs." & Environment.NewLine & Environment.NewLine &
                  "Détails : " & If(ex?.Message, "(aucun)")
        Try
            WF.MessageBox.Show(msg, "SquadMaster — Erreur", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Error)
        Catch
        End Try
    End Sub
End Module
