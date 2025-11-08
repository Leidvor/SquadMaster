' File: App/Program.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Threading
Imports System.Windows.Forms

''' <summary>
''' Point d'entrée WinForms + gestion globale des exceptions (UI et non UI).
''' </summary>
Friend Module Program

    <STAThread>
    Sub Main()
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)

        ' Exceptions du thread UI
        AddHandler Application.ThreadException,
            Sub(sender As Object, e As ThreadExceptionEventArgs)
                Log.[Error]("Unhandled UI exception", e.Exception)
                ShowFatal(e.Exception)
            End Sub

        ' Exceptions non gérées (threads .NET, etc.)
        AddHandler AppDomain.CurrentDomain.UnhandledException,
            Sub(sender As Object, e As UnhandledExceptionEventArgs)
                Dim ex = TryCast(e.ExceptionObject, Exception)
                Log.[Error]("Unhandled non-UI exception", ex)
                ShowFatal(ex)
            End Sub

        Try
            Log.Info("=== SquadMaster starting ===")
            Application.Run(New SquadMasterForm())
        Catch ex As Exception
            Log.[Error]("Fatal exception during startup", ex)
            ShowFatal(ex)
        Finally
            Log.Info("=== SquadMaster exiting ===")
        End Try
    End Sub

    Private Sub ShowFatal(ex As Exception)
        Dim msg = "Une erreur inattendue est survenue." & Environment.NewLine &
                  "Un journal a été créé pour faciliter le diagnostic." & Environment.NewLine &
                  "Menu : Aide → Ouvrir le dossier des logs." & Environment.NewLine & Environment.NewLine &
                  "Détails : " & If(ex?.Message, "(aucun)")
        Try
            MessageBox.Show(msg, "SquadMaster — Erreur", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch
            ' no-op
        End Try
    End Sub

End Module
