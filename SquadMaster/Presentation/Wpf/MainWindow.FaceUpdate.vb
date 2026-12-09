' File: Presentation/Wpf/MainWindow.FaceUpdate.vb — mise à jour des portraits de personnages (option, désactivée par défaut).
Option Strict On
Option Explicit On
Option Infer On

Imports System.Globalization
Imports System.Windows

Partial Public Class MainWindow

    Private _faceUpdateRunning As Boolean

    ''' <summary> Au démarrage : met à jour les portraits si l'option est active et si aucune vérification n'a eu lieu aujourd'hui. </summary>
    Private Sub StartFaceUpdateIfDue()
        FaceUpdater.SetSourceRoot(Ini.Read("GLOBAL", "faces_source_root", ""))
        If Not _s.AutoUpdateFaces Then Return
        Dim today = DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
        If String.Equals(Ini.Read("GLOBAL", "faces_last_check", ""), today, StringComparison.Ordinal) Then Return
        RunFaceUpdate(manual:=False)
    End Sub

    Private Sub BtnUpdateFacesNow_Click(sender As Object, e As RoutedEventArgs)
        RunFaceUpdate(manual:=True)
    End Sub

    Private Async Sub RunFaceUpdate(manual As Boolean)
        If _faceUpdateRunning Then Return
        _faceUpdateRunning = True
        Try
            If manual Then SetStatus("Mise à jour des portraits…", StatusKind.Info)
            Log.Info("FaceUpdater: démarrage (manuel=" & manual.ToString() & ", source=" & FaceUpdater.SourceRoot & ")")
            Dim res = Await FaceUpdater.UpdateAsync()
            Log.Info("FaceUpdater: manquants=" & res.Missing.ToString(CultureInfo.InvariantCulture) &
                     " téléchargés=" & res.Downloaded.ToString(CultureInfo.InvariantCulture) &
                     " échecs=" & res.Failed.ToString(CultureInfo.InvariantCulture) &
                     If(String.IsNullOrEmpty(res.ErrorMessage), "", " erreur=" & res.ErrorMessage))

            ' La date n'est enregistrée que si la source a répondu : en cas d'échec réseau, on réessaiera au prochain lancement.
            If String.IsNullOrEmpty(res.ErrorMessage) Then
                Ini.Write("GLOBAL", "faces_last_check", DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))
            End If

            If res.Downloaded > 0 Then
                ' Force le rechargement de la liste au prochain affichage du sélecteur.
                _faceIconsAll.Clear()
                SetStatus(res.Downloaded.ToString(CultureInfo.InvariantCulture) & " nouveau(x) portrait(s) téléchargé(s).", StatusKind.Success)
            ElseIf manual Then
                If Not String.IsNullOrEmpty(res.ErrorMessage) Then
                    SetStatus("Mise à jour des portraits impossible : " & res.ErrorMessage, StatusKind.Warning)
                Else
                    SetStatus("Les portraits sont à jour.", StatusKind.Success)
                End If
            End If
        Catch ex As Exception
            Log.Warn("FaceUpdater: " & ex.Message)
            If manual Then SetStatus("Mise à jour des portraits impossible : " & ex.Message, StatusKind.Warning)
        Finally
            _faceUpdateRunning = False
        End Try
    End Sub

End Class
