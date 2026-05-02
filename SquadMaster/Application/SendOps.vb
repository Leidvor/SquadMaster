' File: Application/SendOps.vb
Option Strict On
Option Explicit On
Option Infer On

Imports System.Globalization
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms

''' <summary>
''' Opérations d'envoi (temporisations dépendantes d'un profil de vitesse + SendKeys).
''' </summary>
Public Module SendOps

    Private ReadOnly _rnd As New Random()

    ''' <summary>
    ''' Attend en appliquant le facteur du profil + un petit "jitter" (±15ms par défaut) pour éviter des timings trop robotisés.
    ''' </summary>
    Public Sub Delay(baseMs As Integer, speedLabel As String, Optional jitterMs As Integer = 15)
        Dim ms = AppState.ApplySpeed(baseMs, speedLabel)
        If jitterMs > 0 Then
            Dim delta = _rnd.Next(-jitterMs, jitterMs + 1)
            ms = Math.Max(0, ms + delta)
        End If
        If ms > 0 Then Thread.Sleep(ms)
    End Sub

    ''' <summary>Même logique que <see cref="Delay"/> mais sans bloquer la pompe UI (WPF/WinForms) — indispensable avant SendKeys après SetForegroundWindow.</summary>
    Public Async Function DelayAsync(baseMs As Integer, speedLabel As String, Optional jitterMs As Integer = 15) As Task
        Dim ms = AppState.ApplySpeed(baseMs, speedLabel)
        If jitterMs > 0 Then
            Dim delta = _rnd.Next(-jitterMs, jitterMs + 1)
            ms = Math.Max(0, ms + delta)
        End If
        If ms > 0 Then
            Await Task.Delay(ms)
        End If
    End Function

    ''' <summary>Envoie une séquence SendKeys à la fenêtre active.</summary>
    Public Sub SendToActive(sendable As String)
        If String.IsNullOrWhiteSpace(sendable) Then Return
        Try
            SendKeys.SendWait(sendable)
        Catch ex As Exception
            Log.[Error]($"SendKeys.SendWait failed for '{sendable}'", ex)
        End Try
    End Sub

    Private Function TruncateForLog(s As String, maxLen As Integer) As String
        If String.IsNullOrEmpty(s) Then Return ""
        If s.Length <= maxLen Then Return s
        Return s.Substring(0, maxLen - 3) & "..."
    End Function

    Private Function FormatForegroundDesc(h As IntPtr) As String
        If h = IntPtr.Zero Then Return "hwnd=0 (aucune fenêtre)"
        Dim sb As New StringBuilder(512)
        Dim n = Native.GetWindowText(h, sb, sb.Capacity)
        Dim title = If(n <= 0, "", sb.ToString(0, n)).Replace(""""c, "'"c)
        Return "fg=0x" & h.ToInt64().ToString("X", CultureInfo.InvariantCulture) & " """ & TruncateForLog(title, 100) & """"
    End Function

    Private Sub TryRestoreClipboardData(backup As IDataObject)
        Try
            If backup IsNot Nothing Then
                Clipboard.SetDataObject(backup, copy:=True)
            Else
                Clipboard.Clear()
            End If
        Catch ex As Exception
            Log.Warn("PasteTextToForeground: restauration clipboard — " & ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' Met du texte dans le presse-papiers puis envoie Ctrl+V (plus rapide qu’une frappe SendKeys caractère par caractère sous Unity).
    ''' Restaure le contenu précédent du presse-papiers ; en cas d’échec, retombe sur <see cref="SendToActive"/>.
    ''' </summary>
    ''' <param name="expectedForegroundHwnd">Si non nul, un avertissement est journalisé lorsque la fenêtre active ne correspond pas (collage au mauvais endroit).</param>
    ''' <param name="speedLabel">Profil vitesse invites (libellé UI ×N) : <see cref="AppState.ApplySpeed"/> sur les pauses internes ; vide = défaut.</param>
    Public Sub PasteTextToForeground(text As String, Optional expectedForegroundHwnd As IntPtr = Nothing, Optional speedLabel As String = Nothing)
        If String.IsNullOrEmpty(text) Then
            Log.Warn("PasteTextToForeground: texte vide, abandon")
            Return
        End If

        Dim speedResolved = AppState.NormalizeStoredSpeedLabel(If(String.IsNullOrWhiteSpace(speedLabel), AppState.DefaultSpeedProfileLabel, speedLabel))

        Dim fgBefore = Native.GetForegroundWindow()
        If expectedForegroundHwnd <> IntPtr.Zero AndAlso fgBefore <> expectedForegroundHwnd Then
            Log.Warn("PasteTextToForeground: fenêtre active ≠ HWND attendu (client du chef). " & FormatForegroundDesc(fgBefore) &
                     " | attendu=0x" & expectedForegroundHwnd.ToInt64().ToString("X", CultureInfo.InvariantCulture))
        End If

        Dim backup As IDataObject = Nothing
        Try
            backup = Clipboard.GetDataObject()
        Catch ex As Exception
            Log.Warn("PasteTextToForeground: sauvegarde clipboard impossible — " & ex.Message)
        End Try

        ' Unity / le client peut vider ou retarder le presse-papiers juste après Entrée : relecture immédiate donne len=0
        ' alors que ^v part « OK » sur un buffer vide. On retente SetText + courte pause jusqu’à cohérence.
        Const maxSetAttempts As Integer = 10
        Const settleFirstMs As Integer = 22
        Const settleRetryMs As Integer = 36
        Dim clipboardReady As Boolean = False
        For attempt = 1 To maxSetAttempts
            Try
                Clipboard.SetText(text, TextDataFormat.UnicodeText)
            Catch ex As Exception
                Log.[Error]("PasteTextToForeground: Clipboard.SetText a échoué — fallback SendKeys", ex)
                TryRestoreClipboardData(backup)
                SendToActive(text)
                Return
            End Try
            Delay(If(attempt = 1, settleFirstMs, settleRetryMs), speedResolved)
            Try
                Dim verify = Clipboard.GetText(TextDataFormat.UnicodeText)
                If String.Equals(verify, text, StringComparison.Ordinal) Then
                    clipboardReady = True
                    If attempt > 1 Then
                        Log.Warn("PasteTextToForeground: presse-papiers OK seulement après " & attempt.ToString() & " tentative(s)")
                    End If
                    Exit For
                End If
            Catch ex As Exception
                Log.Warn("PasteTextToForeground: relecture clipboard tentative " & attempt.ToString() & " — " & ex.Message)
            End Try
        Next

        If Not clipboardReady Then
            Log.Warn("PasteTextToForeground: presse-papiers instable après " & maxSetAttempts.ToString() & " tentatives — frappe SendKeys (sans Ctrl+V)")
            TryRestoreClipboardData(backup)
            SendToActive(text)
            Return
        End If

        Dim pasteOk As Boolean = False
        Dim fgAtPaste = Native.GetForegroundWindow()
        If fgAtPaste <> fgBefore Then
            Log.Warn("PasteTextToForeground: fenêtre active a changé entre préparation et Ctrl+V (" & FormatForegroundDesc(fgBefore) & " -> " & FormatForegroundDesc(fgAtPaste) & ")")
        End If
        Try
            SendKeys.SendWait("^v")
            pasteOk = True
        Catch ex As Exception
            Log.[Error]("PasteTextToForeground: SendKeys ^v a échoué — fallback SendKeys", ex)
        End Try
        ' Unity traite souvent WM_PASTE de façon asynchrone : restaurer le presse-papiers tout de suite écrase
        ' le buffer avant que le client ne lise le collage (invites « ratées » malgré logs OK).
        If pasteOk Then
            ' Compromis perf / fiabilité Unity : trop court = collage écrasé par la restauration du presse-papiers.
            Const consumeDelayBaseMs As Integer = 140
            Const consumeDelayPerCharMs As Integer = 15
            Const consumeDelayCapMs As Integer = 680
            Dim consumeDelayBase = Math.Min(consumeDelayCapMs, consumeDelayBaseMs + text.Length * consumeDelayPerCharMs)
            Delay(consumeDelayBase, speedResolved)
        End If
        TryRestoreClipboardData(backup)
        If Not pasteOk Then
            Log.Warn("PasteTextToForeground: fallback frappe SendKeys (len=" & text.Length.ToString(CultureInfo.InvariantCulture) & ")")
            SendToActive(text)
        End If
    End Sub

    ''' <summary>
    ''' Touche « ouvrir le chat » vers le client Dofus : <see cref="System.Windows.Forms.SendKeys"/> est souvent ignoré par Unity.
    ''' On envoie d’abord <see cref="Native.PostMessageW"/> (WM_KEYDOWN/UP) sur le HWND du chef, puis <see cref="Native.keybd_event"/> si besoin.
    ''' </summary>
    Public Sub SendChatOpenToGame(gameHwnd As IntPtr, sendable As String)
        If String.IsNullOrWhiteSpace(sendable) Then Return
        Dim s = sendable.Trim()
        Dim vk As Byte
        If Not TryResolveSimpleVk(s, vk) Then
            Log.Warn("SendChatOpenToGame: fallback SendKeys (séquence non triviale) sendable=""" & s & """")
            SendToActive(s)
            Return
        End If

        If gameHwnd <> IntPtr.Zero AndAlso Native.GetForegroundWindow() = gameHwnd Then
            KeybdTapVk(vk)
            Return
        End If

        If gameHwnd <> IntPtr.Zero AndAlso PostMessageKeyTap(gameHwnd, vk) Then
            Return
        End If

        KeybdTapVk(vk)
    End Sub

    Private Sub KeybdTapVk(vk As Byte)
        Dim scan = CByte(Native.MapVirtualKey(CUInt(vk), 0UI) And &HFFUI)
        Native.keybd_event(vk, scan, 0UI, UIntPtr.Zero)
        Native.keybd_event(vk, scan, Native.KEYEVENTF_KEYUP, UIntPtr.Zero)
    End Sub

    Private Function PostMessageKeyTap(hWnd As IntPtr, vk As Byte) As Boolean
        Dim scan = CInt(Native.MapVirtualKey(CUInt(vk), 0UI) And &HFF)
        Dim lpDown As Long = (CLng(scan) << 16) Or 1L
        Dim lpUp As Long = (CLng(scan) << 16) Or &HC0000001L
        If Not Native.PostMessageW(hWnd, Native.WM_KEYDOWN, New IntPtr(vk), New IntPtr(lpDown)) Then Return False
        If Not Native.PostMessageW(hWnd, Native.WM_KEYUP, New IntPtr(vk), New IntPtr(lpUp)) Then Return False
        Return True
    End Function

    ''' <summary> Touches simples (Backspace, F1–F24, une lettre/chiffre) : sinon False pour garder SendKeys. </summary>
    Private Function TryResolveSimpleVk(sendable As String, ByRef vkOut As Byte) As Boolean
        vkOut = 0
        If String.IsNullOrWhiteSpace(sendable) Then Return False
        Dim u = sendable.Trim().ToUpperInvariant()
        Select Case u
            Case "{BACKSPACE}", "{BS}"
                vkOut = &H8
                Return True
            Case "{ENTER}", "{RETURN}"
                vkOut = &HD
                Return True
            Case "{ESC}", "{ESCAPE}"
                vkOut = &H1B
                Return True
            Case "{TAB}"
                vkOut = &H9
                Return True
            Case "{SPACE}"
                vkOut = &H20
                Return True
            Case "{DEL}", "{DELETE}"
                vkOut = &H2E
                Return True
            Case "{INS}", "{INSERT}"
                vkOut = &H2D
                Return True
            Case "{HOME}"
                vkOut = &H24
                Return True
            Case "{END}"
                vkOut = &H23
                Return True
            Case "{PGUP}"
                vkOut = &H21
                Return True
            Case "{PGDN}", "{NEXT}"
                vkOut = &H22
                Return True
            Case "{LEFT}"
                vkOut = &H25
                Return True
            Case "{RIGHT}"
                vkOut = &H27
                Return True
            Case "{UP}"
                vkOut = &H26
                Return True
            Case "{DOWN}"
                vkOut = &H28
                Return True
        End Select

        Dim m = Regex.Match(u, "^\{F(\d{1,2})\}$", RegexOptions.IgnoreCase)
        If m.Success Then
            Dim n = Integer.Parse(m.Groups(1).Value, CultureInfo.InvariantCulture)
            If n >= 1 AndAlso n <= 24 Then
                vkOut = CByte(&H6F + n)
                Return True
            End If
        End If

        If sendable.Trim().Length = 1 Then
            Dim c = sendable.Trim()(0)
            If Char.IsLetter(c) Then
                vkOut = CByte(AscW(Char.ToUpperInvariant(c)))
                Return True
            End If
            If Char.IsDigit(c) Then
                vkOut = CByte(AscW(c))
                Return True
            End If
        End If

        Return False
    End Function

End Module
