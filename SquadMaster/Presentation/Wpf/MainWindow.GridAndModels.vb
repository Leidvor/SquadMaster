' File: Presentation/Wpf/MainWindow.GridAndModels.vb — grille comptes, arbre visuel, modèles de ligne.
Option Strict On
Option Explicit On
Option Infer On

Imports System.ComponentModel
Imports System.IO
Imports System.Runtime.CompilerServices
Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Input
Imports System.Windows.Controls.Primitives
Imports System.Windows.Media
Imports System.Windows.Media.Media3D
Imports System.Windows.Threading

Partial Public Class MainWindow

    Private Sub GridAccounts_CellEditEnding(sender As Object, e As DataGridCellEditEndingEventArgs)
        Dim item = TryCast(e.Row.Item, AccountItem)
        If item Is Nothing Then Return
        If item.IsPlaceholderWindow Then
            e.Cancel = True
            Return
        End If
        Dim headerText = TryCast(e.Column?.Header, String)
        If String.Equals(headerText, "Initiative", StringComparison.OrdinalIgnoreCase) Then
            Dim tb = TryCast(e.EditingElement, TextBox)
            Dim v As Integer
            If tb IsNot Nothing AndAlso Integer.TryParse(tb.Text.Trim(), v) Then
                item.Ref.Initiative = v
                item.Initiative = v
                SaveAccount(item.Ref)
                SortAccounts()
                RebuildRows()
            End If
        End If
    End Sub

    Private Sub GridAccounts_PreparingCellForEdit(sender As Object, e As DataGridPreparingCellForEditEventArgs)
        Dim headerText = TryCast(e.Column?.Header, String)
        If Not String.Equals(headerText, "Initiative", StringComparison.OrdinalIgnoreCase) Then Return

        Dim tb = TryCast(e.EditingElement, TextBox)
        If tb Is Nothing Then Return

        tb.Focus()
        tb.SelectAll()
    End Sub

    Private Sub GridAccounts_PreviewMouseLeftButtonDown(sender As Object, e As MouseButtonEventArgs)
        Dim depObj = TryCast(e.OriginalSource, DependencyObject)
        If depObj Is Nothing Then Return

        Dim cell = FindVisualParent(Of DataGridCell)(depObj)
        If cell Is Nothing Then Return
        If cell.Column Is Nothing Then Return

        Dim headerText = TryCast(cell.Column?.Header, String)

        If cell.Column IsNot Nothing AndAlso cell.Column.DisplayIndex = 2 Then
            Dim item = TryCast(cell.DataContext, AccountItem)
            If item IsNot Nothing AndAlso Not item.IsPlaceholderWindow Then
                OpenFacePicker(item)
                e.Handled = True
                Return
            End If
        End If

        If String.Equals(headerText, "Raccourci", StringComparison.OrdinalIgnoreCase) Then Return
        If String.Equals(headerText, "Répartition", StringComparison.OrdinalIgnoreCase) Then Return
        If String.Equals(headerText, "Chef de groupe", StringComparison.OrdinalIgnoreCase) Then Return
        If String.Equals(headerText, "Sélection", StringComparison.OrdinalIgnoreCase) Then Return

    End Sub

    Private Sub GridAccounts_PreviewTextInput(sender As Object, e As TextCompositionEventArgs)
        If e Is Nothing OrElse String.IsNullOrEmpty(e.Text) Then Return
        If Not Char.IsDigit(e.Text(0)) Then Return

        Dim current = GridAccounts.CurrentCell
        If Not current.IsValid Then Return

        Dim rowItem = TryCast(GridAccounts.CurrentItem, AccountItem)
        If rowItem IsNot Nothing AndAlso rowItem.IsPlaceholderWindow Then Return

        Dim headerText = TryCast(current.Column?.Header, String)
        If Not String.Equals(headerText, "Initiative", StringComparison.OrdinalIgnoreCase) Then Return

        Dim alreadyEditingTb = TryCast(Keyboard.FocusedElement, TextBox)
        If alreadyEditingTb IsNot Nothing Then Return

        GridAccounts.BeginEdit()

        Dispatcher.BeginInvoke(Sub()
                                   Dim tb = TryCast(Keyboard.FocusedElement, TextBox)
                                   If tb Is Nothing Then Return
                                   tb.Text = e.Text
                                   tb.CaretIndex = tb.Text.Length
                                   tb.SelectionLength = 0
                               End Sub, DispatcherPriority.Input)

        e.Handled = True
    End Sub

    Private Sub InitiativeTextBox_GotKeyboardFocus(sender As Object, e As KeyboardFocusChangedEventArgs)
        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing Then Return

        tb.Tag = tb.Text
        tb.Clear()
    End Sub

    Private Sub InitiativeTextBox_LostKeyboardFocus(sender As Object, e As KeyboardFocusChangedEventArgs)
        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing Then Return
        TryCommitInitiativeFromTextBox(tb, persistIni:=True, doReorder:=True)
    End Sub

    Private Sub Window_PreviewMouseDown(sender As Object, e As MouseButtonEventArgs)
        If GridAccounts Is Nothing Then Return

        If FacePickerPage IsNot Nothing AndAlso FacePickerPage.Visibility = Visibility.Visible Then
            Return
        End If

        Dim depObj = TryCast(e.OriginalSource, DependencyObject)
        If depObj Is Nothing Then Return

        If _hotkeyCaptureActive AndAlso _hotkeyCaptureListening Then
            If Not IsWithinNamedElement(depObj, "HotkeyCaptureField") Then
                _hotkeyCaptureListening = False
                UpdateHotkeyCaptureListeningVisual()
                UpdateHotkeyCaptureDisplay()
            End If
        End If

        GridAccounts.CommitEdit(DataGridEditingUnit.Cell, True)
        GridAccounts.CommitEdit(DataGridEditingUnit.Row, True)

        If IsClickOnInteractiveElement(depObj) Then
            Return
        End If

        Dim ownerGrid = FindVisualParent(Of DataGrid)(depObj)
        If ownerGrid Is GridAccounts Then
            DefocusGridAccounts()
            Return
        End If

        DefocusGridAccounts()
    End Sub

    Private Sub DefocusGridAccounts()
        GridAccounts.CommitEdit(DataGridEditingUnit.Cell, True)
        GridAccounts.CommitEdit(DataGridEditingUnit.Row, True)
        GridAccounts.UnselectAllCells()
        GridAccounts.SelectedItem = Nothing
        Keyboard.ClearFocus()
    End Sub

    Private Shared Function IsClickOnInteractiveElement(depObj As DependencyObject) As Boolean
        If FindVisualParent(Of Button)(depObj) IsNot Nothing Then Return True
        If FindVisualParent(Of CheckBox)(depObj) IsNot Nothing Then Return True
        If FindVisualParent(Of ToggleButton)(depObj) IsNot Nothing Then Return True
        If FindVisualParent(Of TextBox)(depObj) IsNot Nothing Then Return True
        If FindVisualParent(Of ComboBox)(depObj) IsNot Nothing Then Return True
        If FindVisualParent(Of ComboBoxItem)(depObj) IsNot Nothing Then Return True
        Dim pop = FindVisualParent(Of Popup)(depObj)
        If pop IsNot Nothing AndAlso TryCast(pop.PlacementTarget, ComboBox) IsNot Nothing Then Return True
        Return False
    End Function

    Private Shared Function FindVisualParent(Of T As DependencyObject)(child As DependencyObject) As T
        Dim current = child
        While current IsNot Nothing
            If TypeOf current Is T Then
                Return CType(current, T)
            End If
            current = GetParentObject(current)
        End While
        Return Nothing
    End Function

    Private Shared Function FindVisualChild(Of T As DependencyObject)(root As DependencyObject) As T
        If root Is Nothing Then Return Nothing
        Dim count = VisualTreeHelper.GetChildrenCount(root)
        For i = 0 To count - 1
            Dim child = VisualTreeHelper.GetChild(root, i)
            If TypeOf child Is T Then Return CType(child, T)
            Dim nested = FindVisualChild(Of T)(child)
            If nested IsNot Nothing Then Return nested
        Next
        Return Nothing
    End Function

    Private Shared Function IsWithinNamedElement(child As DependencyObject, elementName As String) As Boolean
        Dim current = child
        While current IsNot Nothing
            Dim fe = TryCast(current, FrameworkElement)
            If fe IsNot Nothing AndAlso String.Equals(fe.Name, elementName, StringComparison.Ordinal) Then
                Return True
            End If
            current = GetParentObject(current)
        End While
        Return False
    End Function

    Private Shared Function GetParentObject(current As DependencyObject) As DependencyObject
        If current Is Nothing Then Return Nothing
        Dim v = TryCast(current, Visual)
        If v IsNot Nothing Then
            Return VisualTreeHelper.GetParent(v)
        End If
        Dim v3 = TryCast(current, Visual3D)
        If v3 IsNot Nothing Then
            Return VisualTreeHelper.GetParent(v3)
        End If
        Return LogicalTreeHelper.GetParent(current)
    End Function

    Public NotInheritable Class AccountItem
        Implements INotifyPropertyChanged

        Public ReadOnly Property Ref As Account
        Private ReadOnly _defaultHotkey As String

        Public Sub New(a As Account, defaultHotkey As String)
            Ref = a
            _defaultHotkey = defaultHotkey
            _mainColor = If(a.IsMain, Brushes.Gold, Brushes.Gray)
        End Sub

        Public Property Name As String
            Get
                Return Ref.Name
            End Get
            Set(value As String)
            End Set
        End Property

        Public Property FaceIcon As String
            Get
                If String.IsNullOrWhiteSpace(Ref.FaceIcon) Then Return DefaultFaceIcon
                Return Ref.FaceIcon
            End Get
            Set(value As String)
                Dim normalized = If(String.IsNullOrWhiteSpace(value), DefaultFaceIcon, value.Trim())
                If Not String.Equals(Ref.FaceIcon, normalized, StringComparison.OrdinalIgnoreCase) Then
                    Ref.FaceIcon = normalized
                    OnChanged()
                End If
            End Set
        End Property

        Public ReadOnly Property FaceIconFullPath As String
            Get
                ' Nothing si aucun portrait n'est installé localement : l'image reste vide.
                Dim candidate = FaceAssets.ResolveFacePath(FaceIcon)
                If candidate IsNot Nothing Then Return candidate
                Return FaceAssets.ResolveFacePath(DefaultFaceIcon)
            End Get
        End Property

        Public Property Initiative As Integer
            Get
                Return Ref.Initiative
            End Get
            Set(value As Integer)
                If Ref.Initiative <> value Then
                    Ref.Initiative = value
                    OnChanged()
                End If
            End Set
        End Property

        Public Property HotkeyDisplay As String
            Get
                Return If(String.IsNullOrWhiteSpace(EffectiveHotkey), "(définir)", HotkeyText.Pretty(EffectiveHotkey))
            End Get
            Set(value As String)
                OnChanged()
            End Set
        End Property

        Public ReadOnly Property EffectiveHotkey As String
            Get
                If Not String.IsNullOrWhiteSpace(Ref.Hotkey) Then Return Ref.Hotkey
                Return _defaultHotkey
            End Get
        End Property

        Public ReadOnly Property IsHotkeyDefault As Boolean
            Get
                Return String.IsNullOrWhiteSpace(Ref.Hotkey) AndAlso Not String.IsNullOrWhiteSpace(_defaultHotkey)
            End Get
        End Property

        Private _isHotkeyConflict As Boolean
        Public Property IsHotkeyConflict As Boolean
            Get
                Return _isHotkeyConflict
            End Get
            Set(value As Boolean)
                If _isHotkeyConflict <> value Then
                    _isHotkeyConflict = value
                    OnChanged()
                End If
            End Set
        End Property

        Public Property Selected As Boolean
            Get
                Return Ref.Selected
            End Get
            Set(value As Boolean)
                If Ref.Selected <> value Then
                    Ref.Selected = value
                    OnChanged()
                End If
            End Set
        End Property

        Public Property Team As Integer
            Get
                Return If(Ref.Team = 2, 2, 1)
            End Get
            Set(value As Integer)
                Dim normalized = If(value = 2, 2, 1)
                If Ref.Team <> normalized Then
                    Ref.Team = normalized
                    OnChanged()
                End If
            End Set
        End Property

        Public Property Team1Selected As Boolean
            Get
                Return Ref.Team <> 2
            End Get
            Set(value As Boolean)
                Team = If(value, 1, 2)
            End Set
        End Property

        Public Property Team2Selected As Boolean
            Get
                Return Ref.Team = 2
            End Get
            Set(value As Boolean)
                Team = If(value, 2, 1)
            End Set
        End Property

        Public ReadOnly Property TeamLabel As String
            Get
                Return If(Ref.Team = 2, "Team 2", "Team 1")
            End Get
        End Property

        Public Property MainDisplay As String
            Get
                Return If(Ref.IsMain, "★", "☆")
            End Get
            Set(value As String)
                OnChanged()
            End Set
        End Property

        Public ReadOnly Property IsMain As Boolean
            Get
                Return Ref.IsMain
            End Get
        End Property

        Public ReadOnly Property IsMainSelectable As Boolean
            Get
                Return Not Ref.IsMain
            End Get
        End Property

        Private _memoryDisplay As String = "—"

        ''' <summary>Jeu de travail privé du client (RAM réelle, comme le Gestionnaire des tâches) (« 2,4 Go »), « — » si aucune fenêtre n'est associée.</summary>
        Public ReadOnly Property MemoryDisplay As String
            Get
                Return _memoryDisplay
            End Get
        End Property

        Friend Sub SetMemoryBytes(bytes As Long)
            Dim text As String = "—"
            If bytes > 0 Then
                Dim mb As Double = bytes / 1048576.0R
                If mb >= 1024.0R Then
                    text = (mb / 1024.0R).ToString("0.0", System.Globalization.CultureInfo.CurrentCulture) & " Go"
                Else
                    text = mb.ToString("0", System.Globalization.CultureInfo.CurrentCulture) & " Mo"
                End If
            End If
            If text <> _memoryDisplay Then
                _memoryDisplay = text
                RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(MemoryDisplay)))
            End If
        End Sub

        Public ReadOnly Property IsPlaceholderWindow As Boolean
            Get
                Return Not WindowService.IsLikelyCharacterConnected(Ref.Name)
            End Get
        End Property

        Private _mainColor As Brush
        Public Property MainColor As Brush
            Get
                Return If(Ref.IsMain, Brushes.Gold, Brushes.Gray)
            End Get
            Set(value As Brush)
                _mainColor = value
                OnChanged()
            End Set
        End Property

        Public Event PropertyChanged As PropertyChangedEventHandler Implements INotifyPropertyChanged.PropertyChanged

        Private Sub OnChanged(<CallerMemberName> Optional name As String = Nothing)
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(name))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(MainDisplay)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(MainColor)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(IsMain)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(IsMainSelectable)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(HotkeyDisplay)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(EffectiveHotkey)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(IsHotkeyDefault)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(IsHotkeyConflict)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(Team1Selected)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(Team2Selected)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(TeamLabel)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(IsPlaceholderWindow)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(FaceIcon)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(FaceIconFullPath)))
        End Sub
    End Class

    Private NotInheritable Class HotkeyBindingRef
        Public Property Kind As String
        Public Property Id As String
        Public Property Label As String
        Public Property Key As String
        Public Property Account As Account
    End Class
End Class
