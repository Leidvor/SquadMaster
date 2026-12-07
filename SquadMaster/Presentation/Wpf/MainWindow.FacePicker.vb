Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Data
Imports System.Windows.Input
Imports System.Windows.Media
Imports System.Windows.Media.Imaging
Imports MahApps.Metro.IconPacks

Partial Public Class MainWindow

    Private Sub EnsureFaceIconsLoaded()
        If _faceIconsAll.Count > 0 Then Return

        _faceIconsAll.Clear()
        ' Portraits facultatifs : absents par défaut (voir Utils/FaceAssets.vb).
        Dim facesDir = FaceAssets.GetFacesDirectory()
        If facesDir Is Nothing Then Return

        Dim dedup As New Dictionary(Of String, FaceIconOption)(StringComparer.OrdinalIgnoreCase)
        For Each file In Directory.EnumerateFiles(facesDir, "*.png", SearchOption.TopDirectoryOnly)
            Dim fileName = Path.GetFileName(file)
            Dim parsed As FaceIconOption = Nothing
            If TryParseFaceIcon(fileName, file, parsed) Then
                Dim key = $"{parsed.ClassKey}|{parsed.SexGroup}|{parsed.VariantIndex}"
                If Not dedup.ContainsKey(key) Then
                    dedup(key) = parsed
                Else
                    Dim existing = dedup(key)
                    If IsAsciiFileName(parsed.FileName) AndAlso Not IsAsciiFileName(existing.FileName) Then
                        dedup(key) = parsed
                    End If
                End If
            End If
        Next

        _faceIconsAll.AddRange(dedup.Values)
    End Sub

    Private Sub InitializeFacePickerFilters()
        Dim classes = GetAllFacePickerClasses()
        _faceClassOptions.Clear()
        For Each className In classes
            Dim classKey = NormalizeClassKey(className)
            _faceClassOptions.Add(New FaceClassOption With {
                .DisplayName = className,
                .ClassKey = classKey,
                .IconPath = ResolveClassIconPath(classKey, _facePickerSelectedSex)
            })
        Next
        FpClassCombo.ItemsSource = _faceClassOptions

        Dim selected = _faceIconsAll.FirstOrDefault(Function(x) String.Equals(x.FileName, _facePickerSelectedFile, StringComparison.OrdinalIgnoreCase))
        If selected IsNot Nothing Then
            _facePickerSelectedSex = selected.SexGroup
            Dim selectedOption = _faceClassOptions.FirstOrDefault(Function(c) c.ClassKey = selected.ClassKey)
            If selectedOption IsNot Nothing Then
                FpClassCombo.SelectedItem = selectedOption
            End If
        End If

        If FpClassCombo.SelectedIndex < 0 AndAlso _faceClassOptions.Count > 0 Then
            FpClassCombo.SelectedIndex = 0
        End If
    End Sub

    Private Function GetAllFacePickerClasses() As List(Of String)
        Dim ordered = New List(Of String) From {
            "Crâ", "Ecaflip", "Eniripsa", "Enutrof", "Féca", "Iop",
            "Osamodas", "Pandawa", "Sacrieur", "Sadida", "Sram", "Xélor"
        }

        Dim extras = _faceIconsAll.
            GroupBy(Function(x) x.ClassKey).
            Select(Function(g) g.OrderBy(Function(x) x.ClassDisplay).First().ClassDisplay).
            Where(Function(name) Not ordered.Contains(name)).
            OrderBy(Function(name) name)

        ordered.AddRange(extras)
        Return ordered
    End Function

    Private Sub ApplyFacePickerFilters()
        Dim selectedClassOption = TryCast(FpClassCombo.SelectedItem, FaceClassOption)
        Dim selectedClass = selectedClassOption?.DisplayName
        Dim classKey = selectedClassOption?.ClassKey
        If classKey Is Nothing Then classKey = NormalizeClassKey(selectedClass)

        Dim filtered = _faceIconsAll.
            Where(Function(x) x.SexGroup = _facePickerSelectedSex AndAlso (classKey = "" OrElse x.ClassKey = classKey)).
            OrderBy(Function(x) x.VariantIndex).
            ToList()

        _faceIconsVisible.Clear()
        For Each face As FaceIconOption In filtered
            face.IsSelected = String.Equals(face.FileName, _facePickerSelectedFile, StringComparison.OrdinalIgnoreCase)
            _faceIconsVisible.Add(face)
        Next

        FpIconsGrid.ItemsSource = _faceIconsVisible
        RefreshClassOptionIcons()
        Dim selectedBg As New SolidColorBrush(Color.FromRgb(&H6B, &H53, &H2A))
        Dim unselectedBg As Brush = Brushes.Transparent
        Dim selectedTextFg As Brush = CType(FindResource("TextBrush"), Brush)
        Dim unselectedTextFg As Brush = CType(FindResource("TextBrush"), Brush)
        Dim selectedIconFg As Brush = CType(FindResource("AccentGoldBrush"), Brush)
        Dim unselectedIconFg As Brush = CType(FindResource("TextBrush"), Brush)
        FpSexFemaleButton.Background = If(_facePickerSelectedSex = "F", selectedBg, unselectedBg)
        FpSexMaleButton.Background = If(_facePickerSelectedSex = "M", selectedBg, unselectedBg)
        FpSexFemaleLabel.Foreground = If(_facePickerSelectedSex = "F", selectedTextFg, unselectedTextFg)
        FpSexMaleLabel.Foreground = If(_facePickerSelectedSex = "M", selectedTextFg, unselectedTextFg)
        FpSexFemaleIcon.Foreground = If(_facePickerSelectedSex = "F", selectedIconFg, unselectedIconFg)
        FpSexMaleIcon.Foreground = If(_facePickerSelectedSex = "M", selectedIconFg, unselectedIconFg)
        FpCountText.Text = $"{filtered.Count} icônes disponibles"
        FpInfoClassValueText.Text = If(selectedClass, "—")
        If selectedClassOption IsNot Nothing Then
            FpInfoClassIconImage.Source = CreateImageSourceFromPath(ResolveClassIconPath(selectedClassOption.ClassKey, _facePickerSelectedSex))
        Else
            FpInfoClassIconImage.Source = CreateImageSourceFromPath(ResolveClassIconPath("", _facePickerSelectedSex))
        End If
        FpInfoSexValueText.Text = If(_facePickerSelectedSex = "F", "Féminin", "Masculin")
        FpInfoSexIcon.Kind = If(_facePickerSelectedSex = "F", PackIconMaterialKind.GenderFemale, PackIconMaterialKind.GenderMale)
        FpInfoSexIcon.Foreground = If(_facePickerSelectedSex = "F",
                                      New SolidColorBrush(Color.FromRgb(&HDF, &H6F, &HA6)),
                                      New SolidColorBrush(Color.FromRgb(&H5F, &H9E, &HFF)))
    End Sub

    Private Sub RefreshClassOptionIcons()
        For Each opt In _faceClassOptions
            opt.IconPath = ResolveClassIconPath(opt.ClassKey, _facePickerSelectedSex)
        Next
        Dim view = CollectionViewSource.GetDefaultView(FpClassCombo.ItemsSource)
        If view IsNot Nothing Then view.Refresh()
    End Sub

    Private Function ResolveClassIconPath(classKey As String, sexGroup As String) As String
        Dim match = _faceIconsAll.
            Where(Function(x) x.ClassKey = classKey AndAlso x.SexGroup = sexGroup).
            OrderBy(Function(x) x.VariantIndex).
            FirstOrDefault()
        If match IsNot Nothing Then Return match.FullPath

        Dim fallback = _faceIconsAll.
            Where(Function(x) x.ClassKey = classKey).
            OrderBy(Function(x) x.VariantIndex).
            FirstOrDefault()
        If fallback IsNot Nothing Then Return fallback.FullPath

        Return FaceAssets.ResolveFacePath(DefaultFaceIcon)
    End Function

    Private Shared Function CreateImageSourceFromPath(path As String) As ImageSource
        If String.IsNullOrWhiteSpace(path) OrElse Not File.Exists(path) Then Return Nothing
        Return New BitmapImage(New Uri(path, UriKind.Absolute))
    End Function

    Private Shared Function TryParseFaceIcon(fileName As String, fullPath As String, ByRef icon As FaceIconOption) As Boolean
        icon = Nothing
        Dim nameNoExt = Path.GetFileNameWithoutExtension(fileName)
        Dim parts = nameNoExt.Split("_"c)
        If parts.Length < 3 Then Return False

        Dim sexToken = parts(parts.Length - 2).Trim()
        Dim variantToken = parts(parts.Length - 1).Trim()
        Dim classRaw = String.Join("_", parts.Take(parts.Length - 2))

        Dim variantIndex As Integer
        If Not Integer.TryParse(variantToken, variantIndex) Then Return False

        Dim sexGroup = NormalizeSexGroup(sexToken)
        If sexGroup = "" Then Return False

        icon = New FaceIconOption With {
            .FileName = fileName,
            .FullPath = fullPath,
            .ClassDisplay = PrettyClassName(classRaw),
            .ClassKey = NormalizeClassKey(classRaw),
            .SexGroup = sexGroup,
            .VariantIndex = variantIndex,
            .VariantLabel = "#" & variantIndex.ToString()
        }
        Return True
    End Function

    Private Shared Function NormalizeSexGroup(sexToken As String) As String
        Dim s = If(sexToken, "").Trim().ToUpperInvariant()
        If s = "F" Then Return "F"
        If s = "M" OrElse s = "H" Then Return "M"
        Return ""
    End Function

    Private Shared Function IsAsciiFileName(value As String) As Boolean
        If String.IsNullOrWhiteSpace(value) Then Return False
        For Each ch In value
            If AscW(ch) > 127 Then Return False
        Next
        Return True
    End Function

    Private Shared Function NormalizeClassKey(value As String) As String
        If String.IsNullOrWhiteSpace(value) Then Return ""
        Dim normalized = value.Trim().Normalize(NormalizationForm.FormD)
        Dim sb As New StringBuilder()
        For Each ch In normalized
            If CharUnicodeInfo.GetUnicodeCategory(ch) <> UnicodeCategory.NonSpacingMark Then
                sb.Append(Char.ToLowerInvariant(ch))
            End If
        Next
        Return sb.ToString().Replace("_", "")
    End Function

    Private Shared Function PrettyClassName(raw As String) As String
        If String.IsNullOrWhiteSpace(raw) Then Return ""
        Dim t = raw.Trim()
        If t.Equals("cra", StringComparison.OrdinalIgnoreCase) Then Return "Crâ"
        If t.Equals("xelor", StringComparison.OrdinalIgnoreCase) Then Return "Xélor"
        Return Char.ToUpperInvariant(t(0)) & t.Substring(1)
    End Function

    Private Sub BtnBackFromFacePicker_Click(sender As Object, e As RoutedEventArgs)
        CloseFacePicker()
    End Sub

    Private Sub FpFilter_Changed(sender As Object, e As SelectionChangedEventArgs)
        ApplyFacePickerFilters()
    End Sub

    Private Sub FpClassCombo_PreviewMouseLeftButtonDown(sender As Object, e As MouseButtonEventArgs)
        Dim cb = TryCast(sender, ComboBox)
        If cb Is Nothing Then Return

        Dim depObj = TryCast(e.OriginalSource, DependencyObject)
        If depObj IsNot Nothing Then
            If FindVisualParent(Of ComboBoxItem)(depObj) IsNot Nothing Then Return
        End If

        cb.Focus()
        cb.IsDropDownOpen = Not cb.IsDropDownOpen
        e.Handled = True
    End Sub

    Private Sub FpSexMaleButton_Click(sender As Object, e As RoutedEventArgs)
        _facePickerSelectedSex = "M"
        ApplyFacePickerFilters()
    End Sub

    Private Sub FpSexFemaleButton_Click(sender As Object, e As RoutedEventArgs)
        _facePickerSelectedSex = "F"
        ApplyFacePickerFilters()
    End Sub

    Private Sub FpIconButton_Click(sender As Object, e As RoutedEventArgs)
        Dim b = TryCast(sender, Button)
        Dim fileName = TryCast(b?.Tag, String)
        If String.IsNullOrWhiteSpace(fileName) Then Return
        _facePickerSelectedFile = fileName
        ApplyFacePickerFilters()
    End Sub

    Private Sub FpConfirmButton_Click(sender As Object, e As RoutedEventArgs)
        If _facePickerItem IsNot Nothing Then
            _facePickerItem.FaceIcon = _facePickerSelectedFile
            SaveAccount(_facePickerItem.Ref)
        End If
        CloseFacePicker()
    End Sub

    Private NotInheritable Class FaceIconOption
        Public Property FileName As String = ""
        Public Property FullPath As String = ""
        Public Property ClassDisplay As String = ""
        Public Property ClassKey As String = ""
        Public Property SexGroup As String = "M"
        Public Property VariantIndex As Integer
        Public Property VariantLabel As String = ""
        Public Property IsSelected As Boolean
    End Class

    Private NotInheritable Class FaceClassOption
        Implements INotifyPropertyChanged

        Public Property DisplayName As String = ""
        Public Property ClassKey As String = ""

        Private _iconPath As String = ""
        Public Property IconPath As String
            Get
                Return _iconPath
            End Get
            Set(value As String)
                If Not String.Equals(_iconPath, value, StringComparison.OrdinalIgnoreCase) Then
                    _iconPath = value
                    RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(IconPath)))
                End If
            End Set
        End Property

        Public Event PropertyChanged As PropertyChangedEventHandler Implements INotifyPropertyChanged.PropertyChanged
    End Class

End Class
