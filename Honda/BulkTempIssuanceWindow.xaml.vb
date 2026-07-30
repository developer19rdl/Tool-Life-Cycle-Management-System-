Imports System.Data
Imports System.Collections.ObjectModel
Imports System.ComponentModel
Imports System.Windows.Input
Imports System.Windows.Media
Public Class BulkTempIssuanceWindow
    Private _mySql As New MySQLClass()
    Private _activeCycle As String = ""
    Private _allRecords As New List(Of ItemData)()
    Private _recordsMap As New Dictionary(Of String, ItemData)(StringComparer.OrdinalIgnoreCase)
    Private _addedItems As New ObservableCollection(Of ItemData)()
    Private _currentlySearchedItem As ItemData = Nothing
    Private _uploadedFilePath As String = ""

    Public Class ItemData
        Implements INotifyPropertyChanged
        Public Property ControlNo As String
        Public Property Department As String
        Public Property InstrumentName As String
        Public Property Color As String
        Public Property Size As String
        Public Property FullRow As DataRow

        Private _isChecked As Boolean
        Public Property IsChecked As Boolean
            Get
                Return _isChecked
            End Get
            Set(ByVal value As Boolean)
                _isChecked = value
                OnPropertyChanged("IsChecked")
            End Set
        End Property

        Public Event PropertyChanged As PropertyChangedEventHandler Implements INotifyPropertyChanged.PropertyChanged
        Protected Sub OnPropertyChanged(name As String)
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(name))
        End Sub
    End Class

    Public Sub New()
        InitializeComponent()
        GridAddedItems.ItemsSource = _addedItems
    End Sub

    Private Sub Window_Loaded(sender As Object, e As RoutedEventArgs) Handles Me.Loaded
        _activeCycle = GetActiveCycle()
        LoadData()
        TxtSearchControlNo.Focus()
        KeyboardNavigation.SetTabNavigation(GridAddedItems, KeyboardNavigationMode.None)
        KeyboardNavigation.SetDirectionalNavigation(GridAddedItems, KeyboardNavigationMode.None)
        GridAddedItems.Focusable = False
    End Sub

    Private Function GetActiveCycle() As String
        ' Delegate to MySQLClass which reads Admin-configured date ranges + ActiveCycle override
        Return _mySql.GetActiveCycleName()
    End Function


    Private Async Sub LoadData()
        Try
            BtnSubmit.IsEnabled = False
            Dim activeCycle = _activeCycle ' Capture for background thread

            Dim data = Await Task.Run(Function()
                                          ' ONLY controls that have been received
                                          Dim query = $"SELECT *, SizeandRange FROM interchangeability WHERE CycleName = '{activeCycle.Replace("'", "''")}' AND Status = 'Received' ORDER BY ControlNo"
                                          Dim dt = _mySql.ReadDatatable(query)

                                          Dim records As New List(Of ItemData)()
                                          For Each row As DataRow In dt.Rows
                                              Dim item As New ItemData With {
                                                  .ControlNo = row("ControlNo").ToString(),
                                                  .Department = row("Department").ToString(),
                                                  .InstrumentName = row("InstrumentName").ToString(),
                                                  .Color = row("Color").ToString(),
                                                  .Size = row("SizeandRange").ToString(),
                                                  .FullRow = row,
                                                  .IsChecked = False
                                              }
                                              records.Add(item)
                                          Next
                                          Return records
                                      End Function)

            _allRecords.Clear()
            _recordsMap.Clear()
            
            For Each item In data
                _allRecords.Add(item)
                _recordsMap(item.ControlNo) = item
            Next

            UpdateSelectionCount()
        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnSearch_Click(sender As Object, e As RoutedEventArgs)
        Dim searchKey = TxtSearchControlNo.Text.Trim()
        If String.IsNullOrEmpty(searchKey) Then Return

        If _recordsMap.ContainsKey(searchKey) Then
            _currentlySearchedItem = _recordsMap(searchKey)
            Dim status = _currentlySearchedItem.FullRow("Status").ToString()
            TxtItemMeta.Text = $"Found: {_currentlySearchedItem.InstrumentName} - Color: {_currentlySearchedItem.Color} - Status: {status}"
            TxtItemMeta.Foreground = New SolidColorBrush(DirectCast(ColorConverter.ConvertFromString("#3B82F6"), Color)) ' Blue for found
            BtnAdd.IsEnabled = True
        Else
            _currentlySearchedItem = Nothing
            TxtItemMeta.Text = "Control number not found or not in 'Received' status."
            TxtItemMeta.Foreground = Brushes.Red
            BtnAdd.IsEnabled = False
        End If
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As RoutedEventArgs)
        If _currentlySearchedItem Is Nothing Then 
            TxtSearchControlNo.Focus()
            Return
        End If

        If _addedItems.Contains(_currentlySearchedItem) Then
            MessageBox.Show("Item already in the list.", "Notice", MessageBoxButton.OK, MessageBoxImage.Information)
            TxtSearchControlNo.Focus()
            Return
        End If

        _addedItems.Add(_currentlySearchedItem)
        TxtSearchControlNo.Clear()
        TxtItemMeta.Text = "Item added. Search for another..."
        TxtItemMeta.Foreground = New SolidColorBrush(DirectCast(ColorConverter.ConvertFromString("#64748B"), Color))
        _currentlySearchedItem = Nothing
        BtnAdd.IsEnabled = False
        UpdateSelectionCount()
        
        TxtSearchControlNo.Focus()
    End Sub

    Private Sub BtnRemoveItem_Click(sender As Object, e As RoutedEventArgs)
        Dim btn = DirectCast(sender, Button)
        Dim item = DirectCast(btn.DataContext, ItemData)
        If item IsNot Nothing Then
            _addedItems.Remove(item)
            UpdateSelectionCount()
        End If
    End Sub

    Private Sub UpdateSelectionCount()
        Dim count = _addedItems.Count
        lblSelectionCount.Text = $"Items Selected: {count}"
        BtnSubmit.IsEnabled = (count > 0 AndAlso Not String.IsNullOrEmpty(_uploadedFilePath))
    End Sub

    Private Sub BtnBrowse_Click(sender As Object, e As RoutedEventArgs)
        Dim openFileDialog As New Microsoft.Win32.OpenFileDialog()
        openFileDialog.Filter = "PDF Files (*.pdf)|*.pdf"
        If openFileDialog.ShowDialog() = True Then
            Dim source = openFileDialog.FileName
            ' Use "Bulk" as identifier for the centralized helper
            _uploadedFilePath = MySQLClass.CopyFileToDocuments(source, "TempIssuance", "Bulk")
            
            If Not String.IsNullOrEmpty(_uploadedFilePath) Then
                TxtFileName.Text = IO.Path.GetFileName(source)
                UpdateSelectionCount()
            Else
                MessageBox.Show("Failed to copy file to Documents folder.", "Error", MessageBoxButton.OK, MessageBoxImage.Error)
            End If
        End If
    End Sub

    Private Sub BtnCancel_Click(sender As Object, e As RoutedEventArgs)
        Me.DialogResult = False
        Me.Close()
    End Sub

    Private Async Sub BtnSubmit_Click(sender As Object, e As RoutedEventArgs)
        Dim selectedItems = _addedItems.ToList()
        If selectedItems.Count = 0 Then Return

        Dim confirm = MessageBox.Show($"Are you sure you want to process Temp Issuance for {selectedItems.Count} items?", "Confirm Bulk Temp Issuance", MessageBoxButton.YesNo, MessageBoxImage.Warning)
        If confirm <> MessageBoxResult.Yes Then Return

        Try
            Me.IsEnabled = False
            Mouse.OverrideCursor = Cursors.Wait
            
            Dim count = selectedItems.Count
            Dim uploadedPath = _uploadedFilePath
            Dim activeCycle = _activeCycle
            Dim remark = TxtRemark.Text

            Dim result = Await Task.Run(Function()
                                            Dim sCount = 0
                                            
                                            For Each item In selectedItems
                                                ' Call the same method used in single Temp Issuance
                                                Dim success = _mySql.InsertTempIssuance(item.ControlNo, activeCycle, item.Department, item.InstrumentName, item.Color, remark, uploadedPath)
                                                
                                                If success Then
                                                    _mySql.InsertInterchangeRecord(activeCycle, item.ControlNo, item.Department, item.InstrumentName, item.Size, item.Color, "Temp issuance", remark)
                                                    _mySql.AddTempIssuanceCalibration(item.InstrumentName, item.ControlNo, "Temp issuance", activeCycle)
                                                    _mySql.ClearRFIDTag(item.ControlNo) ' Clear RFID when issued temporarily
                                                    sCount += 1
                                                End If
                                            Next
                                            Return sCount
                                        End Function)

            MessageBox.Show($"Successfully processed Temp Issuance for {result} items.", "Bulk Complete", MessageBoxButton.OK, MessageBoxImage.Information)
            Me.DialogResult = True
            Me.Close()
        Catch ex As Exception
            MessageBox.Show("Bulk Error: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        Finally
            Mouse.OverrideCursor = Nothing
            Me.IsEnabled = True
        End Try
    End Sub

    Private Sub RootGrid_MouseDown(sender As Object, e As MouseButtonEventArgs)
        GridAddedItems.SelectedItem = Nothing
    End Sub

    Private Sub TxtSearchControlNo_KeyDown(sender As Object, e As KeyEventArgs) Handles TxtSearchControlNo.KeyDown
        If e.Key = Key.Enter Then
            BtnSearch_Click(Nothing, Nothing)
            If BtnAdd.IsEnabled Then
                BtnAdd.Focus()
            End If
            e.Handled = True
        End If
    End Sub

    Private Sub Window_PreviewKeyDown(sender As Object, e As KeyEventArgs) Handles Me.PreviewKeyDown
        If e.Key = Key.Up OrElse e.Key = Key.Down Then
            Dim focusedElement = TryCast(Keyboard.FocusedElement, DependencyObject)
            If focusedElement IsNot Nothing Then
                ' If inside a multiline textbox, allow normal caret movement unless at boundaries
                Dim tb = TryCast(focusedElement, TextBox)
                If tb IsNot Nothing AndAlso tb.AcceptsReturn Then
                    If e.Key = Key.Up Then
                        Dim lineIndex = tb.GetLineIndexFromCharacterIndex(tb.CaretIndex)
                        If lineIndex > 0 Then Return
                    ElseIf e.Key = Key.Down Then
                        Dim lineIndex = tb.GetLineIndexFromCharacterIndex(tb.CaretIndex)
                        Dim lastLineIndex = tb.LineCount - 1
                        If lineIndex < lastLineIndex Then Return
                    End If
                End If

                ' Skip overriding if inside a DataGrid
                Dim parent = focusedElement
                While parent IsNot Nothing
                    If TypeOf parent Is Controls.DataGrid Then Return
                    parent = VisualTreeHelper.GetParent(parent)
                End While

                Dim request As New TraversalRequest(If(e.Key = Key.Down, FocusNavigationDirection.Next, FocusNavigationDirection.Previous))
                Dim uie = TryCast(focusedElement, UIElement)
                If uie IsNot Nothing Then
                    uie.MoveFocus(request)
                    e.Handled = True
                End If
            End If
        End If
    End Sub
End Class
