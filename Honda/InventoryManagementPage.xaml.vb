Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Data
Imports System.Windows.Media
Imports System.Data
Imports System.Reflection
Imports System.Linq
Imports LiveChartsCore
Imports LiveChartsCore.SkiaSharpView
Imports LiveChartsCore.SkiaSharpView.Painting
Imports SkiaSharp

Public Class AuditCellForegroundConverter
    Implements System.Windows.Data.IMultiValueConverter

    Public Function Convert(values() As Object, targetType As Type, parameter As Object, culture As System.Globalization.CultureInfo) As Object Implements System.Windows.Data.IMultiValueConverter.Convert
        If values Is Nothing OrElse values.Length < 2 Then
            Return New SolidColorBrush(Color.FromRgb(51, 65, 85))
        End If

        Dim cellVal = If(values(0) IsNot Nothing, values(0).ToString().Trim(), "")
        Dim isCalib = If(values(1) IsNot Nothing, values(1).ToString().Trim().ToUpper(), "")

        If cellVal.Equals("Available", StringComparison.OrdinalIgnoreCase) Then
            If isCalib = "YES" Then
                ' Calibrated in calibration section -> Green Text
                Return New SolidColorBrush(CType(ColorConverter.ConvertFromString("#16A34A"), Media.Color))
            Else
                ' Available but NOT calibrated -> Standard dark slate text (NOT green)
                Return New SolidColorBrush(CType(ColorConverter.ConvertFromString("#334155"), Media.Color))
            End If
        ElseIf cellVal.Equals("Not Available", StringComparison.OrdinalIgnoreCase) Then
            ' Not Available -> Bold Red Text
            Return New SolidColorBrush(CType(ColorConverter.ConvertFromString("#DC2626"), Media.Color))
        Else
            ' "-" or Pending -> Neutral Gray Text
            Return New SolidColorBrush(CType(ColorConverter.ConvertFromString("#94A3B8"), Media.Color))
        End If
    End Function

    Public Function ConvertBack(value As Object, targetTypes() As Type, parameter As Object, culture As System.Globalization.CultureInfo) As Object() Implements System.Windows.Data.IMultiValueConverter.ConvertBack
        Throw New NotImplementedException()
    End Function
End Class

Public Class AuditCellBackgroundConverter
    Implements System.Windows.Data.IMultiValueConverter

    Public Function Convert(values() As Object, targetType As Type, parameter As Object, culture As System.Globalization.CultureInfo) As Object Implements System.Windows.Data.IMultiValueConverter.Convert
        If values Is Nothing OrElse values.Length < 2 Then
            Return Brushes.Transparent
        End If

        Dim cellVal = If(values(0) IsNot Nothing, values(0).ToString().Trim(), "")
        Dim isCalib = If(values(1) IsNot Nothing, values(1).ToString().Trim().ToUpper(), "")

        ' If Not Available AND Calibrated -> Cell turns Yellow (#FEF08A)
        If cellVal.Equals("Not Available", StringComparison.OrdinalIgnoreCase) AndAlso isCalib = "YES" Then
            Return New SolidColorBrush(CType(ColorConverter.ConvertFromString("#FEF08A"), Media.Color))
        End If

        Return Brushes.Transparent
    End Function

    Public Function ConvertBack(value As Object, targetTypes() As Type, parameter As Object, culture As System.Globalization.CultureInfo) As Object() Implements System.Windows.Data.IMultiValueConverter.ConvertBack
        Throw New NotImplementedException()
    End Function
End Class



Public Class InventoryManagementPage
    Inherits Page

    Private _mySql As New MySQLClass()
    Private _selectedDept As String = "All"
    Private _isLoading As Boolean = False
    Private _auditDashboardVm As New InventoryAuditDashboardViewModel()
    Private _auditDeptData As List(Of DepartmentAuditSummaryItem) = Nothing
    Private _auditGaugeTypeData As List(Of GaugeTypeAuditSummaryItem) = Nothing

    Private _bulkScanItems As New Collections.ObjectModel.ObservableCollection(Of SearchItem)()
    Private _controlWiseItems As New Collections.ObjectModel.ObservableCollection(Of SearchItem)()
    Private _deptWiseItems As New Collections.ObjectModel.ObservableCollection(Of SearchItem)()
    Private _databaseWiseItems As New Collections.ObjectModel.ObservableCollection(Of SearchItem)()
    Private _isBulkScanning As Boolean = False
    Private _isAuditScanning As Boolean = False
    Private _dashLiveRefreshTimer As Threading.DispatcherTimer = Nothing
    Private _gunClient As RFIDGunClient
    Private _usbScanCts As System.Threading.CancellationTokenSource
    Private _selectedBulkDepts As New List(Of String)()
    Private _selectedBulkTypes As New List(Of String)()
    Private _calibAuditItems As New Collections.ObjectModel.ObservableCollection(Of SearchItem)()
    Private _calibratedCount As Integer = 0
    Private _notCalibratedCount As Integer = 0
    Private _sessionScannedAuditControls As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
    Private _activeAuditScanNo As Integer = 1
    Private _isActiveScanSubmitted As Boolean = False
    Private _exclusionAddItems As New Collections.ObjectModel.ObservableCollection(Of ExclusionItem)()
    Private _exclusionRevokeItems As New Collections.ObjectModel.ObservableCollection(Of ExclusionItem)()
    Private _spareItems As New Collections.ObjectModel.ObservableCollection(Of SearchItem)()

    Public Class ExclusionItem
        Implements System.ComponentModel.INotifyPropertyChanged
        Public Event PropertyChanged As System.ComponentModel.PropertyChangedEventHandler Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged

        Protected Sub OnPropertyChanged(name As String)
            RaiseEvent PropertyChanged(Me, New System.ComponentModel.PropertyChangedEventArgs(name))
        End Sub

        Private _rfidTag As String
        Public Property RfidTag As String
            Get
                Return _rfidTag
            End Get
            Set(value As String)
                _rfidTag = value
                OnPropertyChanged("RfidTag")
            End Set
        End Property

        Private _controlNo As String
        Public Property ControlNo As String
            Get
                Return _controlNo
            End Get
            Set(value As String)
                _controlNo = value
                OnPropertyChanged("ControlNo")
            End Set
        End Property

        Private _instrumentName As String
        Public Property InstrumentName As String
            Get
                Return _instrumentName
            End Get
            Set(value As String)
                _instrumentName = value
                OnPropertyChanged("InstrumentName")
            End Set
        End Property

        Private _isInInterchange As Boolean = False
        Public Property IsInInterchange As Boolean
            Get
                Return _isInInterchange
            End Get
            Set(value As Boolean)
                _isInInterchange = value
                OnPropertyChanged("IsInInterchange")
            End Set
        End Property

        Private _isSelected As Boolean = True ' Checked by default
        Public Property IsSelected As Boolean
            Get
                Return _isSelected
            End Get
            Set(value As Boolean)
                _isSelected = value
                OnPropertyChanged("IsSelected")
            End Set
        End Property
    End Class

    Public Class SearchItem
        Implements System.ComponentModel.INotifyPropertyChanged
        Public Event PropertyChanged As System.ComponentModel.PropertyChangedEventHandler Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged

        Protected Sub OnPropertyChanged(name As String)
            RaiseEvent PropertyChanged(Me, New System.ComponentModel.PropertyChangedEventArgs(name))
        End Sub

        Private _rfidTag As String
        Public Property RfidTag As String
            Get
                Return _rfidTag
            End Get
            Set(value As String)
                _rfidTag = value
                OnPropertyChanged("RfidTag")
            End Set
        End Property

        Private _controlNo As String
        Public Property ControlNo As String
            Get
                Return _controlNo
            End Get
            Set(value As String)
                _controlNo = value
                OnPropertyChanged("ControlNo")
            End Set
        End Property

        Private _instrumentName As String
        Public Property InstrumentName As String
            Get
                Return _instrumentName
            End Get
            Set(value As String)
                _instrumentName = value
                OnPropertyChanged("InstrumentName")
            End Set
        End Property

        Private _cycleName As String
        Public Property CycleName As String
            Get
                Return _cycleName
            End Get
            Set(value As String)
                _cycleName = value
                OnPropertyChanged("CycleName")
            End Set
        End Property

        Private _department As String
        Public Property Department As String
            Get
                Return _department
            End Get
            Set(value As String)
                _department = value
                OnPropertyChanged("Department")
            End Set
        End Property

        Private _actionDate As String
        Public Property ActionDate As String
            Get
                Return _actionDate
            End Get
            Set(value As String)
                _actionDate = value
                OnPropertyChanged("ActionDate")
            End Set
        End Property

        Private _actionTime As String
        Public Property ActionTime As String
            Get
                Return _actionTime
            End Get
            Set(value As String)
                _actionTime = value
                OnPropertyChanged("ActionTime")
            End Set
        End Property

        Private _color As String
        Public Property Color As String
            Get
                Return _color
            End Get
            Set(value As String)
                _color = value
                OnPropertyChanged("Color")
            End Set
        End Property

        Private _status As String
        Public Property Status As String
            Get
                Return _status
            End Get
            Set(value As String)
                _status = value
                OnPropertyChanged("Status")
            End Set
        End Property

        Private _isCalibrated As String
        Public Property IsCalibrated As String
            Get
                Return _isCalibrated
            End Get
            Set(value As String)
                _isCalibrated = value
                OnPropertyChanged("IsCalibrated")
            End Set
        End Property

        Private _calibratedDate As String
        Public Property CalibratedDate As String
            Get
                Return _calibratedDate
            End Get
            Set(value As String)
                _calibratedDate = value
                OnPropertyChanged("CalibratedDate")
            End Set
        End Property

        Private _calibrationStatus As String
        Public Property CalibrationStatus As String
            Get
                Return _calibrationStatus
            End Get
            Set(value As String)
                _calibrationStatus = value
                OnPropertyChanged("CalibrationStatus")
            End Set
        End Property

        Private _isSelected As Boolean = False
        Public Property IsSelected As Boolean
            Get
                Return _isSelected
            End Get
            Set(value As Boolean)
                _isSelected = value
                OnPropertyChanged("IsSelected")
            End Set
        End Property

        Private _found As String = "No"
        Public Property Found As String
            Get
                Return _found
            End Get
            Set(value As String)
                _found = value
                OnPropertyChanged("Found")
            End Set
        End Property
    End Class

    Public Sub New()
        ' This call is required by the designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.
        AuditDashboardView.DataContext = _auditDashboardVm
        BulkScanDataGrid.ItemsSource = _bulkScanItems
        ControlWiseDataGrid.ItemsSource = _controlWiseItems
        DeptWiseDataGrid.ItemsSource = _deptWiseItems
        DatabaseWiseDataGrid.ItemsSource = _databaseWiseItems
        ExclusionAddDataGrid.ItemsSource = _exclusionAddItems
        ExclusionRevokeDataGrid.ItemsSource = _exclusionRevokeItems
        CalibAuditDataGrid.ItemsSource = _calibAuditItems
        SpareDataGrid.ItemsSource = _spareItems

        AddHandler _controlWiseItems.CollectionChanged, AddressOf OnControlItemsChanged

        _dashLiveRefreshTimer = New Threading.DispatcherTimer()
        _dashLiveRefreshTimer.Interval = TimeSpan.FromMilliseconds(300)
        AddHandler _dashLiveRefreshTimer.Tick, AddressOf DashLiveRefreshTimer_Tick
    End Sub

    Private Sub DashLiveRefreshTimer_Tick(sender As Object, e As EventArgs)
        _dashLiveRefreshTimer.Stop()
        If AuditDashboardView.Visibility = Visibility.Visible Then
            LoadAuditDashboardData()
        End If
    End Sub

    Private Sub ScheduleLiveDashboardRefresh()
        If _dashLiveRefreshTimer IsNot Nothing Then
            _dashLiveRefreshTimer.Stop()
            _dashLiveRefreshTimer.Start()
        End If
    End Sub

    Private Sub UpdateLiveScanIndicators()
        If _isAuditScanning Then
            If BtnInventoryAuditScan IsNot Nothing Then
                BtnInventoryAuditScan.Content = "Stop Scan"
                BtnInventoryAuditScan.Background = New Media.SolidColorBrush(Media.Color.FromRgb(220, 38, 38))
            End If
            If BadgeAuditDashLiveScanning IsNot Nothing Then
                BadgeAuditDashLiveScanning.Visibility = Visibility.Visible
            End If
            If BtnAuditDashStopScan IsNot Nothing Then
                BtnAuditDashStopScan.Visibility = Visibility.Visible
            End If
        Else
            If BtnInventoryAuditScan IsNot Nothing Then
                BtnInventoryAuditScan.Content = "Scan"
                BtnInventoryAuditScan.ClearValue(Button.BackgroundProperty)
            End If
            If BadgeAuditDashLiveScanning IsNot Nothing Then
                BadgeAuditDashLiveScanning.Visibility = Visibility.Collapsed
            End If
            If BtnAuditDashStopScan IsNot Nothing Then
                BtnAuditDashStopScan.Visibility = Visibility.Collapsed
            End If
        End If
    End Sub

    Private Sub Page_Unloaded(sender As Object, e As RoutedEventArgs) Handles Me.Unloaded
        StopAllScanning()
    End Sub

    Private Async Sub Page_Loaded(sender As Object, e As RoutedEventArgs) Handles Me.Loaded
        _isLoading = True
        Try
            Dim activeCycle = GetCurrentCycleName()

            Dim dtCycles As DataTable = Nothing
            Dim dtYears As DataTable = Nothing
            Dim dtColors As DataTable = Nothing
            Dim dtCalibStatus As DataTable = Nothing
            Dim dtDepts As DataTable = Nothing

            ' Fetch data asynchronously without blocking UI thread, using a local MySQL instance to prevent cross-thread issues
            Await Task.Run(Sub()
                               Dim localSql As New MySQLClass()
                               dtCycles = localSql.ReadDatatable("SELECT DISTINCT CycleName FROM interchangeability WHERE CycleName IS NOT NULL AND CycleName != ''")
                               dtYears = localSql.ReadDatatable("SELECT DISTINCT YEAR(ActionDate) as YearVal FROM interchangeability WHERE ActionDate IS NOT NULL ORDER BY YearVal DESC")
                               dtColors = localSql.ReadDatatable("SELECT DISTINCT Color FROM interchangeability WHERE Color IS NOT NULL AND Color != '' ORDER BY Color")
                               dtCalibStatus = localSql.ReadDatatable("SELECT DISTINCT calibration_status FROM regular_calibration WHERE calibration_status IS NOT NULL AND calibration_status != '' ORDER BY calibration_status")
                               dtDepts = localSql.ReadDatatable("SELECT DepartmentName FROM departmentmaster ORDER BY DepartmentName")
                           End Sub)

            ' Populate UI Controls - Cycle dropdown synced with Interchangeability (no 'All')
            ComboCycle.Items.Clear()
            ComboAuditDashCycle.Items.Clear()
            Dim cycleList As New List(Of String)()
            If Not String.IsNullOrEmpty(activeCycle) Then cycleList.Add(activeCycle)

            For Each row As DataRow In dtCycles.Rows
                Dim cName = row("CycleName").ToString()
                If Not String.IsNullOrWhiteSpace(cName) AndAlso Not cycleList.Contains(cName) Then
                    cycleList.Add(cName)
                End If
            Next
            cycleList.Sort(Function(a, b) ParseCycleForSort(b).CompareTo(ParseCycleForSort(a)))

            For Each c In cycleList
                ComboCycle.Items.Add(c)
                ComboAuditCycle.Items.Add(c)
                ComboAuditDashCycle.Items.Add(c)
            Next

            If ComboCycle.Items.Count > 0 Then
                ComboCycle.SelectedIndex = 0
            End If
            If ComboAuditCycle.Items.Count > 0 Then
                ComboAuditCycle.SelectedIndex = 0
            End If
            If ComboAuditDashCycle.Items.Count > 0 Then
                ComboAuditDashCycle.SelectedIndex = 0
            End If

            ComboAuditDashMonth.Items.Clear()
            ComboAuditDashMonth.Items.Add("All Months")
            Dim mList = GetMonthsForCycle(If(Not String.IsNullOrEmpty(activeCycle), activeCycle, If(cycleList.Count > 0, cycleList(0), "Jul'26 Green Cycle")), New MySQLClass())
            For Each m In mList
                ComboAuditDashMonth.Items.Add(m)
            Next
            ComboAuditDashMonth.SelectedIndex = 0

            ComboYear.Items.Clear()
            ComboYear.Items.Add("All")
            If dtYears IsNot Nothing Then
                For Each row As DataRow In dtYears.Rows
                    ComboYear.Items.Add(row("YearVal").ToString())
                Next
            End If
            ComboYear.SelectedIndex = 0

            ComboColor.Items.Clear()
            ComboColor.Items.Add("All")
            If dtColors IsNot Nothing Then
                For Each row As DataRow In dtColors.Rows
                    ComboColor.Items.Add(row("Color").ToString())
                Next
            End If
            ComboColor.SelectedIndex = 0

            ComboCalibrationStatus.Items.Clear()
            ComboCalibrationStatus.Items.Add("All")
            If dtCalibStatus IsNot Nothing Then
                For Each row As DataRow In dtCalibStatus.Rows
                    ComboCalibrationStatus.Items.Add(row("calibration_status").ToString())
                Next
            End If
            ComboCalibrationStatus.SelectedIndex = 0

            Dim deptList As New List(Of String)()
            deptList.Add("All")
            ComboAuditDashDept.Items.Clear()
            ComboAuditDashDept.Items.Add("All Departments")
            If dtDepts IsNot Nothing Then
                For Each row As DataRow In dtDepts.Rows
                    Dim dName = row("DepartmentName").ToString()
                    deptList.Add(dName)
                    ComboAuditDashDept.Items.Add(dName)
                Next
            End If
            ComboAuditDashDept.SelectedIndex = 0
            DeptFiltersItemsControl.ItemsSource = deptList

        Catch ex As Exception
            Console.WriteLine("Error during page load: " & ex.Message)
        End Try

        _isLoading = False
        ' Yield UI thread to allow WPF page layout to render immediately without freezing UI
        Await Task.Yield()
        ' Only load the currently visible tab (Inventory Audit). Other tabs load on-demand when clicked.
        Await LoadInventoryAuditDataAsync()
    End Sub


    Private Sub OnControlItemsChanged(sender As Object, e As Collections.Specialized.NotifyCollectionChangedEventArgs)
        If e.NewItems IsNot Nothing Then
            For Each item As SearchItem In e.NewItems
                AddHandler item.PropertyChanged, AddressOf OnSearchItemPropertyChanged
            Next
        End If
        ' Update remove button status for any list change
        UpdateRemoveButtonStatus()
    End Sub

    Private Sub OnSearchItemPropertyChanged(sender As Object, e As System.ComponentModel.PropertyChangedEventArgs)
        If e.PropertyName = "IsSelected" Then
            UpdateRemoveButtonStatus()
        End If
    End Sub

    Private Sub UpdateRemoveButtonStatus()
        If BtnRemoveControl IsNot Nothing Then
            BtnRemoveControl.IsEnabled = _controlWiseItems.Any(Function(x) x.IsSelected)
        End If
    End Sub

    Private Sub LoadCycles()
        Try
            ComboCycle.Items.Clear()

            Dim cycleList As New List(Of String)()
            Dim activeCycle = GetCurrentCycleName()
            If Not String.IsNullOrEmpty(activeCycle) Then cycleList.Add(activeCycle)

            Dim dt = _mySql.ReadDatatable("SELECT DISTINCT CycleName FROM interchangeability WHERE CycleName IS NOT NULL AND CycleName != ''")
            For Each row As DataRow In dt.Rows
                Dim cName = row("CycleName").ToString()
                If Not String.IsNullOrWhiteSpace(cName) AndAlso Not cycleList.Contains(cName) Then
                    cycleList.Add(cName)
                End If
            Next

            cycleList.Sort(Function(a, b) ParseCycleForSort(b).CompareTo(ParseCycleForSort(a)))

            For Each c In cycleList
                ComboCycle.Items.Add(c)
            Next

            If ComboCycle.Items.Count > 0 Then
                ComboCycle.SelectedIndex = 0
            End If
        Catch ex As Exception
            MessageBox.Show("Error loading cycles: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Function ParseCycleForSort(cycleStr As String) As DateTime
        If String.IsNullOrWhiteSpace(cycleStr) Then Return DateTime.MinValue
        Try
            Dim parts = cycleStr.Split(" "c)
            If parts.Length >= 2 Then
                Dim monthYear = parts(0)
                Dim subParts = monthYear.Split("'"c)
                If subParts.Length = 2 Then
                    Dim monthName = subParts(0)
                    Dim yearStr = "20" & subParts(1)
                    Dim monthNum = DateTime.ParseExact(monthName, "MMM", System.Globalization.CultureInfo.InvariantCulture).Month
                    Dim yearNum = Integer.Parse(yearStr)
                    Return New DateTime(yearNum, monthNum, 1)
                End If
            End If
        Catch ex As Exception
        End Try
        Return DateTime.MinValue
    End Function

    Private Function GetCurrentCycleName() As String
        ' Delegate to MySQLClass which reads Admin-configured date ranges + ActiveCycle override
        Return _mySql.GetActiveCycleName()
    End Function


    Private Sub FilterComboBox_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _isLoading Then Return
        LoadAuditData()
    End Sub

    Private Sub PopulateYearFilter()
        Try
            Dim dt = _mySql.ReadDatatable("SELECT DISTINCT YEAR(ActionDate) as YearVal FROM interchangeability WHERE ActionDate IS NOT NULL ORDER BY YearVal DESC")
            ComboYear.Items.Clear()
            ComboYear.Items.Add("All")
            For Each row As DataRow In dt.Rows
                ComboYear.Items.Add(row("YearVal").ToString())
            Next
            ComboYear.SelectedIndex = 0
        Catch ex As Exception
            Console.WriteLine("Error loading years: " & ex.Message)
        End Try
    End Sub

    Private Sub PopulateColorFilter()
        Try
            Dim dt = _mySql.ReadDatatable("SELECT DISTINCT Color FROM interchangeability WHERE Color IS NOT NULL AND Color != '' ORDER BY Color")
            ComboColor.Items.Clear()
            ComboColor.Items.Add("All")
            For Each row As DataRow In dt.Rows
                ComboColor.Items.Add(row("Color").ToString())
            Next
            ComboColor.SelectedIndex = 0
        Catch ex As Exception
            Console.WriteLine("Error loading colors: " & ex.Message)
        End Try
    End Sub

    Private Sub PopulateStatusFilter()
        Try
            ComboCalibrationStatus.Items.Clear()
            ComboCalibrationStatus.Items.Add("All")
            Dim dt = _mySql.ReadDatatable("SELECT DISTINCT calibration_status FROM regular_calibration WHERE calibration_status IS NOT NULL AND calibration_status != '' ORDER BY calibration_status")
            For Each row As DataRow In dt.Rows
                ComboCalibrationStatus.Items.Add(row("calibration_status").ToString())
            Next
            ComboCalibrationStatus.SelectedIndex = 0
        Catch ex As Exception
            Console.WriteLine("Error loading statuses: " & ex.Message)
        End Try
    End Sub

    Private Sub PopulateInterchangeStatusFilter()
        ' Status filter has been removed from UI toolbar; audit defaults strictly to Received
    End Sub

    Private Sub LoadDepartments()
        Try
            Dim dt = _mySql.ReadDatatable("SELECT DepartmentName FROM departmentmaster ORDER BY DepartmentName")
            Dim deptList As New List(Of String)()
            deptList.Add("All")
            For Each row As DataRow In dt.Rows
                deptList.Add(row("DepartmentName").ToString())
            Next
            DeptFiltersItemsControl.ItemsSource = deptList
        Catch ex As Exception
            Console.WriteLine("Error loading departments: " & ex.Message)
        End Try
    End Sub

    Private Sub TxtSearch_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadAuditData()
        End If
    End Sub

    Private Sub LoadAuditData_Click(sender As Object, e As RoutedEventArgs)
        LoadAuditData()
    End Sub

    Private Async Sub LoadAuditData()
        If ComboCycle.SelectedItem Is Nothing Then Return
        Dim selectedCycle = ComboCycle.SelectedItem.ToString()
        Dim selectedYear = If(ComboYear.SelectedItem IsNot Nothing, ComboYear.SelectedItem.ToString(), "All")
        Dim selectedColor = If(ComboColor.SelectedItem IsNot Nothing, ComboColor.SelectedItem.ToString(), "All")
        Dim selectedCalibStatus = If(ComboCalibrationStatus.SelectedItem IsNot Nothing, ComboCalibrationStatus.SelectedItem.ToString(), "All")

        Try
            Dim searchText = TxtSearch.Text.Trim()
            Dim dpFromSelectedDate = DpFrom.SelectedDate
            Dim dpToSelectedDate = DpTo.SelectedDate

            ' Build the query joining interchangeability and regular_calibration
            ' Only show instruments that are currently 'Received'
            Dim query = "SELECT COALESCE(r.instrument_name, i.InstrumentName) as instrument_name, " &
                        "i.ControlNo as control_no, i.CycleName as cycle_name, i.Status as status, i.Department, i.ActionDate, i.ActionTime, i.Color, " &
                        "COALESCE(r.is_calibrated, 'NO') as is_calibrated, r.calibrated_date, r.due_date, r.calibration_status " &
                        "FROM interchangeability i " &
                        "LEFT JOIN regular_calibration r ON i.ControlNo = r.control_no AND i.CycleName = r.CycleName " &
                        "WHERE i.Status = 'Received'"

            If selectedCycle <> "All" AndAlso Not String.IsNullOrWhiteSpace(selectedCycle) Then
                query &= $" AND i.CycleName = '{selectedCycle.Replace("'", "''")}'"
            End If

            If selectedYear <> "All" Then
                query &= $" AND YEAR(i.ActionDate) = {selectedYear}"
            End If

            If selectedColor <> "All" Then
                query &= $" AND i.Color = '{selectedColor.Replace("'", "''")}'"
            End If

            If selectedCalibStatus <> "All" Then
                query &= $" AND r.calibration_status = '{selectedCalibStatus.Replace("'", "''")}'"
            End If

            If dpFromSelectedDate IsNot Nothing Then
                query &= $" AND i.ActionDate >= '{dpFromSelectedDate.Value.ToString("yyyy-MM-dd")}'"
            End If

            If dpToSelectedDate IsNot Nothing Then
                query &= $" AND i.ActionDate <= '{dpToSelectedDate.Value.ToString("yyyy-MM-dd")}'"
            End If

            If _selectedDept <> "All" Then
                query &= $" AND i.Department = '{_selectedDept.Replace("'", "''")}'"
            End If

            If Not String.IsNullOrEmpty(searchText) Then
                query &= $" AND (i.ControlNo LIKE '%{searchText.Replace("'", "''")}%' OR COALESCE(r.instrument_name, i.InstrumentName) LIKE '%{searchText.Replace("'", "''")}%')"
            End If

            query &= " ORDER BY instrument_name ASC"

            Dim dt = Await Task.Run(Function()
                                        Dim localSql As New MySQLClass()
                                        Dim mainTable = localSql.ReadDatatable(query)

                                        mainTable.Columns.Add("RowBgColor", GetType(String))
                                        mainTable.Columns.Add("RowFgColor", GetType(String))

                                        Dim activeCycle = localSql.GetActiveCycleName()
                                        Dim isCurrentCycle = selectedCycle.Equals(activeCycle, StringComparison.OrdinalIgnoreCase)

                                        If isCurrentCycle Then
                                            ' Current Cycle rules:
                                            ' Calibrated YES -> Light Green, NO -> Light Red
                                            For Each row As DataRow In mainTable.Rows
                                                Dim isCalib = row("is_calibrated").ToString().Trim().ToUpper()
                                                If isCalib = "YES" Then
                                                    row("RowBgColor") = "#DCFCE7" ' Light Green
                                                    row("RowFgColor") = "#166534" ' Dark Green
                                                Else
                                                    row("RowBgColor") = "#FEE2E2" ' Light Red
                                                    row("RowFgColor") = "#991B1B" ' Dark Red
                                                End If
                                            Next
                                        Else
                                            ' Previous Cycle rules:
                                            ' Received items issued in current cycle -> Light Blue, else -> Grey
                                            Dim issuedControlNos As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                                            If Not String.IsNullOrEmpty(activeCycle) Then
                                                Dim issuedQuery = $"SELECT DISTINCT ControlNo FROM interchangeability WHERE CycleName = '{activeCycle.Replace("'", "''")}' AND Status = 'Issued'"
                                                Dim dtIssued = localSql.ReadDatatable(issuedQuery)
                                                For Each r As DataRow In dtIssued.Rows
                                                    issuedControlNos.Add(r("ControlNo").ToString().Trim())
                                                Next
                                            End If

                                            For Each row As DataRow In mainTable.Rows
                                                Dim ctrlNo = row("control_no").ToString().Trim()
                                                If issuedControlNos.Contains(ctrlNo) Then
                                                    row("RowBgColor") = "#DBEAFE" ' Light Blue
                                                    row("RowFgColor") = "#1E40AF" ' Dark Blue
                                                Else
                                                    row("RowBgColor") = "#F1F5F9" ' Grey
                                                    row("RowFgColor") = "#475569" ' Dark Grey
                                                End If
                                            Next
                                        End If

                                        Return mainTable
                                    End Function)
            AuditDataGrid.ItemsSource = dt.DefaultView
        Catch ex As Exception
            MessageBox.Show("Error loading audit data: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub TabButton_Click(sender As Object, e As RoutedEventArgs)
        Dim clickedButton As Button = DirectCast(sender, Button)

        ' Update Tab Buttons
        BtnInventoryAudit.Tag = If(clickedButton Is BtnInventoryAudit, "Selected", "")
        BtnAuditDashboard.Tag = If(clickedButton Is BtnAuditDashboard, "Selected", "")
        BtnBulk.Tag = If(clickedButton Is BtnBulk, "Selected", "")
        BtnExclusion.Tag = If(clickedButton Is BtnExclusion, "Selected", "")
        BtnSpare.Tag = If(clickedButton Is BtnSpare, "Selected", "")
        BtnAudit.Tag = If(clickedButton Is BtnAudit, "Selected", "")

        ' Switch Views
        InventoryAuditView.Visibility = If(clickedButton Is BtnInventoryAudit, Visibility.Visible, Visibility.Collapsed)
        AuditDashboardView.Visibility = If(clickedButton Is BtnAuditDashboard, Visibility.Visible, Visibility.Collapsed)
        BulkView.Visibility = If(clickedButton Is BtnBulk, Visibility.Visible, Visibility.Collapsed)
        ExclusionView.Visibility = If(clickedButton Is BtnExclusion, Visibility.Visible, Visibility.Collapsed)
        SpareView.Visibility = If(clickedButton Is BtnSpare, Visibility.Visible, Visibility.Collapsed)
        AuditView.Visibility = If(clickedButton Is BtnAudit, Visibility.Visible, Visibility.Collapsed)

        Dim isSwitchingBetweenAuditViews = (clickedButton Is BtnInventoryAudit OrElse clickedButton Is BtnAuditDashboard)

        If clickedButton Is BtnInventoryAudit Then
            LoadInventoryAuditData()
            UpdateLiveScanIndicators()
        ElseIf clickedButton Is BtnAuditDashboard Then
            If ComboAuditCycle.SelectedItem IsNot Nothing AndAlso ComboAuditDashCycle IsNot Nothing Then
                Dim auditCycle = ComboAuditCycle.SelectedItem.ToString()
                If Not auditCycle.Equals(If(ComboAuditDashCycle.SelectedItem IsNot Nothing, ComboAuditDashCycle.SelectedItem.ToString(), ""), StringComparison.OrdinalIgnoreCase) Then
                    ComboAuditDashCycle.SelectedItem = auditCycle
                End If
            End If
            LoadAuditDashboardData()
            UpdateLiveScanIndicators()
        ElseIf clickedButton Is BtnBulk Then
            If SubBulkScanView.Visibility = Visibility.Collapsed AndAlso
               SubControlView.Visibility = Visibility.Collapsed AndAlso
               SubDeptView.Visibility = Visibility.Collapsed AndAlso
               SubDatabaseView.Visibility = Visibility.Collapsed Then
                SubBulkScanView.Visibility = Visibility.Visible
                BtnSubBulkScan.Tag = "Selected"
            End If
        ElseIf clickedButton Is BtnExclusion Then
            If SubExclusionAddView.Visibility = Visibility.Collapsed AndAlso
               SubExclusionRevokeView.Visibility = Visibility.Collapsed Then
                SubExclusionAddView.Visibility = Visibility.Visible
                BtnSubExclusionAdd.Tag = "Selected"
            End If
        ElseIf clickedButton Is BtnSpare Then
            LoadSpareData()
        ElseIf clickedButton Is BtnAudit Then
            LoadAuditData()
        End If

        ' If we are audit scanning and just switching between Inventory Audit and Audit Dashboard, keep scanning alive!
        If _isAuditScanning AndAlso isSwitchingBetweenAuditViews Then
            ' Do not stop scanning
        Else
            StopAllScanning()
        End If
    End Sub

    Private _isDashLoading As Boolean = False

    Private Sub ComboAuditDashFilter_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _isLoading OrElse _isDashLoading Then Return
        If sender Is ComboAuditDashCycle AndAlso ComboAuditDashCycle.SelectedItem IsNot Nothing Then
            Dim selC = ComboAuditDashCycle.SelectedItem.ToString()
            Dim mList = GetMonthsForCycle(selC, New MySQLClass())
            Dim prevSelMonth = If(ComboAuditDashMonth.SelectedItem IsNot Nothing, ComboAuditDashMonth.SelectedItem.ToString(), "All Months")
            ComboAuditDashMonth.Items.Clear()
            ComboAuditDashMonth.Items.Add("All Months")
            For Each m In mList
                ComboAuditDashMonth.Items.Add(m)
            Next
            If ComboAuditDashMonth.Items.Contains(prevSelMonth) Then
                ComboAuditDashMonth.SelectedItem = prevSelMonth
            Else
                ComboAuditDashMonth.SelectedIndex = 0
            End If
        End If
        LoadAuditDashboardData()
    End Sub

    Private Sub BtnRefreshAuditDash_Click(sender As Object, e As RoutedEventArgs)
        LoadAuditDashboardData()
    End Sub

    Private Sub BtnExportAuditDashCsv_Click(sender As Object, e As RoutedEventArgs)
        ExportAuditDashboardCsv()
    End Sub

    Private Async Sub LoadAuditDashboardData()
        Await LoadAuditDashboardDataAsync()
    End Sub

    Public Async Function LoadAuditDashboardDataAsync() As Task
        If _isDashLoading Then Return
        _isDashLoading = True
        Try
            Dim selectedCycle = If(ComboAuditDashCycle.SelectedItem IsNot Nothing, ComboAuditDashCycle.SelectedItem.ToString(), GetCurrentCycleName())
            If String.IsNullOrEmpty(selectedCycle) Then
                _isDashLoading = False
                Return
            End If

            Dim selectedMonth = If(ComboAuditDashMonth.SelectedItem IsNot Nothing, ComboAuditDashMonth.SelectedItem.ToString(), "All Months")
            Dim selectedDept = If(ComboAuditDashDept.SelectedItem IsNot Nothing, ComboAuditDashDept.SelectedItem.ToString(), "All Departments")

            Await Task.Run(Sub()
                               Dim localSql As New MySQLClass()
                               Dim monthCols = GetMonthsForCycle(selectedCycle, localSql)
                               Dim activeMonth = If(monthCols.Contains($"{DateTime.Now:MMM}'{DateTime.Now:yy}"), $"{DateTime.Now:MMM}'{DateTime.Now:yy}", If(monthCols.Count > 0, monthCols(0), "Jul'26"))
                               Dim targetEvalMonth = If(selectedMonth <> "All Months" AndAlso Not String.IsNullOrWhiteSpace(selectedMonth), selectedMonth, activeMonth)

                               ' 1. Fetch Calibration Data across all calibration tables
                               Dim calibDict As New Dictionary(Of String, DataRow)(StringComparer.OrdinalIgnoreCase)
                               Dim calibTables = {"regular_calibration", "new_addition_calibration", "reintroduction_calibration", "temp_issuance_calibration"}
                               For Each tbl In calibTables
                                   Try
                                       Dim dtCalib = localSql.ReadDatatable($"SELECT control_no, instrument_name, status, is_calibrated, calibrated_date, due_date, calibration_status FROM `{tbl}` WHERE CycleName = '{selectedCycle.Replace("'", "''")}'")
                                       For Each cRow As DataRow In dtCalib.Rows
                                           Dim cNo = cRow("control_no").ToString().Trim()
                                           If Not String.IsNullOrEmpty(cNo) AndAlso Not calibDict.ContainsKey(cNo) Then
                                               calibDict(cNo) = cRow
                                           End If
                                       Next
                                   Catch ex As Exception
                                   End Try
                               Next

                               ' Fallback: check calibration tables without Cycle filter for any calibrated records
                               For Each tbl In calibTables
                                   Try
                                       Dim dtFallback = localSql.ReadDatatable($"SELECT control_no, instrument_name, status, is_calibrated, calibrated_date, due_date, calibration_status FROM `{tbl}` WHERE is_calibrated = 'YES' OR UPPER(calibration_status) IN ('PASS', 'OK') OR (calibrated_date IS NOT NULL AND calibrated_date != '')")
                                       For Each cRow As DataRow In dtFallback.Rows
                                           Dim cNo = cRow("control_no").ToString().Trim()
                                           If Not String.IsNullOrEmpty(cNo) AndAlso Not calibDict.ContainsKey(cNo) Then
                                               calibDict(cNo) = cRow
                                           End If
                                       Next
                                   Catch ex As Exception
                                   End Try
                               Next

                               ' 2. Fetch Target Received Tools
                               Dim query As String = $"SELECT ControlNo, InstrumentName, Department, CycleName " &
                                                      $"FROM interchangeability " &
                                                      $"WHERE CycleName = '{selectedCycle.Replace("'", "''")}' AND Status = 'Received' "

                               If selectedDept <> "All Departments" AndAlso Not String.IsNullOrWhiteSpace(selectedDept) Then
                                   query &= $" AND Department = '{selectedDept.Replace("'", "''")}'"
                               End If

                               query &= " ORDER BY ControlNo ASC"

                               Dim dtTools = localSql.ReadDatatable(query)

                               ' 3. Fetch Audit Scans (take latest ScanNo for each month)
                               Dim scanQuery As String = $"SELECT s.ControlNo, s.MonthYear, s.Status, s.ScanNo " &
                                                         $"FROM inventory_audit_scans s " &
                                                         $"INNER JOIN (" &
                                                         $"    SELECT MonthYear, MAX(ScanNo) AS MaxScanNo " &
                                                         $"    FROM inventory_audit_scans " &
                                                         $"    WHERE CycleName = '{selectedCycle.Replace("'", "''")}' " &
                                                         $"    GROUP BY MonthYear" &
                                                         $") latest ON s.MonthYear = latest.MonthYear AND s.ScanNo = latest.MaxScanNo " &
                                                         $"WHERE s.CycleName = '{selectedCycle.Replace("'", "''")}' " &
                                                         $"ORDER BY s.id ASC"

                               Dim dtScans = localSql.ReadDatatable(scanQuery)
                               Dim scanDict As New Dictionary(Of String, String)()
                               For Each sRow As DataRow In dtScans.Rows
                                   Dim key = $"{sRow("ControlNo").ToString().Trim()}_{sRow("MonthYear")}"
                                   scanDict(key) = sRow("Status").ToString()
                               Next

                               ' Calculate Metrics
                               Dim totalTarget = dtTools.Rows.Count
                               Dim availableCount = 0
                               Dim notAvailableCount = 0
                               Dim pendingCount = 0
                               Dim highRiskCount = 0

                               Dim missingCalibList As New List(Of MissingCalibratedToolItem)()
                               Dim deptDict As New Dictionary(Of String, DepartmentAuditSummaryItem)(StringComparer.OrdinalIgnoreCase)
                               Dim gaugeDict As New Dictionary(Of String, GaugeTypeAuditSummaryItem)(StringComparer.OrdinalIgnoreCase)
                               Dim monthAvailDict As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
                               Dim monthNotAvailDict As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)

                               For Each m In monthCols
                                   monthAvailDict(m) = 0
                                   monthNotAvailDict(m) = 0
                               Next

                               For Each row As DataRow In dtTools.Rows
                                   Dim ctrlNo = row("ControlNo").ToString().Trim()
                                   Dim toolName = row("InstrumentName").ToString()
                                   Dim dept = row("Department").ToString()

                                   ' Check calibration info
                                   Dim calRow As DataRow = If(calibDict.ContainsKey(ctrlNo), calibDict(ctrlNo), Nothing)
                                   Dim isCalibStr = If(calRow IsNot Nothing AndAlso calRow("is_calibrated") IsNot DBNull.Value, calRow("is_calibrated").ToString().Trim().ToUpper(), "NO")
                                   Dim calStatus = If(calRow IsNot Nothing AndAlso calRow("calibration_status") IsNot DBNull.Value, calRow("calibration_status").ToString().Trim().ToUpper(), "")
                                   Dim calibDateObj = If(calRow IsNot Nothing, calRow("calibrated_date"), Nothing)
                                   Dim dueDateObj = If(calRow IsNot Nothing, calRow("due_date"), Nothing)

                                   Dim calibDate As String = "-"
                                   If calibDateObj IsNot Nothing AndAlso calibDateObj IsNot DBNull.Value AndAlso Not String.IsNullOrWhiteSpace(calibDateObj.ToString()) Then
                                       Dim dtVal As DateTime
                                       If DateTime.TryParse(calibDateObj.ToString(), dtVal) Then
                                           calibDate = dtVal.ToString("dd/MM/yyyy")
                                       Else
                                           calibDate = calibDateObj.ToString()
                                       End If
                                   End If

                                   Dim dueDate As String = "-"
                                   If dueDateObj IsNot Nothing AndAlso dueDateObj IsNot DBNull.Value AndAlso Not String.IsNullOrWhiteSpace(dueDateObj.ToString()) Then
                                       Dim dtVal As DateTime
                                       If DateTime.TryParse(dueDateObj.ToString(), dtVal) Then
                                           dueDate = dtVal.ToString("dd/MM/yyyy")
                                       Else
                                           dueDate = dueDateObj.ToString()
                                       End If
                                   End If

                                   Dim isCalibrated = (isCalibStr = "YES" OrElse isCalibStr = "1" OrElse isCalibStr = "Y" OrElse calStatus = "PASS" OrElse calStatus = "OK" OrElse (calibDate <> "-" AndAlso Not String.IsNullOrWhiteSpace(calibDate)))

                                   ' Physical verification in selected/active month
                                   Dim statusKey = $"{ctrlNo}_{targetEvalMonth}"
                                   Dim toolStatus = If(scanDict.ContainsKey(statusKey), scanDict(statusKey), "-")

                                   If toolStatus.Equals("Available", StringComparison.OrdinalIgnoreCase) Then
                                       availableCount += 1
                                   ElseIf toolStatus.Equals("Not Available", StringComparison.OrdinalIgnoreCase) Then
                                       notAvailableCount += 1
                                   Else
                                       pendingCount += 1
                                   End If

                                   ' Check Missing Calibrated Instruments: Calibrated but Not Available or unverified
                                   If isCalibrated AndAlso Not toolStatus.Equals("Available", StringComparison.OrdinalIgnoreCase) Then
                                       highRiskCount += 1
                                       missingCalibList.Add(New MissingCalibratedToolItem With {
                                            .ControlNo = ctrlNo,
                                            .InstrumentName = If(calRow IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(calRow("instrument_name").ToString()), calRow("instrument_name").ToString(), toolName),
                                            .Department = dept,
                                            .CycleName = selectedCycle,
                                            .CalibratedDate = calibDate,
                                            .DueDate = dueDate,
                                            .Status = If(toolStatus = "-", "Pending", toolStatus)
                                        })
                                   End If

                                   ' Track monthly counts for trend
                                   For Each m In monthCols
                                       Dim mKey = $"{ctrlNo}_{m}"
                                       If scanDict.ContainsKey(mKey) Then
                                           Dim sVal = scanDict(mKey)
                                           If sVal.Equals("Available", StringComparison.OrdinalIgnoreCase) Then
                                               monthAvailDict(m) += 1
                                           ElseIf sVal.Equals("Not Available", StringComparison.OrdinalIgnoreCase) Then
                                               monthNotAvailDict(m) += 1
                                           End If
                                       End If
                                   Next

                                   ' Department aggregation
                                   If Not String.IsNullOrEmpty(dept) Then
                                       If Not deptDict.ContainsKey(dept) Then
                                           deptDict(dept) = New DepartmentAuditSummaryItem With {.DepartmentName = dept, .TotalCount = 0, .AvailableCount = 0, .NotAvailableCount = 0, .PendingCount = 0}
                                       End If
                                       Dim dItem = deptDict(dept)
                                       dItem.TotalCount += 1
                                       If toolStatus.Equals("Available", StringComparison.OrdinalIgnoreCase) Then
                                           dItem.AvailableCount += 1
                                       ElseIf toolStatus.Equals("Not Available", StringComparison.OrdinalIgnoreCase) Then
                                           dItem.NotAvailableCount += 1
                                       Else
                                           dItem.PendingCount += 1
                                       End If
                                   End If

                                   ' Gauge type aggregation
                                   If Not String.IsNullOrEmpty(toolName) Then
                                       If Not gaugeDict.ContainsKey(toolName) Then
                                           gaugeDict(toolName) = New GaugeTypeAuditSummaryItem With {.GaugeTypeName = toolName, .TotalCount = 0, .AvailableCount = 0, .NotAvailableCount = 0}
                                       End If
                                       Dim gItem = gaugeDict(toolName)
                                       gItem.TotalCount += 1
                                       If toolStatus.Equals("Available", StringComparison.OrdinalIgnoreCase) Then
                                           gItem.AvailableCount += 1
                                       ElseIf toolStatus.Equals("Not Available", StringComparison.OrdinalIgnoreCase) Then
                                           gItem.NotAvailableCount += 1
                                       End If
                                   End If
                               Next

                               ' Calculate percentages
                               For Each d In deptDict.Values
                                   d.CompletionRate = If(d.TotalCount > 0, $"{(d.AvailableCount / CDbl(d.TotalCount) * 100.0):F1}%", "0.0%")
                               Next
                               For Each g In gaugeDict.Values
                                   g.CompletionRate = If(g.TotalCount > 0, $"{(g.AvailableCount / CDbl(g.TotalCount) * 100.0):F1}%", "0.0%")
                               Next

                               Dim completionRate = If(totalTarget > 0, (availableCount / CDbl(totalTarget)) * 100.0, 0.0)

                               ' 1. Status Pie Series
                               Dim pieList As New List(Of ISeries)()
                               If availableCount > 0 Then
                                   pieList.Add(New PieSeries(Of Double) With {
                                       .Values = {CDbl(availableCount)},
                                       .Name = $"Available ({availableCount})",
                                       .Fill = New SolidColorPaint(SKColor.Parse("#16A34A")),
                                       .HoverPushout = 4
                                   })
                               End If
                               If notAvailableCount > 0 Then
                                   pieList.Add(New PieSeries(Of Double) With {
                                       .Values = {CDbl(notAvailableCount)},
                                       .Name = $"Not Available ({notAvailableCount})",
                                       .Fill = New SolidColorPaint(SKColor.Parse("#DC2626")),
                                       .HoverPushout = 4
                                   })
                               End If
                               If pendingCount > 0 Then
                                   pieList.Add(New PieSeries(Of Double) With {
                                       .Values = {CDbl(pendingCount)},
                                       .Name = $"Pending ({pendingCount})",
                                       .Fill = New SolidColorPaint(SKColor.Parse("#94A3B8")),
                                       .HoverPushout = 4
                                   })
                               End If

                               ' 2. Monthly Trend Series
                               Dim trendAvailVals As New List(Of Double)()
                               Dim trendNotAvailVals As New List(Of Double)()
                               Dim trendMonths As New List(Of String)()
                               For Each m In monthCols
                                   trendMonths.Add(m)
                                   trendAvailVals.Add(monthAvailDict(m))
                                   trendNotAvailVals.Add(monthNotAvailDict(m))
                               Next

                               Dim trendSeries As ISeries() = {
                                   New LineSeries(Of Double) With {
                                       .Values = trendAvailVals,
                                       .Name = "Available (Audited)",
                                       .Stroke = New SolidColorPaint(SKColor.Parse("#16A34A"), 3),
                                       .Fill = New SolidColorPaint(SKColor.Parse("#DCFCE7").WithAlpha(90)),
                                       .GeometrySize = 7,
                                       .GeometryStroke = New SolidColorPaint(SKColor.Parse("#16A34A"), 2)
                                   },
                                   New LineSeries(Of Double) With {
                                       .Values = trendNotAvailVals,
                                       .Name = "Not Available",
                                       .Stroke = New SolidColorPaint(SKColor.Parse("#DC2626"), 3),
                                       .Fill = New SolidColorPaint(SKColor.Parse("#FEE2E2").WithAlpha(90)),
                                       .GeometrySize = 7,
                                       .GeometryStroke = New SolidColorPaint(SKColor.Parse("#DC2626"), 2)
                                   }
                               }

                               Dim deptList = deptDict.Values.ToList()
                               Dim gaugeList = gaugeDict.Values.ToList()

                               ' Dispatch to UI
                               Dispatcher.Invoke(Sub()
                                                     _auditDeptData = deptList
                                                     _auditGaugeTypeData = gaugeList

                                                     _auditDashboardVm.TotalAuditableCount = totalTarget
                                                     _auditDashboardVm.AvailableCount = availableCount
                                                     _auditDashboardVm.NotAvailableCount = notAvailableCount
                                                     _auditDashboardVm.PendingCount = pendingCount
                                                     _auditDashboardVm.HighRiskMissingCalibratedCount = highRiskCount
                                                     _auditDashboardVm.CompletionRatePercent = completionRate

                                                     _auditDashboardVm.StatusPieSeries = pieList.ToArray()

                                                     _auditDashboardVm.MonthlyTrendSeries = trendSeries
                                                     _auditDashboardVm.MonthlyTrendXAxes = {New Axis With {.Labels = trendMonths.ToArray(), .TextSize = 11}}

                                                     RenderAuditDepartmentChart()
                                                     RenderAuditGaugeTypeChart()

                                                     _auditDashboardVm.MissingCalibratedTools.Clear()
                                                     For Each item In missingCalibList
                                                         _auditDashboardVm.MissingCalibratedTools.Add(item)
                                                     Next

                                                     _auditDashboardVm.DepartmentSummaryList.Clear()
                                                     For Each item In deptDict.Values.OrderByDescending(Function(x) x.TotalCount)
                                                         _auditDashboardVm.DepartmentSummaryList.Add(item)
                                                     Next
                                                 End Sub)
                           End Sub)
        Catch ex As Exception
            Console.WriteLine("LoadAuditDashboardDataAsync Error: " & ex.Message)
        Finally
            _isDashLoading = False
        End Try
    End Function

    Private Sub RbAuditDeptFilter_Checked(sender As Object, e As RoutedEventArgs)
        RenderAuditDepartmentChart()
    End Sub

    Private Sub RbAuditGaugeFilter_Checked(sender As Object, e As RoutedEventArgs)
        RenderAuditGaugeTypeChart()
    End Sub

    Private Sub RenderAuditDepartmentChart()
        If _auditDashboardVm Is Nothing OrElse _auditDeptData Is Nothing Then Return

        Dim isTop12 = If(RbAuditDeptTop12 IsNot Nothing, RbAuditDeptTop12.IsChecked.GetValueOrDefault(True), True)

        Dim items = _auditDeptData.OrderByDescending(Function(x) x.TotalCount).ToList()
        If isTop12 Then
            items = items.Take(12).ToList()
        End If

        ' Order ascending by TotalCount so largest item renders at top of horizontal chart
        items = items.OrderBy(Function(x) x.TotalCount).ToList()

        Dim deptNames As New List(Of String)()
        Dim deptAvailVals As New List(Of Double)()
        Dim deptNotAvailVals As New List(Of Double)()

        For Each d In items
            deptNames.Add(d.DepartmentName)
            deptAvailVals.Add(d.AvailableCount)
            deptNotAvailVals.Add(d.NotAvailableCount)
        Next

        _auditDashboardVm.DepartmentSeries = {
            New StackedRowSeries(Of Double) With {
                .Values = deptAvailVals,
                .Name = "Available",
                .MaxBarWidth = 15,
                .Fill = New SolidColorPaint(SKColor.Parse("#16A34A"))
            },
            New StackedRowSeries(Of Double) With {
                .Values = deptNotAvailVals,
                .Name = "Not Available",
                .MaxBarWidth = 15,
                .Fill = New SolidColorPaint(SKColor.Parse("#DC2626"))
            }
        }

        _auditDashboardVm.DepartmentYAxes = {
            New Axis With {
                .Labels = deptNames.ToArray(),
                .MinStep = 1,
                .ForceStepToMin = True,
                .TextSize = 11
            }
        }
        _auditDashboardVm.DepartmentXAxes = {
            New Axis With {
                .MinStep = 1,
                .MinLimit = 0,
                .TextSize = 11
            }
        }

        If AuditDeptChart IsNot Nothing Then
            If isTop12 Then
                AuditDeptChart.Height = Double.NaN
            Else
                AuditDeptChart.Height = Math.Max(270, items.Count * 30)
            End If
        End If
    End Sub

    Private Sub RenderAuditGaugeTypeChart()
        If _auditDashboardVm Is Nothing OrElse _auditGaugeTypeData Is Nothing Then Return

        Dim isTop12 = If(RbAuditGaugeTop12 IsNot Nothing, RbAuditGaugeTop12.IsChecked.GetValueOrDefault(True), True)

        Dim items = _auditGaugeTypeData.OrderByDescending(Function(x) x.TotalCount).ToList()
        If isTop12 Then
            items = items.Take(12).ToList()
        End If

        ' Order ascending by TotalCount so largest item renders at top of horizontal chart
        items = items.OrderBy(Function(x) x.TotalCount).ToList()

        Dim gaugeNames As New List(Of String)()
        Dim gaugeAvailVals As New List(Of Double)()
        Dim gaugeNotAvailVals As New List(Of Double)()

        For Each g In items
            gaugeNames.Add(g.GaugeTypeName)
            gaugeAvailVals.Add(g.AvailableCount)
            gaugeNotAvailVals.Add(g.NotAvailableCount)
        Next

        _auditDashboardVm.GaugeTypeSeries = {
            New StackedRowSeries(Of Double) With {
                .Values = gaugeAvailVals,
                .Name = "Available",
                .MaxBarWidth = 15,
                .Fill = New SolidColorPaint(SKColor.Parse("#16A34A"))
            },
            New StackedRowSeries(Of Double) With {
                .Values = gaugeNotAvailVals,
                .Name = "Not Available",
                .MaxBarWidth = 15,
                .Fill = New SolidColorPaint(SKColor.Parse("#DC2626"))
            }
        }

        _auditDashboardVm.GaugeTypeYAxes = {
            New Axis With {
                .Labels = gaugeNames.ToArray(),
                .MinStep = 1,
                .ForceStepToMin = True,
                .TextSize = 11
            }
        }
        _auditDashboardVm.GaugeTypeXAxes = {
            New Axis With {
                .MinStep = 1,
                .MinLimit = 0,
                .TextSize = 11
            }
        }

        If AuditGaugeTypeChart IsNot Nothing Then
            If isTop12 Then
                AuditGaugeTypeChart.Height = Double.NaN
            Else
                AuditGaugeTypeChart.Height = Math.Max(270, items.Count * 30)
            End If
        End If
    End Sub

    Private Sub ExportAuditDashboardCsv()
        Try
            Dim selectedCycle = If(ComboAuditDashCycle.SelectedItem IsNot Nothing, ComboAuditDashCycle.SelectedItem.ToString(), GetCurrentCycleName())
            Dim sfd As New Microsoft.Win32.SaveFileDialog()
            sfd.FileName = $"Inventory_Audit_Dashboard_{selectedCycle.Replace(" ", "_").Replace("'", "")}_{DateTime.Now:yyyyMMdd}.csv"
            sfd.Filter = "CSV files (*.csv)|*.csv|All files (*.*)|*.*"

            If sfd.ShowDialog() = True Then
                Dim sb As New Text.StringBuilder()
                sb.AppendLine("INVENTORY AUDIT DASHBOARD SUMMARY")
                sb.AppendLine($"Cycle,{selectedCycle}")
                sb.AppendLine($"Generated Date,{DateTime.Now:yyyy-MM-dd HH:mm:ss}")
                sb.AppendLine()
                sb.AppendLine("SUMMARY METRICS")
                sb.AppendLine($"Total Auditable Tools,{_auditDashboardVm.TotalAuditableCount}")
                sb.AppendLine($"Physically Verified (Available),{_auditDashboardVm.AvailableCount}")
                sb.AppendLine($"Not Available,{_auditDashboardVm.NotAvailableCount}")
                sb.AppendLine($"Pending Verification,{_auditDashboardVm.PendingCount}")
                sb.AppendLine($"Critical Risk Missing Calibrated,{_auditDashboardVm.HighRiskMissingCalibratedCount}")
                sb.AppendLine($"Overall Completion Rate,{_auditDashboardVm.CompletionRatePercent:F1}%")
                sb.AppendLine()
                sb.AppendLine("DEPARTMENT COMPLIANCE SUMMARY")
                sb.AppendLine("Department,Total,Available,Not Available,Pending,Rate%")
                For Each d In _auditDashboardVm.DepartmentSummaryList
                    sb.AppendLine(String.Format("""{0}"",{1},{2},{3},{4},{5}", d.DepartmentName, d.TotalCount, d.AvailableCount, d.NotAvailableCount, d.PendingCount, d.CompletionRate))
                Next
                sb.AppendLine()
                sb.AppendLine("CRITICAL RISK: MISSING CALIBRATED INSTRUMENTS")
                sb.AppendLine("Control No,Instrument Name,Department,Calibrated Date,Due Date,Status")
                For Each m In _auditDashboardVm.MissingCalibratedTools
                    sb.AppendLine(String.Format("""{0}"",""{1}"",""{2}"",""{3}"",""{4}"",""{5}""", m.ControlNo, m.InstrumentName, m.Department, m.CalibratedDate, m.DueDate, m.Status))
                Next

                IO.File.WriteAllText(sfd.FileName, sb.ToString(), Text.Encoding.UTF8)
                MessageBox.Show("Inventory Audit Dashboard CSV exported successfully!", "Export CSV", MessageBoxButton.OK, MessageBoxImage.Information)
            End If
        Catch ex As Exception
            MessageBox.Show("Error exporting CSV: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private _isAuditLoading As Boolean = False

    Private Sub ComboAuditCycle_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _isLoading OrElse _isAuditLoading OrElse ComboAuditCycle.SelectedItem Is Nothing Then Return
        LoadInventoryAuditData()
        RefreshActiveAuditScanInfo()
    End Sub

    Private Sub TxtAuditControlNo_KeyDown(sender As Object, e As Input.KeyEventArgs)
        If e.Key = Input.Key.Enter Then
            LoadInventoryAuditData()
        End If
    End Sub

    Private Sub BtnAuditControlSearch_Click(sender As Object, e As RoutedEventArgs)
        LoadInventoryAuditData()
    End Sub

    Private Sub RefreshActiveAuditScanInfo()
        Try
            Dim selectedCycle = If(ComboAuditCycle.SelectedItem IsNot Nothing, ComboAuditCycle.SelectedItem.ToString(), GetCurrentCycleName())
            If String.IsNullOrEmpty(selectedCycle) Then Return

            Dim localSql As New MySQLClass()
            Dim monthCols = GetMonthsForCycle(selectedCycle, localSql)
            Dim currentMonthStr = $"{DateTime.Now:MMM}'{DateTime.Now:yy}"
            Dim targetMonth = If(monthCols.Contains(currentMonthStr), currentMonthStr, If(monthCols.Count > 0, monthCols(0), currentMonthStr))

            Dim info = localSql.GetActiveAuditScanInfo(selectedCycle, targetMonth)
            If info.HasScans Then
                _activeAuditScanNo = info.ActiveScanNo
                _isActiveScanSubmitted = info.IsSubmitted
            Else
                _activeAuditScanNo = 1
                _isActiveScanSubmitted = False
            End If

            UpdateAuditScanInfoLabel()
        Catch ex As Exception
            Console.WriteLine("RefreshActiveAuditScanInfo Error: " & ex.Message)
        End Try
    End Sub

    Private Sub UpdateAuditScanInfoLabel()
        Try
            If TxtAuditScanNoLabel Is Nothing Then Return

            Dim selectedCycle = If(ComboAuditCycle.SelectedItem IsNot Nothing, ComboAuditCycle.SelectedItem.ToString(), GetCurrentCycleName())
            Dim localSql As New MySQLClass()
            Dim monthCols = GetMonthsForCycle(selectedCycle, localSql)
            Dim currentMonthStr = $"{DateTime.Now:MMM}'{DateTime.Now:yy}"
            Dim targetMonth = If(monthCols.Contains(currentMonthStr), currentMonthStr, If(monthCols.Count > 0, monthCols(0), currentMonthStr))

            Dim displayMonth = targetMonth
            Try
                Dim p = targetMonth.Split("'"c)(0)
                Dim mDate = DateTime.ParseExact(p, "MMM", System.Globalization.CultureInfo.InvariantCulture)
                displayMonth = mDate.ToString("MMMM")
            Catch
            End Try

            Dim scanNoToDisplay = _activeAuditScanNo
            TxtAuditScanNoLabel.Text = $"{displayMonth}, Scan : {scanNoToDisplay}"

            If TxtAuditScanStatusBadge IsNot Nothing AndAlso BadgeAuditScanStatusPill IsNot Nothing Then
                If _isAuditScanning Then
                    TxtAuditScanStatusBadge.Text = "Live Scanning"
                    TxtAuditScanStatusBadge.Foreground = New SolidColorBrush(CType(ColorConverter.ConvertFromString("#15803D"), Color))
                    BadgeAuditScanStatusPill.Background = New SolidColorBrush(CType(ColorConverter.ConvertFromString("#DCFCE7"), Color))
                ElseIf _isActiveScanSubmitted Then
                    TxtAuditScanStatusBadge.Text = "Submitted"
                    TxtAuditScanStatusBadge.Foreground = New SolidColorBrush(CType(ColorConverter.ConvertFromString("#475569"), Color))
                    BadgeAuditScanStatusPill.Background = New SolidColorBrush(CType(ColorConverter.ConvertFromString("#F1F5F9"), Color))
                ElseIf _sessionScannedAuditControls.Count > 0 Then
                    TxtAuditScanStatusBadge.Text = "Paused"
                    TxtAuditScanStatusBadge.Foreground = New SolidColorBrush(CType(ColorConverter.ConvertFromString("#B45309"), Color))
                    BadgeAuditScanStatusPill.Background = New SolidColorBrush(CType(ColorConverter.ConvertFromString("#FEF3C7"), Color))
                Else
                    TxtAuditScanStatusBadge.Text = "Ready"
                    TxtAuditScanStatusBadge.Foreground = New SolidColorBrush(CType(ColorConverter.ConvertFromString("#1E40AF"), Color))
                    BadgeAuditScanStatusPill.Background = New SolidColorBrush(CType(ColorConverter.ConvertFromString("#DBEAFE"), Color))
                End If
            End If
        Catch ex As Exception
            Console.WriteLine("UpdateAuditScanInfoLabel Error: " & ex.Message)
        End Try
    End Sub

    Private Sub BtnInventoryAuditScan_Click(sender As Object, e As RoutedEventArgs)
        If _isBulkScanning OrElse _isAuditScanning Then
            StopAllScanning()
        Else
            Dim cycleText = If(ComboAuditCycle.SelectedItem IsNot Nothing, ComboAuditCycle.SelectedItem.ToString(), GetCurrentCycleName())
            Dim localSql As New MySQLClass()
            Dim monthCols = GetMonthsForCycle(cycleText, localSql)
            Dim currentMonthStr = $"{DateTime.Now:MMM}'{DateTime.Now:yy}"
            Dim targetMonth = If(monthCols.Contains(currentMonthStr), currentMonthStr, If(monthCols.Count > 0, monthCols(0), currentMonthStr))

            Dim displayMonth = targetMonth
            Try
                Dim p = targetMonth.Split("'"c)(0)
                Dim mDate = DateTime.ParseExact(p, "MMM", System.Globalization.CultureInfo.InvariantCulture)
                displayMonth = mDate.ToString("MMMM")
            Catch
            End Try

            ' Check if previous scan was submitted -> increment to next ScanNo
            Dim info = localSql.GetActiveAuditScanInfo(cycleText, targetMonth)
            If info.HasScans AndAlso info.IsSubmitted Then
                _activeAuditScanNo = info.ActiveScanNo + 1
                _isActiveScanSubmitted = False
            ElseIf info.HasScans Then
                _activeAuditScanNo = info.ActiveScanNo
                _isActiveScanSubmitted = False
            Else
                _activeAuditScanNo = 1
                _isActiveScanSubmitted = False
            End If

            Dim promptMsg As String
            If Not String.IsNullOrEmpty(cycleText) Then
                promptMsg = $"Are you sure you want to start the Inventory Audit scan for cycle '{cycleText}', month '{displayMonth}' (Scan No: {_activeAuditScanNo})?"
            Else
                promptMsg = $"Are you sure you want to start the Inventory Audit scan for month '{displayMonth}' (Scan No: {_activeAuditScanNo})?"
            End If

            Dim result = MessageBox.Show(promptMsg, "Start Scan", MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No)
            If result <> MessageBoxResult.Yes Then
                Return
            End If

            Dim isGunScan = If(RbInventoryAuditGun IsNot Nothing, RbInventoryAuditGun.IsChecked.GetValueOrDefault(True), True)
            _isAuditScanning = True
            StartScanning(BtnInventoryAuditScan, isGunScan:=isGunScan)
            UpdateLiveScanIndicators()
            UpdateAuditScanInfoLabel()
        End If
    End Sub

    Private Async Sub BtnInventoryAuditSubmit_Click(sender As Object, e As RoutedEventArgs)
        Try
            If _isAuditScanning Then
                StopAllScanning()
            End If

            Dim selectedCycle = If(ComboAuditCycle.SelectedItem IsNot Nothing, ComboAuditCycle.SelectedItem.ToString(), GetCurrentCycleName())
            If String.IsNullOrEmpty(selectedCycle) Then
                MessageBox.Show("Please select a valid cycle before submitting.", "Submit Scan Data", MessageBoxButton.OK, MessageBoxImage.Warning)
                Return
            End If

            Dim localSql As New MySQLClass()
            Dim monthCols = GetMonthsForCycle(selectedCycle, localSql)
            Dim currentMonthStr = $"{DateTime.Now:MMM}'{DateTime.Now:yy}"
            Dim targetMonth = If(monthCols.Contains(currentMonthStr), currentMonthStr, If(monthCols.Count > 0, monthCols(0), currentMonthStr))

            Dim displayMonth = targetMonth
            Try
                Dim p = targetMonth.Split("'"c)(0)
                Dim mDate = DateTime.ParseExact(p, "MMM", System.Globalization.CultureInfo.InvariantCulture)
                displayMonth = mDate.ToString("MMMM")
            Catch
            End Try

            Dim currentScanNo = _activeAuditScanNo
            Dim confirmMsg = $"Are you sure you want to submit scan data for cycle '{selectedCycle}', month '{displayMonth}' (Scan No: {currentScanNo})?" & vbCrLf & vbCrLf &
                             $"This will finalize Scan No: {currentScanNo}. Any unscanned received tools for this month will be recorded as 'Not Available'."

            Dim result = MessageBox.Show(confirmMsg, "Submit Scan Data", MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No)
            If result <> MessageBoxResult.Yes Then
                Return
            End If

            Dim currentUser = ProjectSettings.Current.Username

            Dim success = Await Task.Run(Function()
                                             Return localSql.SubmitAuditScanSession(selectedCycle, targetMonth, currentScanNo, currentUser)
                                         End Function)

            If success Then
                _isActiveScanSubmitted = True
                _sessionScannedAuditControls.Clear()
                LoadInventoryAuditData()
                If AuditDashboardView.Visibility = Visibility.Visible Then
                    LoadAuditDashboardData()
                End If
                UpdateAuditScanInfoLabel()
                MessageBox.Show($"Scan data for month '{displayMonth}' (Scan No: {currentScanNo}) submitted successfully!" & vbCrLf & vbCrLf & $"The next scan session for {displayMonth} will start as Scan No: {currentScanNo + 1}.", "Submission Successful", MessageBoxButton.OK, MessageBoxImage.Information)
            Else
                MessageBox.Show("Failed to submit scan data. Please check database connection.", "Error", MessageBoxButton.OK, MessageBoxImage.Error)
            End If
        Catch ex As Exception
            MessageBox.Show("Error submitting scan data: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnAuditDashStopScan_Click(sender As Object, e As RoutedEventArgs)
        StopAllScanning()
    End Sub



    Private Function GetMonthsForCycle(cycleName As String, localSql As MySQLClass) As List(Of String)
        Dim monthList As New List(Of String)()
        Try
            Dim startDate As DateTime = DateTime.MinValue
            Dim endDate As DateTime = DateTime.MinValue

            If cycleName.IndexOf("Green", StringComparison.OrdinalIgnoreCase) >= 0 Then
                Dim gs = localSql.GetConfigValue("GreenCycleStart")
                Dim ge = localSql.GetConfigValue("GreenCycleEnd")
                DateTime.TryParse(gs, startDate)
                DateTime.TryParse(ge, endDate)
            ElseIf cycleName.IndexOf("Yellow", StringComparison.OrdinalIgnoreCase) >= 0 Then
                Dim ys = localSql.GetConfigValue("YellowCycleStart")
                Dim ye = localSql.GetConfigValue("YellowCycleEnd")
                DateTime.TryParse(ys, startDate)
                DateTime.TryParse(ye, endDate)
            End If

            If startDate <> DateTime.MinValue AndAlso endDate <> DateTime.MinValue AndAlso endDate >= startDate Then
                Dim curr = New DateTime(startDate.Year, startDate.Month, 1)
                Dim endMonth = New DateTime(endDate.Year, endDate.Month, 1)
                While curr <= endMonth
                    monthList.Add($"{curr:MMM}'{curr:yy}")
                    curr = curr.AddMonths(1)
                End While
            Else
                ' Fallback: Parse month/year from cycle name e.g. "Jul'26 Green Cycle"
                Dim parts = cycleName.Split(" "c)
                If parts.Length >= 1 Then
                    Dim subParts = parts(0).Split("'"c)
                    If subParts.Length = 2 Then
                        Dim monthNum = DateTime.ParseExact(subParts(0), "MMM", System.Globalization.CultureInfo.InvariantCulture).Month
                        Dim yearNum = Integer.Parse("20" & subParts(1))
                        Dim curr = New DateTime(yearNum, monthNum, 1)
                        For i As Integer = 0 To 5
                            Dim nextM = curr.AddMonths(i)
                            monthList.Add($"{nextM:MMM}'{nextM:yy}")
                        Next
                    End If
                End If
            End If
        Catch ex As Exception
            Console.WriteLine("GetMonthsForCycle error: " & ex.Message)
        End Try

        If monthList.Count = 0 Then
            monthList.Add("Jul'26")
            monthList.Add("Aug'26")
            monthList.Add("Sep'26")
            monthList.Add("Oct'26")
            monthList.Add("Nov'26")
            monthList.Add("Dec'26")
        End If

        Return monthList
    End Function

    Private Async Sub ProcessAuditTagScanned(rfid As String)
        Dim cleanTag = rfid.Replace(" ", "").ToUpper().Replace("'", "''")
        Dim selectedCycle = If(ComboAuditCycle.SelectedItem IsNot Nothing, ComboAuditCycle.SelectedItem.ToString(), GetCurrentCycleName())
        If String.IsNullOrEmpty(selectedCycle) Then Return

        Await Task.Run(Sub()
                           Dim localSql As New MySQLClass()

                           ' Match scanned tag or control no in interchangeability (only if Received)
                           Dim dtMatch = localSql.ReadDatatable($"SELECT ControlNo, RFID_tag FROM interchangeability WHERE CycleName = '{selectedCycle.Replace("'", "''")}' AND Status = 'Received' AND (ControlNo = '{cleanTag}' OR RFID_tag = '{cleanTag}' OR UPPER(REPLACE(RFID_tag, ' ', '')) = '{cleanTag}') ORDER BY id DESC LIMIT 1")

                           If dtMatch.Rows.Count > 0 Then
                               Dim ctrlNo = dtMatch.Rows(0)("ControlNo").ToString()
                               Dim tagVal = dtMatch.Rows(0)("RFID_tag").ToString()
                               Dim currentUser = ProjectSettings.Current.Username

                               ' Determine active month column based on cycle dates configured in Settings
                               Dim monthCols = GetMonthsForCycle(selectedCycle, localSql)
                               Dim currentMonthStr = $"{DateTime.Now:MMM}'{DateTime.Now:yy}"
                               Dim targetMonth = If(monthCols.Contains(currentMonthStr), currentMonthStr, monthCols(0))

                               ' Check if already recorded in this active scan session
                               If _sessionScannedAuditControls.Contains(ctrlNo) Then
                                   ' Already recorded for this session -> skip inserting duplicates
                                   Return
                               End If

                               ' Track this control number as detected in the active scan session
                               _sessionScannedAuditControls.Add(ctrlNo)

                               ' Save scan silently into DB (only 1 time per session) with active ScanNo
                               localSql.UpsertInventoryAuditScan(ctrlNo, selectedCycle, targetMonth, "Available", tagVal, currentUser, scanNo:=_activeAuditScanNo, isSubmitted:=False)

                               ' Update UI cell in real time without any popups/banners
                               Dispatcher.Invoke(Sub()
                                                     Dim dv As DataView = TryCast(DgInventoryAudit.ItemsSource, DataView)
                                                     If dv IsNot Nothing Then
                                                         For Each rowView As DataRowView In dv
                                                             If rowView("Control No").ToString().Equals(ctrlNo, StringComparison.OrdinalIgnoreCase) Then
                                                                 If dv.Table.Columns.Contains(targetMonth) Then
                                                                     rowView(targetMonth) = "Available"
                                                                 End If
                                                                 Exit For
                                                             End If
                                                         Next
                                                     End If

                                                     ' Update badge / status
                                                     UpdateAuditScanInfoLabel()

                                                     ' Live update Audit Dashboard
                                                     ScheduleLiveDashboardRefresh()
                                                 End Sub)
                           End If
                       End Sub)
    End Sub

    ' Fire-and-forget wrapper — used by button clicks and sub-tab switches
    Private Async Sub LoadInventoryAuditData()
        Await LoadInventoryAuditDataAsync()
    End Sub

    ' Awaitable version — called from Page_Loaded so it can be properly sequenced
    Private Async Function LoadInventoryAuditDataAsync() As Task
        If _isAuditLoading Then Return
        _isAuditLoading = True
        Try
            Dim selectedCycle = If(ComboAuditCycle.SelectedItem IsNot Nothing, ComboAuditCycle.SelectedItem.ToString(), GetCurrentCycleName())
            If String.IsNullOrEmpty(selectedCycle) Then
                _isAuditLoading = False
                Return
            End If

            Dim searchFilter = TxtAuditControlNo.Text.Trim()

            Dim dtResult As DataTable = Await Task.Run(Function()
                                                           Dim localSql As New MySQLClass()

                                                           ' Dynamically calculate month columns for the selected cycle from settings date range
                                                           Dim monthCols = GetMonthsForCycle(selectedCycle, localSql)
                                                           Dim dtRes As New DataTable()
                                                           dtRes.Columns.Add("S.no", GetType(Integer))
                                                           dtRes.Columns.Add("Control No", GetType(String))
                                                           dtRes.Columns.Add("Gauge Type", GetType(String))
                                                           dtRes.Columns.Add("Dept", GetType(String))
                                                           dtRes.Columns.Add("Status", GetType(String))
                                                           dtRes.Columns.Add("IsCalibrated", GetType(String))

                                                           For Each mCol In monthCols
                                                               dtRes.Columns.Add(mCol, GetType(String))
                                                           Next

                                                           ' Fetch calibration lookup across all calibration tables
                                                           Dim calibSet As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                                                           For Each tbl In {"regular_calibration", "new_addition_calibration", "reintroduction_calibration", "temp_issuance_calibration"}
                                                               Try
                                                                   Dim dtCalib = localSql.ReadDatatable($"SELECT control_no, is_calibrated, calibration_status, calibrated_date FROM `{tbl}` WHERE CycleName = '{selectedCycle.Replace("'", "''")}'")
                                                                   For Each cRow As DataRow In dtCalib.Rows
                                                                       Dim cNo = cRow("control_no").ToString().Trim()
                                                                       Dim isCalStr = cRow("is_calibrated").ToString().Trim().ToUpper()
                                                                       Dim calSt = cRow("calibration_status").ToString().Trim().ToUpper()
                                                                       Dim hasDate = (cRow("calibrated_date") IsNot DBNull.Value AndAlso Not String.IsNullOrWhiteSpace(cRow("calibrated_date").ToString()))
                                                                       If isCalStr = "YES" OrElse isCalStr = "1" OrElse isCalStr = "Y" OrElse calSt = "PASS" OrElse calSt = "OK" OrElse hasDate Then
                                                                           calibSet.Add(cNo)
                                                                       End If
                                                                   Next
                                                               Catch ex As Exception
                                                               End Try
                                                           Next

                                                           ' Fallback: also check all calibrated tools across tables without CycleName restriction
                                                           For Each tbl In {"regular_calibration", "new_addition_calibration", "reintroduction_calibration", "temp_issuance_calibration"}
                                                               Try
                                                                   Dim dtFallback = localSql.ReadDatatable($"SELECT control_no FROM `{tbl}` WHERE is_calibrated = 'YES' OR UPPER(calibration_status) IN ('PASS', 'OK') OR (calibrated_date IS NOT NULL AND calibrated_date != '')")
                                                                   For Each cRow As DataRow In dtFallback.Rows
                                                                       Dim cNo = cRow("control_no").ToString().Trim()
                                                                       If Not String.IsNullOrEmpty(cNo) Then calibSet.Add(cNo)
                                                                   Next
                                                               Catch ex As Exception
                                                               End Try
                                                           Next

                                                           ' Query ONLY Received items from interchangeability for selected cycle
                                                           Dim query As String = $"SELECT ControlNo, " &
                                                                                 $"InstrumentName, " &
                                                                                 $"Department, " &
                                                                                 $"Status " &
                                                                                 $"FROM interchangeability " &
                                                                                 $"WHERE CycleName = '{selectedCycle.Replace("'", "''")}' AND Status = 'Received' "

                                                           If Not String.IsNullOrEmpty(searchFilter) Then
                                                               query &= $" AND (ControlNo LIKE '%{searchFilter.Replace("'", "''")}%' OR InstrumentName LIKE '%{searchFilter.Replace("'", "''")}%')"
                                                           End If

                                                           query &= " ORDER BY ControlNo ASC"

                                                           Dim dtMaster = localSql.ReadDatatable(query)

                                                           ' 3. Fetch Audit Scans (take latest ScanNo for each month)
                                                           Dim scanQuery As String = $"SELECT s.ControlNo, s.MonthYear, s.Status, s.ScanNo " &
                                                                                     $"FROM inventory_audit_scans s " &
                                                                                     $"INNER JOIN (" &
                                                                                     $"    SELECT MonthYear, MAX(ScanNo) AS MaxScanNo " &
                                                                                     $"    FROM inventory_audit_scans " &
                                                                                     $"    WHERE CycleName = '{selectedCycle.Replace("'", "''")}' " &
                                                                                     $"    GROUP BY MonthYear" &
                                                                                     $") latest ON s.MonthYear = latest.MonthYear AND s.ScanNo = latest.MaxScanNo " &
                                                                                     $"WHERE s.CycleName = '{selectedCycle.Replace("'", "''")}' " &
                                                                                     $"ORDER BY s.id ASC"

                                                           Dim dtScans = localSql.ReadDatatable(scanQuery)
                                                           Dim statusDict As New Dictionary(Of String, String)()
                                                           For Each sRow As DataRow In dtScans.Rows
                                                               Dim key = $"{sRow("ControlNo").ToString().Trim()}_{sRow("MonthYear")}"
                                                               statusDict(key) = sRow("Status").ToString()
                                                           Next

                                                           Dim sNo As Integer = 1
                                                           For Each mRow As DataRow In dtMaster.Rows
                                                               Dim ctrlNo = mRow("ControlNo").ToString().Trim()
                                                               Dim gaugeType = mRow("InstrumentName").ToString()
                                                               Dim dept = mRow("Department").ToString()
                                                               Dim status = mRow("Status").ToString()
                                                               Dim isCalibrated = calibSet.Contains(ctrlNo)

                                                               Dim newRow = dtRes.NewRow()
                                                               newRow("S.no") = sNo
                                                               newRow("Control No") = ctrlNo
                                                               newRow("Gauge Type") = gaugeType
                                                               newRow("Dept") = dept
                                                               newRow("Status") = status
                                                               newRow("IsCalibrated") = If(isCalibrated, "YES", "NO")

                                                               For Each mCol In monthCols
                                                                   Dim key = $"{ctrlNo}_{mCol}"
                                                                   If statusDict.ContainsKey(key) Then
                                                                       newRow(mCol) = statusDict(key)
                                                                   Else
                                                                       newRow(mCol) = "-"
                                                                   End If
                                                               Next

                                                               dtRes.Rows.Add(newRow)
                                                               sNo += 1
                                                           Next

                                                           Return dtRes
                                                       End Function)

            DgInventoryAudit.ItemsSource = dtResult.DefaultView
            RefreshActiveAuditScanInfo()
        Catch ex As Exception
            Console.WriteLine("LoadInventoryAuditData Error: " & ex.Message)
        Finally
            _isAuditLoading = False
        End Try
    End Function

    Private Sub DgInventoryAudit_AutoGeneratingColumn(sender As Object, e As DataGridAutoGeneratingColumnEventArgs)
        If e.PropertyName = "IsCalibrated" Then
            e.Cancel = True
            Return
        End If

        If e.PropertyName = "S.no" Then
            e.Column.Width = New DataGridLength(60)
        ElseIf e.PropertyName = "Control No" Then
            e.Column.Width = New DataGridLength(130)
        ElseIf e.PropertyName = "Gauge Type" Then
            e.Column.Width = New DataGridLength(180)
        ElseIf e.PropertyName = "Dept" Then
            e.Column.Width = New DataGridLength(140)
        ElseIf e.PropertyName = "Status" Then
            e.Column.Width = New DataGridLength(110)
        Else
            e.Column.Width = New DataGridLength(100)

            ' 1. Foreground Text Styling (Text stays Red for Not Available, Green for Calibrated Available)
            Dim textBlockStyle As New Style(GetType(TextBlock))
            textBlockStyle.Setters.Add(New Setter(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center))
            textBlockStyle.Setters.Add(New Setter(TextBlock.PaddingProperty, New Thickness(12, 0, 12, 0)))
            textBlockStyle.Setters.Add(New Setter(TextBlock.FontWeightProperty, FontWeights.SemiBold))

            Dim fgBinding As New MultiBinding()
            fgBinding.Converter = New AuditCellForegroundConverter()
            fgBinding.Bindings.Add(New Binding(e.PropertyName))
            fgBinding.Bindings.Add(New Binding("IsCalibrated"))
            textBlockStyle.Setters.Add(New Setter(TextBlock.ForegroundProperty, fgBinding))

            DirectCast(e.Column, DataGridTextColumn).ElementStyle = textBlockStyle

            ' 2. Cell Background Styling (Cell goes Yellow when Not Available AND Calibrated)
            Dim cellStyle As New Style(GetType(DataGridCell))
            cellStyle.Setters.Add(New Setter(DataGridCell.BorderThicknessProperty, New Thickness(0)))

            Dim bgBinding As New MultiBinding()
            bgBinding.Converter = New AuditCellBackgroundConverter()
            bgBinding.Bindings.Add(New Binding(e.PropertyName))
            bgBinding.Bindings.Add(New Binding("IsCalibrated"))
            cellStyle.Setters.Add(New Setter(DataGridCell.BackgroundProperty, bgBinding))

            e.Column.CellStyle = cellStyle
        End If
    End Sub

    Private Sub BtnAuditExportCsv_Click(sender As Object, e As RoutedEventArgs)
        Try
            Dim selectedCycle = If(ComboAuditCycle.SelectedItem IsNot Nothing, ComboAuditCycle.SelectedItem.ToString(), GetCurrentCycleName())
            Dim localSql As New MySQLClass()

            Dim query As String = "SELECT " &
                "s.id AS `Scan ID`, " &
                "s.ControlNo AS `Control No`, " &
                "COALESCE(i.InstrumentName, '') AS `Gauge Type`, " &
                "COALESCE(i.Department, '') AS `Dept`, " &
                "s.CycleName AS `Cycle`, " &
                "s.MonthYear AS `Month`, " &
                "s.ScanNo AS `Scan No`, " &
                "s.Status AS `Status`, " &
                "IF(s.IsSubmitted = 1, 'Yes', 'No') AS `Submitted`, " &
                "DATE_FORMAT(s.ScannedDate, '%Y-%m-%d %H:%i:%s') AS `Scanned Date`, " &
                "COALESCE(s.ScannedBy, 'System') AS `Scanned By`, " &
                "COALESCE(s.RFIDTag, '') AS `RFID Tag` " &
                "FROM inventory_audit_scans s " &
                "LEFT JOIN (SELECT ControlNo, CycleName, MAX(COALESCE(InstrumentName, '')) AS InstrumentName, MAX(COALESCE(Department, '')) AS Department FROM interchangeability GROUP BY ControlNo, CycleName) i " &
                "ON s.ControlNo = i.ControlNo AND s.CycleName = i.CycleName "

            If Not String.IsNullOrEmpty(selectedCycle) Then
                query &= $"WHERE s.CycleName = '{selectedCycle.Replace("'", "''")}' "
            End If

            query &= "ORDER BY s.id DESC"

            Dim dt = localSql.ReadDatatable(query)
            If dt Is Nothing OrElse dt.Rows.Count = 0 Then
                MessageBox.Show("No scan history records available to export.", "Export CSV", MessageBoxButton.OK, MessageBoxImage.Information)
                Return
            End If

            Dim sfd As New Microsoft.Win32.SaveFileDialog()
            sfd.Filter = "CSV Files (*.csv)|*.csv"
            sfd.FileName = $"Inventory_Audit_History_{DateTime.Now:yyyyMMdd_HHmmss}.csv"

            If sfd.ShowDialog() = True Then
                Dim sb As New System.Text.StringBuilder()

                Dim cols = dt.Columns.Cast(Of DataColumn)().Select(Function(c) $"""{c.ColumnName}""")
                sb.AppendLine(String.Join(",", cols))

                For Each row As DataRow In dt.Rows
                    Dim fields = row.ItemArray.Select(Function(field) $"""{field.ToString().Replace("""", """""")}""")
                    sb.AppendLine(String.Join(",", fields))
                Next

                System.IO.File.WriteAllText(sfd.FileName, sb.ToString(), System.Text.Encoding.UTF8)
                MessageBox.Show($"Exported {dt.Rows.Count} scan history records successfully!", "Export CSV", MessageBoxButton.OK, MessageBoxImage.Information)
            End If
        Catch ex As Exception
            MessageBox.Show("Error exporting CSV: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub


    Private Sub LoadSpareData()
        _spareItems.Clear()
        Dim dt = _mySql.GetSpareItems()
        For Each row As DataRow In dt.Rows
            Dim ctrlNo = row("ControlNo").ToString()
            Dim rfid = row("RFIDTag").ToString()
            Dim instrName = row("InstrumentName").ToString()
            Dim itemType = row("ItemType").ToString()
            Dim dept = row("Department").ToString()
            Dim color = row("Color").ToString()
            Dim cycle = row("CycleName").ToString()
            Dim status = row("Status").ToString()
            Dim aDate = If(row("ActionDate") Is DBNull.Value, "", Convert.ToDateTime(row("ActionDate")).ToString("dd/MM/yy"))
            Dim aTime = row("ActionTime").ToString()
            Dim isCalib = row("is_calibrated").ToString()
            Dim calibDate = If(row("calibrated_date") Is DBNull.Value, "", Convert.ToDateTime(row("calibrated_date")).ToString("dd/MM/yyyy"))
            Dim calibStatus = row("calibration_status").ToString()

            _spareItems.Add(New SearchItem With {
                .RfidTag = FormatRfidWithSpacesIfNeeded(rfid),
                .ControlNo = ctrlNo,
                .InstrumentName = instrName,
                .CycleName = cycle,
                .Department = dept,
                .Color = color,
                .Status = status,
                .ActionDate = aDate,
                .ActionTime = aTime,
                .IsCalibrated = isCalib,
                .CalibratedDate = calibDate,
                .CalibrationStatus = calibStatus,
                .Found = "No" ' Mark as not scanned yet
            })
        Next

        If BtnRemoveSpare IsNot Nothing Then
            BtnRemoveSpare.IsEnabled = False
        End If
    End Sub

    Private Sub SubTabButton_Click(sender As Object, e As RoutedEventArgs)
        Dim clickedButton As Button = DirectCast(sender, Button)

        ' Update Sub-tab Buttons
        BtnSubBulkScan.Tag = If(clickedButton Is BtnSubBulkScan, "Selected", "")
        BtnSubControl.Tag = If(clickedButton Is BtnSubControl, "Selected", "")
        BtnSubDept.Tag = If(clickedButton Is BtnSubDept, "Selected", "")
        BtnSubDatabase.Tag = If(clickedButton Is BtnSubDatabase, "Selected", "")
        BtnSubCalibAudit.Tag = If(clickedButton Is BtnSubCalibAudit, "Selected", "")
        If BtnSubExclusionAdd IsNot Nothing Then BtnSubExclusionAdd.Tag = If(clickedButton Is BtnSubExclusionAdd, "Selected", "")
        If BtnSubExclusionRevoke IsNot Nothing Then BtnSubExclusionRevoke.Tag = If(clickedButton Is BtnSubExclusionRevoke, "Selected", "")

        ' Switch Sub-views
        SubBulkScanView.Visibility = If(clickedButton Is BtnSubBulkScan, Visibility.Visible, Visibility.Collapsed)
        SubControlView.Visibility = If(clickedButton Is BtnSubControl, Visibility.Visible, Visibility.Collapsed)
        SubDeptView.Visibility = If(clickedButton Is BtnSubDept, Visibility.Visible, Visibility.Collapsed)
        SubDatabaseView.Visibility = If(clickedButton Is BtnSubDatabase, Visibility.Visible, Visibility.Collapsed)
        SubCalibAuditView.Visibility = If(clickedButton Is BtnSubCalibAudit, Visibility.Visible, Visibility.Collapsed)
        If SubExclusionAddView IsNot Nothing Then SubExclusionAddView.Visibility = If(clickedButton Is BtnSubExclusionAdd, Visibility.Visible, Visibility.Collapsed)
        If SubExclusionRevokeView IsNot Nothing Then
            SubExclusionRevokeView.Visibility = If(clickedButton Is BtnSubExclusionRevoke, Visibility.Visible, Visibility.Collapsed)
            If clickedButton Is BtnSubExclusionRevoke Then
                LoadRevokeExclusionList()
            End If
        End If

        StopAllScanning()
    End Sub

    Private Sub BtnScanning_Click(sender As Object, e As RoutedEventArgs)
        Dim scanButton As Button = TryCast(sender, Button)
        If scanButton Is Nothing Then Return

        Dim isGunScan As Boolean = True
        If scanButton Is BtnBulkScan Then
            isGunScan = RbBulkScanGun.IsChecked.GetValueOrDefault()
        ElseIf scanButton Is BtnControlScan Then
            ' Mandatory check for Control Wise tab
            If SubControlView.Visibility = Visibility.Visible AndAlso _controlWiseItems.Count = 0 Then
                MessageBox.Show("Please add at least one Control Number before scanning.", "List Empty", MessageBoxButton.OK, MessageBoxImage.Warning)
                Return
            End If
            isGunScan = RbControlGun.IsChecked.GetValueOrDefault()
        ElseIf scanButton Is BtnDeptScan Then
            isGunScan = RbDeptGun.IsChecked.GetValueOrDefault()
        ElseIf scanButton Is BtnDatabaseScan Then
            ' Mandatory check for Instrument/Gauge Wise tab
            If SubDatabaseView.Visibility = Visibility.Visible AndAlso _selectedBulkTypes.Count = 0 Then
                MessageBox.Show("Please select at least one instrument/gauge type before scanning.", "Selection Required", MessageBoxButton.OK, MessageBoxImage.Warning)
                Return
            End If
            isGunScan = RbDatabaseGun.IsChecked.GetValueOrDefault()
        ElseIf scanButton Is BtnExclusionScan Then
            isGunScan = RbExclusionGun.IsChecked.GetValueOrDefault()
        ElseIf scanButton Is BtnCalibAuditScan Then
            isGunScan = RbCalibAuditGun.IsChecked.GetValueOrDefault()
        ElseIf scanButton Is BtnSpareScan Then
            isGunScan = RbSpareGun.IsChecked.GetValueOrDefault()
        End If

        If _isBulkScanning Then
            StopScanning(scanButton)
        Else
            ' Mandatory check for Department Wise tab
            If SubDeptView.Visibility = Visibility.Visible AndAlso _selectedBulkDepts.Count = 0 Then
                MessageBox.Show("Please select at least one department before scanning.", "Selection Required", MessageBoxButton.OK, MessageBoxImage.Warning)
                Return
            End If

            StartScanning(scanButton, isGunScan)
        End If
    End Sub

    Private Sub StartScanning(btn As Button, isGunScan As Boolean)
        _isBulkScanning = True
        btn.Content = "Stop Scan"
        btn.Background = New Media.SolidColorBrush(Media.Color.FromRgb(220, 38, 38)) ' Red

        _bulkScanItems.Clear()
        _calibAuditItems.Clear()
        _sessionScannedAuditControls.Clear()

        _calibratedCount = 0
        _notCalibratedCount = 0
        TxtCalibratedCount.Text = "0"
        TxtNotCalibratedCount.Text = "0"

        ' Note: We don't clear _controlWiseItems, _deptWiseItems, or _spareItems because they are pre-added/loaded.
        ' However, we should reset their "Found" status when starting a fresh scan.
        If True Then ' Apply to both for safety
            For Each item In _controlWiseItems
                item.Found = "No"
            Next
            For Each item In _deptWiseItems
                item.Found = "No"
            Next
            For Each item In _spareItems
                item.Found = "No"
            Next
        End If

        If isGunScan Then
            Dim ip = "192.168.1.51"
            Dim port = "3000"
            If ProjectSettings.Current IsNot Nothing Then
                If Not String.IsNullOrEmpty(ProjectSettings.Current.RfidGunIp) Then ip = ProjectSettings.Current.RfidGunIp
                If Not String.IsNullOrEmpty(ProjectSettings.Current.RfidGunPort) Then port = ProjectSettings.Current.RfidGunPort
            End If

            _gunClient = New RFIDGunClient()
            AddHandler RFIDGunClient.RFIDScanned, AddressOf OnTagScanned
            Dim discardTask = _gunClient.StartStreamingAsync(ip, port)
        Else
            _usbScanCts = New System.Threading.CancellationTokenSource()
            Dim token = _usbScanCts.Token
            Task.Run(Sub()
                         While Not token.IsCancellationRequested
                             Dim tags = CommManager.ScanBulkTags(Nothing, 400)
                             If tags IsNot Nothing AndAlso tags.Count > 0 Then
                                 For Each t In tags
                                     OnTagScanned(t)
                                 Next
                             End If
                             System.Threading.Thread.Sleep(50)
                         End While
                     End Sub, token)
        End If
    End Sub

    Private Sub StopScanning(btn As Button)
        StopAllScanning()
    End Sub

    Private Sub StopAllScanning()
        If Not _isBulkScanning AndAlso Not _isAuditScanning Then Return

        Dim wasAuditScanning = _isAuditScanning
        _isBulkScanning = False
        _isAuditScanning = False

        ' Reset UI for all possible scan buttons and live badges
        UpdateLiveScanIndicators()
        Dim scanBtns = {BtnInventoryAuditScan, BtnBulkScan, BtnControlScan, BtnDeptScan, BtnDatabaseScan, BtnExclusionScan, BtnCalibAuditScan, BtnSpareScan}
        For Each btn In scanBtns
            If btn IsNot Nothing Then
                btn.Content = "Scan"
                btn.ClearValue(Button.BackgroundProperty)
            End If
        Next

        ' Stop Logic
        If _gunClient IsNot Nothing Then
            RemoveHandler RFIDGunClient.RFIDScanned, AddressOf OnTagScanned
            _gunClient.StopStreaming()
            _gunClient = Nothing
        End If

        If _usbScanCts IsNot Nothing Then
            _usbScanCts.Cancel()
            _usbScanCts = Nothing
        End If

        ' When stopping audit scan, leave session PAUSED (do NOT mark unscanned as Not Available and do NOT submit)
        If wasAuditScanning OrElse InventoryAuditView.Visibility = Visibility.Visible Then
            UpdateAuditScanInfoLabel()
        End If

        ' If dashboard view is visible, refresh it so final stats are immediately shown
        If AuditDashboardView.Visibility = Visibility.Visible Then
            LoadAuditDashboardData()
        End If
    End Sub

    Private Sub OnTagScanned(rfid As String)
        Dispatcher.Invoke(Sub()
                              Dim formattedRfid = FormatRfidWithSpacesIfNeeded(rfid)
                              Dim cleanTag = rfid.Replace(" ", "").ToUpper().Replace("'", "''")

                              ' 0. Handle Inventory Audit View or Audit Dashboard when audit scanning
                              If _isAuditScanning OrElse InventoryAuditView.Visibility = Visibility.Visible Then
                                  ProcessAuditTagScanned(rfid)
                                  Return
                              End If

                              ' 1. Handle Exclusion List Addition tab FIRST
                              If ExclusionView.Visibility = Visibility.Visible AndAlso SubExclusionAddView.Visibility = Visibility.Visible Then
                                  ' Check if already in exclusion database
                                  If _mySql.IsTagExcluded(rfid) Then Return

                                  ' Check if already in UI list
                                  If _exclusionAddItems.Any(Function(x) x.RfidTag.Replace(" ", "").Equals(rfid.Replace(" ", ""), StringComparison.OrdinalIgnoreCase)) Then Return

                                  ' Fetch info from interchangeability (any cycle)
                                  Dim dtInfo = _mySql.GetInterchangeInfoByTag(rfid)
                                  Dim ctrlNoEx = "N/A"
                                  Dim instrNameEx = "Unknown Tag"
                                  If dtInfo.Rows.Count > 0 Then
                                      ctrlNoEx = dtInfo.Rows(0)("ControlNo").ToString()
                                      instrNameEx = dtInfo.Rows(0)("InstrumentName").ToString()
                                  End If

                                  _exclusionAddItems.Add(New ExclusionItem With {
                                      .RfidTag = formattedRfid,
                                      .IsSelected = True,
                                      .ControlNo = ctrlNoEx,
                                      .InstrumentName = instrNameEx,
                                      .IsInInterchange = (dtInfo.Rows.Count > 0)
                                  })
                                  Return
                              End If

                              ' 1b. Handle Spare View tab FIRST
                              If SpareView.Visibility = Visibility.Visible Then
                                  Dim existingItem = _spareItems.FirstOrDefault(Function(x)
                                                                                    Return Not String.IsNullOrWhiteSpace(x.RfidTag) AndAlso x.RfidTag.Replace(" ", "").Equals(cleanTag, StringComparison.OrdinalIgnoreCase)
                                                                                End Function)

                                  If existingItem IsNot Nothing Then
                                      existingItem.Found = "Yes"
                                  Else
                                      ' Search spare_instruments table for tag
                                      Dim spareQuery = "SELECT s.ControlNo, s.RFIDTag, s.ItemName as InstrumentName, s.ItemType, " &
                                                       "i.CycleName, i.Department, i.Color, i.Status, i.ActionDate, i.ActionTime, " &
                                                       "COALESCE(r.is_calibrated, 'NO') as is_calibrated, r.calibrated_date, r.calibration_status " &
                                                       "FROM spare_instruments s " &
                                                       "LEFT JOIN (SELECT * FROM interchangeability WHERE id IN (SELECT MAX(id) FROM interchangeability GROUP BY ControlNo)) i ON s.ControlNo = i.ControlNo " &
                                                       "LEFT JOIN regular_calibration r ON s.ControlNo = r.control_no AND i.CycleName = r.CycleName " &
                                                       $"WHERE UPPER(REPLACE(s.RFIDTag, ' ', '')) = '{cleanTag}' LIMIT 1"
                                      Dim dtSpare = _mySql.ReadDatatable(spareQuery)
                                      If dtSpare.Rows.Count > 0 Then
                                          Dim sRow = dtSpare.Rows(0)
                                          Dim sCtrlNo = sRow("ControlNo").ToString()
                                          Dim sRfid = sRow("RFIDTag").ToString()
                                          Dim existingByCtrl = _spareItems.FirstOrDefault(Function(x) x.ControlNo.Equals(sCtrlNo, StringComparison.OrdinalIgnoreCase))
                                          If existingByCtrl IsNot Nothing Then
                                              existingByCtrl.Found = "Yes"
                                          Else
                                              _spareItems.Add(New SearchItem With {
                                                  .RfidTag = FormatRfidWithSpacesIfNeeded(sRfid),
                                                  .ControlNo = sCtrlNo,
                                                  .InstrumentName = sRow("InstrumentName").ToString(),
                                                  .CycleName = sRow("CycleName").ToString(),
                                                  .Department = sRow("Department").ToString(),
                                                  .Color = sRow("Color").ToString(),
                                                  .Status = sRow("Status").ToString(),
                                                  .ActionDate = If(sRow("ActionDate") Is DBNull.Value, "", Convert.ToDateTime(sRow("ActionDate")).ToString("dd/MM/yy")),
                                                  .ActionTime = sRow("ActionTime").ToString(),
                                                  .IsCalibrated = sRow("is_calibrated").ToString(),
                                                  .CalibratedDate = If(sRow("calibrated_date") Is DBNull.Value, "", Convert.ToDateTime(sRow("calibrated_date")).ToString("dd/MM/yyyy")),
                                                  .CalibrationStatus = sRow("calibration_status").ToString(),
                                                  .Found = "Yes"
                                              })
                                          End If
                                      End If
                                  End If
                                  Return
                              End If

                              ' 2. Existing audit/search logic
                              Dim query = "SELECT i.ControlNo, i.InstrumentName, i.CycleName, i.Department, i.Color, i.Status, i.ActionDate, i.ActionTime, " &
                        "COALESCE(r.is_calibrated, 'NO') as is_calibrated, r.calibrated_date, r.calibration_status " &
                        "FROM interchangeability i " &
                        "LEFT JOIN regular_calibration r ON i.ControlNo = r.control_no AND i.CycleName = r.CycleName " &
                        $"WHERE UPPER(REPLACE(i.RFID_tag, ' ', '')) = '{cleanTag}' LIMIT 1"
                              Dim dt = _mySql.ReadDatatable(query)

                              If dt.Rows.Count > 0 Then
                                  Dim row = dt.Rows(0)
                                  Dim ctrlNo = row("ControlNo").ToString().Trim()
                                  Dim instrName = row("InstrumentName").ToString()
                                  Dim dept = row("Department").ToString()
                                  Dim color = row("Color").ToString()
                                  Dim cycle = row("CycleName").ToString()
                                  Dim status = row("Status").ToString()
                                  Dim aDate = If(row("ActionDate") Is DBNull.Value, "", Convert.ToDateTime(row("ActionDate")).ToString("dd/MM/yy"))
                                  Dim aTime = row("ActionTime").ToString()
                                  Dim isCalib = row("is_calibrated").ToString()
                                  Dim calibDate = If(row("calibrated_date") Is DBNull.Value, "", Convert.ToDateTime(row("calibrated_date")).ToString("dd/MM/yyyy"))
                                  Dim calibStatus = row("calibration_status").ToString()

                                  ' Handle Control Number Wise tab
                                  If SubControlView.Visibility = Visibility.Visible Then
                                      Dim existingItem = _controlWiseItems.FirstOrDefault(Function(x) x.ControlNo.Trim().Equals(ctrlNo, StringComparison.OrdinalIgnoreCase))
                                      If existingItem IsNot Nothing Then
                                          existingItem.Found = "Yes"
                                      Else
                                          _controlWiseItems.Add(New SearchItem With {
                            .RfidTag = formattedRfid,
                            .ControlNo = ctrlNo,
                            .InstrumentName = instrName,
                            .CycleName = cycle,
                            .Department = dept,
                            .Color = color,
                            .Status = status,
                            .ActionDate = aDate,
                            .ActionTime = aTime,
                            .IsCalibrated = isCalib,
                            .CalibratedDate = calibDate,
                            .CalibrationStatus = calibStatus,
                            .Found = "Yes"
                        })
                                      End If
                                      Return
                                  End If

                                  ' Handle Department Wise tab
                                  If SubDeptView.Visibility = Visibility.Visible Then
                                      ' Only process if the item's department is in the selected list
                                      If _selectedBulkDepts.Contains(dept) Then
                                          Dim existingItem = _deptWiseItems.FirstOrDefault(Function(x) x.ControlNo.Trim().Equals(ctrlNo, StringComparison.OrdinalIgnoreCase))
                                          If existingItem Is Nothing Then
                                              _deptWiseItems.Add(New SearchItem With {
                                .RfidTag = formattedRfid,
                                .ControlNo = ctrlNo,
                                .InstrumentName = instrName,
                                .CycleName = cycle,
                                .Department = dept,
                                .Color = color,
                                .Status = status,
                                .ActionDate = aDate,
                                .ActionTime = aTime,
                                .IsCalibrated = isCalib,
                                .CalibratedDate = calibDate,
                                .CalibrationStatus = calibStatus
                            })
                                          End If
                                      End If
                                      Return
                                  End If

                                  ' Handle Database Wise tab
                                  If SubDatabaseView.Visibility = Visibility.Visible Then
                                      ' Only process if the item's instrument name (type) is in the selected list
                                      If _selectedBulkTypes.Contains(instrName) Then
                                          Dim existingItem = _databaseWiseItems.FirstOrDefault(Function(x) x.ControlNo.Trim().Equals(ctrlNo, StringComparison.OrdinalIgnoreCase))
                                          If existingItem Is Nothing Then
                                              _databaseWiseItems.Add(New SearchItem With {
                                .RfidTag = formattedRfid,
                                .ControlNo = ctrlNo,
                                .InstrumentName = instrName,
                                .CycleName = cycle,
                                .Department = dept,
                                .Color = color,
                                .Status = status,
                                .ActionDate = aDate,
                                .ActionTime = aTime,
                                .IsCalibrated = isCalib,
                                .CalibratedDate = calibDate,
                                .CalibrationStatus = calibStatus
                            })
                                          End If
                                      End If
                                      Return
                                  End If

                                  ' Handle Calibration Audit tab
                                  If SubCalibAuditView.Visibility = Visibility.Visible Then
                                      Dim existingItem = _calibAuditItems.FirstOrDefault(Function(x) x.ControlNo.Trim().Equals(ctrlNo, StringComparison.OrdinalIgnoreCase))
                                      If existingItem Is Nothing Then
                                          _calibAuditItems.Add(New SearchItem With {
                                .RfidTag = formattedRfid,
                                .ControlNo = ctrlNo,
                                .InstrumentName = instrName,
                                .CycleName = cycle,
                                .Department = dept,
                                .Color = color,
                                .Status = status,
                                .ActionDate = aDate,
                                .ActionTime = aTime,
                                .IsCalibrated = isCalib,
                                .CalibratedDate = calibDate,
                                .CalibrationStatus = calibStatus
                            })
                                          ' Update Counts
                                          If isCalib.ToUpper() = "YES" Then
                                              _calibratedCount += 1
                                          Else
                                              _notCalibratedCount += 1
                                          End If
                                          TxtCalibratedCount.Text = _calibratedCount.ToString()
                                          TxtNotCalibratedCount.Text = _notCalibratedCount.ToString()
                                      End If
                                      Return
                                  End If

                                  ' Duplicate check for Bulk Scan
                                  For Each item In _bulkScanItems
                                      If item.ControlNo.Trim().Equals(ctrlNo, StringComparison.OrdinalIgnoreCase) Then Return
                                  Next

                                  Dim newItem As New SearchItem With {
                    .RfidTag = formattedRfid,
                    .ControlNo = ctrlNo,
                    .InstrumentName = instrName,
                    .CycleName = cycle,
                    .Department = dept,
                    .Color = color,
                    .Status = status,
                    .ActionDate = aDate,
                    .ActionTime = aTime,
                    .IsCalibrated = isCalib,
                    .CalibratedDate = calibDate,
                    .CalibrationStatus = calibStatus
                }
                                  _bulkScanItems.Add(newItem)
                              Else
                                  ' Tag not in interchangeability
                                  ' Note: Exclusion tab already handled at top
                              End If
                          End Sub)
    End Sub

    Private Function FormatRfidWithSpacesIfNeeded(rfid As String) As String
        Dim clean = rfid.Replace(" ", "").Trim()
        If clean.Length Mod 2 <> 0 OrElse clean.Length = 0 Then Return rfid
        Dim parts As New List(Of String)
        For i As Integer = 0 To clean.Length - 1 Step 2
            parts.Add(clean.Substring(i, 2))
        Next
        Return String.Join(" ", parts)
    End Function

    Private Sub LoadRevokeExclusionList()
        _exclusionRevokeItems.Clear()
        Dim dt = _mySql.GetExclusionList()
        For Each row As DataRow In dt.Rows
            _exclusionRevokeItems.Add(New ExclusionItem With {
                .RfidTag = row("rfid_tag").ToString(),
                .IsSelected = False
            })
        Next
    End Sub

    Private Sub BtnClearSpare_Click(sender As Object, e As RoutedEventArgs)
        Dim res = MessageBox.Show("Are you sure you want to clear all items from Spare? This will remove them from the database.", "Confirm Clear", MessageBoxButton.YesNo, MessageBoxImage.Warning)
        If res = MessageBoxResult.Yes Then
            _mySql.ExecuteNonQuery("DELETE FROM spare_instruments")
            LoadSpareData()
        End If
    End Sub

    Private Sub BtnRemoveSpare_Click(sender As Object, e As RoutedEventArgs)
        Dim selectedItems = _spareItems.Where(Function(x) x.IsSelected).ToList()
        If selectedItems.Count = 0 Then
            MessageBox.Show("Please select at least one item to remove.", "Selection Required", MessageBoxButton.OK, MessageBoxImage.Warning)
            Return
        End If

        Dim res = MessageBox.Show($"Are you sure you want to remove {selectedItems.Count} item(s) from Spare?", "Confirm Remove", MessageBoxButton.YesNo, MessageBoxImage.Question)
        If res = MessageBoxResult.Yes Then
            Dim ctrlList = String.Join("','", selectedItems.Select(Function(x) x.ControlNo.Replace("'", "''")))
            _mySql.ExecuteNonQuery($"DELETE FROM spare_instruments WHERE ControlNo IN ('{ctrlList}')")
            LoadSpareData()
        End If
    End Sub

    Private Sub SpareCheckBox_Click(sender As Object, e As RoutedEventArgs)
        If BtnRemoveSpare IsNot Nothing AndAlso _spareItems IsNot Nothing Then
            BtnRemoveSpare.IsEnabled = _spareItems.Any(Function(x) x.IsSelected)
        End If
    End Sub

    Private Sub SpareDataGrid_MouseDoubleClick(sender As Object, e As MouseButtonEventArgs)
        Dim item = TryCast(SpareDataGrid.SelectedItem, SearchItem)
        If item Is Nothing Then Return

        Dim linkWin As New LinkTagWindow(item.ControlNo)
        If linkWin.ShowDialog() = True Then
            ' Save tag ONLY to spare_instruments table (not to interchangeability or receive table)
            _mySql.UpdateSpareRFID(item.ControlNo, linkWin.RfidTag)

            ' Refresh spare data and notify user
            LoadSpareData()
            MessageBox.Show($"Tag linked successfully for Control No: {item.ControlNo}", "Success", MessageBoxButton.OK, MessageBoxImage.Information)
        End If
    End Sub

    Private Sub BtnClearCalibAudit_Click(sender As Object, e As RoutedEventArgs)
        _calibAuditItems.Clear()
        _calibratedCount = 0
        _notCalibratedCount = 0
        TxtCalibratedCount.Text = "0"
        TxtNotCalibratedCount.Text = "0"
    End Sub

    Private Sub BtnRevokeExclusion_Click(sender As Object, e As RoutedEventArgs)
        Dim selectedItems = _exclusionRevokeItems.Where(Function(x) x.IsSelected).ToList()
        If selectedItems.Count = 0 Then
            MessageBox.Show("Please select at least one tag to revoke.", "No Selection", MessageBoxButton.OK, MessageBoxImage.Warning)
            Return
        End If

        Dim res = MessageBox.Show($"Are you sure you want to revoke {selectedItems.Count} tag(s)?", "Confirm Revocation", MessageBoxButton.YesNo, MessageBoxImage.Question)
        If res = MessageBoxResult.Yes Then
            Dim successCount = 0
            For Each item In selectedItems
                If _mySql.DeleteExclusion(item.RfidTag) Then
                    successCount += 1
                End If
            Next

            If successCount > 0 Then
                MessageBox.Show($"{successCount} tag(s) revoked successfully.", "Success", MessageBoxButton.OK, MessageBoxImage.Information)
                LoadRevokeExclusionList()
            Else
                MessageBox.Show("Failed to revoke selected tags.", "Error", MessageBoxButton.OK, MessageBoxImage.Error)
            End If
        End If
    End Sub


    Private Sub BtnAddExclusion_Click(sender As Object, e As RoutedEventArgs)
        Dim selectedItems = _exclusionAddItems.Where(Function(x) x.IsSelected).ToList()
        If selectedItems.Count = 0 Then
            MessageBox.Show("Please select at least one tag to exclude.", "Selection Required", MessageBoxButton.OK, MessageBoxImage.Warning)
            Return
        End If

        Dim confirmWin As New ExclusionConfirmWindow(selectedItems)
        Dim result = confirmWin.ShowDialog()
        If result <> True Then Return

        ' Warning logic for interchangeability
        Dim warnings As New List(Of String)()
        For Each item In selectedItems
            Dim dtInterchange = _mySql.GetInterchangeInfoByTag(item.RfidTag)
            If dtInterchange.Rows.Count > 0 Then
                Dim ctrlNo = dtInterchange.Rows(0)("ControlNo").ToString()
                Dim instrName = dtInterchange.Rows(0)("InstrumentName").ToString()
                warnings.Add($"Tag: {item.RfidTag}, Control: {ctrlNo}, Name: {instrName}")
            End If
        Next

        If warnings.Count > 0 Then
            Dim warnMsg = "Warning: The following tags already exist in the interchangeability table. Do you still want to exclude them?" & vbCrLf & vbCrLf & String.Join(vbCrLf, warnings)
            Dim warnResult = MessageBox.Show(warnMsg, "Exclusion Warning", MessageBoxButton.YesNo, MessageBoxImage.Warning)
            If warnResult <> MessageBoxResult.Yes Then Return
        End If

        ' Insertion logic
        Dim successCount = 0
        For Each item In selectedItems
            If _mySql.InsertExclusion(item.RfidTag) Then
                successCount += 1
            End If
        Next

        If successCount > 0 Then
            MessageBox.Show($"{successCount} tags added to exclusion list.", "Success", MessageBoxButton.OK, MessageBoxImage.Information)
            _exclusionAddItems.Clear()
        End If
    End Sub

    Private Sub BtnAddControl_Click(sender As Object, e As RoutedEventArgs)
        Dim ctrlNo = TxtBulkControlNo.Text.Trim()
        If String.IsNullOrEmpty(ctrlNo) Then
            MessageBox.Show("Please enter a Control No.", "Input Required", MessageBoxButton.OK, MessageBoxImage.Warning)
            Return
        End If

        ' 1. Check duplicate in current list
        If _controlWiseItems.Any(Function(x) x.ControlNo.Equals(ctrlNo, StringComparison.OrdinalIgnoreCase)) Then
            MessageBox.Show("Control Number already in the list.", "Duplicate", MessageBoxButton.OK, MessageBoxImage.Information)
            Return
        End If

        ' 2. Search Master Tables
        Dim foundItem = SearchMasterTables(ctrlNo)
        If foundItem IsNot Nothing Then
            _controlWiseItems.Add(foundItem)
            TxtBulkControlNo.Clear()
        Else
            MessageBox.Show("Control Number not found in Master List.", "Not Found", MessageBoxButton.OK, MessageBoxImage.Warning)
        End If
    End Sub

    Private Sub BtnClearControl_Click(sender As Object, e As RoutedEventArgs)
        If _controlWiseItems.Count > 0 Then
            _controlWiseItems.Clear()
        End If
    End Sub

    Private Sub BtnClearBulkScan_Click(sender As Object, e As RoutedEventArgs)
        If _bulkScanItems.Count > 0 Then
            _bulkScanItems.Clear()
        End If
    End Sub

    Private Sub BtnClearDeptWise_Click(sender As Object, e As RoutedEventArgs)
        If _deptWiseItems.Count > 0 Then
            _deptWiseItems.Clear()
        End If
    End Sub

    Private Sub BtnClearDatabaseWise_Click(sender As Object, e As RoutedEventArgs)
        If _databaseWiseItems.Count > 0 Then
            _databaseWiseItems.Clear()
        End If
    End Sub

    Private Sub BtnClearExclusionAdd_Click(sender As Object, e As RoutedEventArgs)
        If _exclusionAddItems.Count > 0 Then
            _exclusionAddItems.Clear()
        End If
    End Sub

    Private Sub BtnRemoveControl_Click(sender As Object, e As RoutedEventArgs)
        Dim toRemove = _controlWiseItems.Where(Function(x) x.IsSelected).ToList()
        For Each item In toRemove
            _controlWiseItems.Remove(item)
        Next
    End Sub

    Private Function SearchMasterTables(ctrlNo As String) As SearchItem
        Try
            Dim activeCycle = GetCurrentCycleName()
            Dim query = "SELECT i.ControlNo, i.InstrumentName, i.CycleName, i.Department, i.Color, i.Status, i.ActionDate, i.ActionTime, i.RFID_tag, " &
                        "COALESCE(r.is_calibrated, 'NO') as is_calibrated, r.calibrated_date, r.calibration_status " &
                        "FROM interchangeability i " &
                        "LEFT JOIN regular_calibration r ON i.ControlNo = r.control_no AND i.CycleName = r.CycleName " &
                        $"WHERE i.ControlNo = '{ctrlNo.Replace("'", "''")}' AND i.CycleName = '{activeCycle.Replace("'", "''")}' LIMIT 1"

            Dim dt = _mySql.ReadDatatable(query)
            If dt.Rows.Count > 0 Then
                Dim row = dt.Rows(0)
                Dim item As New SearchItem()
                item.ControlNo = ctrlNo
                item.InstrumentName = row("InstrumentName").ToString()
                item.CycleName = row("CycleName").ToString()
                item.Department = row("Department").ToString()
                item.Color = row("Color").ToString()
                item.Status = row("Status").ToString()
                item.ActionDate = If(row("ActionDate") Is DBNull.Value, "", Convert.ToDateTime(row("ActionDate")).ToString("dd/MM/yy"))
                item.ActionTime = row("ActionTime").ToString()
                item.RfidTag = FormatRfidWithSpacesIfNeeded(row("RFID_tag").ToString())
                item.IsCalibrated = row("is_calibrated").ToString()
                item.CalibratedDate = If(row("calibrated_date") Is DBNull.Value, "", Convert.ToDateTime(row("calibrated_date")).ToString("dd/MM/yyyy"))
                item.CalibrationStatus = row("calibration_status").ToString()
                item.Found = "No"
                Return item
            End If
        Catch ex As Exception
            Console.WriteLine("Error searching master tables: " & ex.Message)
        End Try
        Return Nothing
    End Function

    Private Sub BtnSelectDept_Click(sender As Object, e As RoutedEventArgs)
        Try
            Dim dt = _mySql.ReadDatatable("SELECT DepartmentName FROM departmentmaster ORDER BY DepartmentName")
            Dim allDepts As New List(Of String)()
            For Each row As DataRow In dt.Rows
                allDepts.Add(row("DepartmentName").ToString())
            Next

            Dim selectWin As New DepartmentSelectionWindow(allDepts, _selectedBulkDepts)
            selectWin.Owner = Window.GetWindow(Me)
            If selectWin.ShowDialog() = True Then
                _selectedBulkDepts = selectWin.SelectedDepartments
                _deptWiseItems.Clear() ' Clear previous scans when selection changes
                If _selectedBulkDepts.Count > 0 Then
                    TxtSelectedDepts.Text = String.Join(", ", _selectedBulkDepts)
                Else
                    TxtSelectedDepts.Text = "None Selected"
                End If
            End If
        Catch ex As Exception
            MessageBox.Show("Error selecting departments: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub LoadDeptWiseData()
        ' This is now just a placeholder or helper to clear data
        _deptWiseItems.Clear()
    End Sub

    Private Sub BtnToggleDeptFilter_Click(sender As Object, e As RoutedEventArgs)
        If DeptFilterContainer.Visibility = Visibility.Collapsed Then
            DeptFilterContainer.Visibility = Visibility.Visible
            TxtToggleDeptFilter.Text = "Hide Dept Filter"
        Else
            DeptFilterContainer.Visibility = Visibility.Collapsed
            TxtToggleDeptFilter.Text = "Department Filter"
        End If
    End Sub

    Private Sub BtnToggleMoreFilters_Click(sender As Object, e As RoutedEventArgs)
        If MoreFiltersContainer.Visibility = Visibility.Collapsed Then
            MoreFiltersContainer.Visibility = Visibility.Visible
        Else
            MoreFiltersContainer.Visibility = Visibility.Collapsed
        End If
    End Sub

    Private Sub FilterDatePicker_SelectedDateChanged(sender As Object, e As SelectionChangedEventArgs)
        If _isLoading Then Return
        LoadAuditData()
    End Sub

    Private Sub BtnClearDates_Click(sender As Object, e As RoutedEventArgs)
        _isLoading = True
        DpFrom.SelectedDate = Nothing
        DpTo.SelectedDate = Nothing
        _isLoading = False
        LoadAuditData()
    End Sub

    Private Sub DeptFilterButton_Click(sender As Object, e As RoutedEventArgs)
        Dim btn = DirectCast(sender, Button)
        _selectedDept = btn.Content.ToString()

        ' Update UI tags for visual feedback
        For Each item In DeptFiltersItemsControl.ItemsSource
            Dim container = DeptFiltersItemsControl.ItemContainerGenerator.ContainerFromItem(item)
            If container IsNot Nothing Then
                Dim childBtn = FindVisualChild(Of Button)(container)
                If childBtn IsNot Nothing Then
                    childBtn.Tag = If(item.ToString() = _selectedDept, "Selected", "")
                End If
            End If
        Next

        LoadAuditData()
    End Sub

    Private Sub ControlNo_Click(sender As Object, e As RoutedEventArgs)
        Dim btn = DirectCast(sender, Button)
        Dim row = TryCast(btn.DataContext, DataRowView)
        If row Is Nothing Then Return

        Dim ctrl = row("control_no").ToString()
        If String.IsNullOrEmpty(ctrl) Then Return

        Try
            ' Find table name and item type by checking master list tables
            Dim tblName = "unknown"
            Dim itemType = ""
            Dim dtSettings = _mySql.ReadDatatable("SELECT TypeName, Category FROM type_details")

            For Each r As DataRow In dtSettings.Rows
                Dim typeName = r("TypeName").ToString()
                Dim testTbl = MySQLClass.TypeNameToTableName(typeName, forInventory:=True)
                Dim chk = _mySql.ReadDatatable($"SELECT ControlNo FROM `{testTbl}` WHERE ControlNo='{ctrl.Replace("'", "''")}'")
                If chk.Rows.Count > 0 Then
                    tblName = testTbl
                    itemType = r("Category").ToString()
                    Exit For
                End If
            Next

            If tblName = "unknown" Then
                MessageBox.Show("Could not find master list entry for " & ctrl, "Not Found", MessageBoxButton.OK, MessageBoxImage.Warning)
                Return
            End If

            ' Open ItemDetailsWindow
            Dim detailsWin As New ItemDetailsWindow()
            detailsWin.WindowStartupLocation = WindowStartupLocation.CenterScreen
            detailsWin.LoadDetails(ctrl, itemType, tblName)
            detailsWin.ShowDialog()
        Catch ex As Exception
            MessageBox.Show("Error opening item details: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnSelectType_Click(sender As Object, e As RoutedEventArgs)
        Try
            Dim dt = _mySql.ReadDatatable("SELECT TypeName, Category FROM type_details ORDER BY TypeName")

            Dim win As New TypeSelectionWindow(dt, _selectedBulkTypes)
            win.Owner = Window.GetWindow(Me)
            If win.ShowDialog() = True Then
                _selectedBulkTypes = win.SelectedTypes
                _databaseWiseItems.Clear() ' Clear previous scans when selection changes
                If _selectedBulkTypes.Count > 0 Then
                    TxtSelectedTypes.Text = String.Join(", ", _selectedBulkTypes)
                Else
                    TxtSelectedTypes.Text = "None Selected"
                End If
            End If
        Catch ex As Exception
            MessageBox.Show("Error selecting types: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub LoadTypeWiseData()
        ' Repurposed to just clear the list
        _databaseWiseItems.Clear()
    End Sub

    ' Helper to find child in template
    Private Function FindVisualChild(Of T As DependencyObject)(ByVal obj As DependencyObject) As T
        For i As Integer = 0 To Media.VisualTreeHelper.GetChildrenCount(obj) - 1
            Dim child = Media.VisualTreeHelper.GetChild(obj, i)
            If child IsNot Nothing AndAlso TypeOf child Is T Then
                Return DirectCast(child, T)
            Else
                Dim childOfChild = FindVisualChild(Of T)(child)
                If childOfChild IsNot Nothing Then Return childOfChild
            End If
        Next
        Return Nothing
    End Function

    Private Sub BtnPullUpToggle_Click(sender As Object, e As RoutedEventArgs)
        If PageTitle.Visibility = Visibility.Visible Then
            PageTitle.Visibility = Visibility.Collapsed
            BtnPullUpToggle.Content = "Pull Down"
        Else
            PageTitle.Visibility = Visibility.Visible
            BtnPullUpToggle.Content = "Pull Up"
        End If
    End Sub
End Class
