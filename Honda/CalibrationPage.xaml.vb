Imports System.Windows
Imports System.Data
Imports System.Reflection
Imports ExcelDataReader
Imports Microsoft.Win32
Imports System.IO
Imports LiveChartsCore
Imports LiveChartsCore.SkiaSharpView
Imports LiveChartsCore.SkiaSharpView.Painting
Imports SkiaSharp

Partial Class CalibrationPage
    Private _mySql As New MySQLClass()
    Private _previousTab As UIElement
    Private _currentInstrumentName As String
    ' Tracks whether the currently open Regular Calibration card detail came from
    ' the Instrument tab (regular_calibration_instrument) or Gauge tab (regular_calibration_gauge)
    Private _currentRegularCalibCardTable As String = "regular_calibration_instrument"

    ' Calibration Dashboard ViewModel & Scope Filter
    Private _calibDashboardVm As New CalibrationDashboardViewModel()
    Private _selectedDashboardScope As String = "ALL"

    ' Calibration Dashboard Data Caches for Chart Filtering
    Private _calibDeptData As New List(Of DepartmentCalibDetailItem)()
    Private _calibGaugeTypeData As New List(Of GaugeTypeCalibDetailItem)()
    Private _trendDates As New List(Of Date)()
    Private _combinedDtCache As DataTable

    Private _isInitializing As Boolean = False
    Private _isLoadedFirstTime As Boolean = False

    Public Sub New()
        ' This call is required by the designer.
        InitializeComponent()

        ' Bind Calibration Dashboard ViewModel
        CalibrationDashboardTabView.DataContext = _calibDashboardVm
    End Sub

    Private Sub Page_Loaded(sender As Object, e As RoutedEventArgs) Handles MyBase.Loaded
        If _isLoadedFirstTime Then Return
        _isLoadedFirstTime = True

        _isInitializing = True
        LoadCycleDropdown()
        LoadCalibrationMasterYears()
        _isInitializing = False

        ' Initial load for the default active tab (Regular Calibration)
        LoadRegularCalibration()
    End Sub

    Private Function ParseCycleForSort(cycle As String) As Long
        Try
            Dim safeCycle = cycle.Replace("""", "'")
            Dim parts = safeCycle.Split(" "c)
            Dim tag = parts(0) ' e.g. Jan'26, Jul'26, Apr'26
            Dim mPart = tag.Split("'"c)(0)
            Dim yPart = Integer.Parse(tag.Split("'"c)(1))
            ' Parse any 3-letter month abbreviation (not just Jan/Jul)
            Dim mNum As Integer = 1
            Try
                mNum = DateTime.ParseExact(mPart, "MMM", System.Globalization.CultureInfo.InvariantCulture).Month
            Catch
                mNum = If(mPart.Equals("Jan", StringComparison.OrdinalIgnoreCase), 1, 7)
            End Try
            Return (CLng(yPart) * 12L) + mNum
        Catch
            Return 0
        End Try
    End Function

    Private Sub LoadCycleDropdown()
        Try
            Dim combos As ComboBox() = {ComboCycle, ComboNewEditionCycle, ComboReintroCycle, ComboTempIssuanceCycle, ComboDashboardCycle}

            For Each cmb In combos
                cmb.Items.Clear()
            Next

            Dim activeCycle = GetCurrentCycleName()
            Dim cycleList As New List(Of String)()
            If Not String.IsNullOrEmpty(activeCycle) Then cycleList.Add(activeCycle)

            ' Get unique cycles from both tables to ensure no cycles are omitted
            Try
                Dim dtInter = _mySql.ReadDatatable("SELECT DISTINCT CycleName FROM interchangeability WHERE CycleName IS NOT NULL AND CycleName != ''")
                For Each row As DataRow In dtInter.Rows
                    Dim cName = row("CycleName").ToString()
                    If Not cycleList.Contains(cName) Then
                        cycleList.Add(cName)
                    End If
                Next
            Catch ex As Exception
            End Try

            Try
                Dim dtCal = _mySql.ReadDatatable("SELECT DISTINCT CycleName FROM regular_calibration WHERE CycleName IS NOT NULL AND CycleName != ''")
                For Each row As DataRow In dtCal.Rows
                    Dim cName = row("CycleName").ToString()
                    If Not cycleList.Contains(cName) Then
                        cycleList.Add(cName)
                    End If
                Next
            Catch ex As Exception
            End Try

            ' Sort Chronologically Latest First
            cycleList.Sort(Function(a, b) ParseCycleForSort(b).CompareTo(ParseCycleForSort(a)))

            For Each c In cycleList
                For Each cmb In combos
                    cmb.Items.Add(c)
                Next
            Next

            ' Select newest cycle by default (sync with interchange tab)
            For Each cmb In combos
                If cmb.Items.Count > 0 Then
                    cmb.SelectedIndex = 0
                End If
            Next
        Catch ex As Exception
            MessageBox.Show("Error loading cycles: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Function GetCurrentCycleName() As String
        ' Delegate to MySQLClass which reads Admin-configured date ranges + ActiveCycle override
        Return _mySql.GetActiveCycleName()
    End Function


    Private Sub ComboCycle_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _isInitializing Then Return
        If ComboCycle IsNot Nothing AndAlso ComboCycle.Items.Count > 0 AndAlso ComboCycle.SelectedItem IsNot Nothing AndAlso BtnImportRegularCalib IsNot Nothing Then
            Dim latestCycle = ComboCycle.Items(0).ToString()
            BtnImportRegularCalib.IsEnabled = (ComboCycle.SelectedItem.ToString() = latestCycle)
        End If
        RefreshActiveTab()
    End Sub

    Private Sub LoadCalibrationData(tableName As String, comboCycle As ComboBox, dataGrid As DataGrid, instrumentControl As ItemsControl, gaugeControl As ItemsControl, Optional searchKeyword As String = "")
        If comboCycle.SelectedItem Is Nothing Then Return
        Dim selectedCycle = comboCycle.SelectedItem.ToString()

        Try
            Dim whereSearch As String = ""
            If Not String.IsNullOrEmpty(searchKeyword) Then
                whereSearch = $" AND (control_no LIKE '%{searchKeyword.Replace("'", "''")}%' OR instrument_name LIKE '%{searchKeyword.Replace("'", "''")}%')"
            End If

            ' 1. Load DataGrid data
            ' Only new_addition_calibration has the RequestNo column — keep other tables on the original 7 columns
            Dim extraCol As String = If(tableName = "new_addition_calibration", ", RequestNo", "")
            Dim queryGrid = $"SELECT instrument_name, control_no, status, is_calibrated, calibrated_date, due_date, calibration_status{extraCol} " &
                            $"FROM {tableName} " &
                            $"WHERE CycleName = '{selectedCycle.Replace("'", "''")}'{whereSearch}"
            Dim dtGrid = _mySql.ReadDatatable(queryGrid)
            dataGrid.ItemsSource = dtGrid.DefaultView

            ' 2. Load and Partition Card Data
            Dim queryCards = $"SELECT DISTINCT r.instrument_name, m.category, t.TypeImage " &
                             $"FROM {tableName} r " &
                             $"LEFT JOIN calibrationmapping m ON r.instrument_name = m.type_name " &
                             $"LEFT JOIN type_details t ON r.instrument_name = t.TypeName " &
                             $"WHERE r.CycleName = '{selectedCycle.Replace("'", "''")}' " &
                             $"ORDER BY r.instrument_name ASC"
            Dim dtCards = _mySql.ReadDatatable(queryCards)

            Dim instrumentList As New DataTable()
            instrumentList.Columns.Add("instrument_name")
            instrumentList.Columns.Add("TypeImage")

            Dim gaugeList As New DataTable()
            gaugeList.Columns.Add("instrument_name")
            gaugeList.Columns.Add("TypeImage")

            For Each row As DataRow In dtCards.Rows
                Dim name = row("instrument_name").ToString()
                Dim category = row("category").ToString().ToLower()
                Dim typeImg = row("TypeImage").ToString()

                If category = "gauge" OrElse name.ToLower().Contains("gauge") Then
                    gaugeList.Rows.Add(name, typeImg)
                Else
                    instrumentList.Rows.Add(name, typeImg)
                End If
            Next

            instrumentControl.ItemsSource = instrumentList.DefaultView
            gaugeControl.ItemsSource = gaugeList.DefaultView

        Catch ex As Exception
            MessageBox.Show($"Error loading calibration data for {tableName}: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub LoadRegularCalibration(Optional searchKeyword As String = "")
        If ComboCycle.SelectedItem Is Nothing Then Return
        Dim selectedCycle = ComboCycle.SelectedItem.ToString()

        Try
            Dim whereSearch As String = ""
            If Not String.IsNullOrEmpty(searchKeyword) Then
                whereSearch = $" AND (control_no LIKE '%{searchKeyword.Replace("'", "''")}%' OR instrument_name LIKE '%{searchKeyword.Replace("'", "''")}%')"
            End If

            ' 1. Calibration Status DataGrid — still reads from the main regular_calibration table
            Dim queryGrid = $"SELECT instrument_name, control_no, status, is_calibrated, calibrated_date, due_date, calibration_status " &
                            $"FROM regular_calibration " &
                            $"WHERE CycleName = '{selectedCycle.Replace("'", "''")}'{whereSearch}"
            Dim dtGrid = _mySql.ReadDatatable(queryGrid)
            RegularCalibDataGrid.ItemsSource = dtGrid.DefaultView

            ' 2. Instrument cards — read from regular_calibration_instrument
            Dim queryInst = $"SELECT DISTINCT r.instrument_name, t.TypeImage " &
                            $"FROM regular_calibration_instrument r " &
                            $"LEFT JOIN type_details t ON r.instrument_name = t.TypeName " &
                            $"WHERE r.CycleName = '{selectedCycle.Replace("'", "''")}' " &
                            $"ORDER BY r.instrument_name ASC"
            Dim dtInst = _mySql.ReadDatatable(queryInst)
            InstrumentCardsControl.ItemsSource = dtInst.DefaultView

            ' 3. Gauge cards — read from regular_calibration_gauge
            Dim queryGauge = $"SELECT DISTINCT r.instrument_name, t.TypeImage " &
                             $"FROM regular_calibration_gauge r " &
                             $"LEFT JOIN type_details t ON r.instrument_name = t.TypeName " &
                             $"WHERE r.CycleName = '{selectedCycle.Replace("'", "''")}' " &
                             $"ORDER BY r.instrument_name ASC"
            Dim dtGauge = _mySql.ReadDatatable(queryGauge)
            GaugeCardsControl.ItemsSource = dtGauge.DefaultView

        Catch ex As Exception
            MessageBox.Show($"Error loading Regular Calibration data: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnSearchRegular_Click(sender As Object, e As RoutedEventArgs)
        LoadRegularCalibration(TxtSearchRegular.Text.Trim())
    End Sub

    Private Sub TxtSearchRegular_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadRegularCalibration(TxtSearchRegular.Text.Trim())
            e.Handled = True
        End If
    End Sub

    Private Sub LoadNewEditionCalibration(Optional searchKeyword As String = "")
        LoadCalibrationData("new_addition_calibration", ComboNewEditionCycle, NewEditionCalibDataGrid, NewEditionInstrumentCardsControl, NewEditionGaugeCardsControl, searchKeyword)

        ' Populate the Request No filter combo
        Try
            Dim dv = TryCast(NewEditionCalibDataGrid.ItemsSource, DataView)
            If dv Is Nothing Then Return

            Dim currentFilter = If(ComboNewEditionRequestFilter.SelectedItem IsNot Nothing, ComboNewEditionRequestFilter.SelectedItem.ToString(), "All")

            ' Suppress filter handler while repopulating
            _suppressNewEditionFilter = True
            ComboNewEditionRequestFilter.Items.Clear()
            ComboNewEditionRequestFilter.Items.Add("All")

            Dim seen As New System.Collections.Generic.HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each row As DataRowView In dv
                Dim reqNo = row("RequestNo").ToString().Trim()
                If Not String.IsNullOrEmpty(reqNo) AndAlso seen.Add(reqNo) Then
                    ComboNewEditionRequestFilter.Items.Add(reqNo)
                End If
            Next

            ' Re-select previous value or default to All
            Dim matchIdx = ComboNewEditionRequestFilter.Items.IndexOf(currentFilter)
            ComboNewEditionRequestFilter.SelectedIndex = If(matchIdx >= 0, matchIdx, 0)

            _suppressNewEditionFilter = False

            ' Re-apply filter in case it was active
            ApplyNewEditionRequestFilter()
        Catch ex As Exception
            _suppressNewEditionFilter = False
            Console.WriteLine("LoadNewEditionCalibration filter error: " & ex.Message)
        End Try
    End Sub

    Private Sub BtnSearchNewEdition_Click(sender As Object, e As RoutedEventArgs)
        LoadNewEditionCalibration(TxtSearchNewEdition.Text.Trim())
    End Sub

    Private Sub TxtSearchNewEdition_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadNewEditionCalibration(TxtSearchNewEdition.Text.Trim())
            e.Handled = True
        End If
    End Sub

    Private _suppressNewEditionFilter As Boolean = False

    Private Sub ComboNewEditionRequestFilter_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _suppressNewEditionFilter Then Return
        ApplyNewEditionRequestFilter()
    End Sub

    Private Sub ApplyNewEditionRequestFilter()
        Dim dv = TryCast(NewEditionCalibDataGrid.ItemsSource, DataView)
        If dv Is Nothing Then Return

        If ComboNewEditionRequestFilter.SelectedItem Is Nothing OrElse
           ComboNewEditionRequestFilter.SelectedItem.ToString() = "All" Then
            dv.RowFilter = ""
        Else
            Dim selectedReq = ComboNewEditionRequestFilter.SelectedItem.ToString().Replace("'", "''")
            dv.RowFilter = $"RequestNo = '{selectedReq}'"
        End If
    End Sub

    Private Sub LoadReintroductionCalibration(Optional searchKeyword As String = "")
        LoadCalibrationData("reintroduction_calibration", ComboReintroCycle, ReintroCalibDataGrid, ReintroInstrumentCardsControl, ReintroGaugeCardsControl, searchKeyword)
    End Sub

    Private Sub BtnSearchReintro_Click(sender As Object, e As RoutedEventArgs)
        LoadReintroductionCalibration(TxtSearchReintro.Text.Trim())
    End Sub

    Private Sub TxtSearchReintro_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadReintroductionCalibration(TxtSearchReintro.Text.Trim())
            e.Handled = True
        End If
    End Sub

    Private Sub LoadTempIssuanceCalibration(Optional searchKeyword As String = "")
        LoadCalibrationData("temp_issuance_calibration", ComboTempIssuanceCycle, TempIssuanceCalibDataGrid, TempIssuanceInstrumentCardsControl, TempIssuanceGaugeCardsControl, searchKeyword)
    End Sub

    Private Sub BtnSearchTempIssuance_Click(sender As Object, e As RoutedEventArgs)
        LoadTempIssuanceCalibration(TxtSearchTempIssuance.Text.Trim())
    End Sub

    Private Sub TxtSearchTempIssuance_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadTempIssuanceCalibration(TxtSearchTempIssuance.Text.Trim())
            e.Handled = True
        End If
    End Sub

    Private Sub RefreshActiveTab()
        If CardDetailTabView.Visibility = Visibility.Visible Then
            LoadCardDetailData(_currentRegularCalibCardTable, ComboCycle, DetailCalibDataGrid, _currentInstrumentName)
        ElseIf NewEditionCardDetailTabView.Visibility = Visibility.Visible Then
            LoadCardDetailData("new_addition_calibration", ComboNewEditionCycle, NewEditionDetailCalibDataGrid, _currentInstrumentName)
        ElseIf ReintroCardDetailTabView.Visibility = Visibility.Visible Then
            LoadCardDetailData("reintroduction_calibration", ComboReintroCycle, ReintroDetailCalibDataGrid, _currentInstrumentName)
        ElseIf TempIssuanceCardDetailTabView.Visibility = Visibility.Visible Then
            LoadCardDetailData("temp_issuance_calibration", ComboTempIssuanceCycle, TempIssuanceDetailCalibDataGrid, _currentInstrumentName)
        ElseIf RegularCalibTabView.Visibility = Visibility.Visible Then
            LoadRegularCalibration()
        ElseIf NewEditionCalibTabView.Visibility = Visibility.Visible Then
            LoadNewEditionCalibration()
        ElseIf ReintroTabView.Visibility = Visibility.Visible Then
            LoadReintroductionCalibration()
        ElseIf TempIssuanceTabView.Visibility = Visibility.Visible Then
            LoadTempIssuanceCalibration()
        ElseIf CalibrationMasterTabView.Visibility = Visibility.Visible Then
            If MasterDetailsView.Visibility = Visibility.Visible Then
                LoadCalibrationMasterDetails()
            Else
                LoadCalibrationMasterTypesCards()
            End If
        ElseIf NGListTabView.Visibility = Visibility.Visible Then
            LoadNGList()
        ElseIf CalibrationDashboardTabView.Visibility = Visibility.Visible Then
            LoadCalibrationDashboardData()
        End If
    End Sub

    Private Sub RefreshAllGrids()
        LoadRegularCalibration()
        LoadNewEditionCalibration()
        LoadReintroductionCalibration()
        LoadTempIssuanceCalibration()
        LoadNGList()

        ' If we are currently in the detail view, refresh it as well
        If Not String.IsNullOrEmpty(_currentInstrumentName) Then
            If CardDetailTabView.Visibility = Visibility.Visible Then
                ' Use the tracked split table (instrument or gauge) for Regular Calibration cards
                LoadCardDetailData(_currentRegularCalibCardTable, ComboCycle, DetailCalibDataGrid, _currentInstrumentName)
            ElseIf NewEditionCardDetailTabView.Visibility = Visibility.Visible Then
                LoadCardDetailData("new_addition_calibration", ComboNewEditionCycle, NewEditionDetailCalibDataGrid, _currentInstrumentName)
            ElseIf ReintroCardDetailTabView.Visibility = Visibility.Visible Then
                LoadCardDetailData("reintroduction_calibration", ComboReintroCycle, ReintroDetailCalibDataGrid, _currentInstrumentName)
            ElseIf TempIssuanceCardDetailTabView.Visibility = Visibility.Visible Then
                LoadCardDetailData("temp_issuance_calibration", ComboTempIssuanceCycle, TempIssuanceDetailCalibDataGrid, _currentInstrumentName)
            End If
        End If
    End Sub

    Private Sub Button_Vernier300_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New VernierCaliper300()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Vernier600_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New VernierCaliper600()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_VernierLowForce_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New VernierCaliperLowForce()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_DepthVernier_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New DepthVernierCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_TPM25_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ThreadPitchMicrometer25()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_TPM50_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ThreadPitchMicrometer50()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_TPM70_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ThreadPitchMicrometer70()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_TPM100_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ThreadPitchMicrometer100()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Point25_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New PointMicrometer25()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Point50_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New PointMicrometer50()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Inside25_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New InsideMicrometer25()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Inside50_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New InsideMicrometer50()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Groove25_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New GrooveMicrometer25()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Groove50_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New GrooveMicrometer50()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Geartooth50_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New GeartoothMicrometer50()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_ExtMic100_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ExternalMicrometer100()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_DiscMic_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New DiscMicrometer75()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_DepthMic_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New DepthMicrometer()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_BladeMic_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New BladeMicrometer75()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_BoreGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New BoreGauge3()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_HeightMaster_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New HeightMastergaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Passameter60_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New Passameter60()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_DialGuage100_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New DialGuage100()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Bevel_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New BevelCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_VAnvil_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New VAnvilCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_Dialtestindicator100_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New Dialtestindicator100()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_HeightGauge600_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New HeightGauge600()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_KeyGrooveGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New KeyGrooveGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_PlainPlugGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New PlainPlugGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_PlainRingGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New PlainRingGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_SnapGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New SnapGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_SpecialHeightGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New SpecialHeightGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_SplineRingGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New SplineRingGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_StraightPlugGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New StraightPlugGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_ThreadRingGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ThreadRingGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_ThreadPlugGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ThreadPlugGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_TaperPlugGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New TaperPlugGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_TaperRingGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New TaperRingGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_FeelerGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New FeelerGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_RadiusGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New RadiusGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_ThreadPitchGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ThreadPitchGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub Button_SpecialDepthGauge_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New SpecialDepthGaugeCalibration()
        AddHandler frm.Closed, AddressOf OnCalibrationWindowClosed
        frm.Show()
    End Sub

    Private Sub OnCalibrationWindowClosed(sender As Object, e As EventArgs)
        RefreshAllGrids()
    End Sub

    Private Sub TabButton_Click(sender As Object, e As RoutedEventArgs)
        Dim clickedButton As Button = DirectCast(sender, Button)

        ' Reset all tab buttons
        BtnRegularCalib.Tag = ""
        BtnNewEditionCalib.Tag = ""
        BtnReintroduction.Tag = ""
        BtnTempIssuance.Tag = ""
        BtnCalibrationMaster.Tag = ""
        BtnNGList.Tag = ""
        BtnCalibrationDashboard.Tag = ""
        BtnTest.Tag = ""

        ' Set selected tab button
        clickedButton.Tag = "Selected"

        ' Hide all tab views
        RegularCalibTabView.Visibility = Visibility.Collapsed
        NewEditionCalibTabView.Visibility = Visibility.Collapsed
        ReintroTabView.Visibility = Visibility.Collapsed
        TempIssuanceTabView.Visibility = Visibility.Collapsed
        CalibrationMasterTabView.Visibility = Visibility.Collapsed
        NGListTabView.Visibility = Visibility.Collapsed
        CalibrationDashboardTabView.Visibility = Visibility.Collapsed
        TestTabView.Visibility = Visibility.Collapsed

        ' Show corresponding tab view
        If clickedButton Is BtnRegularCalib Then
            RegularCalibTabView.Visibility = Visibility.Visible
            _mySql.CurrentTargetTrackingTable = "regular_calibration"
            LoadRegularCalibration()
        ElseIf clickedButton Is BtnNewEditionCalib Then
            NewEditionCalibTabView.Visibility = Visibility.Visible
            _mySql.CurrentTargetTrackingTable = "new_addition_calibration"
            LoadNewEditionCalibration()
        ElseIf clickedButton Is BtnReintroduction Then
            ReintroTabView.Visibility = Visibility.Visible
            _mySql.CurrentTargetTrackingTable = "reintroduction_calibration"
            LoadReintroductionCalibration()
        ElseIf clickedButton Is BtnTempIssuance Then
            TempIssuanceTabView.Visibility = Visibility.Visible
            _mySql.CurrentTargetTrackingTable = "temp_issuance_calibration"
            LoadTempIssuanceCalibration()
        ElseIf clickedButton Is BtnCalibrationMaster Then
            CalibrationMasterTabView.Visibility = Visibility.Visible
            ' Default to Details sub-tab
            BtnMasterDetails.Tag = "Selected"
            BtnMasterDatabase.Tag = ""
            MasterDetailsView.Visibility = Visibility.Visible
            MasterDatabaseView.Visibility = Visibility.Collapsed
            LoadCalibrationMasterDetails() ' Initial load
        ElseIf clickedButton Is BtnNGList Then
            NGListTabView.Visibility = Visibility.Visible
            LoadNGList()
        ElseIf clickedButton Is BtnCalibrationDashboard Then
            CalibrationDashboardTabView.Visibility = Visibility.Visible
            LoadCalibrationDashboardData()
        ElseIf clickedButton Is BtnTest Then
            TestTabView.Visibility = Visibility.Visible
        End If
    End Sub

    Private Sub DashboardSubTabButton_Click(sender As Object, e As RoutedEventArgs)
        Dim clickedButton As Button = DirectCast(sender, Button)

        BtnDashSubAllCombined.Tag = ""
        BtnDashSubRegularCalib.Tag = ""
        BtnDashSubNewEdition.Tag = ""
        BtnDashSubReintro.Tag = ""
        BtnDashSubTempIssuance.Tag = ""

        clickedButton.Tag = "Selected"

        If clickedButton Is BtnDashSubAllCombined Then
            _selectedDashboardScope = "ALL"
        ElseIf clickedButton Is BtnDashSubRegularCalib Then
            _selectedDashboardScope = "regular_calibration"
        ElseIf clickedButton Is BtnDashSubNewEdition Then
            _selectedDashboardScope = "new_addition_calibration"
        ElseIf clickedButton Is BtnDashSubReintro Then
            _selectedDashboardScope = "reintroduction_calibration"
        ElseIf clickedButton Is BtnDashSubTempIssuance Then
            _selectedDashboardScope = "temp_issuance_calibration"
        End If

        LoadCalibrationDashboardData()
    End Sub

    Private Sub ComboDashboardCycle_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _isInitializing Then Return
        LoadCalibrationDashboardData()
    End Sub

    Private Sub BtnRefreshDashboard_Click(sender As Object, e As RoutedEventArgs)
        LoadCalibrationDashboardData()
    End Sub

    Private Sub LoadCalibrationDashboardData()
        If ComboDashboardCycle Is Nothing OrElse ComboDashboardCycle.SelectedItem Is Nothing Then Return
        Dim selectedCycle As String = ComboDashboardCycle.SelectedItem.ToString()

        Try
            Dim tablesToQuery As New List(Of String)()
            If _selectedDashboardScope = "ALL" Then
                tablesToQuery.AddRange({"regular_calibration", "new_addition_calibration", "reintroduction_calibration", "temp_issuance_calibration"})
            Else
                tablesToQuery.Add(_selectedDashboardScope)
            End If

            Dim combinedDt As New DataTable()
            combinedDt.Columns.Add("instrument_name", GetType(String))
            combinedDt.Columns.Add("control_no", GetType(String))
            combinedDt.Columns.Add("status", GetType(String))
            combinedDt.Columns.Add("is_calibrated", GetType(String))
            combinedDt.Columns.Add("calibrated_date", GetType(String))
            combinedDt.Columns.Add("due_date", GetType(String))
            combinedDt.Columns.Add("calibration_status", GetType(String))
            combinedDt.Columns.Add("Department", GetType(String))

            For Each tbl In tablesToQuery
                Try
                    Dim sql = $"SELECT c.instrument_name, c.control_no, c.status, c.is_calibrated, c.calibrated_date, c.due_date, c.calibration_status, " &
                              $"COALESCE(NULLIF(d.Department, ''), 'Unassigned') AS Department " &
                              $"FROM `{tbl}` c " &
                              $"LEFT JOIN department_list d ON c.control_no = d.`Control No` AND c.CycleName = d.CycleName " &
                              $"WHERE c.CycleName = '{selectedCycle.Replace("'", "''")}'"
                    Dim dt = _mySql.ReadDatatable(sql)
                    For Each row As DataRow In dt.Rows
                        Dim nRow = combinedDt.NewRow()
                        nRow("instrument_name") = row("instrument_name").ToString()
                        nRow("control_no") = row("control_no").ToString()
                        nRow("status") = row("status").ToString()
                        nRow("is_calibrated") = row("is_calibrated").ToString()
                        nRow("calibrated_date") = row("calibrated_date").ToString()
                        nRow("due_date") = row("due_date").ToString()
                        nRow("calibration_status") = row("calibration_status").ToString()
                        nRow("Department") = row("Department").ToString()
                        combinedDt.Rows.Add(nRow)
                    Next
                Catch ex As Exception
                    Console.WriteLine($"Error reading {tbl}: " & ex.Message)
                End Try
            Next

            ' 1. Calculate Summary Totals
            Dim totalCount As Integer = combinedDt.Rows.Count
            Dim calibratedCount As Integer = 0
            Dim overdueCount As Integer = 0
            Dim pendingCount As Integer = 0

            Dim todayDate As Date = Date.Today

            For Each row As DataRow In combinedDt.Rows
                Dim isCal = row("is_calibrated").ToString().Equals("YES", StringComparison.OrdinalIgnoreCase)
                Dim calStatus = row("calibration_status").ToString().ToUpper()
                Dim dueDateStr = row("due_date").ToString()

                Dim isOverdueOrNG As Boolean = calStatus.Equals("FAIL") OrElse row("status").ToString().Equals("NG", StringComparison.OrdinalIgnoreCase)
                If Not isOverdueOrNG AndAlso Not isCal AndAlso Not String.IsNullOrEmpty(dueDateStr) Then
                    Dim dDate As Date
                    If Date.TryParse(dueDateStr, dDate) Then
                        If dDate < todayDate Then isOverdueOrNG = True
                    End If
                End If

                If isCal OrElse calStatus = "PASS" Then
                    calibratedCount += 1
                ElseIf isOverdueOrNG Then
                    overdueCount += 1
                Else
                    pendingCount += 1
                End If
            Next

            Dim ratePercent As Double = If(totalCount > 0, (calibratedCount / CDbl(totalCount)) * 100.0, 0.0)

            _calibDashboardVm.TotalItemsCount = totalCount
            _calibDashboardVm.CalibratedCount = calibratedCount
            _calibDashboardVm.PendingCount = pendingCount
            _calibDashboardVm.OverdueNGCount = overdueCount
            _calibDashboardVm.CompletionRatePercent = ratePercent

            ' 2. Pie Chart: Calibration Status
            Dim pieSeries As New List(Of ISeries)()
            pieSeries.Add(New PieSeries(Of Integer) With {
                .Values = New Integer() {calibratedCount},
                .Name = "Calibrated",
                .Fill = New SolidColorPaint(SKColor.Parse("#10B981"))
            })
            pieSeries.Add(New PieSeries(Of Integer) With {
                .Values = New Integer() {pendingCount},
                .Name = "Pending",
                .Fill = New SolidColorPaint(SKColor.Parse("#F59E0B"))
            })
            pieSeries.Add(New PieSeries(Of Integer) With {
                .Values = New Integer() {overdueCount},
                .Name = "Overdue / NG",
                .Fill = New SolidColorPaint(SKColor.Parse("#EF4444"))
            })
            _calibDashboardVm.StatusPieSeries = pieSeries.ToArray()

            ' 3. Department Wise Breakdown
            Dim deptDict As New Dictionary(Of String, Tuple(Of Integer, Integer))()
            For Each row As DataRow In combinedDt.Rows
                Dim dName = row("Department").ToString()
                If String.IsNullOrWhiteSpace(dName) Then dName = "Unassigned"
                Dim isCal = row("is_calibrated").ToString().Equals("YES", StringComparison.OrdinalIgnoreCase) OrElse row("calibration_status").ToString().Equals("PASS", StringComparison.OrdinalIgnoreCase)

                If Not deptDict.ContainsKey(dName) Then
                    deptDict(dName) = New Tuple(Of Integer, Integer)(0, 0)
                End If
                Dim cur = deptDict(dName)
                deptDict(dName) = New Tuple(Of Integer, Integer)(cur.Item1 + 1, cur.Item2 + If(isCal, 1, 0))
            Next

            _calibDeptData.Clear()
            _calibDashboardVm.DepartmentDetails.Clear()

            For Each kvp In deptDict.OrderByDescending(Function(x) x.Value.Item1)
                Dim deptName = kvp.Key
                Dim total = kvp.Value.Item1
                Dim calib = kvp.Value.Item2
                Dim pend = Math.Max(0, total - calib)
                Dim rateStr = If(total > 0, $"{(calib / CDbl(total)) * 100.0:F1}%", "0.0%")

                Dim item As New DepartmentCalibDetailItem With {
                    .DepartmentName = deptName,
                    .TotalCount = total,
                    .CalibratedCount = calib,
                    .PendingCount = pend,
                    .CompletionRate = rateStr
                }
                _calibDashboardVm.DepartmentDetails.Add(item)
                _calibDeptData.Add(item)
            Next

            RenderDepartmentCalibChart()

            ' 4. Gauge Type Wise Breakdown
            Dim typeDict As New Dictionary(Of String, Tuple(Of Integer, Integer))()
            For Each row As DataRow In combinedDt.Rows
                Dim tName = row("instrument_name").ToString()
                If String.IsNullOrWhiteSpace(tName) Then tName = "Unknown"
                Dim isCal = row("is_calibrated").ToString().Equals("YES", StringComparison.OrdinalIgnoreCase) OrElse row("calibration_status").ToString().Equals("PASS", StringComparison.OrdinalIgnoreCase)

                If Not typeDict.ContainsKey(tName) Then
                    typeDict(tName) = New Tuple(Of Integer, Integer)(0, 0)
                End If
                Dim cur = typeDict(tName)
                typeDict(tName) = New Tuple(Of Integer, Integer)(cur.Item1 + 1, cur.Item2 + If(isCal, 1, 0))
            Next

            _calibGaugeTypeData.Clear()
            _calibDashboardVm.GaugeTypeDetails.Clear()

            For Each kvp In typeDict.OrderByDescending(Function(x) x.Value.Item1)
                Dim tName = kvp.Key
                Dim total = kvp.Value.Item1
                Dim calib = kvp.Value.Item2
                Dim pend = Math.Max(0, total - calib)
                Dim rateStr = If(total > 0, $"{(calib / CDbl(total)) * 100.0:F1}%", "0.0%")

                Dim item As New GaugeTypeCalibDetailItem With {
                    .GaugeTypeName = tName,
                    .TotalCount = total,
                    .CalibratedCount = calib,
                    .PendingCount = pend,
                    .CompletionRate = rateStr
                }
                _calibDashboardVm.GaugeTypeDetails.Add(item)
                _calibGaugeTypeData.Add(item)
            Next

            RenderGaugeTypeCalibChart()

            ' 5. Daily Calibration Activity Trend Graph
            Dim dateDict As New SortedDictionary(Of Date, Integer)()
            For Each row As DataRow In combinedDt.Rows
                Dim isCal = row("is_calibrated").ToString().Equals("YES", StringComparison.OrdinalIgnoreCase) OrElse row("calibration_status").ToString().Equals("PASS", StringComparison.OrdinalIgnoreCase)
                If isCal Then
                    Dim calDateStr = row("calibrated_date").ToString()
                    Dim parsedDate As Date
                    If Date.TryParse(calDateStr, parsedDate) Then
                        Dim dKey = parsedDate.Date
                        If Not dateDict.ContainsKey(dKey) Then
                            dateDict(dKey) = 0
                        End If
                        dateDict(dKey) += 1
                    End If
                End If
            Next

            _combinedDtCache = combinedDt
            _trendDates.Clear()

            Dim dateLabels As New List(Of String)()
            Dim dateValues As New List(Of Integer)()
            For Each kvp In dateDict
                _trendDates.Add(kvp.Key)
                dateLabels.Add(kvp.Key.ToString("dd-MMM"))
                dateValues.Add(kvp.Value)
            Next

            If dateLabels.Count = 0 Then
                dateLabels.Add("No Data")
                dateValues.Add(0)
            End If

            _calibDashboardVm.TrendSeries = {
                New LineSeries(Of Integer) With {
                    .Values = dateValues.ToArray(),
                    .Name = "Daily Calibrated",
                    .Stroke = New SolidColorPaint(SKColor.Parse("#0263E0")) With {.StrokeThickness = 3},
                    .GeometrySize = 8,
                    .Fill = New SolidColorPaint(SKColor.Parse("#1A0263E0"))
                }
            }
            _calibDashboardVm.TrendXAxes = {
                New Axis With {
                    .Labels = dateLabels.ToArray(),
                    .LabelsRotation = 45,
                    .TextSize = 10
                }
            }

        Catch ex As Exception
            MessageBox.Show("Error loading Calibration Dashboard data: " & ex.Message, "Dashboard Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub MasterSubTabButton_Click(sender As Object, e As RoutedEventArgs)
        Dim clickedButton As Button = DirectCast(sender, Button)

        ' Reset all master sub-tab buttons
        BtnMasterDetails.Tag = ""
        BtnMasterDatabase.Tag = ""

        ' Set selected sub-tab button
        clickedButton.Tag = "Selected"

        ' Hide all master sub-tab views
        MasterDetailsView.Visibility = Visibility.Collapsed
        MasterDatabaseView.Visibility = Visibility.Collapsed

        ' Show corresponding sub-tab view
        If clickedButton Is BtnMasterDetails Then
            MasterDetailsView.Visibility = Visibility.Visible
            LoadCalibrationMasterDetails()
        ElseIf clickedButton Is BtnMasterDatabase Then
            MasterDatabaseView.Visibility = Visibility.Visible
            LoadCalibrationMasterTypesCards()
        End If
    End Sub

    Private Sub LoadCalibrationMasterYears()
        Try
            Dim dt = _mySql.ReadDatatable("SELECT DISTINCT YEAR(CalDate) as CalYear FROM calibrationmaster_details WHERE CalDate IS NOT NULL ORDER BY CalYear DESC")
            ComboYear.Items.Clear()
            For Each row As DataRow In dt.Rows
                ComboYear.Items.Add(row("CalYear").ToString())
            Next

            If ComboYear.Items.Count > 0 Then
                ComboYear.SelectedIndex = 0
            Else
                ' If no records, just add current year as placeholder
                ComboYear.Items.Add(DateTime.Now.Year.ToString())
                ComboYear.SelectedIndex = 0
            End If
        Catch ex As Exception
            Console.WriteLine("Error loading master years: " & ex.Message)
        End Try
    End Sub

    Private Sub ComboYear_SelectionChanged(sender As Object, e As SelectionChangedEventArgs)
        If _isInitializing Then Return
        LoadCalibrationMasterDetails()
    End Sub

    Private Sub LoadCalibrationMasterDetails()
        If ComboYear.SelectedItem Is Nothing Then Return
        Dim selectedYear = ComboYear.SelectedItem.ToString()

        Try
            Dim query = $"SELECT * FROM calibrationmaster_details WHERE YEAR(CalDate) = {selectedYear} ORDER BY CalDate DESC"
            Dim dt = _mySql.ReadDatatable(query)
            MasterDetailsDataGrid.ItemsSource = dt.DefaultView
        Catch ex As Exception
            MessageBox.Show("Error loading calibration master details: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnViewMasterDocument_Click(sender As Object, e As RoutedEventArgs)
        Dim btn = DirectCast(sender, Button)
        Dim row = TryCast(btn.DataContext, DataRowView)
        If row Is Nothing Then Return

        Dim uploadedDoc = row("uploaded_doc").ToString()
        Dim masterName = row("Description").ToString()

        If String.IsNullOrEmpty(uploadedDoc) Then
            MessageBox.Show("No document uploaded for this record.", "Information", MessageBoxButton.OK, MessageBoxImage.Information)
            Return
        End If

        Try
            Dim appPath = AppDomain.CurrentDomain.BaseDirectory
            Dim filePath = System.IO.Path.Combine(appPath, uploadedDoc)

            If System.IO.File.Exists(filePath) Then
                Process.Start(New ProcessStartInfo(filePath) With {.UseShellExecute = True})
            Else
                MessageBox.Show("The document file could not be found." & vbCrLf & filePath, "File Not Found", MessageBoxButton.OK, MessageBoxImage.Warning)
            End If
        Catch ex As Exception
            MessageBox.Show("Error opening document: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub LoadCalibrationMasterTypesCards()
        Try
            Dim dt = _mySql.GetCalibrationMasterTypes()
            If dt IsNot Nothing AndAlso dt.Columns.Contains("CalibrationMasterName") Then
                ' Map column so the common card binding (instrument_name) works.
                dt.Columns("CalibrationMasterName").ColumnName = "instrument_name"
                CalibrationMasterCardsControl.ItemsSource = dt.DefaultView
            Else
                CalibrationMasterCardsControl.ItemsSource = Nothing
            End If
        Catch ex As Exception
            MessageBox.Show("Error loading master cards: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub SubTabButton_Click(sender As Object, e As RoutedEventArgs)
        Dim clickedButton As Button = DirectCast(sender, Button)

        ' Which tab group is this button in?
        Dim parentStack = TryCast(clickedButton.Parent, StackPanel)
        If parentStack Is Nothing Then Return

        ' Reset tags for all buttons in this group
        For Each child In parentStack.Children
            If TypeOf child Is Button Then
                DirectCast(child, Button).Tag = ""
            End If
        Next

        ' Set selected tab tag
        clickedButton.Tag = "Selected"

        ' Handle Regular Calibration Sub-tabs
        If clickedButton Is BtnStatusTab OrElse clickedButton Is BtnInstrumentTab OrElse clickedButton Is BtnGaugeTab Then
            StatusTabView.Visibility = If(clickedButton Is BtnStatusTab, Visibility.Visible, Visibility.Collapsed)
            InstrumentTabView.Visibility = If(clickedButton Is BtnInstrumentTab, Visibility.Visible, Visibility.Collapsed)
            GaugeTabView.Visibility = If(clickedButton Is BtnGaugeTab, Visibility.Visible, Visibility.Collapsed)
            CardDetailTabView.Visibility = Visibility.Collapsed
            If clickedButton Is BtnStatusTab Then LoadRegularCalibration()

            ' Handle New Edition Sub-tabs
        ElseIf clickedButton Is BtnNewEditionStatusTab OrElse clickedButton Is BtnNewEditionInstrumentTab OrElse clickedButton Is BtnNewEditionGaugeTab Then
            NewEditionStatusTabView.Visibility = If(clickedButton Is BtnNewEditionStatusTab, Visibility.Visible, Visibility.Collapsed)
            NewEditionInstrumentTabView.Visibility = If(clickedButton Is BtnNewEditionInstrumentTab, Visibility.Visible, Visibility.Collapsed)
            NewEditionGaugeTabView.Visibility = If(clickedButton Is BtnNewEditionGaugeTab, Visibility.Visible, Visibility.Collapsed)
            NewEditionCardDetailTabView.Visibility = Visibility.Collapsed
            If clickedButton Is BtnNewEditionStatusTab Then LoadNewEditionCalibration()

            ' Handle Reintroduction Sub-tabs
        ElseIf clickedButton Is BtnReintroStatusTab OrElse clickedButton Is BtnReintroInstrumentTab OrElse clickedButton Is BtnReintroGaugeTab Then
            ReintroStatusTabView.Visibility = If(clickedButton Is BtnReintroStatusTab, Visibility.Visible, Visibility.Collapsed)
            ReintroInstrumentTabView.Visibility = If(clickedButton Is BtnReintroInstrumentTab, Visibility.Visible, Visibility.Collapsed)
            ReintroGaugeTabView.Visibility = If(clickedButton Is BtnReintroGaugeTab, Visibility.Visible, Visibility.Collapsed)
            ReintroCardDetailTabView.Visibility = Visibility.Collapsed
            If clickedButton Is BtnReintroStatusTab Then LoadReintroductionCalibration()

            ' Handle Temp Issuance Sub-tabs
        ElseIf clickedButton Is BtnTempIssuanceStatusTab OrElse clickedButton Is BtnTempIssuanceInstrumentTab OrElse clickedButton Is BtnTempIssuanceGaugeTab Then
            TempIssuanceStatusTabView.Visibility = If(clickedButton Is BtnTempIssuanceStatusTab, Visibility.Visible, Visibility.Collapsed)
            TempIssuanceInstrumentTabView.Visibility = If(clickedButton Is BtnTempIssuanceInstrumentTab, Visibility.Visible, Visibility.Collapsed)
            TempIssuanceGaugeTabView.Visibility = If(clickedButton Is BtnTempIssuanceGaugeTab, Visibility.Visible, Visibility.Collapsed)
            TempIssuanceCardDetailTabView.Visibility = Visibility.Collapsed
            If clickedButton Is BtnTempIssuanceStatusTab Then LoadTempIssuanceCalibration()
        End If
    End Sub

    Private Sub TestTabSelector_Click(sender As Object, e As RoutedEventArgs)
        Dim clickedButton As Button = DirectCast(sender, Button)

        ' Reset test tab selector tags
        BtnTestInstruments.Tag = ""
        BtnTestGauges.Tag = ""

        ' Set selected tab tag
        clickedButton.Tag = "Selected"

        ' Toggle visibility
        If clickedButton Is BtnTestInstruments Then
            TestInstrumentsPanel.Visibility = Visibility.Visible
            TestGaugesPanel.Visibility = Visibility.Collapsed
        ElseIf clickedButton Is BtnTestGauges Then
            TestGaugesPanel.Visibility = Visibility.Visible
            TestInstrumentsPanel.Visibility = Visibility.Collapsed
        End If
    End Sub

    Private Sub Card_MouseLeftButtonDown(sender As Object, e As Input.MouseButtonEventArgs)
        Dim border = DirectCast(sender, Border)
        Dim row = TryCast(border.DataContext, DataRowView)
        If row Is Nothing Then Return

        Dim instrumentName = row("instrument_name").ToString()
        ShowCardDetails(instrumentName)
    End Sub

    Private Sub MasterCard_MouseLeftButtonDown(sender As Object, e As Input.MouseButtonEventArgs)
        Dim border = DirectCast(sender, Border)
        Dim row = TryCast(border.DataContext, DataRowView)
        If row Is Nothing Then Return

        Dim masterName = row("instrument_name").ToString()

        ' Navigate to generic calibration master management page entirely
        Me.NavigationService.Navigate(New CalibrationMasterManagementPage(masterName))
    End Sub

    Private Sub ShowCardDetails(instrumentName As String)
        ' Store current tab to return to it later based on active major tab
        If RegularCalibTabView.Visibility = Visibility.Visible Then
            If GaugeTabView.Visibility = Visibility.Visible OrElse (BtnGaugeTab IsNot Nothing AndAlso BtnGaugeTab.Tag IsNot Nothing AndAlso BtnGaugeTab.Tag.ToString() = "Selected") Then
                _previousTab = GaugeTabView
            Else
                _previousTab = InstrumentTabView
            End If
        ElseIf NewEditionCalibTabView.Visibility = Visibility.Visible Then
            If NewEditionGaugeTabView.Visibility = Visibility.Visible OrElse (BtnNewEditionGaugeTab IsNot Nothing AndAlso BtnNewEditionGaugeTab.Tag IsNot Nothing AndAlso BtnNewEditionGaugeTab.Tag.ToString() = "Selected") Then
                _previousTab = NewEditionGaugeTabView
            Else
                _previousTab = NewEditionInstrumentTabView
            End If
        ElseIf ReintroTabView.Visibility = Visibility.Visible Then
            If ReintroGaugeTabView.Visibility = Visibility.Visible OrElse (BtnReintroGaugeTab IsNot Nothing AndAlso BtnReintroGaugeTab.Tag IsNot Nothing AndAlso BtnReintroGaugeTab.Tag.ToString() = "Selected") Then
                _previousTab = ReintroGaugeTabView
            Else
                _previousTab = ReintroInstrumentTabView
            End If
        ElseIf TempIssuanceTabView.Visibility = Visibility.Visible Then
            If TempIssuanceGaugeTabView.Visibility = Visibility.Visible OrElse (BtnTempIssuanceGaugeTab IsNot Nothing AndAlso BtnTempIssuanceGaugeTab.Tag IsNot Nothing AndAlso BtnTempIssuanceGaugeTab.Tag.ToString() = "Selected") Then
                _previousTab = TempIssuanceGaugeTabView
            Else
                _previousTab = TempIssuanceInstrumentTabView
            End If
        End If

        ' Hide card views
        InstrumentTabView.Visibility = Visibility.Collapsed
        GaugeTabView.Visibility = Visibility.Collapsed
        NewEditionInstrumentTabView.Visibility = Visibility.Collapsed
        NewEditionGaugeTabView.Visibility = Visibility.Collapsed
        ReintroInstrumentTabView.Visibility = Visibility.Collapsed
        ReintroGaugeTabView.Visibility = Visibility.Collapsed
        TempIssuanceInstrumentTabView.Visibility = Visibility.Collapsed
        TempIssuanceGaugeTabView.Visibility = Visibility.Collapsed

        _currentInstrumentName = instrumentName

        ' Show detail view based on active major tab
        If RegularCalibTabView.Visibility = Visibility.Visible Then
            CardDetailTabView.Visibility = Visibility.Visible
            TxtDetailTitle.Text = $"Calibration: {instrumentName}"
            ' Determine which split table to query based on which card tab was active
            If _previousTab Is GaugeTabView OrElse (BtnGaugeTab IsNot Nothing AndAlso BtnGaugeTab.Tag IsNot Nothing AndAlso BtnGaugeTab.Tag.ToString() = "Selected") Then
                _currentRegularCalibCardTable = "regular_calibration_gauge"
            Else
                _currentRegularCalibCardTable = "regular_calibration_instrument"
            End If
            LoadCardDetailData(_currentRegularCalibCardTable, ComboCycle, DetailCalibDataGrid, instrumentName)
        ElseIf NewEditionCalibTabView.Visibility = Visibility.Visible Then
            NewEditionCardDetailTabView.Visibility = Visibility.Visible
            TxtNewEditionDetailTitle.Text = $"Calibration: {instrumentName}"
            LoadCardDetailData("new_addition_calibration", ComboNewEditionCycle, NewEditionDetailCalibDataGrid, instrumentName)
        ElseIf ReintroTabView.Visibility = Visibility.Visible Then
            ReintroCardDetailTabView.Visibility = Visibility.Visible
            TxtReintroDetailTitle.Text = $"Calibration: {instrumentName}"
            LoadCardDetailData("reintroduction_calibration", ComboReintroCycle, ReintroDetailCalibDataGrid, instrumentName)
        ElseIf TempIssuanceTabView.Visibility = Visibility.Visible Then
            TempIssuanceCardDetailTabView.Visibility = Visibility.Visible
            TxtTempIssuanceDetailTitle.Text = $"Calibration: {instrumentName}"
            LoadCardDetailData("temp_issuance_calibration", ComboTempIssuanceCycle, TempIssuanceDetailCalibDataGrid, instrumentName)
        End If
    End Sub

    Private Sub BtnViewGroupResult_Click(sender As Object, e As RoutedEventArgs)
        If String.IsNullOrEmpty(_currentInstrumentName) Then Return

        Dim selectedCycle = ""
        If RegularCalibTabView.Visibility = Visibility.Visible AndAlso ComboCycle.SelectedItem IsNot Nothing Then
            selectedCycle = ComboCycle.SelectedItem.ToString()
        ElseIf NewEditionCalibTabView.Visibility = Visibility.Visible AndAlso ComboNewEditionCycle.SelectedItem IsNot Nothing Then
            selectedCycle = ComboNewEditionCycle.SelectedItem.ToString()
        ElseIf ReintroTabView.Visibility = Visibility.Visible AndAlso ComboReintroCycle.SelectedItem IsNot Nothing Then
            selectedCycle = ComboReintroCycle.SelectedItem.ToString()
        ElseIf TempIssuanceTabView.Visibility = Visibility.Visible AndAlso ComboTempIssuanceCycle.SelectedItem IsNot Nothing Then
            selectedCycle = ComboTempIssuanceCycle.SelectedItem.ToString()
        Else
            Return
        End If

        ' Open the new summary window
        Dim frm As New CalibrationResultSummaryWindow(_currentInstrumentName, selectedCycle)
        frm.Owner = Window.GetWindow(Me)
        frm.ShowDialog()
    End Sub

    Private Sub LoadCardDetailData(tableName As String, comboCycle As ComboBox, dataGrid As DataGrid, instrumentName As String, Optional searchKeyword As String = "")
        If comboCycle.SelectedItem Is Nothing Then Return
        Dim selectedCycle = comboCycle.SelectedItem.ToString()

        Try
            Dim whereSearch As String = ""
            If Not String.IsNullOrEmpty(searchKeyword) Then
                whereSearch = $" AND control_no LIKE '%{searchKeyword.Replace("'", "''")}%'"
            End If

            Dim query = $"SELECT instrument_name, control_no, status, is_calibrated, calibrated_date, due_date, calibration_status " &
                        $"FROM {tableName} " &
                        $"WHERE CycleName = '{selectedCycle.Replace("'", "''")}' " &
                        $"AND instrument_name = '{instrumentName.Replace("'", "''")}'{whereSearch}"
            Dim dt = _mySql.ReadDatatable(query)
            dataGrid.ItemsSource = dt.DefaultView
        Catch ex As Exception
            MessageBox.Show($"Error loading details for {tableName}: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnSearchDetail_Click(sender As Object, e As RoutedEventArgs)
        LoadCardDetailData(_currentRegularCalibCardTable, ComboCycle, DetailCalibDataGrid, _currentInstrumentName, TxtSearchDetail.Text.Trim())
    End Sub

    Private Sub TxtSearchDetail_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadCardDetailData(_currentRegularCalibCardTable, ComboCycle, DetailCalibDataGrid, _currentInstrumentName, TxtSearchDetail.Text.Trim())
            e.Handled = True
        End If
    End Sub

    Private Sub BtnSearchNewEditionDetail_Click(sender As Object, e As RoutedEventArgs)
        LoadCardDetailData("new_addition_calibration", ComboNewEditionCycle, NewEditionDetailCalibDataGrid, _currentInstrumentName, TxtSearchNewEditionDetail.Text.Trim())
    End Sub

    Private Sub TxtSearchNewEditionDetail_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadCardDetailData("new_addition_calibration", ComboNewEditionCycle, NewEditionDetailCalibDataGrid, _currentInstrumentName, TxtSearchNewEditionDetail.Text.Trim())
            e.Handled = True
        End If
    End Sub

    Private Sub BtnSearchReintroDetail_Click(sender As Object, e As RoutedEventArgs)
        LoadCardDetailData("reintroduction_calibration", ComboReintroCycle, ReintroDetailCalibDataGrid, _currentInstrumentName, TxtSearchReintroDetail.Text.Trim())
    End Sub

    Private Sub TxtSearchReintroDetail_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadCardDetailData("reintroduction_calibration", ComboReintroCycle, ReintroDetailCalibDataGrid, _currentInstrumentName, TxtSearchReintroDetail.Text.Trim())
            e.Handled = True
        End If
    End Sub

    Private Sub BtnSearchTempIssuanceDetail_Click(sender As Object, e As RoutedEventArgs)
        LoadCardDetailData("temp_issuance_calibration", ComboTempIssuanceCycle, TempIssuanceDetailCalibDataGrid, _currentInstrumentName, TxtSearchTempIssuanceDetail.Text.Trim())
    End Sub

    Private Sub TxtSearchTempIssuanceDetail_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            LoadCardDetailData("temp_issuance_calibration", ComboTempIssuanceCycle, TempIssuanceDetailCalibDataGrid, _currentInstrumentName, TxtSearchTempIssuanceDetail.Text.Trim())
            e.Handled = True
        End If
    End Sub

    Private Sub BtnBackToCards_Click(sender As Object, e As RoutedEventArgs)
        CardDetailTabView.Visibility = Visibility.Collapsed
        NewEditionCardDetailTabView.Visibility = Visibility.Collapsed
        ReintroCardDetailTabView.Visibility = Visibility.Collapsed
        TempIssuanceCardDetailTabView.Visibility = Visibility.Collapsed

        If RegularCalibTabView.Visibility = Visibility.Visible Then
            If _previousTab Is GaugeTabView OrElse (BtnGaugeTab IsNot Nothing AndAlso BtnGaugeTab.Tag IsNot Nothing AndAlso BtnGaugeTab.Tag.ToString() = "Selected") Then
                GaugeTabView.Visibility = Visibility.Visible
                InstrumentTabView.Visibility = Visibility.Collapsed
                StatusTabView.Visibility = Visibility.Collapsed
            Else
                InstrumentTabView.Visibility = Visibility.Visible
                GaugeTabView.Visibility = Visibility.Collapsed
                StatusTabView.Visibility = Visibility.Collapsed
            End If
        ElseIf NewEditionCalibTabView.Visibility = Visibility.Visible Then
            If _previousTab Is NewEditionGaugeTabView OrElse (BtnNewEditionGaugeTab IsNot Nothing AndAlso BtnNewEditionGaugeTab.Tag IsNot Nothing AndAlso BtnNewEditionGaugeTab.Tag.ToString() = "Selected") Then
                NewEditionGaugeTabView.Visibility = Visibility.Visible
                NewEditionInstrumentTabView.Visibility = Visibility.Collapsed
                NewEditionStatusTabView.Visibility = Visibility.Collapsed
            Else
                NewEditionInstrumentTabView.Visibility = Visibility.Visible
                NewEditionGaugeTabView.Visibility = Visibility.Collapsed
                NewEditionStatusTabView.Visibility = Visibility.Collapsed
            End If
        ElseIf ReintroTabView.Visibility = Visibility.Visible Then
            If _previousTab Is ReintroGaugeTabView OrElse (BtnReintroGaugeTab IsNot Nothing AndAlso BtnReintroGaugeTab.Tag IsNot Nothing AndAlso BtnReintroGaugeTab.Tag.ToString() = "Selected") Then
                ReintroGaugeTabView.Visibility = Visibility.Visible
                ReintroInstrumentTabView.Visibility = Visibility.Collapsed
                ReintroStatusTabView.Visibility = Visibility.Collapsed
            Else
                ReintroInstrumentTabView.Visibility = Visibility.Visible
                ReintroGaugeTabView.Visibility = Visibility.Collapsed
                ReintroStatusTabView.Visibility = Visibility.Collapsed
            End If
        ElseIf TempIssuanceTabView.Visibility = Visibility.Visible Then
            If _previousTab Is TempIssuanceGaugeTabView OrElse (BtnTempIssuanceGaugeTab IsNot Nothing AndAlso BtnTempIssuanceGaugeTab.Tag IsNot Nothing AndAlso BtnTempIssuanceGaugeTab.Tag.ToString() = "Selected") Then
                TempIssuanceGaugeTabView.Visibility = Visibility.Visible
                TempIssuanceInstrumentTabView.Visibility = Visibility.Collapsed
                TempIssuanceStatusTabView.Visibility = Visibility.Collapsed
            Else
                TempIssuanceInstrumentTabView.Visibility = Visibility.Visible
                TempIssuanceGaugeTabView.Visibility = Visibility.Collapsed
                TempIssuanceStatusTabView.Visibility = Visibility.Collapsed
            End If
        Else
            If _previousTab IsNot Nothing Then
                _previousTab.Visibility = Visibility.Visible
            End If
        End If
    End Sub

    Private Sub BtnViewResult_Click(sender As Object, e As RoutedEventArgs)
        Dim frm As New ResultWindow()
        frm.Owner = Window.GetWindow(Me)
        frm.ShowDialog()
    End Sub

    Private Sub ControlNo_Click(sender As Object, e As RoutedEventArgs)
        Dim btn = DirectCast(sender, Button)
        Dim row = TryCast(btn.DataContext, DataRowView)
        If row Is Nothing Then Return

        Dim controlNo = row("control_no").ToString()

        ' Check if already calibrated
        Dim isCalib = row("is_calibrated").ToString()
        
        Dim selectedCycle As String = ""
        If RegularCalibTabView.Visibility = Visibility.Visible Then
            selectedCycle = If(ComboCycle.SelectedItem IsNot Nothing, ComboCycle.SelectedItem.ToString(), "")
        ElseIf NewEditionCalibTabView.Visibility = Visibility.Visible Then
            selectedCycle = If(ComboNewEditionCycle.SelectedItem IsNot Nothing, ComboNewEditionCycle.SelectedItem.ToString(), "")
        ElseIf ReintroTabView.Visibility = Visibility.Visible Then
            selectedCycle = If(ComboReintroCycle.SelectedItem IsNot Nothing, ComboReintroCycle.SelectedItem.ToString(), "")
        ElseIf TempIssuanceTabView.Visibility = Visibility.Visible Then
            selectedCycle = If(ComboTempIssuanceCycle.SelectedItem IsNot Nothing, ComboTempIssuanceCycle.SelectedItem.ToString(), "")
        Else
            selectedCycle = If(ComboCycle.SelectedItem IsNot Nothing, ComboCycle.SelectedItem.ToString(), "")
        End If

        If String.IsNullOrEmpty(selectedCycle) Then
            selectedCycle = GetCurrentCycleName()
        End If

        Dim activeCycle = GetCurrentCycleName()

        If isCalib.Equals("YES", StringComparison.OrdinalIgnoreCase) Then
            ' Only allow editing if it's the active cycle
            If selectedCycle <> activeCycle Then
                MessageBox.Show("This instrument has already been calibrated in a historical cycle and cannot be modified.", "Historical Record Protected", MessageBoxButton.OK, MessageBoxImage.Information)
                Return
            End If

            ' If active cycle, ask for confirmation to edit
            Dim result = MessageBox.Show("This instrument has already been calibrated in the current cycle. Do you want to edit the existing record?", "Edit Calibration", MessageBoxButton.YesNo, MessageBoxImage.Question)
            If result <> MessageBoxResult.Yes Then Return
        End If

        ' 1. Get Size from inventory (interchangeability/department_list)
        Dim size = _mySql.GetInstrumentSizeByControlNo(controlNo)

        ' 2. Resolve Form Name from calibrationmapping
        Dim formName = _mySql.GetCalibrationMappingForm(controlNo, size)

        If formName = "DialGauge" Then
            formName = "DialGuage100"
        ElseIf formName = "DialTestIndicator" Then
            formName = "Dialtestindicator100"
        ElseIf formName = "BoreGauge" Then
            formName = "BoreGauge3"
        ElseIf formName = "HeightGauge300" Then
            formName = "HeightGauge600"
        End If

        If Not String.IsNullOrEmpty(formName) Then
            Try
                ' 3. Open Window using reflection
                ' RootNamespace is "Honda" as seen in .vbproj
                Dim typeName = "Honda." & formName
                Dim winType = Type.GetType(typeName)

                ' Fallback if Honda prefix isn't needed or different
                If winType Is Nothing Then
                    winType = Assembly.GetExecutingAssembly().GetType(typeName)
                End If
                If winType Is Nothing Then
                    winType = Assembly.GetExecutingAssembly().GetType(formName)
                End If

                If winType IsNot Nothing Then
                    Dim win = DirectCast(Activator.CreateInstance(winType), Window)
                    win.Owner = Window.GetWindow(Me)

                    ' Always pass TargetCycle so the calibration form knows the active cycle
                    Dim propCycle = winType.GetProperty("TargetCycle")
                    If propCycle IsNot Nothing Then propCycle.SetValue(win, selectedCycle)

                    ' Pass CalibrationType based on which tab is active
                    Dim calType As String = "Regular"
                    If NewEditionCalibTabView.Visibility = Visibility.Visible Then
                        calType = "New Addition"
                    ElseIf ReintroTabView.Visibility = Visibility.Visible Then
                        calType = "Reintroduction"
                    ElseIf TempIssuanceTabView.Visibility = Visibility.Visible Then
                        calType = "Temp Issuance"
                    End If
                    Dim propCalType = winType.GetProperty("CalibrationType")
                    If propCalType IsNot Nothing Then propCalType.SetValue(win, calType)

                    ' Set Edit mode if applicable
                    If isCalib.Equals("YES", StringComparison.OrdinalIgnoreCase) Then
                        Dim propEdit = winType.GetProperty("IsEditMode")
                        If propEdit IsNot Nothing Then propEdit.SetValue(win, True)
                    End If

                    ' Auto-populate Control No, and directly populate Size ComboBox
                    Try
                        ' Set Control No
                        Dim txtCtrl = TryCast(win.FindName("TextBox1"), TextBox)
                        If txtCtrl Is Nothing Then txtCtrl = TryCast(win.FindName("TxtControlNo"), TextBox)
                        If txtCtrl IsNot Nothing Then txtCtrl.Text = controlNo

                        ' Determine category for size lookup
                        Dim mappingCat = _mySql.ReadDatatable(
                                $"SELECT category FROM calibrationmapping WHERE type_name = '{formName.Replace("'", "''")}' LIMIT 1")
                        Dim sizeCat As String = "Instrument"
                        If mappingCat.Rows.Count > 0 AndAlso mappingCat.Rows(0)("category").ToString().ToLower() = "gauge" Then
                            sizeCat = "Gauge"
                        End If

                        ' TextBox21 is a ComboBox in instrument forms — populate its ItemsSource directly
                        Dim cmbSize = TryCast(win.FindName("TextBox21"), ComboBox)
                        If cmbSize IsNot Nothing Then
                            Dim prefix = MySQLClass.ExtractPrefix(controlNo)
                            Dim sizes = _mySql.GetSizesForGroup(prefix, sizeCat)
                            cmbSize.ItemsSource = sizes
                            ' Auto-select matching size
                            If Not String.IsNullOrEmpty(size) AndAlso sizes.Count > 0 Then
                                Dim cleanTarget = size.ToLower().Replace("mm", "").Replace(" ", "").Trim()
                                Dim matched = sizes.FirstOrDefault(
                                        Function(s) s.ToLower().Replace("mm", "").Replace(" ", "").Trim() = cleanTarget)
                                If matched IsNot Nothing Then
                                    cmbSize.SelectedItem = matched
                                ElseIf sizes.Count = 1 Then
                                    cmbSize.SelectedIndex = 0
                                End If
                            End If
                        Else
                            ' Fallback for gauge forms that use plain TextBox (TxtSize / TxtGoSize)
                            Dim txtSizeFallback = TryCast(win.FindName("TxtSize"), TextBox)
                            If txtSizeFallback Is Nothing Then txtSizeFallback = TryCast(win.FindName("TxtGoSize"), TextBox)
                            If txtSizeFallback IsNot Nothing Then txtSizeFallback.Text = size
                        End If
                    Catch
                        ' Ignore if controls don't exist
                    End Try

                    win.ShowDialog()

                    ' Refresh grid after potential calibration
                    RefreshAllGrids()
                Else
                    MessageBox.Show($"Calibration form class '{formName}' could not be found in the application.{vbCrLf}Please check if the form name in settings matches the actual window name.", "Mapping Resolution Error", MessageBoxButton.OK, MessageBoxImage.Warning)
                End If
            Catch ex As Exception
                MessageBox.Show("Error opening calibration form: " & ex.Message, "System Error", MessageBoxButton.OK, MessageBoxImage.Error)
            End Try
        Else
            MessageBox.Show($"No calibration form mapping found for this instrument group/prefix and calibration category.{vbCrLf}{vbCrLf}Control No: {controlNo}{vbCrLf}Size: {If(String.IsNullOrEmpty(size), "Unknown", size)}{vbCrLf}{vbCrLf}You can configure this in Settings -> Calibration Mapping.", "Mapping Not Found", MessageBoxButton.OK, MessageBoxImage.Information)
        End If
    End Sub

    Private Sub LoadNGList()
        If ComboCycle.SelectedItem Is Nothing Then Return
        Dim selectedCycle = ComboCycle.SelectedItem.ToString()

        Try
            Dim query = $"SELECT * FROM ng_list WHERE CycleName = '{selectedCycle.Replace("'", "''")}' ORDER BY id DESC"
            Dim dt = _mySql.ReadDatatable(query)
            NGListDataGrid.ItemsSource = dt.DefaultView
        Catch ex As Exception
            MessageBox.Show("Error loading NG list: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnImportRegularCalib_Click(sender As Object, e As RoutedEventArgs)
        If ComboCycle.SelectedItem Is Nothing Then
            MessageBox.Show("Please select a cycle first.", "Warning", MessageBoxButton.OK, MessageBoxImage.Warning)
            Return
        End If

        Dim selectedCycle = ComboCycle.SelectedItem.ToString()
        Dim latestCycle = ComboCycle.Items(0).ToString()
        If selectedCycle <> latestCycle Then
            MessageBox.Show("You can only import data to the latest cycle.", "Warning", MessageBoxButton.OK, MessageBoxImage.Warning)
            Return
        End If

        Dim ofd As New OpenFileDialog()
        ofd.Filter = "Excel Files (*.xls;*.xlsx;*.csv)|*.xls;*.xlsx;*.csv"
        If ofd.ShowDialog() = True Then
            Try
                System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance)

                Dim dtExcel As DataTable = Nothing

                Using stream = File.Open(ofd.FileName, FileMode.Open, FileAccess.Read)
                    Using reader = If(ofd.FileName.EndsWith(".csv", StringComparison.OrdinalIgnoreCase),
                                     ExcelReaderFactory.CreateCsvReader(stream),
                                     ExcelReaderFactory.CreateReader(stream))

                        Dim conf = New ExcelDataSetConfiguration() With {
                            .ConfigureDataTable = Function(__) New ExcelDataTableConfiguration() With {
                                .UseHeaderRow = True
                            }
                        }

                        Dim dataSet = reader.AsDataSet(conf)
                        If dataSet.Tables.Count > 0 Then
                            dtExcel = dataSet.Tables(0)
                        End If
                    End Using
                End Using

                If dtExcel Is Nothing OrElse dtExcel.Rows.Count = 0 Then
                    MessageBox.Show("No data found in the selected file.", "Error", MessageBoxButton.OK, MessageBoxImage.Error)
                    Return
                End If

                Dim importedCount As Integer = 0
                For Each row As DataRow In dtExcel.Rows
                    Try
                        ' Extract values using explicit column names
                        Dim instName As String = If(dtExcel.Columns.Contains("instrument_name"), row("instrument_name").ToString(), "")
                        Dim ctrlNo As String = If(dtExcel.Columns.Contains("control_no"), row("control_no").ToString(), "").Trim()
                        Dim status As String = If(dtExcel.Columns.Contains("status"), row("status").ToString(), "")
                        Dim isCalib As String = If(dtExcel.Columns.Contains("is_calibrated"), row("is_calibrated").ToString(), "")
                        Dim calibDate As String = If(dtExcel.Columns.Contains("calibrated_date"), row("calibrated_date").ToString(), "")
                        Dim dueDate As String = If(dtExcel.Columns.Contains("due_date"), row("due_date").ToString(), "")
                        Dim calibStatus As String = If(dtExcel.Columns.Contains("calibration_status"), row("calibration_status").ToString(), "")

                        If String.IsNullOrEmpty(ctrlNo) Then Continue For

                        Dim calibDateParsed As String = "NULL"
                        Dim dueDateParsed As String = "NULL"

                        Dim tempDate As DateTime
                        If DateTime.TryParse(calibDate, tempDate) Then
                            calibDateParsed = $"'{tempDate.ToString("yyyy-MM-dd HH:mm:ss")}'"
                        End If
                        If DateTime.TryParse(dueDate, tempDate) Then
                            dueDateParsed = $"'{tempDate.ToString("yyyy-MM-dd HH:mm:ss")}'"
                        End If

                        ' Delete existing record with same control_no and CycleName
                        Dim deleteQuery = $"DELETE FROM regular_calibration WHERE control_no = '{ctrlNo.Replace("'", "''")}' AND CycleName = '{selectedCycle.Replace("'", "''")}'"
                        _mySql.ExecuteQuery(deleteQuery)

                        ' Insert new record (id is omitted so it auto-increments in MySQL)
                        Dim insertQuery = $"INSERT INTO regular_calibration (instrument_name, control_no, status, is_calibrated, calibrated_date, due_date, calibration_status, CycleName) " &
                                          $"VALUES ('{instName.Replace("'", "''")}', '{ctrlNo.Replace("'", "''")}', '{status.Replace("'", "''")}', " &
                                          $"'{isCalib.Replace("'", "''")}', {calibDateParsed}, {dueDateParsed}, '{calibStatus.Replace("'", "''")}', '{selectedCycle.Replace("'", "''")}')"

                        _mySql.ExecuteQuery(insertQuery)
                        importedCount += 1
                    Catch ex As Exception
                        ' Skip on error for a specific row
                        Console.WriteLine($"Error importing row: {ex.Message}")
                    End Try
                Next

                MessageBox.Show($"Successfully imported {importedCount} records.", "Import Success", MessageBoxButton.OK, MessageBoxImage.Information)
                RefreshAllGrids()

            Catch ex As Exception
                MessageBox.Show("Error importing file: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
            End Try
        End If
    End Sub
    Private Sub BtnPullUpToggle_Click(sender As Object, e As RoutedEventArgs)
        If PageTitle.Visibility = Visibility.Visible Then
            PageTitle.Visibility = Visibility.Collapsed
            BtnPullUpToggle.Content = "Pull Down"
        Else
            PageTitle.Visibility = Visibility.Visible
            BtnPullUpToggle.Content = "Pull Up"
        End If
    End Sub

    Private Sub RbDeptFilter_Checked(sender As Object, e As RoutedEventArgs)
        RenderDepartmentCalibChart()
    End Sub

    Private Sub RbGaugeFilter_Checked(sender As Object, e As RoutedEventArgs)
        RenderGaugeTypeCalibChart()
    End Sub

    Private Sub RenderDepartmentCalibChart()
        If _calibDashboardVm Is Nothing OrElse _calibDeptData Is Nothing Then Return

        Dim isTop12 = If(RbDeptTop12 IsNot Nothing, RbDeptTop12.IsChecked.GetValueOrDefault(True), True)

        Dim items = _calibDeptData.OrderByDescending(Function(x) x.TotalCount).ToList()
        If isTop12 Then
            items = items.Take(12).ToList()
        End If

        ' Order ascending by TotalCount so largest item renders at top of horizontal chart
        items = items.OrderBy(Function(x) x.TotalCount).ToList()

        Dim names As New List(Of String)()
        Dim calibVals As New List(Of Integer)()
        Dim pendVals As New List(Of Integer)()

        For Each item In items
            names.Add(item.DepartmentName)
            calibVals.Add(item.CalibratedCount)
            pendVals.Add(item.PendingCount)
        Next

        _calibDashboardVm.DepartmentSeries = {
            New StackedRowSeries(Of Integer) With {
                .Values = calibVals,
                .Name = "Calibrated",
                .MaxBarWidth = 15,
                .Fill = New SolidColorPaint(SKColor.Parse("#10B981"))
            },
            New StackedRowSeries(Of Integer) With {
                .Values = pendVals,
                .Name = "Pending",
                .MaxBarWidth = 15,
                .Fill = New SolidColorPaint(SKColor.Parse("#F59E0B"))
            }
        }

        _calibDashboardVm.DepartmentYAxes = {
            New Axis With {
                .Labels = names.ToArray(),
                .MinStep = 1,
                .ForceStepToMin = True,
                .TextSize = 11
            }
        }
        _calibDashboardVm.DepartmentXAxes = {
            New Axis With {
                .MinStep = 1,
                .MinLimit = 0,
                .TextSize = 11
            }
        }

        If DepartmentChart IsNot Nothing Then
            If isTop12 Then
                DepartmentChart.Height = Double.NaN
            Else
                DepartmentChart.Height = Math.Max(280, items.Count * 30)
            End If
        End If
    End Sub

    Private Sub RenderGaugeTypeCalibChart()
        If _calibDashboardVm Is Nothing OrElse _calibGaugeTypeData Is Nothing Then Return

        Dim isTop12 = If(RbGaugeTop12 IsNot Nothing, RbGaugeTop12.IsChecked.GetValueOrDefault(True), True)

        Dim items = _calibGaugeTypeData.OrderByDescending(Function(x) x.TotalCount).ToList()
        If isTop12 Then
            items = items.Take(12).ToList()
        End If

        ' Order ascending by TotalCount so largest item renders at top of horizontal chart
        items = items.OrderBy(Function(x) x.TotalCount).ToList()

        Dim names As New List(Of String)()
        Dim calibVals As New List(Of Integer)()
        Dim pendVals As New List(Of Integer)()

        For Each item In items
            names.Add(item.GaugeTypeName)
            calibVals.Add(item.CalibratedCount)
            pendVals.Add(item.PendingCount)
        Next

        _calibDashboardVm.GaugeTypeSeries = {
            New StackedRowSeries(Of Integer) With {
                .Values = calibVals,
                .Name = "Calibrated",
                .MaxBarWidth = 15,
                .Fill = New SolidColorPaint(SKColor.Parse("#3B82F6"))
            },
            New StackedRowSeries(Of Integer) With {
                .Values = pendVals,
                .Name = "Pending",
                .MaxBarWidth = 15,
                .Fill = New SolidColorPaint(SKColor.Parse("#CBD5E1"))
            }
        }

        _calibDashboardVm.GaugeTypeYAxes = {
            New Axis With {
                .Labels = names.ToArray(),
                .MinStep = 1,
                .ForceStepToMin = True,
                .TextSize = 11
            }
        }
        _calibDashboardVm.GaugeTypeXAxes = {
            New Axis With {
                .MinStep = 1,
                .MinLimit = 0,
                .TextSize = 11
            }
        }

        If GaugeTypeChart IsNot Nothing Then
            If isTop12 Then
                GaugeTypeChart.Height = Double.NaN
            Else
                GaugeTypeChart.Height = Math.Max(280, items.Count * 30)
            End If
        End If
    End Sub

    Private Sub CalibTrendChart_DataPointerDown(sender As Object, e As IEnumerable(Of LiveChartsCore.Kernel.ChartPoint))
        Dim point = e.FirstOrDefault()
        If point Is Nothing Then Return

        Dim idx = CInt(point.Coordinate.SecondaryValue)
        If idx < 0 OrElse idx >= _trendDates.Count Then Return

        Dim clickedDate = _trendDates(idx)
        Dim cycleName = If(ComboDashboardCycle.SelectedItem?.ToString(), "")

        Dim win As New DailyCalibratedToolsWindow(cycleName, clickedDate, _combinedDtCache)
        win.Owner = Window.GetWindow(Me)
        win.ShowDialog()
    End Sub

End Class
