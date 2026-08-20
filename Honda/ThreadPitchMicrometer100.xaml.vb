Imports System.Data
Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Media
Imports MySql.Data.MySqlClient
Imports System.Linq

Public Class ThreadPitchMicrometer100
    Public Property IsEditMode As Boolean = False
    Public Property TargetCycle As String = ""
    Public Property CalibrationType As String = "Regular"
    Private MySqlCls As New MySQLClass()
    Private _masterLimits As DataRow = Nothing
    Private _instrumentName As String = ""
    Private _category As String = "Instrument"
    Private _selectedMasters As New List(Of MasterSelectorItem)
    Private _attachedDocPath As String = ""
    Private _pendingDocSourcePath As String = ""
    Private _docRemoved As Boolean = False

    Private _timerRealTime As System.Windows.Threading.DispatcherTimer
    Private _isTimeOutManual As Boolean = False
    Private _activeMinRange As Decimal = 75
    Private _activeMaxRange As Decimal = 100

    Private ReadOnly nominalRanges As Decimal() = {77.5, 80.1, 82.7, 85.3, 87.9, 90.0, 92.6, 95.2, 97.8, 100.0}

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub Window_Loaded(sender As Object, e As RoutedEventArgs) Handles Me.Loaded
        ComboBox1.Text = "Micrometer"
        LoadDynamicLC()
        LoadCalibrationMasters()

        ' Add handlers for all trial textboxes
        For Each r In nominalRanges
            Dim tbs = GetTextBoxesForRange(r)
            For Each tb In tbs
                tb.IsEnabled = False
                AddHandler tb.KeyDown, AddressOf ObservationKeyDown
                AddHandler tb.TextChanged, AddressOf TrialTextChanged
                AddHandler tb.LostFocus, AddressOf ObservationLostFocus
            Next
        Next

        If Not String.IsNullOrWhiteSpace(TextBox1.Text) Then
            LoadInstrumentDetails(TextBox1.Text.Trim())
        End If

        If Not IsEditMode Then TxtCalibrationDate.SelectedDate = DateTime.Today

        ' Add handlers for Duration calculation
        AddHandler TextBox24.TextChanged, AddressOf UpdateDuration
        AddHandler TextBox26.TextChanged, AddressOf UpdateDuration
        AddHandler TextBox26.GotFocus, Sub() _isTimeOutManual = True
        AddHandler TextBox26.PreviewKeyDown, Sub() _isTimeOutManual = True

        ' Setup Real-time timer
        _timerRealTime = New System.Windows.Threading.DispatcherTimer()
        _timerRealTime.Interval = TimeSpan.FromSeconds(5)
        AddHandler _timerRealTime.Tick, AddressOf TimerRealTime_Tick
        _timerRealTime.Start()

        ' Initialize LC to none and disable all observations initially
        ComboBox5.SelectedIndex = -1
        DisableAllObservationFields()
        ResetAllTrials()
        UpdateSizeLockState()

        If IsEditMode Then PopulateCalibrationData()

        ' Add handlers for Environmental conditions
        AddHandler TextBox30.TextChanged, AddressOf EnvironmentTextChanged
        AddHandler TextBox28.TextChanged, AddressOf EnvironmentTextChanged
        AddHandler TextBox20.TextChanged, AddressOf EnvironmentTextChanged

        ' Enter key navigation for environmental and tracking fields
        AddHandler TextBox30.KeyDown, Sub(s, ke)
                                          If ke.Key = Key.Enter Then
                                              ke.Handled = True
                                              TextBox28.Focus()
                                          End If
                                      End Sub
        AddHandler TextBox28.KeyDown, Sub(s, ke)
                                          If ke.Key = Key.Enter Then
                                              ke.Handled = True
                                              If TextBox20.IsEnabled AndAlso Not TextBox20.IsReadOnly Then
                                                  TextBox20.Focus()
                                              Else
                                                  FocusFirstObservation()
                                              End If
                                          End If
                                      End Sub
        AddHandler TextBox20.KeyDown, Sub(s, ke)
                                          If ke.Key = Key.Enter Then
                                              ke.Handled = True
                                              FocusFirstObservation()
                                          End If
                                      End Sub
        AddHandler TextBox24.KeyDown, Sub(s, ke)
                                          If ke.Key = Key.Enter Then
                                              ke.Handled = True
                                              TextBox26.Focus()
                                          End If
                                      End Sub
        AddHandler TextBox26.KeyDown, Sub(s, ke)
                                          If ke.Key = Key.Enter Then
                                              ke.Handled = True
                                              If ComboBox4.IsEnabled Then
                                                  ComboBox4.Focus()
                                              Else
                                                  TextBox19.Focus()
                                              End If
                                          End If
                                      End Sub
        AddHandler TextBox19.KeyDown, Sub(s, ke)
                                          If ke.Key = Key.Enter Then
                                              ke.Handled = True
                                              Button2.Focus()
                                          End If
                                      End Sub
    End Sub

    Private Sub PopulateCalibrationData()
        Try
            Dim dt = MySqlCls.GetThreadPitchMicrometer100Data(TextBox1.Text.Trim(), TargetCycle)
            If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
                Dim row = dt.Rows(0)
                If dt.Columns.Contains("LC") AndAlso Not IsDBNull(row("LC")) Then
                    ComboBox5.Text = row("LC").ToString()
                    _masterLimits = MySqlCls.GetThreadPitchMicrometer100MasterLimits(row("LC").ToString())
                End If
                If dt.Columns.Contains("Size") Then TextBox21.Text = row("Size").ToString()

                Dim safeAssign = Sub(tb As TextBox, col As String)
                                     If dt.Columns.Contains(col) AndAlso Not IsDBNull(row(col)) Then
                                         Dim val = row(col).ToString()
                                         If val <> "-" Then tb.Text = val
                                     End If
                                 End Sub

                Dim obsCols = {"Obs77_5", "Obs80_1", "Obs82_7", "Obs85_3", "Obs87_9", "Obs90_0", "Obs92_6", "Obs95_2", "Obs97_8", "Obs100_0"}
                For i = 0 To nominalRanges.Length - 1
                    Dim tbs = GetTextBoxesForRange(nominalRanges(i))
                    Dim colPrefix = obsCols(i)
                    For j = 0 To 2
                        If tbs.Count > j Then safeAssign(tbs(j), $"{colPrefix}_{j + 1}")
                    Next
                Next

                safeAssign(TextBox30, "Temperature")
                safeAssign(TextBox28, "Humidity")
                safeAssign(TextBox20, "DepthError")

                If dt.Columns.Contains("Date") AndAlso Not IsDBNull(row("Date")) Then
                    Dim d As DateTime
                    If DateTime.TryParse(row("Date").ToString(), d) Then TxtCalibrationDate.SelectedDate = d
                End If

                safeAssign(TextBox24, "TimeIn")
                safeAssign(TextBox26, "TimeOut")
                safeAssign(TextBox25, "TotalTime")
                safeAssign(TextBox19, "Remark")

                TextBox1.IsReadOnly = True
                ComboBox5.IsEnabled = False

                UpdateOverallStatus()
                TriggerAllValidations()
                CalculateTMU()

                ' Restore saved Status after initial validation pass (preserves manual NG)
                If dt.Columns.Contains("Status") AndAlso Not IsDBNull(row("Status")) Then
                    Dim stat = row("Status").ToString()
                    For Each item As ComboBoxItem In ComboBox4.Items
                        If item.Content.ToString().Equals(stat, StringComparison.OrdinalIgnoreCase) Then
                            ComboBox4.SelectedItem = item
                            Exit For
                        End If
                    Next
                End If

                ' Final TMU pre-fill (after CalculateTMU potentially cleared it)
                If dt.Columns.Contains("TMU") AndAlso Not IsDBNull(row("TMU")) Then
                    TextBox29.Text = row("TMU").ToString()
                    TextBox29.Background = Brushes.White
                End If

                ' Restore cached calibration masters
                Dim cachedMasters = CalibrationMasterCache.LoadMasters(TextBox1.Text.Trim(), TargetCycle)
                If cachedMasters.Count > 0 Then
                    _selectedMasters = MySqlCls.GetMastersByDescriptions(cachedMasters)
                    UpdateMasterUI()
                End If

                ' Restore attached document
                Try
                    Dim dtDoc = MySqlCls.GetCalibrationDocument(TextBox1.Text.Trim(), TargetCycle, CalibrationType)
                    If dtDoc.Rows.Count > 0 Then
                        _attachedDocPath = dtDoc.Rows(0)("FilePath").ToString()
                        TxtDocName.Text = dtDoc.Rows(0)("DocumentName").ToString()
                        BtnViewDoc.Visibility = Visibility.Visible
                        BtnRemoveDoc.Visibility = Visibility.Visible
                    End If
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
            MessageBox.Show("Error loading calibration data: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub TriggerAllValidations()
        Try
            ' Environment
            EnvironmentTextChanged(TextBox30, Nothing)
            EnvironmentTextChanged(TextBox28, Nothing)
            EnvironmentTextChanged(TextBox20, Nothing) ' Depth Error
            
            ' Observations
            For Each r In nominalRanges
                For Each tb In GetTextBoxesForRange(r)
                    TrialTextChanged(tb, Nothing)
                Next
            Next
            
            UpdateOverallStatus()
        Catch ex As Exception
        End Try
    End Sub

    Private Sub TextBox21_SelectionChanged(sender As Object, e As SelectionChangedEventArgs) Handles TextBox21.SelectionChanged
        If TextBox21.SelectedItem IsNot Nothing Then
            AdjustVisibilityBySize(TextBox21.SelectedItem.ToString())
        End If
    End Sub

    Private Function IsNominalInRange(nominal As Decimal) As Boolean
        Return nominal >= _activeMinRange AndAlso nominal <= _activeMaxRange
    End Function

    Private Sub AdjustVisibilityBySize(sizeStr As String)
        Try
            _activeMinRange = 75 : _activeMaxRange = 100
            If Not String.IsNullOrEmpty(sizeStr) Then
                Dim sep = If(sizeStr.Contains("~"), "~"c, "-"c)
                Dim parts = sizeStr.Split(sep)
                If parts.Length > 1 Then
                    Decimal.TryParse(parts(0).Replace("mm", "").Trim(), _activeMinRange)
                    Decimal.TryParse(parts(1).Replace("mm", "").Trim(), _activeMaxRange)
                End If
            End If

            For Each r In nominalRanges
                Dim inRange = IsNominalInRange(r)
                Dim tbs = GetTextBoxesForRange(r)
                
                Dim nomStr = r.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture).Replace(".", "_")
                Dim lblName = $"Label{nomStr}"
                Dim lbl = DirectCast(Me.FindName(lblName), TextBlock)

                For Each tb In tbs
                    tb.IsEnabled = inRange
                    tb.Background = If(inRange, Brushes.White, New SolidColorBrush(Color.FromRgb(241, 245, 249)))
                    If Not inRange Then tb.Text = ""
                Next

                If lbl IsNot Nothing Then
                    lbl.Foreground = If(inRange, New SolidColorBrush(Color.FromRgb(51, 65, 85)), Brushes.LightSlateGray)
                End If
            Next
            UpdateSizeLockState()
        Catch ex As Exception
        End Try
    End Sub

    Private Sub FocusFirstObservation()
        For Each r In nominalRanges
            If IsNominalInRange(r) Then
                Dim tbs = GetTextBoxesForRange(r)
                If tbs.Count > 0 AndAlso tbs(0).IsEnabled Then
                    tbs(0).Focus()
                    Exit Sub
                End If
            End If
        Next
    End Sub

    Private Sub ObservationKeyDown(sender As Object, e As KeyEventArgs)
        If e.Key = Key.Enter Then
            e.Handled = True
            Dim tb = DirectCast(sender, TextBox)
            Dim name = tb.Name
            If name.StartsWith("txt", StringComparison.OrdinalIgnoreCase) Then
                name = name.Substring(3)
            End If
            Dim lastIdx = name.LastIndexOf("_"c)
            If lastIdx > 0 Then
                Dim trialStr = name.Substring(lastIdx + 1)
                Dim trialNum As Integer
                If Integer.TryParse(trialStr, trialNum) Then
                    If trialNum < 3 Then
                        ' Move to next trial in same range
                        Dim prefix = tb.Name.Substring(0, tb.Name.LastIndexOf("_"c))
                        Dim nextTbName = $"{prefix}_{trialNum + 1}"
                        Dim nextTb = DirectCast(Me.FindName(nextTbName), TextBox)
                        If nextTb IsNot Nothing Then
                            nextTb.Focus()
                            Return
                        End If
                    Else
                        ' Trial 3 completed: move to first trial of the next active range
                        Dim currentNominal = GetNominalFromTextBox(tb)
                        If currentNominal <> -1 Then
                            Dim nominalIdx = Array.IndexOf(nominalRanges, currentNominal)
                            Dim moved As Boolean = False
                            If nominalIdx >= 0 Then
                                For i = nominalIdx + 1 To nominalRanges.Length - 1
                                    Dim nextNom = nominalRanges(i)
                                    If IsNominalInRange(nextNom) Then
                                        EnableRange(nextNom)
                                        Dim nextTbs = GetTextBoxesForRange(nextNom)
                                        If nextTbs.Count > 0 Then
                                            nextTbs(0).Focus()
                                            moved = True
                                            Exit For
                                        End If
                                    End If
                                Next
                            End If
                            If Not moved Then
                                ' Finished all observation ranges
                                If TextBox20.IsEnabled AndAlso Not TextBox20.IsReadOnly Then
                                    TextBox20.Focus()
                                ElseIf TextBox24.IsEnabled AndAlso Not TextBox24.IsReadOnly Then
                                    TextBox24.Focus()
                                ElseIf TextBox19.IsEnabled Then
                                    TextBox19.Focus()
                                Else
                                    Button2.Focus()
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    End Sub

    Private Sub ObservationLostFocus(sender As Object, e As RoutedEventArgs)
        Dim tb = DirectCast(sender, TextBox)
        If Not String.IsNullOrWhiteSpace(tb.Text) Then
            Dim val As Decimal
            If Decimal.TryParse(tb.Text, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, val) Then
                tb.Text = val.ToString("0.000")
            End If
        End If
    End Sub

    Private Sub TrialTextChanged(sender As Object, e As TextChangedEventArgs)
        Dim txtBox As TextBox = DirectCast(sender, TextBox)
        If _masterLimits Is Nothing Then
            txtBox.Background = Brushes.White
            Return
        End If

        Dim nominal As Decimal = GetNominalFromTextBox(txtBox)
        If nominal = -1 Then Return

        Dim prefix As String = "Obs"
        Dim nomStr = nominal.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture).Replace(".", "_")
        Dim ulCol As String = $"{prefix}{nomStr}_UL"
        Dim llCol As String = $"{prefix}{nomStr}_LL"

        Try
            UpdateObservationLabel(nominal)
            CalculateTMU()
            UpdateSizeLockState()

            If String.IsNullOrWhiteSpace(txtBox.Text) Then
                txtBox.Background = Brushes.White
                txtBox.Foreground = Brushes.Black
                UpdateOverallStatus()
                Return
            End If

            Dim val As Decimal
            If Decimal.TryParse(txtBox.Text, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, val) Then
                Dim error1 As Decimal = val
                Dim error2 As Decimal = val - nominal
                Dim errorVal As Decimal = If(Math.Abs(error1) < Math.Abs(error2), error1, error2)

                If _masterLimits.Table.Columns.Contains(ulCol) AndAlso _masterLimits.Table.Columns.Contains(llCol) Then
                    If Not IsDBNull(_masterLimits(ulCol)) AndAlso Not IsDBNull(_masterLimits(llCol)) Then
                        Dim ul As Decimal = Convert.ToDecimal(_masterLimits(ulCol))
                        Dim ll As Decimal = Convert.ToDecimal(_masterLimits(llCol))

                        If errorVal >= ll AndAlso errorVal <= ul Then
                            txtBox.Background = New SolidColorBrush(Color.FromRgb(144, 238, 144))
                            txtBox.Foreground = Brushes.Black
                        Else
                            txtBox.Background = New SolidColorBrush(Color.FromRgb(255, 182, 193))
                            txtBox.Foreground = Brushes.Red
                        End If
                    Else
                        txtBox.Background = Brushes.White
                        txtBox.Foreground = Brushes.Black
                    End If
                Else
                    txtBox.Background = Brushes.White
                    txtBox.Foreground = Brushes.Black
                End If
                UpdateOverallStatus()
            Else
                txtBox.Background = Brushes.White
                txtBox.Foreground = Brushes.Black
                UpdateOverallStatus()
            End If
        Catch ex As Exception
            txtBox.Background = Brushes.White
            txtBox.Foreground = Brushes.Black
            UpdateOverallStatus()
        End Try
    End Sub

    Private Sub EnableNextRange(currentNominal As Decimal)
        Dim nominalIdx = Array.IndexOf(nominalRanges, currentNominal)
        For i = nominalIdx + 1 To nominalRanges.Length - 1
            If IsNominalInRange(nominalRanges(i)) Then
                EnableRange(nominalRanges(i))
                Exit For
            End If
        Next
    End Sub

    Private Sub EnableRange(nominal As Decimal)
        If String.IsNullOrWhiteSpace(ComboBox5.Text) AndAlso ComboBox5.SelectedItem Is Nothing Then Return
        If Not IsNominalInRange(nominal) Then Return
        Dim tbs = GetTextBoxesForRange(nominal)
        For Each tb In tbs
            tb.IsEnabled = True
            If String.IsNullOrWhiteSpace(tb.Text) Then tb.Background = Brushes.White
        Next
        If tbs.Count > 0 Then tbs(0).Focus()
    End Sub

    Private Sub TxtCalibrationDate_SelectedDateChanged(sender As Object, e As SelectionChangedEventArgs) Handles TxtCalibrationDate.SelectedDateChanged
        If TxtCalibrationDate.SelectedDate.HasValue Then
            Dim selectedDateStr = TxtCalibrationDate.SelectedDate.Value.ToShortDateString()
            Dim env = EnvironmentCache.LoadEnvironment(Me.GetType().Name, selectedDateStr)
            If env IsNot Nothing Then
                TextBox30.Text = env.Temperature
                TextBox28.Text = env.Humidity
                TextBox20.Text = env.DepthError
                TextBox24.Text = env.TimeIn
            Else
                TextBox30.Text = "" : TextBox28.Text = "" : TextBox20.Text = "" : TextBox24.Text = ""
            End If
        End If
    End Sub

    Private Sub DisableAllObservationFields()
        For Each r In nominalRanges
            For Each tb In GetTextBoxesForRange(r)
                tb.IsEnabled = False
                tb.Background = New SolidColorBrush(Color.FromRgb(241, 245, 249))
            Next
        Next
    End Sub

    Private Sub ResetAllTrials()
        For Each r In nominalRanges
            For Each tb In GetTextBoxesForRange(r)
                tb.Clear()
            Next
            UpdateObservationLabel(r)
        Next
        If TextBox21.SelectedItem IsNot Nothing Then
            AdjustVisibilityBySize(TextBox21.SelectedItem.ToString())
        Else
            AdjustVisibilityBySize(TextBox21.Text)
        End If
        CalculateTMU()
    End Sub

    Private Sub UpdateSizeLockState()
        Try
            Dim anyFilled As Boolean = False
            For Each r In nominalRanges
                For Each tb In GetTextBoxesForRange(r)
                    If Not String.IsNullOrWhiteSpace(tb.Text) Then
                        anyFilled = True
                        Exit For
                    End If
                Next
                If anyFilled Then Exit For
            Next
            TextBox21.IsEnabled = Not anyFilled
        Catch ex As Exception
        End Try
    End Sub

    Private Function GetNominalFromTextBox(tb As TextBox) As Decimal
        If tb Is Nothing OrElse String.IsNullOrEmpty(tb.Name) Then Return -1
        Dim name = tb.Name
        If name.StartsWith("txt", StringComparison.OrdinalIgnoreCase) Then
            name = name.Substring(3)
        End If
        Dim lastIdx = name.LastIndexOf("_"c)
        If lastIdx > 0 Then
            Dim nomStr = name.Substring(0, lastIdx).Replace("_"c, "."c)
            Dim nominal As Decimal
            If Decimal.TryParse(nomStr, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, nominal) Then
                Return nominal
            End If
        End If
        Return -1
    End Function

    Private Function GetTextBoxesForRange(nominal As Decimal) As List(Of TextBox)
        Dim list As New List(Of TextBox)()
        Dim nomStr = nominal.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture).Replace(".", "_")
        For i = 1 To 3
            Dim tbName = $"txt{nomStr}_{i}"
            Dim tb = DirectCast(Me.FindName(tbName), TextBox)
            If tb IsNot Nothing Then list.Add(tb)
        Next
        Return list
    End Function

    Private Sub UpdateObservationLabel(nominal As Decimal)
        Dim nomStr = nominal.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture).Replace(".", "_")
        Dim lblName = $"Label{nomStr}"
        Dim lbl = DirectCast(Me.FindName(lblName), TextBlock)
        If lbl IsNot Nothing Then
            Dim tbs = GetTextBoxesForRange(nominal)
            Dim count = tbs.Where(Function(t) Not String.IsNullOrWhiteSpace(t.Text)).Count()
            Dim inRange = IsNominalInRange(nominal)
            If inRange Then
                lbl.Foreground = New SolidColorBrush(Color.FromRgb(51, 65, 85))
            Else
                lbl.Foreground = If(count >= 3, Brushes.Gray, Brushes.DodgerBlue)
            End If
        End If
    End Sub

    Private Sub TextBox1_LostFocus(sender As Object, e As RoutedEventArgs) Handles TextBox1.LostFocus
        If Not String.IsNullOrWhiteSpace(TextBox1.Text) Then
            LoadInstrumentDetails(TextBox1.Text.Trim())
        End If
    End Sub

    Private Sub LoadInstrumentDetails(controlNo As String)
        Try
            Dim dtSettings = MySqlCls.ReadDatatable("SELECT TypeName, Category FROM type_details")
            Dim found As Boolean = False
            For Each r As DataRow In dtSettings.Rows
                Dim tbl = MySQLClass.TypeNameToTableName(r("TypeName").ToString())
                Dim dt = MySqlCls.ReadDatatable($"SELECT * FROM `{tbl}` WHERE ControlNo = '{controlNo.Replace("'", "''")}' LIMIT 1")
                If dt.Rows.Count > 0 Then
                    Dim row = dt.Rows(0)
                    Dim cycleName = MySqlCls.GetActiveCycleName()
                    Dim dtDept = MySqlCls.ReadDatatable($"SELECT Department, Color, SizeandRange FROM department_list WHERE `Control No` = '{controlNo.Replace("'", "''")}' AND CycleName = '{cycleName.Replace("'", "''")}' LIMIT 1")
                    
                    _category = r("Category").ToString()
                    Dim prefix = MySQLClass.ExtractPrefix(controlNo)
                    Dim sizes = MySqlCls.GetSizesForGroup(prefix, _category)
                    
                    TextBox21.IsEnabled = True
                    TextBox21.ItemsSource = sizes

                    ' Size Matching Logic: Try to match size from database with combobox items
                    Dim matchedSize As String = ""
                    If row.Table.Columns.Contains("Size") AndAlso Not IsDBNull(row("Size")) Then
                        matchedSize = TryMatchSize(row("Size").ToString(), sizes)
                    End If

                    If Not String.IsNullOrEmpty(matchedSize) Then
                        TextBox21.SelectedItem = matchedSize
                    ElseIf sizes.Count = 1 Then
                        TextBox21.SelectedIndex = 0
                    Else
                        TextBox21.SelectedIndex = -1
                        TextBox21.Text = ""
                    End If

                    If TextBox21.SelectedItem IsNot Nothing Then
                        AdjustVisibilityBySize(TextBox21.SelectedItem.ToString())
                    Else
                        AdjustVisibilityBySize(TextBox21.Text)
                    End If

                    If dtDept.Rows.Count > 0 Then
                        ComboBox2.Text = dtDept.Rows(0)("Department").ToString()
                        TextBoxColor.Text = dtDept.Rows(0)("Color").ToString()
                    Else
                        If row.Table.Columns.Contains("Location") AndAlso Not IsDBNull(row("Location")) Then ComboBox2.Text = row("Location").ToString()
                        If row.Table.Columns.Contains("Color") AndAlso Not IsDBNull(row("Color")) Then TextBoxColor.Text = row("Color").ToString()
                    End If

                    If row.Table.Columns.Contains("InstrumentName") AndAlso Not IsDBNull(row("InstrumentName")) Then
                        _instrumentName = row("InstrumentName").ToString()
                    ElseIf row.Table.Columns.Contains("GaugeName") AndAlso Not IsDBNull(row("GaugeName")) Then
                        _instrumentName = row("GaugeName").ToString()
                    End If

                    found = True
                    Exit For
                End If
            Next

            If Not found Then
                MessageBox.Show("Control No details not found.", "Information", MessageBoxButton.OK, MessageBoxImage.Information)
            End If
        Catch ex As Exception
            MessageBox.Show("Error fetching instrument details: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Function TryMatchSize(dbSize As String, comboSizes As List(Of String)) As String
        If String.IsNullOrWhiteSpace(dbSize) OrElse comboSizes Is Nothing OrElse comboSizes.Count = 0 Then
            Return ""
        End If

        Dim cleanDbSize = dbSize.ToLower().Replace("mm", "").Replace(" ", "").Trim()
        For Each item In comboSizes
            Dim cleanItem = item.ToLower().Replace("mm", "").Replace(" ", "").Trim()
            If cleanDbSize = cleanItem Then Return item
        Next

        For Each item In comboSizes
            Dim cleanItem = item.ToLower().Replace("mm", "").Replace(" ", "").Trim()
            If cleanItem.Contains(cleanDbSize) OrElse cleanDbSize.Contains(cleanItem) Then Return item
        Next

        Return ""
    End Function

    Private Sub LoadCalibrationMasters()
        _selectedMasters.Clear()
    End Sub

    Private Sub BtnBrowseMaster_Click(sender As Object, e As RoutedEventArgs)
        Dim currentSelection = _selectedMasters.Select(Function(m) m.Description).ToList()
        Dim calibDate = If(TxtCalibrationDate.SelectedDate, DateTime.Today)
        Dim selector As New MasterSelector(currentSelection, calibDate)
        selector.Owner = Me
        If selector.ShowDialog() = True Then
            _selectedMasters = selector.SelectedMasters
            UpdateMasterUI() : CalculateTMU()
        End If
    End Sub

    Private Sub UpdateMasterUI()
        ItemsControlSelectedMasters.ItemsSource = Nothing
        ItemsControlSelectedMasters.ItemsSource = _selectedMasters
        MasterGroupBox.Visibility = If(_selectedMasters.Count > 0, Visibility.Visible, Visibility.Collapsed)
    End Sub

    Private Sub BtnBrowseDoc_Click(sender As Object, e As RoutedEventArgs)
        Try
            Dim ofd As New Microsoft.Win32.OpenFileDialog()
            ofd.Filter = "Document Files (*.pdf;*.jpg;*.png;*.xlsx)|*.pdf;*.jpg;*.png;*.xlsx|All Files (*.*)|*.*"
            If ofd.ShowDialog() = True Then
                _pendingDocSourcePath = ofd.FileName
                _docRemoved = False
                TxtDocName.Text = System.IO.Path.GetFileName(ofd.FileName)
                BtnViewDoc.Visibility = Visibility.Visible
                BtnRemoveDoc.Visibility = Visibility.Visible
            End If
        Catch ex As Exception
            MessageBox.Show("Error selecting document: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnViewDoc_Click(sender As Object, e As RoutedEventArgs)
        Try
            Dim targetPath As String = ""
            If Not String.IsNullOrEmpty(_pendingDocSourcePath) AndAlso System.IO.File.Exists(_pendingDocSourcePath) Then
                targetPath = _pendingDocSourcePath
            ElseIf Not String.IsNullOrEmpty(_attachedDocPath) Then
                targetPath = MySQLClass.GetFullFilePath(_attachedDocPath)
            End If

            If Not String.IsNullOrEmpty(targetPath) AndAlso System.IO.File.Exists(targetPath) Then
                Process.Start(New ProcessStartInfo(targetPath) With {.UseShellExecute = True})
            Else
                MessageBox.Show("Document file not found.", "Notice", MessageBoxButton.OK, MessageBoxImage.Information)
            End If
        Catch ex As Exception
            MessageBox.Show("Error opening document: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Sub BtnRemoveDoc_Click(sender As Object, e As RoutedEventArgs)
        _pendingDocSourcePath = ""
        _attachedDocPath = ""
        _docRemoved = True
        TxtDocName.Text = ""
        BtnViewDoc.Visibility = Visibility.Collapsed
        BtnRemoveDoc.Visibility = Visibility.Collapsed
    End Sub

    Private Sub TimerRealTime_Tick(sender As Object, e As EventArgs)
        If Not _isTimeOutManual AndAlso Not String.IsNullOrWhiteSpace(TextBox24.Text) Then
            TextBox26.Text = DateTime.Now.ToString("HH:mm")
        End If
    End Sub

    Private Sub LoadDynamicLC()
        Try
            Dim dt = MySqlCls.ReadDatatable("SELECT DISTINCT LC FROM thread_pitch_micrometer_100 WHERE RowType='MASTER' ORDER BY LC ASC")
            ComboBox5.Items.Clear()
            For Each row As DataRow In dt.Rows
                ComboBox5.Items.Add(row("LC").ToString())
            Next
        Catch ex As Exception
            Console.WriteLine("LoadDynamicLC Error: " & ex.Message)
        End Try
    End Sub

    Private Sub ComboBox5_SelectionChanged(sender As Object, e As SelectionChangedEventArgs) Handles ComboBox5.SelectionChanged
        If ComboBox5.SelectedItem IsNot Nothing Then
            Dim selectedLC As String = ComboBox5.SelectedItem.ToString()
            _masterLimits = MySqlCls.GetThreadPitchMicrometer100MasterLimits(selectedLC)
            ResetAllTrials() : EnableRange(nominalRanges(0))
        Else
            _masterLimits = Nothing :  ResetAllTrials() : DisableAllObservationFields()
        End If
    End Sub

    Private Sub UpdateOverallStatus()
        Dim isNG As Boolean = False
        For Each r In nominalRanges
            Dim tbs = GetTextBoxesForRange(r)
            For Each tb In tbs
                If tb.Background IsNot Nothing AndAlso TypeOf tb.Background Is SolidColorBrush Then
                    Dim col = DirectCast(tb.Background, SolidColorBrush).Color
                    If col = Color.FromRgb(255, 182, 193) OrElse col = Color.FromRgb(254, 226, 226) Then
                        isNG = True
                        Exit For
                    End If
                End If
            Next
            If isNG Then Exit For
        Next
        If Not isNG Then
            For Each tb In {TextBox30, TextBox28, TextBox20}
                If tb.Background IsNot Nothing AndAlso TypeOf tb.Background Is SolidColorBrush Then
                    Dim col = DirectCast(tb.Background, SolidColorBrush).Color
                    If col = Color.FromRgb(255, 182, 193) OrElse col = Color.FromRgb(254, 226, 226) Then isNG = True
                End If
            Next
        End If
        ComboBox4.SelectedIndex = If(isNG, 1, 0)
    End Sub

    Private Sub Button2_Click(sender As Object, e As RoutedEventArgs) Handles Button2.Click
        For Each r In nominalRanges
            Dim tbs = GetTextBoxesForRange(r)
            Dim count = tbs.Where(Function(t) Not String.IsNullOrWhiteSpace(t.Text)).Count()
            If count > 0 AndAlso count < 3 Then
                MessageBox.Show($"Please complete all 3 trials for {r}mm.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning) : Return
            End If
        Next

        If String.IsNullOrWhiteSpace(TextBox1.Text) OrElse ComboBox5.SelectedItem Is Nothing Then
            MessageBox.Show("Control No and LC must be filled.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning) : Return
        End If
        If ComboBox4.SelectedItem Is Nothing Then MessageBox.Show("Please select Status.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning) : Return

        Dim timeInStr = TextBox24.Text.Trim(), timeOutStr = TextBox26.Text.Trim()
        If String.IsNullOrEmpty(timeOutStr) Then timeOutStr = DateTime.Now.ToString("HH:mm") : TextBox26.Text = timeOutStr
        Dim duration = CalculateDuration(timeInStr, timeOutStr)
        If duration < 120 Then MessageBox.Show("Calibration duration must be at least 2 hours.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning) : Return

        Dim dateStr = If(TxtCalibrationDate.SelectedDate, DateTime.Today).ToShortDateString()
        EnvironmentCache.SaveEnvironment(Me.GetType().Name, dateStr, TextBox30.Text, TextBox28.Text, TextBox24.Text, TextBox20.Text)

        Dim statusVal = DirectCast(ComboBox4.SelectedItem, ComboBoxItem).Content.ToString()
        Dim cycleName = MySqlCls.GetActiveCycleName(), calibDateToSave = If(TxtCalibrationDate.SelectedDate, DateTime.Today)

        Dim obs77_5 = GetTrialsArrayFromUI(nominalRanges(0))
        Dim obs80_1 = GetTrialsArrayFromUI(nominalRanges(1))
        Dim obs82_7 = GetTrialsArrayFromUI(nominalRanges(2))
        Dim obs85_3 = GetTrialsArrayFromUI(nominalRanges(3))
        Dim obs87_9 = GetTrialsArrayFromUI(nominalRanges(4))
        Dim obs90_0 = GetTrialsArrayFromUI(nominalRanges(5))
        Dim obs92_6 = GetTrialsArrayFromUI(nominalRanges(6))
        Dim obs95_2 = GetTrialsArrayFromUI(nominalRanges(7))
        Dim obs97_8 = GetTrialsArrayFromUI(nominalRanges(8))
        Dim obs100_0 = GetTrialsArrayFromUI(nominalRanges(9))

        Dim saved As Boolean
        If IsEditMode Then
            saved = MySqlCls.UpdateThreadPitchMicrometer100(
                _instrumentName, TextBox1.Text.Trim(), TargetCycle, TextBox21.Text, ComboBox5.Text, TextBoxColor.Text, ComboBox2.Text, TextBox30.Text, TextBox28.Text, TextBox29.Text,
                obs77_5, obs80_1, obs82_7, obs85_3, obs87_9, obs90_0, obs92_6, obs95_2, obs97_8, obs100_0,
                If(String.IsNullOrEmpty(TextBox20.Text), "-", TextBox20.Text), TextBox24.Text, TextBox26.Text, TextBox25.Text, statusVal, TextBox19.Text,
                calibDateToSave)
        Else
            saved = MySqlCls.InsertThreadPitchMicrometer100(
                _instrumentName, TextBox1.Text.Trim(), cycleName, TextBox21.Text, ComboBox5.Text, TextBoxColor.Text, ComboBox2.Text, TextBox30.Text, TextBox28.Text, TextBox29.Text,
                obs77_5, obs80_1, obs82_7, obs85_3, obs87_9, obs90_0, obs92_6, obs95_2, obs97_8, obs100_0,
                If(String.IsNullOrEmpty(TextBox20.Text), "-", TextBox20.Text), TextBox24.Text, TextBox26.Text, TextBox25.Text, statusVal, TextBox19.Text,
                calibDateToSave)
        End If

        If saved Then
            MySqlCls.UpdateRegularCalibrationStatus(TextBox1.Text.Trim(), calibDateToSave, statusVal, cycleName)
            If Not String.IsNullOrEmpty(cycleName) Then MySqlCls.InsertResultRecord(TextBox1.Text.Trim(), _category, _instrumentName, cycleName)

            ' Save masters to cache
            CalibrationMasterCache.SaveMasters(TextBox1.Text.Trim(), cycleName, _selectedMasters)

            Dim ctrlNo = TextBox1.Text.Trim()
            Dim activeCycle = If(IsEditMode AndAlso Not String.IsNullOrEmpty(TargetCycle), TargetCycle, cycleName)
            Dim dtDept = MySqlCls.ReadDatatable($"SELECT * FROM department_list WHERE `Control No` = '{ctrlNo.Replace("'", "''")}' AND CycleName = '{activeCycle.Replace("'", "''")}' LIMIT 1")
            Dim dept = If(dtDept.Rows.Count > 0, dtDept.Rows(0)("Department").ToString(), ComboBox2.Text)
            Dim instName = If(dtDept.Rows.Count > 0, dtDept.Rows(0)("InstrumentName").ToString(), _instrumentName)
            Dim color = If(dtDept.Rows.Count > 0, dtDept.Rows(0)("Color").ToString(), TextBoxColor.Text)
            Dim size = If(dtDept.Rows.Count > 0, dtDept.Rows(0)("SizeandRange").ToString(), TextBox21.Text)

            If statusVal = "NG" Then
                MySqlCls.HandleCalibrationNG(ctrlNo, activeCycle, dept, instName, color, size, calibDateToSave, TextBox19.Text, statusVal)
            ElseIf statusVal = "OK" Then
                MySqlCls.HandleCalibrationReverseNGToOK(ctrlNo, activeCycle, dept, instName, color, size, calibDateToSave)
            End If

            ' Save or Delete attached document
            If Not String.IsNullOrEmpty(_pendingDocSourcePath) Then
                MySqlCls.SaveCalibrationDocument(ctrlNo, activeCycle, CalibrationType, "ThreadPitchMicrometer100", _pendingDocSourcePath)
            ElseIf _docRemoved Then
                MySqlCls.DeleteCalibrationDocument(ctrlNo, activeCycle, CalibrationType)
            End If

            MessageBox.Show("Record Saved Successfully!") : Me.Close()
        Else
            MessageBox.Show("Failed to save record. " & MySqlCls.LastError)
        End If
    End Sub

    Private Function GetTrialsArrayFromUI(nominal As Decimal) As Object()
        Dim tbs = GetTextBoxesForRange(nominal), trials(2) As Object
        For i = 0 To 2
            If i < tbs.Count Then
                Dim val As Decimal = 0D
                If Decimal.TryParse(tbs(i).Text, val) Then
                    Dim errorVal As Decimal = If(Math.Abs(val) < Math.Abs(val - nominal), val, val - nominal)
                    trials(i) = errorVal.ToString("0.000")
                Else
                    trials(i) = "-"
                End If
            Else
                trials(i) = "-"
            End If
        Next
        Return trials
    End Function

    Private Function calcSigmaB1(arr() As Decimal) As Decimal
        Dim n = arr.Length
        If n <= 1 Then Return 0
        Dim mean = arr.Average()
        Dim sumSqDiff = arr.Sum(Function(v) (v - mean) ^ 2)
        Dim divisor = CDec(n) * CDec(n - 1)
        If divisor = 0 Then Return 0
        Return CDec(Math.Sqrt(sumSqDiff / divisor))
    End Function

    Private Sub CalculateTMU()
        Try
            If _selectedMasters Is Nothing OrElse _selectedMasters.Count = 0 Then
                TextBox29.Text = ""
                TextBox29.Background = New SolidColorBrush(Color.FromRgb(241, 245, 249))
                Return
            End If
            TextBox29.Background = Brushes.White

            ' 1. Combined Master Uncertainty
            Dim sumSqMaster As Decimal = 0
            For Each m In _selectedMasters
                sumSqMaster += (m.MasterUncertainty ^ 2)
            Next
            Dim masterU As Decimal = CDec(Math.Sqrt(sumSqMaster))

            ' 2. Thread Pitch Micrometer has 10 nominal series
            Dim sumSqMU As Decimal = 0
            For Each r In nominalRanges
                Dim valsList As New List(Of Decimal)
                For Each t In GetTextBoxesForRange(r)
                    Dim val As Decimal
                    If Decimal.TryParse(t.Text, val) Then
                        Dim err1 = val : Dim err2 = val - r
                        valsList.Add(If(Math.Abs(err1) < Math.Abs(err2), err1, err2))
                    End If
                Next
                If valsList.Count > 0 Then
                    Dim sigmaR1_r As Decimal = 0
                    If valsList.Count > 1 Then
                        Dim mean = valsList.Average()
                        Dim sumSq = valsList.Sum(Function(x) (x - mean) ^ 2)
                        sigmaR1_r = CDec(Math.Sqrt(sumSq / (valsList.Count - 1)))
                    End If
                    Dim sigmaB1_r = sigmaR1_r / CDec(Math.Sqrt(valsList.Count))
                    Dim mu_r = CDec(Math.Sqrt((sigmaB1_r ^ 2) + (masterU ^ 2)))
                    sumSqMU += (mu_r ^ 2)
                End If
            Next

            Dim preTMU = CDec(Math.Sqrt(sumSqMU))
            Dim tmu = preTMU * 2
            TextBox29.Text = tmu.ToString("0.00000")
        Catch ex As Exception
            TextBox29.Text = "Error"
        End Try
    End Sub

    Private Sub UpdateDuration(sender As Object, e As TextChangedEventArgs)
        Dim timeInStr = TextBox24.Text.Trim(), timeOutStr = TextBox26.Text.Trim()
        Dim dummyTimeOut = If(String.IsNullOrEmpty(timeOutStr), DateTime.Now.ToString("HH:mm"), timeOutStr)
        Dim totalMinutes = CalculateDuration(timeInStr, dummyTimeOut)
        If totalMinutes >= 0 Then
            Dim hours = totalMinutes \ 60, mins = totalMinutes Mod 60
            TextBox25.Text = $"{hours:D2}:{mins:D2}"
            TextBox25.Background = If(totalMinutes < 120, New SolidColorBrush(Color.FromRgb(255, 182, 193)), New SolidColorBrush(Color.FromRgb(144, 238, 144)))
        Else
            TextBox25.Text = "" : TextBox25.Background = Brushes.White
        End If
    End Sub

    Private Function CalculateDuration(timeInStr As String, timeOutStr As String) As Integer
        Try
            Dim timeIn, timeOut As DateTime
            Dim formats As String() = {"HH:mm", "H:mm"}
            If DateTime.TryParseExact(timeInStr.Trim(), formats, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, timeIn) AndAlso
               DateTime.TryParseExact(timeOutStr.Trim(), formats, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, timeOut) Then
                If timeOut < timeIn Then timeOut = timeOut.AddDays(1)
                Return CInt((timeOut - timeIn).TotalMinutes)
            End If
        Catch ex As Exception
        End Try
        Return -1
    End Function

    Private Sub EnvironmentTextChanged(sender As Object, e As TextChangedEventArgs)
        If _masterLimits Is Nothing Then Return
        Dim tb = DirectCast(sender, TextBox)
        Dim val As Decimal
        If Decimal.TryParse(tb.Text, val) Then
            Dim isOK = True
            If tb.Name = "TextBox30" Then ' Temp
                If _masterLimits.Table.Columns.Contains("Env_Temp_LL") AndAlso _masterLimits.Table.Columns.Contains("Env_Temp_UL") Then
                    Dim ll = Convert.ToDecimal(_masterLimits("Env_Temp_LL"))
                    Dim ul = Convert.ToDecimal(_masterLimits("Env_Temp_UL"))
                    If val < ll OrElse val > ul Then isOK = False
                End If
            ElseIf tb.Name = "TextBox28" Then ' Humidity
                If _masterLimits.Table.Columns.Contains("Env_Hum_LL") AndAlso _masterLimits.Table.Columns.Contains("Env_Hum_UL") Then
                    Dim ll = Convert.ToDecimal(_masterLimits("Env_Hum_LL"))
                    Dim ul = Convert.ToDecimal(_masterLimits("Env_Hum_UL"))
                    If val < ll OrElse val > ul Then isOK = False
                End If
            ElseIf tb.Name = "TextBox20" Then ' Depth Error
                If _masterLimits.Table.Columns.Contains("Depth_LL") AndAlso _masterLimits.Table.Columns.Contains("Depth_UL") Then
                    Dim ll = Convert.ToDecimal(_masterLimits("Depth_LL"))
                    Dim ul = Convert.ToDecimal(_masterLimits("Depth_UL"))
                    If val < ll OrElse val > ul Then isOK = False
                End If
            End If

            If Not isOK Then
                tb.Background = New SolidColorBrush(Color.FromRgb(254, 226, 226))
                tb.Foreground = Brushes.Red
            Else
                tb.Background = New SolidColorBrush(Color.FromRgb(220, 252, 231))
                tb.Foreground = Brushes.Black
            End If
        Else
            tb.Background = Brushes.White : tb.Foreground = Brushes.Black
        End If
        UpdateOverallStatus()
    End Sub
End Class
