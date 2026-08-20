Imports System.Data
Imports System.Diagnostics
Imports System.IO
Imports System.Windows
Imports System.Windows.Controls
Imports Microsoft.Win32

Public Class VAnvilCalibration
    Private MySqlCls As New MySQLClass()
    Private _uploadedFilePath As String = ""
    Private _documentRelativePath As String = ""
    Private _isPopulating As Boolean = False

    Public Property IsEditMode As Boolean = False
    Public Property TargetCycle As String = ""
    Public Property CalibrationType As String = "Regular"

    Public Sub New()
        InitializeComponent()
    End Sub

    Public Sub New(controlNo As String)
        Me.New()
        If Not String.IsNullOrEmpty(controlNo) Then
            TxtControlNo.Text = controlNo
        End If
    End Sub

    Private Sub Window_Loaded(sender As Object, e As RoutedEventArgs)
        If String.IsNullOrWhiteSpace(TargetCycle) Then
            TargetCycle = MySqlCls.GetActiveCycleName()
        End If

        If Not IsEditMode AndAlso Not TxtCalibrationDate.SelectedDate.HasValue Then
            TxtCalibrationDate.SelectedDate = DateTime.Today
        End If

        If Not String.IsNullOrWhiteSpace(TxtControlNo.Text) Then
            LoadControlData(TxtControlNo.Text.Trim())
        End If
    End Sub

    Private Sub TxtControlNo_LostFocus(sender As Object, e As RoutedEventArgs)
        If Not String.IsNullOrWhiteSpace(TxtControlNo.Text) Then
            LoadControlData(TxtControlNo.Text.Trim())
        End If
    End Sub

    Private Sub TxtCalibrationDate_SelectedDateChanged(sender As Object, e As SelectionChangedEventArgs)
        If _isPopulating Then Return
        If TxtCalibrationDate.SelectedDate.HasValue Then
            TxtDueDate.SelectedDate = TxtCalibrationDate.SelectedDate.Value.AddYears(1).AddDays(-1)
        End If
    End Sub

    Private Sub LoadControlData(controlNo As String)
        _isPopulating = True
        Try
            Dim cycleName = If(String.IsNullOrEmpty(TargetCycle), MySqlCls.GetActiveCycleName(), TargetCycle)

            ' 1. Load Calibration Record
            Dim dt = MySqlCls.GetVAnvilCalibrationData(controlNo, cycleName)
            If dt.Rows.Count > 0 Then
                Dim row = dt.Rows(0)
                If Not IsDBNull(row("CalDate")) Then
                    TxtCalibrationDate.SelectedDate = Convert.ToDateTime(row("CalDate"))
                End If
                If Not IsDBNull(row("DueDate")) Then
                    TxtDueDate.SelectedDate = Convert.ToDateTime(row("DueDate"))
                End If
                If row.Table.Columns.Contains("Status") AndAlso Not IsDBNull(row("Status")) Then
                    Dim st = row("Status").ToString().Trim()
                    For Each item As ComboBoxItem In ComboStatus.Items
                        If item.Content.ToString().Equals(st, StringComparison.OrdinalIgnoreCase) Then
                            ComboStatus.SelectedItem = item
                            Exit For
                        End If
                    Next
                End If
                If Not IsDBNull(row("Remarks")) Then
                    TxtRemarks.Text = row("Remarks").ToString()
                End If
            End If

            ' 2. Load Document from calibration_documents
            Dim dtDoc = MySqlCls.GetCalibrationDocument(controlNo, cycleName)
            If dtDoc.Rows.Count > 0 Then
                Dim docRow = dtDoc.Rows(0)
                _documentRelativePath = docRow("FilePath").ToString()
                TxtDocumentPath.Text = docRow("DocumentName").ToString()
                TxtDocumentPath.ToolTip = _documentRelativePath
                BtnViewDocument.IsEnabled = True
            End If

        Catch ex As Exception
            Console.WriteLine("V Anvil LoadControlData Error: " & ex.Message)
        End Try
        _isPopulating = False
    End Sub

    Public Sub BtnBrowseDocument_Click(sender As Object, e As RoutedEventArgs)
        Dim openFileDialog As New OpenFileDialog()
        openFileDialog.Filter = "All Supported Files (*.pdf;*.png;*.jpg;*.jpeg;*.xlsx;*.xls;*.docx;*.doc)|*.pdf;*.png;*.jpg;*.jpeg;*.xlsx;*.xls;*.docx;*.doc|PDF Files (*.pdf)|*.pdf|Images (*.png;*.jpg;*.jpeg)|*.png;*.jpg;*.jpeg|All Files (*.*)|*.*"
        openFileDialog.Title = "Select Calibration Document"

        If openFileDialog.ShowDialog() = True Then
            _uploadedFilePath = openFileDialog.FileName
            TxtDocumentPath.Text = Path.GetFileName(_uploadedFilePath)
            TxtDocumentPath.ToolTip = _uploadedFilePath
            BtnViewDocument.IsEnabled = True
        End If
    End Sub

    Public Sub BtnViewDocument_Click(sender As Object, e As RoutedEventArgs)
        Try
            Dim targetFile As String = ""
            If Not String.IsNullOrEmpty(_uploadedFilePath) AndAlso File.Exists(_uploadedFilePath) Then
                targetFile = _uploadedFilePath
            ElseIf Not String.IsNullOrEmpty(_documentRelativePath) Then
                targetFile = MySQLClass.GetFullFilePath(_documentRelativePath)
            End If

            If Not String.IsNullOrEmpty(targetFile) AndAlso File.Exists(targetFile) Then
                Process.Start(New ProcessStartInfo(targetFile) With {.UseShellExecute = True})
            Else
                MessageBox.Show("Document file not found.", "File Not Found", MessageBoxButton.OK, MessageBoxImage.Warning)
            End If
        Catch ex As Exception
            MessageBox.Show("Error opening document: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Public Sub BtnCancel_Click(sender As Object, e As RoutedEventArgs)
        Me.Close()
    End Sub

    Public Sub BtnSubmit_Click(sender As Object, e As RoutedEventArgs)
        Dim controlNo = TxtControlNo.Text.Trim()
        If String.IsNullOrWhiteSpace(controlNo) Then
            MessageBox.Show("Please enter the Control Number.", "Validation", MessageBoxButton.OK, MessageBoxImage.Warning)
            TxtControlNo.Focus()
            Return
        End If

        Dim calDate = TxtCalibrationDate.SelectedDate
        Dim dueDate = TxtDueDate.SelectedDate
        Dim statusVal = "OK"
        If ComboStatus.SelectedItem IsNot Nothing Then
            Dim cItem = TryCast(ComboStatus.SelectedItem, ComboBoxItem)
            statusVal = If(cItem IsNot Nothing, cItem.Content.ToString(), ComboStatus.Text)
        Else
            statusVal = ComboStatus.Text
        End If
        If String.IsNullOrWhiteSpace(statusVal) Then statusVal = "OK"

        Dim remarks = TxtRemarks.Text.Trim()
        Dim timeVal = DateTime.Now.ToString("HH:mm:ss")
        Dim cycleName = If(String.IsNullOrEmpty(TargetCycle), MySqlCls.GetActiveCycleName(), TargetCycle)

        Dim success As Boolean = False
        If IsEditMode Then
            success = MySqlCls.UpdateVAnvilCalibration(controlNo, cycleName, calDate, dueDate, timeVal, statusVal, remarks)
        Else
            success = MySqlCls.InsertVAnvilCalibration(controlNo, cycleName, calDate, dueDate, timeVal, statusVal, remarks)
        End If

        If success Then
            ' Save document if a file was selected
            If Not String.IsNullOrEmpty(_uploadedFilePath) AndAlso File.Exists(_uploadedFilePath) Then
                MySqlCls.SaveCalibrationDocument(controlNo, cycleName, CalibrationType, "VAnvilCalibration", _uploadedFilePath)
            End If

            ' Update tracking status across regular/addition/reintro/temp tables
            Dim effectiveCalDate = If(calDate.HasValue, calDate.Value, DateTime.Today)
            MySqlCls.UpdateRegularCalibrationStatus(controlNo, effectiveCalDate, statusVal, cycleName)
            MySqlCls.InsertResultRecord(controlNo, "Instrument", "V Anvil", cycleName)

            If statusVal = "NG" Then
                ProcessNGFlow(controlNo, cycleName, effectiveCalDate, statusVal, remarks)
            End If

            MessageBox.Show("V Anvil calibration record saved successfully.", "Success", MessageBoxButton.OK, MessageBoxImage.Information)
            Me.Close()
        Else
            MessageBox.Show("Failed to save V Anvil calibration record.", "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End If
    End Sub

    Private Sub ProcessNGFlow(ctrlNo As String, cycleName As String, calibDate As DateTime, statusVal As String, remarksText As String)
        Try
            Dim dtDept = MySqlCls.ReadDatatable($"SELECT * FROM department_list WHERE `Control No` = '{ctrlNo.Replace("'", "''")}' AND CycleName = '{cycleName.Replace("'", "''")}' LIMIT 1")
            If dtDept.Rows.Count > 0 Then
                Dim row = dtDept.Rows(0)
                Dim dept = row("Department").ToString(), instName = row("InstrumentName").ToString()
                Dim color = row("Color").ToString()
                Dim ngReason = If(Not String.IsNullOrWhiteSpace(remarksText), remarksText, "Calibration NG")
                Dim wopReason = "Calibration NG" & If(Not String.IsNullOrWhiteSpace(remarksText), ": " & remarksText, "")
                Dim dueDate = calibDate.AddYears(1).AddDays(-1)

                MySqlCls.InsertNGRecord(ctrlNo, instName, dept, cycleName, ngReason, calibDate, dueDate, statusVal)
                MySqlCls.InsertWOPRecord(ctrlNo, cycleName, dept, instName, color, wopReason)
                Dim sizeStr = ""
                If row.Table.Columns.Contains("SizeandRange") AndAlso Not IsDBNull(row("SizeandRange")) Then sizeStr = row("SizeandRange").ToString()
                MySqlCls.InsertInterchangeRecord(cycleName, ctrlNo, dept, instName, sizeStr, color, "WOP", wopReason)
                MySqlCls.ClearRFIDTag(ctrlNo)
            End If
        Catch ex As Exception
            Console.WriteLine("V Anvil ProcessNGFlow Error: " & ex.Message)
        End Try
    End Sub
End Class
