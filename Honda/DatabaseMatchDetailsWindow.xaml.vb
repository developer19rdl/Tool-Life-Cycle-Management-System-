Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Input
Imports System.Data
Imports System.IO

Public Class DatabaseMatchDetailsWindow
    Private _mySql As New MySQLClass()
    Private _cycleName As String = ""
    Private _allDbCtrlNos As HashSet(Of String)
    Private _sourceDataTable As DataTable
    Private _enrichedDataTable As DataTable
    Private _isInitializing As Boolean = True

    Public Sub New(cycleName As String, dataTable As DataTable, Optional dbControlNos As HashSet(Of String) = Nothing)
        InitializeComponent()
        _cycleName = cycleName
        _sourceDataTable = If(dataTable IsNot Nothing, dataTable.Copy(), New DataTable())

        If dbControlNos IsNot Nothing Then
            _allDbCtrlNos = dbControlNos
        Else
            _allDbCtrlNos = _mySql.GetAllDatabaseControlNumbers()
        End If
    End Sub

    Private Sub Window_Loaded(sender As Object, e As RoutedEventArgs) Handles MyBase.Loaded
        Try
            TxtHeaderSubtitle.Text = $"Cycle: {_cycleName} • Interchangeability control numbers matched against Database masterlists"
            BuildEnrichedDataTable()
            UpdateSummaryStats()
            _isInitializing = False
            ApplyFilters()
        Catch ex As Exception
            Console.WriteLine("DatabaseMatchDetailsWindow Loaded Error: " & ex.Message)
        End Try
    End Sub

    Private Sub BuildEnrichedDataTable()
        _enrichedDataTable = New DataTable()
        _enrichedDataTable.Columns.Add("RowIndex", GetType(Integer))
        _enrichedDataTable.Columns.Add("Department", GetType(String))
        _enrichedDataTable.Columns.Add("ActionDate", GetType(Object))
        _enrichedDataTable.Columns.Add("ActionTime", GetType(Object))
        _enrichedDataTable.Columns.Add("ActionBy", GetType(String))
        _enrichedDataTable.Columns.Add("ControlNo", GetType(String))
        _enrichedDataTable.Columns.Add("Color", GetType(String))
        _enrichedDataTable.Columns.Add("Status", GetType(String))
        _enrichedDataTable.Columns.Add("InstrumentName", GetType(String))
        _enrichedDataTable.Columns.Add("SizeandRange", GetType(String))
        _enrichedDataTable.Columns.Add("MatchStatus", GetType(String)) ' "Matched" or "Unmatched"
        _enrichedDataTable.Columns.Add("IsMatched", GetType(Boolean))
        _enrichedDataTable.Columns.Add("Remarks", GetType(String))

        If _sourceDataTable Is Nothing OrElse _sourceDataTable.Rows.Count = 0 Then Return

        Dim idx As Integer = 1
        For Each r As DataRow In _sourceDataTable.Rows
            Dim ctrlNo = ""
            If _sourceDataTable.Columns.Contains("Control No") Then
                ctrlNo = If(IsDBNull(r("Control No")), "", r("Control No").ToString().Trim())
            ElseIf _sourceDataTable.Columns.Contains("ControlNo") Then
                ctrlNo = If(IsDBNull(r("ControlNo")), "", r("ControlNo").ToString().Trim())
            End If

            Dim isMatched = (Not String.IsNullOrEmpty(ctrlNo)) AndAlso _allDbCtrlNos.Contains(ctrlNo)
            Dim matchStatus = If(isMatched, "Matched", "Unmatched")

            Dim newRow = _enrichedDataTable.NewRow()
            newRow("RowIndex") = idx
            idx += 1

            newRow("Department") = If(_sourceDataTable.Columns.Contains("Department") AndAlso Not IsDBNull(r("Department")), r("Department").ToString(), "")
            newRow("ActionDate") = If(_sourceDataTable.Columns.Contains("ActionDate") AndAlso Not IsDBNull(r("ActionDate")), r("ActionDate"), DBNull.Value)
            newRow("ActionTime") = If(_sourceDataTable.Columns.Contains("ActionTime") AndAlso Not IsDBNull(r("ActionTime")), r("ActionTime"), DBNull.Value)
            newRow("ActionBy") = If(_sourceDataTable.Columns.Contains("ActionBy") AndAlso Not IsDBNull(r("ActionBy")), r("ActionBy").ToString(), "")
            newRow("ControlNo") = ctrlNo
            newRow("Color") = If(_sourceDataTable.Columns.Contains("Color") AndAlso Not IsDBNull(r("Color")), r("Color").ToString(), "")
            newRow("Status") = If(_sourceDataTable.Columns.Contains("Status") AndAlso Not IsDBNull(r("Status")), r("Status").ToString(), "")
            newRow("InstrumentName") = If(_sourceDataTable.Columns.Contains("InstrumentName") AndAlso Not IsDBNull(r("InstrumentName")), r("InstrumentName").ToString(), "")
            newRow("SizeandRange") = If(_sourceDataTable.Columns.Contains("SizeandRange") AndAlso Not IsDBNull(r("SizeandRange")), r("SizeandRange").ToString(), "As per master list")
            newRow("MatchStatus") = matchStatus
            newRow("IsMatched") = isMatched
            newRow("Remarks") = If(_sourceDataTable.Columns.Contains("Remarks") AndAlso Not IsDBNull(r("Remarks")), r("Remarks").ToString(), "")

            _enrichedDataTable.Rows.Add(newRow)
        Next
    End Sub

    Private Sub UpdateSummaryStats()
        Dim totalCount = If(_enrichedDataTable IsNot Nothing, _enrichedDataTable.Rows.Count, 0)
        Dim matchedCount = 0

        If _enrichedDataTable IsNot Nothing Then
            For Each r As DataRow In _enrichedDataTable.Rows
                If r("MatchStatus").ToString() = "Matched" Then
                    matchedCount += 1
                End If
            Next
        End If

        Dim unmatchedCount = totalCount - matchedCount
        Dim matchedPct = If(totalCount > 0, (CDbl(matchedCount) / CDbl(totalCount)) * 100.0, 0.0)
        Dim unmatchedPct = If(totalCount > 0, (CDbl(unmatchedCount) / CDbl(totalCount)) * 100.0, 0.0)

        TxtSummaryTotal.Text = $"{totalCount:N0}"
        TxtSummaryMatched.Text = $"{matchedCount:N0} ({matchedPct:0.#}%)"
        TxtSummaryUnmatched.Text = $"{unmatchedCount:N0} ({unmatchedPct:0.#}%)"

        RbFilterAll.Content = $"All ({totalCount:N0})"
        RbFilterMatched.Content = $"✓ Matched ({matchedCount:N0})"
        RbFilterUnmatched.Content = $"✗ Unmatched ({unmatchedCount:N0})"
    End Sub

    Private Sub ApplyFilters()
        If _isInitializing OrElse _enrichedDataTable Is Nothing Then Return

        Dim searchText = TxtSearchBox.Text.Trim()
        TxtSearchPlaceholder.Visibility = If(String.IsNullOrEmpty(searchText), Visibility.Visible, Visibility.Collapsed)

        Dim dv As DataView = _enrichedDataTable.DefaultView
        Dim filterExpressions As New List(Of String)()

        ' 1. Match Status Toggle Filter
        If RbFilterMatched.IsChecked = True Then
            filterExpressions.Add("MatchStatus = 'Matched'")
        ElseIf RbFilterUnmatched.IsChecked = True Then
            filterExpressions.Add("MatchStatus = 'Unmatched'")
        End If

        ' 2. Search Text Filter
        If Not String.IsNullOrEmpty(searchText) Then
            Dim escapedSearch = searchText.Replace("'", "''").Replace("[", "[[]").Replace("%", "[%]")
            Dim searchFilter = $"(ControlNo LIKE '%{escapedSearch}%' OR Department LIKE '%{escapedSearch}%' OR InstrumentName LIKE '%{escapedSearch}%' OR Status LIKE '%{escapedSearch}%' OR Remarks LIKE '%{escapedSearch}%' OR Color LIKE '%{escapedSearch}%')"
            filterExpressions.Add(searchFilter)
        End If

        If filterExpressions.Count > 0 Then
            dv.RowFilter = String.Join(" AND ", filterExpressions)
        Else
            dv.RowFilter = ""
        End If

        MatchDataGrid.ItemsSource = dv
        Dim visibleCount = dv.Count
        Dim totalCount = _enrichedDataTable.Rows.Count
        TxtFooterCount.Text = $"Showing {visibleCount:N0} of {totalCount:N0} items"
    End Sub

    Private Sub TxtSearchBox_TextChanged(sender As Object, e As TextChangedEventArgs)
        ApplyFilters()
    End Sub

    Private Sub FilterToggle_Checked(sender As Object, e As RoutedEventArgs)
        ApplyFilters()
    End Sub

    Private Sub ControlNoHistory_Click(sender As Object, e As RoutedEventArgs)
        Dim link = TryCast(sender, Hyperlink)
        If link Is Nothing Then Return
        Dim rowView = TryCast(link.DataContext, DataRowView)
        If rowView IsNot Nothing Then
            Dim ctrlNo = rowView("ControlNo").ToString()
            OpenHistoryForControl(ctrlNo)
        End If
    End Sub

    Private Sub BtnSizeDetails_Click(sender As Object, e As RoutedEventArgs)
        Dim link = TryCast(sender, Hyperlink)
        If link Is Nothing Then Return
        Dim rowView = TryCast(link.DataContext, DataRowView)
        If rowView IsNot Nothing Then
            Dim ctrlNo = rowView("ControlNo").ToString()
            OpenMasterDetails(ctrlNo)
        End If
    End Sub

    Private Sub MatchDataGrid_MouseDoubleClick(sender As Object, e As MouseButtonEventArgs)
        Dim rowView = TryCast(MatchDataGrid.SelectedItem, DataRowView)
        If rowView IsNot Nothing Then
            Dim ctrlNo = rowView("ControlNo").ToString()
            OpenHistoryForControl(ctrlNo)
        End If
    End Sub

    Private Sub OpenHistoryForControl(ctrlNo As String)
        If String.IsNullOrEmpty(ctrlNo) Then Return

        ' Find table name
        Dim tblName = "unknown"
        Dim dtSettings = _mySql.ReadDatatable("SELECT TypeName FROM type_details")
        For Each r As DataRow In dtSettings.Rows
            Dim testTbl = MySQLClass.TypeNameToTableName(r(0).ToString(), forInventory:=True)
            Dim chk = _mySql.ReadDatatable($"SELECT ControlNo FROM `{testTbl}` WHERE ControlNo='{ctrlNo.Replace("'", "''")}'")
            If chk.Rows.Count > 0 Then tblName = testTbl : Exit For
        Next

        Dim histWin As New HistoryWindow(ctrlNo, "Lifecycle History", tblName)
        histWin.Owner = Me
        histWin.ShowDialog()
    End Sub

    Private Sub OpenMasterDetails(ctrlNo As String)
        If String.IsNullOrEmpty(ctrlNo) Then Return

        Dim tblName = "unknown"
        Dim itemType = "unknown"
        Dim dtSettings = _mySql.ReadDatatable("SELECT TypeName, Category FROM type_details")
        For Each r As DataRow In dtSettings.Rows
            Dim testTbl = MySQLClass.TypeNameToTableName(r("TypeName").ToString(), forInventory:=True)
            Dim chk = _mySql.ReadDatatable($"SELECT ControlNo FROM `{testTbl}` WHERE ControlNo='{ctrlNo.Replace("'", "''")}'")
            If chk.Rows.Count > 0 Then
                tblName = testTbl
                itemType = r("Category").ToString()
                Exit For
            End If
        Next

        If tblName = "unknown" Then
            MessageBox.Show("Control number " & ctrlNo & " is not registered in any Database master list table.", "Not In Master Database", MessageBoxButton.OK, MessageBoxImage.Information)
            Return
        End If

        Dim detailsWin As New ItemDetailsWindow()
        detailsWin.Owner = Me
        detailsWin.WindowStartupLocation = WindowStartupLocation.CenterOwner
        detailsWin.LoadDetails(ctrlNo, itemType, tblName)
        detailsWin.ShowDialog()
    End Sub

    Private Sub BtnExportCSV_Click(sender As Object, e As RoutedEventArgs)
        Try
            Dim dv As DataView = TryCast(MatchDataGrid.ItemsSource, DataView)
            If dv Is Nothing OrElse dv.Count = 0 Then
                MessageBox.Show("No data available to export.", "Export CSV", MessageBoxButton.OK, MessageBoxImage.Information)
                Return
            End If

            Dim saveFileDialog As New Microsoft.Win32.SaveFileDialog()
            saveFileDialog.Filter = "CSV file (*.csv)|*.csv"
            saveFileDialog.Title = "Export Match Details to CSV"
            saveFileDialog.FileName = $"Database_Match_Details_{_cycleName.Replace(" ", "_")}.csv"

            If saveFileDialog.ShowDialog() = True Then
                Dim csvContent As New System.Text.StringBuilder()
                csvContent.AppendLine("S.No,Department,Date,Time,User,Control No,Color,Status,Instrument Name,Size and Range,DB Match Status,Remarks")

                For Each r As DataRowView In dv
                    Dim dtStr = If(IsDBNull(r("ActionDate")), "", Convert.ToDateTime(r("ActionDate")).ToString("dd/MM/yyyy"))
                    Dim timeStr = If(IsDBNull(r("ActionTime")), "", r("ActionTime").ToString())
                    Dim fields = {
                        EscapeCsvField(r("RowIndex").ToString()),
                        EscapeCsvField(r("Department").ToString()),
                        EscapeCsvField(dtStr),
                        EscapeCsvField(timeStr),
                        EscapeCsvField(r("ActionBy").ToString()),
                        EscapeCsvField(r("ControlNo").ToString()),
                        EscapeCsvField(r("Color").ToString()),
                        EscapeCsvField(r("Status").ToString()),
                        EscapeCsvField(r("InstrumentName").ToString()),
                        EscapeCsvField(r("SizeandRange").ToString()),
                        EscapeCsvField(r("MatchStatus").ToString()),
                        EscapeCsvField(r("Remarks").ToString())
                    }
                    csvContent.AppendLine(String.Join(",", fields))
                Next

                File.WriteAllText(saveFileDialog.FileName, csvContent.ToString())
                MessageBox.Show("Data exported successfully!", "Export Complete", MessageBoxButton.OK, MessageBoxImage.Information)
            End If
        Catch ex As Exception
            MessageBox.Show("Error exporting CSV: " & ex.Message, "Export Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub

    Private Function EscapeCsvField(field As String) As String
        If String.IsNullOrEmpty(field) Then Return ""
        If field.Contains(",") OrElse field.Contains("""") OrElse field.Contains(vbCr) OrElse field.Contains(vbLf) Then
            Return $"""{field.Replace("""", """""")}"""
        End If
        Return field
    End Function

    Private Sub BtnClose_Click(sender As Object, e As RoutedEventArgs)
        Me.Close()
    End Sub
End Class
