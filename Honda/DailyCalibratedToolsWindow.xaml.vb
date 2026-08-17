Imports System.Data
Imports System.Windows
Imports System.Windows.Controls

Public Class DailyCalibratedToolsWindow
    Private _allRows As DataTable

    Public Sub New(cycleName As String, selectedDate As Date, sourceTable As DataTable)
        InitializeComponent()

        TxtHeaderTitle.Text = $"Calibrated Tools on {selectedDate:dd-MMM-yyyy}"
        TxtHeaderSubtitle.Text = $"List of tools and instruments calibrated on {selectedDate:dd-MMM-yyyy} (Cycle: {cycleName})"

        ' Filter sourceTable for records calibrated on selectedDate
        _allRows = New DataTable()
        If sourceTable IsNot Nothing Then
            _allRows = sourceTable.Clone()
            For Each row As DataRow In sourceTable.Rows
                Dim isCal = row("is_calibrated").ToString().Equals("YES", StringComparison.OrdinalIgnoreCase) OrElse row("calibration_status").ToString().Equals("PASS", StringComparison.OrdinalIgnoreCase)
                If isCal Then
                    Dim calDateStr = row("calibrated_date").ToString()
                    Dim dVal As Date
                    If Date.TryParse(calDateStr, dVal) AndAlso dVal.Date = selectedDate.Date Then
                        _allRows.ImportRow(row)
                    End If
                End If
            Next
        End If

        TxtCountBadge.Text = $"{_allRows.Rows.Count} Tools Calibrated"
        CalibratedToolsDataGrid.ItemsSource = _allRows.DefaultView
    End Sub

    Private Sub TxtSearch_TextChanged(sender As Object, e As TextChangedEventArgs)
        If _allRows Is Nothing Then Return
        Dim filterStr = TxtSearch.Text.Trim().Replace("'", "''")
        If String.IsNullOrEmpty(filterStr) Then
            _allRows.DefaultView.RowFilter = ""
        Else
            _allRows.DefaultView.RowFilter = $"control_no LIKE '%{filterStr}%' OR instrument_name LIKE '%{filterStr}%' OR status LIKE '%{filterStr}%' OR calibration_status LIKE '%{filterStr}%'"
        End If
    End Sub

    Private Sub BtnClose_Click(sender As Object, e As RoutedEventArgs)
        Me.Close()
    End Sub
End Class
