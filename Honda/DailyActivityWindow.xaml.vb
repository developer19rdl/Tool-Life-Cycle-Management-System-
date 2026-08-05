Imports System.Collections.ObjectModel
Imports System.Data
Imports System.Windows

Public Class DailyActivityWindow
    Private _mySql As New MySQLClass()
    Private _dashboardVm As New CycleDashboardViewModel()
    
    Public Sub New(cycleName As String, dateStr As String)
        InitializeComponent()
        DataContext = _dashboardVm
        
        ' Determine colors based on cycle name
        Dim issueColor As String = "Yellow"
        Dim receiveColor As String = "Green"
        If cycleName.Contains("Green", StringComparison.OrdinalIgnoreCase) Then
            issueColor = "Green"
            receiveColor = "Yellow"
        End If
        
        TxtTitle.Text = $"Daily Activity: {dateStr}"
        TxtIssueHeader.Text = issueColor.ToUpper() & " ISSUE"
        TxtReceiveHeader.Text = receiveColor.ToUpper() & " RECEIVE"
        TxtDeptSubtitle.Text = issueColor & " issue and " & receiveColor.ToLower() & " receive shown independently"
        
        LoadData(cycleName, dateStr)
    End Sub
    
    Private Sub LoadData(cycle As String, dateStr As String)
        Dim safeCycle = cycle.Replace("'", "''")
        
        Dim issueColor As String = "Yellow"
        Dim receiveColor As String = "Green"
        If cycle.Contains("Green", StringComparison.OrdinalIgnoreCase) Then
            issueColor = "Green"
            receiveColor = "Yellow"
        End If
        
        Try
            ' Load Department Details filtered by date
            Dim detQ = $"SELECT Department, " &
                       $"SUM(CASE WHEN Color='{issueColor}' AND Status NOT IN ('WOP', 'Write off') THEN 1 ELSE 0 END) as IssueOp, " &
                       $"SUM(CASE WHEN Color='{issueColor}' AND Status='Issued' THEN 1 ELSE 0 END) as IssueDone, " &
                       $"SUM(CASE WHEN Color='{issueColor}' AND Status='Pending' THEN 1 ELSE 0 END) as IssuePending, " &
                       $"SUM(CASE WHEN Color='{issueColor}' AND Status IN ('WOP', 'Write off') THEN 1 ELSE 0 END) as IssueWop, " &
                       $"SUM(CASE WHEN Color='{receiveColor}' AND Status NOT IN ('WOP', 'Write off') THEN 1 ELSE 0 END) as RecOp, " &
                       $"SUM(CASE WHEN Color='{receiveColor}' AND Status='Received' THEN 1 ELSE 0 END) as RecDone, " &
                       $"SUM(CASE WHEN Color='{receiveColor}' AND Status='Pending' THEN 1 ELSE 0 END) as RecPending, " &
                       $"SUM(CASE WHEN Color='{receiveColor}' AND Status IN ('WOP', 'Write off') THEN 1 ELSE 0 END) as RecWop " &
                       $"FROM interchangeability WHERE CycleName='{safeCycle}' AND DATE_FORMAT(ActionDate, '%m/%d') = '{dateStr}' GROUP BY Department ORDER BY Department"
            
            Dim detDt = _mySql.ReadDatatable(detQ)
            Dim detList As New List(Of DepartmentDetailItem)
            For Each r As DataRow In detDt.Rows
                detList.Add(New DepartmentDetailItem With {
                    .DepartmentName = r("Department").ToString(),
                    .IssueOperational = Convert.ToInt32(r("IssueOp")),
                    .IssuedCount = Convert.ToInt32(r("IssueDone")),
                    .IssuePendingCount = Convert.ToInt32(r("IssuePending")),
                    .IssueEligible = Convert.ToInt32(r("IssueOp")),
                    .IssueWopWor = Convert.ToInt32(r("IssueWop")),
                    .ReceiveOperational = Convert.ToInt32(r("RecOp")),
                    .ReceivedCount = Convert.ToInt32(r("RecDone")),
                    .ReceivePendingCount = Convert.ToInt32(r("RecPending")),
                    .ReceiveWopWor = Convert.ToInt32(r("RecWop"))
                })
            Next
            
            _dashboardVm.DepartmentDetails.Clear()
            For Each itm In detList
                _dashboardVm.DepartmentDetails.Add(itm)
            Next
            
            ' Load Recent Activities filtered by date
            Dim rActQ = $"SELECT ControlNo as ToolId, Department, Color, Status, ActionDate, ActionTime FROM interchangeability WHERE CycleName='{safeCycle}' AND DATE_FORMAT(ActionDate, '%m/%d') = '{dateStr}' ORDER BY ActionDate DESC, ActionTime DESC LIMIT 100"
            Dim rActDt = _mySql.ReadDatatable(rActQ)
            
            Dim actList As New List(Of RecentActivityItem)
            For Each r As DataRow In rActDt.Rows
                Dim dt = DateTime.Now
                If r("ActionDate") IsNot DBNull.Value AndAlso TypeOf r("ActionDate") Is DateTime Then
                    dt = DirectCast(r("ActionDate"), DateTime)
                    If r("ActionTime") IsNot DBNull.Value AndAlso TypeOf r("ActionTime") Is TimeSpan Then
                        dt = dt.Date.Add(DirectCast(r("ActionTime"), TimeSpan))
                    End If
                End If
                Dim dStr = dt.ToString("dd MMM, HH:mm")
                
                Dim stat = r("Status").ToString()
                Dim col = "#64748B"
                If stat = "Received" Then col = "#16A34A"
                If stat = "Issued" Then col = "#3B82F6"
                If stat = "WOP" Or stat = "Write off" Then col = "#EF4444"
                If stat = "Pending" Then col = "#F59E0B"
                
                actList.Add(New RecentActivityItem With {
                    .ToolId = r("ToolId").ToString(),
                    .Description = r("Department").ToString() & " - " & r("Color").ToString(),
                    .Status = stat,
                    .StatusColor = col,
                    .DateString = dStr
                })
            Next
            
            _dashboardVm.RecentActivities.Clear()
            For Each itm In actList
                _dashboardVm.RecentActivities.Add(itm)
            Next
            
        Catch ex As Exception
            MessageBox.Show("Error loading daily activity: " & ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
    End Sub
End Class
