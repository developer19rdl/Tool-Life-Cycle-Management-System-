Imports System.Windows
Imports System.Data

Public Class CycleManager

    Public Shared Function ParseCycleYear(cycleName As String) As Integer
        Try
            If String.IsNullOrEmpty(cycleName) Then Return DateTime.Today.Year
            Dim apos = cycleName.IndexOf("'"c)
            If apos >= 0 AndAlso cycleName.Length >= apos + 3 Then
                Dim yr2Digits = cycleName.Substring(apos + 1, 2)
                Dim yr As Integer
                If Integer.TryParse(yr2Digits, yr) Then
                    Return 2000 + yr
                End If
            End If
        Catch ex As Exception
        End Try
        Return DateTime.Today.Year
    End Function

    Public Shared Function GetCycleDateRange(cycleName As String, mysql As MySQLClass) As Tuple(Of DateTime, DateTime)
        Dim year = ParseCycleYear(cycleName)
        Dim isYellow = cycleName.ToLower().Contains("yellow")

        Dim sVal As String = If(isYellow, mysql.GetConfigValue("YellowCycleStart"), mysql.GetConfigValue("GreenCycleStart"))
        Dim eVal As String = If(isYellow, mysql.GetConfigValue("YellowCycleEnd"), mysql.GetConfigValue("GreenCycleEnd"))

        Dim startDate As DateTime
        Dim endDate As DateTime

        If isYellow Then
            ' Default Yellow: 01-Jan to 30-Jun
            startDate = New DateTime(year, 1, 1)
            endDate = New DateTime(year, 6, 30, 23, 59, 59)
        Else
            ' Default Green: 01-Jul to 31-Dec
            startDate = New DateTime(year, 7, 1)
            endDate = New DateTime(year, 12, 31, 23, 59, 59)
        End If

        Dim parsedS As DateTime
        If DateTime.TryParse(sVal, parsedS) Then
            startDate = New DateTime(year, parsedS.Month, parsedS.Day)
        End If

        Dim parsedE As DateTime
        If DateTime.TryParse(eVal, parsedE) Then
            Dim endYear = If(parsedE.Month < startDate.Month, year + 1, year)
            endDate = New DateTime(endYear, parsedE.Month, parsedE.Day, 23, 59, 59)
        End If

        Return Tuple.Create(startDate, endDate)
    End Function

    Public Shared Function GetNextCycleName(currentCycle As String, mysql As MySQLClass) As String
        Try
            Dim safeCycle = currentCycle.Replace("""", "'")
            Dim isYellow = safeCycle.ToLower().Contains("yellow")
            Dim year = ParseCycleYear(safeCycle)

            Dim gsVal = mysql.GetConfigValue("GreenCycleStart")
            Dim ysVal = mysql.GetConfigValue("YellowCycleStart")
            Dim greenStart As DateTime
            Dim yellowStart As DateTime
            If Not DateTime.TryParse(gsVal, greenStart) Then greenStart = New DateTime(2000, 7, 1)
            If Not DateTime.TryParse(ysVal, yellowStart) Then yellowStart = New DateTime(2000, 1, 1)

            ' Yellow -> next is Green (same year); Green -> next is Yellow (year + 1)
            If isYellow Then
                Return $"{greenStart.ToString("MMM")}'{(year Mod 100).ToString("00")} Green Cycle"
            Else
                Return $"{yellowStart.ToString("MMM")}'{((year + 1) Mod 100).ToString("00")} Yellow Cycle"
            End If
        Catch ex As Exception
            Return "Next Cycle"
        End Try
    End Function

    Public Shared Function GetNaturalCycleNameForDate(dt As DateTime, mysql As MySQLClass) As String
        Try
            Dim gsVal = mysql.GetConfigValue("GreenCycleStart")
            Dim geVal = mysql.GetConfigValue("GreenCycleEnd")
            Dim ysVal = mysql.GetConfigValue("YellowCycleStart")
            Dim yeVal = mysql.GetConfigValue("YellowCycleEnd")

            If Not String.IsNullOrEmpty(gsVal) AndAlso Not String.IsNullOrEmpty(geVal) AndAlso
               Not String.IsNullOrEmpty(ysVal) AndAlso Not String.IsNullOrEmpty(yeVal) Then

                Dim greenStart As DateTime
                Dim greenEnd As DateTime
                Dim yellowStart As DateTime
                Dim yellowEnd As DateTime

                If DateTime.TryParse(gsVal, greenStart) AndAlso DateTime.TryParse(geVal, greenEnd) AndAlso
                   DateTime.TryParse(ysVal, yellowStart) AndAlso DateTime.TryParse(yeVal, yellowEnd) Then

                    If dt >= greenStart AndAlso dt <= greenEnd Then
                        Return $"{greenStart.ToString("MMM")}'{greenStart.ToString("yy")} Green Cycle"
                    End If
                    If dt >= yellowStart AndAlso dt <= yellowEnd Then
                        Return $"{yellowStart.ToString("MMM")}'{yellowStart.ToString("yy")} Yellow Cycle"
                    End If
                    
                    Dim startColor = mysql.GetConfigValue("CycleStartColor")
                    If startColor = "Yellow" Then
                        Return $"{yellowStart.ToString("MMM")}'{yellowStart.ToString("yy")} Yellow Cycle"
                    Else
                        Return $"{greenStart.ToString("MMM")}'{greenStart.ToString("yy")} Green Cycle"
                    End If
                End If
            End If
        Catch ex As Exception
            Console.WriteLine("GetNaturalCycleNameForDate config read error: " & ex.Message)
        End Try

        If dt.Month >= 1 AndAlso dt.Month <= 6 Then
            Return $"Jan'{dt.ToString("yy")} Yellow Cycle"
        Else
            Return $"Jul'{dt.ToString("yy")} Green Cycle"
        End If
    End Function

    Public Shared Function PerformRollover(activeCycle As String, nextCycle As String, mysql As MySQLClass, currentUser As String) As Boolean
        Try
            Dim userParamVal = If(String.IsNullOrEmpty(currentUser), "System", currentUser)
            Dim pUser As New MySql.Data.MySqlClient.MySqlParameter("@user", userParamVal)

            ' 1. Snapshot previous cycle history in bulk
            mysql.LogCycleHistoryBulk(activeCycle)

            ' 2. Bulk process Temp Issuance items -> WOP in next cycle
            Dim wopTempQuery = "INSERT INTO wop (ControlNo, WOPDate, Time, CycleName, Department, InstrumentName, Color, ReportedReason, ReportedBy, uploaded_doc) " &
                               $"SELECT ControlNo, CURDATE(), CURTIME(), '{nextCycle.Replace("'", "''")}', Department, InstrumentName, Color, " &
                               "CASE WHEN InstrumentName LIKE '%Gauge%' THEN 'Gauge missing' ELSE 'Instrument missing' END, " &
                               "@user, '' " &
                               "FROM interchangeability " &
                               $"WHERE CycleName = '{activeCycle.Replace("'", "''")}' AND Status = 'Temp issuance' " &
                               "AND ControlNo IS NOT NULL AND ControlNo != ''"
            mysql.ExecuteNonQuery(wopTempQuery, pUser)

            Dim interTempQuery = "INSERT INTO interchangeability (CycleName, ControlNo, Department, InstrumentName, SizeandRange, Color, Status, ActionDate, ActionTime, Remarks, ActionBy) " &
                                 $"SELECT '{nextCycle.Replace("'", "''")}', ControlNo, Department, InstrumentName, SizeandRange, Color, " &
                                 "'WOP', CURDATE(), CURTIME(), " &
                                 "CASE WHEN InstrumentName LIKE '%Gauge%' THEN 'Gauge missing' ELSE 'Instrument missing' END, " &
                                 "@user " &
                                 "FROM interchangeability " &
                                 $"WHERE CycleName = '{activeCycle.Replace("'", "''")}' AND Status = 'Temp issuance' " &
                                 "AND ControlNo IS NOT NULL AND ControlNo != '' " &
                                 "ON DUPLICATE KEY UPDATE Status = VALUES(Status), Remarks = VALUES(Remarks), ActionBy = VALUES(ActionBy)"
            mysql.ExecuteNonQuery(interTempQuery, pUser)

            ' 3. Bulk insert Pending items -> WOP in next cycle
            Dim wopPendingQuery = "INSERT INTO wop (ControlNo, WOPDate, Time, CycleName, Department, InstrumentName, Color, ReportedReason, ReportedBy, uploaded_doc) " &
                                  $"SELECT ControlNo, CURDATE(), CURTIME(), '{nextCycle.Replace("'", "''")}', Department, InstrumentName, Color, " &
                                  "CASE " &
                                  "  WHEN ('" & activeCycle.Replace("'", "''") & "' LIKE '%Yellow%' AND LOWER(Color) = 'yellow') OR ('" & activeCycle.Replace("'", "''") & "' LIKE '%Green%' AND LOWER(Color) = 'green') THEN 'Not Issued' " &
                                  "  ELSE 'Not Recieved' " &
                                  "END, " &
                                  "@user, '' " &
                                  "FROM interchangeability " &
                                  $"WHERE CycleName = '{activeCycle.Replace("'", "''")}' AND (Status = 'Pending' OR Status IS NULL OR Status = '') " &
                                  "AND ControlNo IS NOT NULL AND ControlNo != ''"
            mysql.ExecuteNonQuery(wopPendingQuery, pUser)

            ' 4. Bulk rollover all active interchangeability records to next cycle
            Dim query = "INSERT INTO interchangeability (CycleName, ControlNo, Department, InstrumentName, SizeandRange, Color, Status, ActionDate, ActionTime, Remarks, ActionBy) " &
                        $"SELECT '{nextCycle.Replace("'", "''")}', ControlNo, Department, InstrumentName, SizeandRange, Color, " &
                        "CASE " &
                        "  WHEN Status = 'WOP' THEN 'WOP' " &
                        "  WHEN Status = 'Pending' OR Status IS NULL OR Status = '' THEN 'WOP' " &
                        "  ELSE 'Pending' " &
                        "END, " &
                        "CURDATE(), CURTIME(), " &
                        "CASE " &
                        "  WHEN Status = 'WOP' THEN Remarks " &
                        "  WHEN Status = 'Pending' OR Status IS NULL OR Status = '' THEN " &
                        "    CASE " &
                        "      WHEN ('" & activeCycle.Replace("'", "''") & "' LIKE '%Yellow%' AND LOWER(Color) = 'yellow') OR ('" & activeCycle.Replace("'", "''") & "' LIKE '%Green%' AND LOWER(Color) = 'green') THEN 'Not Issued' " &
                        "      ELSE 'Not Recieved' " &
                        "    END " &
                        "  ELSE '' " &
                        "END, @user " &
                        "FROM interchangeability " &
                        $"WHERE CycleName = '{activeCycle.Replace("'", "''")}' AND Status NOT IN ('Write off', 'Temp issuance') " &
                        "AND ControlNo IS NOT NULL AND ControlNo != '' " &
                        "ON DUPLICATE KEY UPDATE Status = VALUES(Status), Remarks = VALUES(Remarks), ActionBy = VALUES(ActionBy)"

            If mysql.ExecuteNonQuery(query, pUser) Then
                Try
                    Dim deptListQuery = "INSERT INTO department_list (Department, InstrumentName, SizeandRange, `Control No`, Color, Status, Remarks, ImportBatch, CycleName) " &
                                       $"SELECT d.Department, d.InstrumentName, d.SizeandRange, d.`Control No`, d.Color, " &
                                       "'Pending', d.Remarks, 'Cycle Rollover', " &
                                       $"'{nextCycle.Replace("'", "''")}' " &
                                       "FROM department_list d " &
                                       $"WHERE d.CycleName = '{activeCycle.Replace("'", "''")}' " &
                                       "AND d.`Control No` NOT IN (" &
                                       $"  SELECT ControlNo FROM interchangeability WHERE CycleName = '{activeCycle.Replace("'", "''")}' AND Status = 'Write off'" &
                                       ") " &
                                       "AND d.`Control No` IS NOT NULL AND d.`Control No` != '' " &
                                       "AND d.`Control No` NOT IN (" &
                                       $"  SELECT `Control No` FROM department_list WHERE CycleName = '{nextCycle.Replace("'", "''")}'" &
                                       ")"
                    mysql.ExecuteNonQuery(deptListQuery)
                Catch exDept As Exception
                    Console.WriteLine("Department List Rollover Error: " & exDept.Message)
                End Try

                mysql.SetConfigValue("ActiveCycle", nextCycle)
                mysql.CleanupStaleRFIDs(nextCycle)
                Return True
            End If
            Return False
        Catch ex As Exception
            Console.WriteLine("Rollover Error: " & ex.Message)
            Return False
        End Try
    End Function

    Public Shared Sub CheckAndRunAutomatedRollover(mysql As MySQLClass, currentUser As String)
        Try
            Dim activeCycle = mysql.GetConfigValue("ActiveCycle")
            
            If String.IsNullOrEmpty(activeCycle) Then
                Dim todayNaturalCycle = GetNaturalCycleNameForDate(DateTime.Today, mysql)
                mysql.SetConfigValue("ActiveCycle", todayNaturalCycle)
                Return
            End If

            ' Determine the date range of the currently active cycle
            Dim dateRange = GetCycleDateRange(activeCycle, mysql)
            Dim cycleEndDate = dateRange.Item2.Date

            ' Automated rollover should ONLY trigger if today's date has strictly
            ' passed the current active cycle's end date (i.e. cycle has officially expired).
            ' It will never roll backward into a past cycle or undo manual admin rollovers.
            If DateTime.Today > cycleEndDate Then
                Dim nextCycle = GetNextCycleName(activeCycle, mysql)
                If Not String.IsNullOrEmpty(nextCycle) AndAlso nextCycle <> "Next Cycle" Then
                    PerformRollover(activeCycle, nextCycle, mysql, If(currentUser, "System"))
                End If
            End If
        Catch ex As Exception
            Console.WriteLine("Auto Rollover Error: " & ex.Message)
        End Try
    End Sub

    Public Shared Sub CheckForUpcomingRolloverWarning(mysql As MySQLClass)
        Try
            Dim activeCycle = mysql.GetConfigValue("ActiveCycle")
            If String.IsNullOrEmpty(activeCycle) Then Return

            Dim dateRange = GetCycleDateRange(activeCycle, mysql)
            Dim cycleEndDate = dateRange.Item2.Date

            ' If today is the last day of the active cycle (tomorrow is past cycleEndDate)
            If DateTime.Today.AddDays(1) > cycleEndDate AndAlso DateTime.Today <= cycleEndDate Then
                Dim nextCycle = GetNextCycleName(activeCycle, mysql)
                MessageBox.Show($"Notice: The automated cycle change to {nextCycle} will occur tomorrow. Please ensure all records are updated today.", "Upcoming Cycle Change", MessageBoxButton.OK, MessageBoxImage.Information)
            End If
        Catch ex As Exception
            Console.WriteLine("Warning Check Error: " & ex.Message)
        End Try
    End Sub

End Class
