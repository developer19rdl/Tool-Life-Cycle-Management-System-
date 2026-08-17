Imports System.Data
Imports System.IO
Imports System.IO.Compression
Imports System.Text
Imports System.Text.Json
Imports MySql.Data.MySqlClient

''' <summary>Metadata written into every .hbak archive.</summary>
Public Class BackupManifest
    Public Property Version As String = "1.0"
    Public Property AppVersion As String = "1.3.9"
    Public Property Timestamp As String = ""
    Public Property DatabaseName As String = ""
    Public Property TableCount As Integer = 0
    Public Property FileCount As Integer = 0
End Class

''' <summary>
''' Event arguments for detailed backup/restore progress reporting,
''' including percentage and estimated time remaining (ETA).
''' </summary>
Public Class BackupProgressEventArgs
    Inherits EventArgs
    Public Property Percentage As Double
    Public Property Message As String
    Public Property EstimatedTimeRemaining As TimeSpan?
End Class

''' <summary>
''' Zero-dependency backup/restore engine with live percentage and ETA tracking.
''' Optimized for high performance and smooth non-blocking UI updates.
''' </summary>
Public Class BackupManager

    Public Shared Event ProgressChanged(message As String)
    Public Shared Event DetailedProgressChanged(sender As Object, e As BackupProgressEventArgs)

    Private Shared _startTime As DateTime

    Private Shared Sub Report(message As String, Optional percentage As Double = -1, Optional logToConsole As Boolean = True)
        Dim eta As TimeSpan? = Nothing
        If percentage >= 0 Then
            Dim elapsed = DateTime.Now - _startTime
            If percentage > 0 AndAlso percentage < 100 Then
                Dim totalEstimatedTicks = CType(elapsed.Ticks / (percentage / 100.0), Long)
                Dim remainingTicks = totalEstimatedTicks - elapsed.Ticks
                eta = If(remainingTicks > 0, TimeSpan.FromTicks(remainingTicks), TimeSpan.Zero)
            ElseIf percentage >= 100 Then
                eta = TimeSpan.Zero
            End If
        End If

        If logToConsole Then
            RaiseEvent ProgressChanged(message)
        End If
        RaiseEvent DetailedProgressChanged(Nothing, New BackupProgressEventArgs With {
            .Percentage = percentage,
            .Message = message,
            .EstimatedTimeRemaining = eta
        })
    End Sub

    ' ── BACKUP ───────────────────────────────────────────────────────────────

    Public Shared Async Function CreateBackupAsync(outputPath As String) As Task(Of Boolean)
        _startTime = DateTime.Now
        Dim tempDir = Path.Combine(Path.GetTempPath(), "TLCMS_Backup_" & DateTime.Now.ToString("yyyyMMddHHmmss"))
        Try
            Directory.CreateDirectory(tempDir)
            Report("📁 Preparing temporary workspace...", 5)

            Report("🗄️  Exporting database tables...", 10)
            Dim tableCount As Integer = 0
            Dim sql As String = ""
            Dim dumpOk As Boolean = False
            Await Task.Run(Sub()
                               Try
                                   sql = DumpDatabaseToSql(tableCount)
                                   dumpOk = Not String.IsNullOrEmpty(sql)
                               Catch ex As Exception
                                   Report("❌ DB export error: " & ex.Message, 10)
                               End Try
                           End Sub)

            If Not dumpOk Then
                Report("❌ Database export failed. Backup aborted.", 100)
                Return False
            End If
            File.WriteAllText(Path.Combine(tempDir, "database_dump.sql"), sql, Encoding.UTF8)
            Report($"✅ {tableCount} tables exported.", 65)

            Dim fileCount As Integer = 0
            Dim storageRoot = ProjectSettings.GetFileStorageRoot()
            If Directory.Exists(storageRoot) Then
                Report("📄 Copying uploaded files...", 67)
                Dim filesDestDir = Path.Combine(tempDir, "files")
                Directory.CreateDirectory(filesDestDir)
                Await Task.Run(Sub() fileCount = CopyDirRecursiveWithProgress(storageRoot, filesDestDir, 67, 85))
                Report($"✅ {fileCount} file(s) copied.", 85)
            Else
                Report("ℹ️  No file storage folder found — skipping files.", 85)
            End If

            Dim manifest As New BackupManifest With {
                .Timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                .DatabaseName = ProjectSettings.Current.Database,
                .TableCount = tableCount,
                .FileCount = fileCount
            }
            File.WriteAllText(Path.Combine(tempDir, "backup_manifest.json"),
                JsonSerializer.Serialize(manifest, New JsonSerializerOptions With {.WriteIndented = True}))

            Report("🗜️  Compressing archive...", 88)
            If File.Exists(outputPath) Then File.Delete(outputPath)
            Await Task.Run(Sub() ZipFile.CreateFromDirectory(tempDir, outputPath))

            ProjectSettings.Current.LastBackupTimestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
            ProjectSettings.Save()

            Dim sizeMB = (New FileInfo(outputPath).Length / 1048576.0).ToString("F2")
            Report($"🎉 Backup complete!  Size: {sizeMB} MB", 100)
            Report($"📍 File: {outputPath}", 100)
            Return True

        Catch ex As Exception
            Report($"❌ Backup error: {ex.Message}", 100)
            Return False
        Finally
            Try
                If Directory.Exists(tempDir) Then Directory.Delete(tempDir, True)
            Catch
            End Try
        End Try
    End Function

    Private Shared Function DumpDatabaseToSql(ByRef tableCount As Integer) As String
        Dim sb As New StringBuilder()
        tableCount = 0
        Try
            Dim mysql As New MySQLClass()
            If mysql.MySQLDBConnect() <> 1 Then Return ""

            sb.AppendLine("-- ================================================")
            sb.AppendLine("-- TLCMS Database Backup")
            sb.AppendLine($"-- Generated : {DateTime.Now:yyyy-MM-dd HH:mm:ss}")
            sb.AppendLine($"-- Database  : {ProjectSettings.Current.Database}")
            sb.AppendLine("-- ================================================")
            sb.AppendLine()
            sb.AppendLine("SET FOREIGN_KEY_CHECKS=0;")
            sb.AppendLine("SET SQL_MODE='NO_AUTO_VALUE_ON_ZERO';")
            sb.AppendLine("SET NAMES utf8mb4;")
            sb.AppendLine()

            Dim tables = mysql.GetAllTableNames()
            tableCount = tables.Count

            For i As Integer = 0 To tables.Count - 1
                Dim tblName = tables(i)
                Dim pct = 10.0 + ((i + 1) / CDbl(tables.Count)) * 55.0
                Report($"🗄️ Exporting database table ({i + 1}/{tables.Count}): {tblName}", pct, logToConsole:=False)

                sb.AppendLine($"-- ── Table: `{tblName}` ──")
                sb.AppendLine($"DROP TABLE IF EXISTS `{tblName}`;")

                Dim createDt = mysql.ReadDatatable($"SHOW CREATE TABLE `{tblName}`")
                If createDt.Rows.Count > 0 Then
                    sb.AppendLine(createDt.Rows(0)(1).ToString() & ";")
                End If
                sb.AppendLine()

                Dim dataDt = mysql.ReadDatatable($"SELECT * FROM `{tblName}`")
                If dataDt.Rows.Count > 0 Then
                    Dim cols As New List(Of String)
                    For Each col As DataColumn In dataDt.Columns
                        cols.Add($"`{col.ColumnName}`")
                    Next
                    Dim colList = String.Join(", ", cols)

                    For Each row As DataRow In dataDt.Rows
                        Dim vals As New List(Of String)
                        For Each col As DataColumn In dataDt.Columns
                            vals.Add(FormatSqlValue(row(col)))
                        Next
                        sb.AppendLine($"INSERT INTO `{tblName}` ({colList}) VALUES ({String.Join(", ", vals)});")
                    Next
                End If
                sb.AppendLine()
            Next

            sb.AppendLine("SET FOREIGN_KEY_CHECKS=1;")
            Return sb.ToString()
        Catch ex As Exception
            Console.WriteLine("DumpDatabaseToSql Error: " & ex.Message)
            Return ""
        End Try
    End Function

    Private Shared Function FormatSqlValue(val As Object) As String
        If IsDBNull(val) OrElse val Is Nothing Then Return "NULL"
        If TypeOf val Is Boolean Then Return If(CBool(val), "1", "0")
        If TypeOf val Is Byte OrElse TypeOf val Is Short OrElse TypeOf val Is Integer OrElse
           TypeOf val Is Long OrElse TypeOf val Is Single OrElse TypeOf val Is Double OrElse
           TypeOf val Is Decimal Then Return val.ToString()
        If TypeOf val Is DateTime Then
            Dim dt = CDate(val)
            If dt = DateTime.MinValue Then Return "NULL"
            Return $"'{dt:yyyy-MM-dd HH:mm:ss}'"
        End If
        Dim s = val.ToString()
        s = s.Replace("\", "\\")
        s = s.Replace("'", "\'")
        s = s.Replace(vbCrLf, "\n")
        s = s.Replace(vbCr, "\n")
        s = s.Replace(vbLf, "\n")
        Return $"'{s}'"
    End Function

    Private Shared Function CopyDirRecursiveWithProgress(src As String, dest As String, startPct As Double, endPct As Double) As Integer
        Dim allFiles As String() = Array.Empty(Of String)()
        Try
            allFiles = Directory.GetFiles(src, "*.*", SearchOption.AllDirectories)
        Catch
        End Try

        Dim totalFiles = Math.Max(1, allFiles.Length)
        Dim count As Integer = 0
        Dim lastReportTime As DateTime = DateTime.MinValue

        Return CopySubDir(src, dest, count, totalFiles, startPct, endPct, lastReportTime)
    End Function

    Private Shared Function CopySubDir(src As String, dest As String, ByRef count As Integer, totalFiles As Integer, startPct As Double, endPct As Double, ByRef lastReportTime As DateTime) As Integer
        Dim subCount As Integer = 0
        For Each f In Directory.GetFiles(src)
            File.Copy(f, Path.Combine(dest, Path.GetFileName(f)), True)
            count += 1
            subCount += 1
            Dim now = DateTime.Now
            If (now - lastReportTime).TotalMilliseconds >= 100 OrElse count >= totalFiles Then
                lastReportTime = now
                Dim pct = startPct + (count / CDbl(totalFiles)) * (endPct - startPct)
                Report($"📄 Copying file ({count}/{totalFiles}): {Path.GetFileName(f)}", pct, logToConsole:=False)
            End If
        Next
        For Each d In Directory.GetDirectories(src)
            Dim destSub = Path.Combine(dest, Path.GetFileName(d))
            Directory.CreateDirectory(destSub)
            subCount += CopySubDir(d, destSub, count, totalFiles, startPct, endPct, lastReportTime)
        Next
        Return subCount
    End Function

    ' ── RESTORE ──────────────────────────────────────────────────────────────

    Public Shared Async Function RestoreBackupAsync(backupPath As String) As Task(Of Boolean)
        _startTime = DateTime.Now
        Dim tempDir = Path.Combine(Path.GetTempPath(), "TLCMS_Restore_" & DateTime.Now.ToString("yyyyMMddHHmmss"))
        Try
            Report("📦 Reading backup archive...", 5)
            If Not File.Exists(backupPath) Then
                Report("❌ Backup file not found.", 100)
                Return False
            End If

            Report("📦 Extracting backup archive...", 15)
            Await Task.Run(Sub() ZipFile.ExtractToDirectory(backupPath, tempDir, True))

            Dim manifestPath = Path.Combine(tempDir, "backup_manifest.json")
            If Not File.Exists(manifestPath) Then
                Report("❌ Invalid backup — manifest missing. File may be corrupted.", 100)
                Return False
            End If

            Dim manifest = JsonSerializer.Deserialize(Of BackupManifest)(File.ReadAllText(manifestPath))
            Report($"📋 Backup date  : {manifest.Timestamp}", 25)
            Report($"🗄️  Tables       : {manifest.TableCount}", 25)
            Report($"📄 Files        : {manifest.FileCount}", 25)
            Report("")

            Dim sqlPath = Path.Combine(tempDir, "database_dump.sql")
            If File.Exists(sqlPath) Then
                Report("🗄️  Restoring database...", 30)
                Dim sql = File.ReadAllText(sqlPath, Encoding.UTF8)
                Dim dbOk As Boolean = False
                Await Task.Run(Sub()
                                   Try
                                       Dim mysql As New MySQLClass()
                                       dbOk = mysql.ExecuteSqlScript(sql, Sub(pct, msg)
                                                                             Dim overallPct = 30.0 + (pct / 100.0) * 50.0
                                                                             Report(msg, overallPct, logToConsole:=False)
                                                                         End Sub)
                                       If dbOk Then
                                           mysql.SyncMasterStatusesFromWriteoff()
                                       End If
                                   Catch ex As Exception
                                       Report("⚠️  DB error: " & ex.Message, 80)
                                   End Try
                               End Sub)
                Report(If(dbOk, "✅ Database restored.", "⚠️  Database restore had errors."), 80)
            End If

            Dim filesDir = Path.Combine(tempDir, "files")
            If Directory.Exists(filesDir) Then
                Report("📄 Restoring uploaded files...", 82)
                Dim storageRoot = ProjectSettings.GetFileStorageRoot()
                Directory.CreateDirectory(storageRoot)
                Dim fileCount As Integer = 0
                Await Task.Run(Sub() fileCount = CopyDirRecursiveWithProgress(filesDir, storageRoot, 82, 95))
                Report($"✅ {fileCount} file(s) restored.", 95)
            Else
                Report("ℹ️  No files in archive — skipping.", 95)
            End If

            ProjectSettings.Current.LastBackupTimestamp =
                "Restored: " & manifest.Timestamp
            ProjectSettings.Save()

            Report("")
            Report("🎉 Restore complete!", 100)

            If String.IsNullOrWhiteSpace(ProjectSettings.Current.FileStorageBasePath) Then
                Dim documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
                Dim defaultPath = Path.Combine(documents, "Tool Life Cycle Management System Files")
                Report("")
                Report("📁 No custom file storage path is configured.")
                Report($"   Files have been restored to the default location:")
                Report($"   {defaultPath}")
                Report("   To change this, go to Settings → Admin → File Storage Location.")
            Else
                Report($"📁 Files restored to: {ProjectSettings.GetFileStorageRoot()}")
            End If

            Report("🔄 Please restart the application.", 100)
            Return True

        Catch ex As Exception
            Report($"❌ Restore error: {ex.Message}", 100)
            Return False
        Finally
            Try
                If Directory.Exists(tempDir) Then Directory.Delete(tempDir, True)
            Catch
            End Try
        End Try
    End Function

End Class
