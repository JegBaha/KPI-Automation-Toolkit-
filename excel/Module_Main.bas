Attribute VB_Name = "Module_Main"
'===============================================================================
' KPI AUTOMATION TOOLKIT - MAIN MODULE
' Version: 1.0.0
' Description: Orchestrates Python pipeline and Excel refresh operations
'===============================================================================
Option Explicit

' Configuration constants
Private Const PYTHON_EXE As String = "python"
Private Const PIPELINE_SCRIPT As String = "src\pipeline.py"
Private Const LOG_SHEET As String = "Logs"
Private Const CONFIG_SHEET As String = "Config"
Private Const HOME_SHEET As String = "Home"

'-------------------------------------------------------------------------------
' PUBLIC PROCEDURES - Button Click Handlers
'-------------------------------------------------------------------------------

Public Sub btn_ImportUpdateData_Click()
    '===========================================================================
    ' Main entry point for Import/Update Data button
    '===========================================================================
    On Error GoTo ErrorHandler

    Dim selectedLine As String
    Dim startDate As String
    Dim endDate As String

    ' Get user selections from Home sheet
    With ThisWorkbook.Sheets(HOME_SHEET)
        selectedLine = GetCellValue(.Range("SelectedLine"))
        startDate = GetCellValue(.Range("StartDate"))
        endDate = GetCellValue(.Range("EndDate"))
    End With

    ' Validate inputs
    If Not ValidateInputs(selectedLine, startDate, endDate) Then
        Exit Sub
    End If

    ' Show progress
    Application.StatusBar = "Running KPI Pipeline..."
    Application.ScreenUpdating = False

    ' Log start
    LogEntry "INFO", "Starting data import", "User initiated pipeline run"

    ' Run Python pipeline
    Dim success As Boolean
    success = RunPythonPipeline(selectedLine, startDate, endDate)

    If success Then
        ' Refresh Power Query connections
        RefreshDataConnections

        ' Update dashboard
        UpdateDashboard

        ' Log success
        LogEntry "INFO", "Pipeline completed", "Data refreshed successfully"
        MsgBox "Data import and KPI calculation completed successfully!", _
               vbInformation, "KPI Automation"
    Else
        LogEntry "ERROR", "Pipeline failed", "Check logs for details"
        MsgBox "Pipeline execution failed. Please check the logs.", _
               vbExclamation, "KPI Automation"
    End If

Cleanup:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    LogEntry "ERROR", "VBA Error", Err.Description
    MsgBox "An error occurred: " & Err.Description, vbCritical, "Error"
    Resume Cleanup
End Sub

Public Sub btn_RecalculateKPIs_Click()
    '===========================================================================
    ' Recalculate KPIs without reimporting data
    '===========================================================================
    On Error GoTo ErrorHandler

    Application.StatusBar = "Recalculating KPIs..."
    Application.ScreenUpdating = False

    LogEntry "INFO", "Recalculating KPIs", "User initiated recalculation"

    ' Refresh calculations on Dashboard
    ThisWorkbook.Sheets("Dashboard").Calculate

    ' Update summary metrics
    UpdateKPISummary

    LogEntry "INFO", "Recalculation complete", "Dashboard updated"
    MsgBox "KPIs recalculated successfully!", vbInformation, "KPI Automation"

Cleanup:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    LogEntry "ERROR", "Recalculation Error", Err.Description
    MsgBox "Error during recalculation: " & Err.Description, vbCritical, "Error"
    Resume Cleanup
End Sub

Public Sub btn_GenerateReport_Click()
    '===========================================================================
    ' Generate weekly report
    '===========================================================================
    On Error GoTo ErrorHandler

    Dim reportPath As String
    Dim weekNum As Integer

    weekNum = Application.WorksheetFunction.WeekNum(Date)
    reportPath = ThisWorkbook.Path & "\reports\Weekly_Report_W" & weekNum & "_" & _
                 Format(Date, "YYYYMMDD") & ".xlsx"

    ' Create reports folder if needed
    CreateFolderIfNotExists ThisWorkbook.Path & "\reports"

    LogEntry "INFO", "Generating report", "Week " & weekNum

    ' Copy Dashboard to new workbook
    Dim newWb As Workbook
    ThisWorkbook.Sheets("Dashboard").Copy
    Set newWb = ActiveWorkbook

    ' Save report
    Application.DisplayAlerts = False
    newWb.SaveAs reportPath, xlOpenXMLWorkbook
    newWb.Close False
    Application.DisplayAlerts = True

    LogEntry "INFO", "Report generated", reportPath
    MsgBox "Weekly report saved to:" & vbCrLf & reportPath, vbInformation, "Report Generated"

    Exit Sub

ErrorHandler:
    LogEntry "ERROR", "Report Error", Err.Description
    MsgBox "Error generating report: " & Err.Description, vbCritical, "Error"
End Sub

Public Sub btn_OpenLogs_Click()
    '===========================================================================
    ' Navigate to Logs sheet
    '===========================================================================
    ThisWorkbook.Sheets(LOG_SHEET).Activate
    ActiveSheet.Range("A1").Select
End Sub

'-------------------------------------------------------------------------------
' PRIVATE HELPER FUNCTIONS
'-------------------------------------------------------------------------------

Private Function RunPythonPipeline(line As String, startDate As String, _
                                   endDate As String) As Boolean
    '===========================================================================
    ' Execute Python pipeline with parameters
    '===========================================================================
    On Error GoTo ErrorHandler

    Dim baseDir As String
    Dim cmd As String
    Dim result As Long

    baseDir = ThisWorkbook.Path

    ' Build command
    cmd = PYTHON_EXE & " """ & baseDir & "\" & PIPELINE_SCRIPT & """"
    cmd = cmd & " --base-dir """ & baseDir & """"

    If line <> "" And line <> "ALL" Then
        cmd = cmd & " --line " & line
    End If

    If startDate <> "" Then
        cmd = cmd & " --start " & Format(CDate(startDate), "YYYY-MM-DD")
    End If

    If endDate <> "" Then
        cmd = cmd & " --end " & Format(CDate(endDate), "YYYY-MM-DD")
    End If

    LogEntry "DEBUG", "Executing command", cmd

    ' Run command and wait
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    result = wsh.Run("cmd /c " & cmd, 0, True)

    RunPythonPipeline = (result = 0)

    Exit Function

ErrorHandler:
    LogEntry "ERROR", "Pipeline execution error", Err.Description
    RunPythonPipeline = False
End Function

Private Sub RefreshDataConnections()
    '===========================================================================
    ' Refresh all Power Query connections
    '===========================================================================
    On Error Resume Next

    Dim conn As WorkbookConnection

    For Each conn In ThisWorkbook.Connections
        conn.Refresh
    Next conn

    ' Also refresh query tables
    Dim ws As Worksheet
    Dim qt As QueryTable

    For Each ws In ThisWorkbook.Worksheets
        For Each qt In ws.QueryTables
            qt.Refresh BackgroundQuery:=False
        Next qt
    Next ws

    On Error GoTo 0
End Sub

Private Sub UpdateDashboard()
    '===========================================================================
    ' Update dashboard with latest data
    '===========================================================================
    On Error Resume Next

    ' Calculate all sheets
    Application.Calculate

    ' Update KPI cards
    UpdateKPISummary

    On Error GoTo 0
End Sub

Private Sub UpdateKPISummary()
    '===========================================================================
    ' Update KPI summary cards from output data
    '===========================================================================
    On Error GoTo ErrorHandler

    Dim kpiPath As String
    Dim jsonText As String
    Dim fso As Object
    Dim ts As Object

    kpiPath = ThisWorkbook.Path & "\data\output\output_kpis.json"

    ' Check if file exists
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(kpiPath) Then
        LogEntry "WARNING", "KPI file not found", kpiPath
        Exit Sub
    End If

    ' Read JSON file
    Set ts = fso.OpenTextFile(kpiPath, 1)
    jsonText = ts.ReadAll
    ts.Close

    ' Parse and update Dashboard (simplified - extract key values)
    Dim dashSheet As Worksheet
    Set dashSheet = ThisWorkbook.Sheets("Dashboard")

    ' Update OEE card
    dashSheet.Range("OEE_Value").Value = ExtractJSONValue(jsonText, "oee_pct")
    dashSheet.Range("Availability_Value").Value = ExtractJSONValue(jsonText, "availability_pct")
    dashSheet.Range("Performance_Value").Value = ExtractJSONValue(jsonText, "performance_pct")
    dashSheet.Range("Quality_Value").Value = ExtractJSONValue(jsonText, "quality_pct")

    ' Update MTTR/MTBF
    dashSheet.Range("MTTR_Value").Value = ExtractJSONValue(jsonText, "mttr_min")
    dashSheet.Range("MTBF_Value").Value = ExtractJSONValue(jsonText, "mtbf_min")

    ' Update Supplier KPI
    dashSheet.Range("SupplierOnTime_Value").Value = ExtractJSONValue(jsonText, "overall_on_time_pct")

    Exit Sub

ErrorHandler:
    LogEntry "WARNING", "Dashboard update error", Err.Description
End Sub

Private Function ExtractJSONValue(jsonText As String, key As String) As Double
    '===========================================================================
    ' Simple JSON value extraction (for numeric values)
    '===========================================================================
    Dim startPos As Long
    Dim endPos As Long
    Dim valueStr As String

    startPos = InStr(1, jsonText, """" & key & """:") + Len(key) + 3
    If startPos > Len(key) + 3 Then
        endPos = InStr(startPos, jsonText, ",")
        If endPos = 0 Then endPos = InStr(startPos, jsonText, "}")
        valueStr = Trim(Mid(jsonText, startPos, endPos - startPos))
        If IsNumeric(valueStr) Then
            ExtractJSONValue = CDbl(valueStr)
        Else
            ExtractJSONValue = 0
        End If
    Else
        ExtractJSONValue = 0
    End If
End Function

Private Function ValidateInputs(line As String, startDate As String, _
                                 endDate As String) As Boolean
    '===========================================================================
    ' Validate user inputs
    '===========================================================================
    ValidateInputs = True

    ' Date validation
    If startDate <> "" And endDate <> "" Then
        If CDate(startDate) > CDate(endDate) Then
            MsgBox "Start date cannot be after end date.", vbExclamation, "Validation Error"
            ValidateInputs = False
            Exit Function
        End If
    End If
End Function

Private Function GetCellValue(rng As Range) As String
    '===========================================================================
    ' Safely get cell value as string
    '===========================================================================
    On Error Resume Next
    If rng Is Nothing Then
        GetCellValue = ""
    Else
        GetCellValue = Trim(CStr(rng.Value))
    End If
    On Error GoTo 0
End Function

Private Sub CreateFolderIfNotExists(folderPath As String)
    '===========================================================================
    ' Create folder if it doesn't exist
    '===========================================================================
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath
    End If
End Sub

'-------------------------------------------------------------------------------
' LOGGING FUNCTIONS
'-------------------------------------------------------------------------------

Public Sub LogEntry(logLevel As String, category As String, message As String)
    '===========================================================================
    ' Add entry to log sheet
    '===========================================================================
    On Error Resume Next

    Dim logSheet As Worksheet
    Dim nextRow As Long

    Set logSheet = ThisWorkbook.Sheets(LOG_SHEET)
    nextRow = logSheet.Cells(logSheet.Rows.Count, 1).End(xlUp).Row + 1

    With logSheet
        .Cells(nextRow, 1).Value = Now
        .Cells(nextRow, 2).Value = logLevel
        .Cells(nextRow, 3).Value = category
        .Cells(nextRow, 4).Value = message
        .Cells(nextRow, 5).Value = Environ("USERNAME")
    End With

    On Error GoTo 0
End Sub

Public Sub ClearLogs()
    '===========================================================================
    ' Clear all log entries (keep header)
    '===========================================================================
    Dim logSheet As Worksheet
    Set logSheet = ThisWorkbook.Sheets(LOG_SHEET)

    If logSheet.Cells(2, 1).Value <> "" Then
        logSheet.Range(logSheet.Cells(2, 1), _
            logSheet.Cells(logSheet.Rows.Count, 5).End(xlUp)).ClearContents
    End If

    MsgBox "Logs cleared.", vbInformation, "Logs"
End Sub
