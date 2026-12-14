Option Explicit

' ============================================================================
' Module RefreshAndExport
'
' RefreshAndExportReport  - the button macro. Steps:
'   1. builds the PivotTables if they are missing (first run on a fresh file);
'   2. refreshes every PivotCache and every PivotTable in the workbook;
'   3. recalculates all formulas (Application.CalculateFull);
'   4. writes today's date into the named cell ReportDate on Weekly_Report;
'   5. saves Weekly_Report as PDF to <workbook folder>/exports/
'      with the date in the file name: Weekly_Report_YYYY-MM-DD.pdf;
'   6. writes a one-line status to README (named cell MacroStatus).
'
' RefreshAndExportQuiet   - the same without message boxes (used by the build
'                           script that drives Excel through AppleScript).
'
' Works in Excel for Mac (365 / 2019+) and Excel for Windows.
' ============================================================================

Private Const REPORT_SHEET As String = "Weekly_Report"
Private Const EXPORT_FOLDER As String = "exports"
Private Const SALES_TABLE As String = "tblSales"

Public Sub RefreshAndExportReport()
    Dim msg As String
    msg = RunAll()
    If Left$(msg, 2) = "OK" Then
        MsgBox msg, vbInformation, "RefreshAndExport"
    Else
        MsgBox msg, vbExclamation, "RefreshAndExport"
    End If
End Sub

Public Sub RefreshAndExportQuiet()
    RunAll
End Sub

Private Function RunAll() As String
    Dim pdfPath As String, nPivots As Long, msg As String
    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    EnsurePivotTables
    nPivots = RefreshAllPivots()
    Application.CalculateFull

    ThisWorkbook.Names("ReportDate").RefersToRange.Value = Date

    pdfPath = ExportReportPdf(Date)

    msg = "OK " & Format$(Now, "yyyy-mm-dd hh:nn") & ": " & nPivots & _
          " PivotTables refreshed, PDF saved to " & Mid$(pdfPath, Len(ThisWorkbook.Path) + 2)
    GoTo Done
Fail:
    msg = "ERROR " & Format$(Now, "yyyy-mm-dd hh:nn") & ": " & Err.Description
Done:
    On Error Resume Next
    ThisWorkbook.Names("MacroStatus").RefersToRange.Value = msg
    Application.ScreenUpdating = True
    RunAll = msg
End Function

' ---------------------------------------------------------------------------
' Pivot tables
' ---------------------------------------------------------------------------
Private Sub EnsurePivotTables()
    EnsurePivot "Weekly_Report", "pvtWeekCountry", "V8", False
    EnsurePivot "Monthly_Report", "pvtMonthCountry", "V5", True
End Sub

Private Sub EnsurePivot(ByVal sheetName As String, ByVal pivotName As String, _
                        ByVal topLeft As String, ByVal byMonth As Boolean)
    Dim ws As Worksheet, pt As PivotTable, pc As PivotCache

    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error Resume Next
    Set pt = ws.PivotTables(pivotName)
    On Error GoTo 0
    If Not pt Is Nothing Then Exit Sub

    Set pc = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=SALES_TABLE)
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range(topLeft), TableName:=pivotName)

    With pt
        .RowAxisLayout xlTabularRow
        .ColumnGrand = True
        .RowGrand = True
        With .PivotFields("week")
            .Orientation = xlRowField
            .Position = 1
        End With
        With .PivotFields("country")
            .Orientation = xlColumnField
            .Position = 1
        End With
        .AddDataField .PivotFields("revenue_eur"), "Revenue, EUR ", xlSum
        .DataBodyRange.NumberFormat = "#,##0"
    End With

    If byMonth Then
        ' group the weekly dates into months (Periods: s, min, h, d, months, quarters, years)
        pt.PivotFields("week").DataRange.Cells(1).Group Start:=True, End:=True, _
            Periods:=Array(False, False, False, False, True, False, False)
        pt.PivotFields("week").Caption = "Month"
    Else
        pt.PivotFields("week").DataRange.NumberFormat = "dd.mm.yyyy"
        pt.PivotFields("week").Caption = "Week starting"
    End If
    pt.PivotFields("country").Caption = "Country"
End Sub

Private Function RefreshAllPivots() As Long
    Dim pc As PivotCache, ws As Worksheet, pt As PivotTable, n As Long

    For Each pc In ThisWorkbook.PivotCaches
        pc.Refresh
    Next pc
    For Each ws In ThisWorkbook.Worksheets
        For Each pt In ws.PivotTables
            pt.RefreshTable
            n = n + 1
        Next pt
    Next ws
    RefreshAllPivots = n
End Function

' ---------------------------------------------------------------------------
' PDF export
' ---------------------------------------------------------------------------
Private Function ExportReportPdf(ByVal reportDay As Date) As String
    Dim sep As String, folder As String, pdfPath As String

    sep = Application.PathSeparator
    folder = ThisWorkbook.Path & sep & EXPORT_FOLDER
    pdfPath = folder & sep & "Weekly_Report_" & Format$(reportDay, "yyyy-mm-dd") & ".pdf"

#If Mac Then
    ' Excel for Mac runs in a sandbox: it asks once for access to the folder.
    If Not GrantAccessToMultipleFiles(Array(ThisWorkbook.Path, folder, pdfPath)) Then
        Err.Raise vbObjectError + 513, , "Excel was not given access to " & folder
    End If
#End If

    ' VBA file functions (MkDir, Kill, GetAttr) can fail on Mac when the path has
    ' non-ASCII characters, while ExportAsFixedFormat handles such paths. So the
    ' folder is created here only when possible; the build script also creates it.
    On Error Resume Next
    If Not FolderExists(folder) Then MkDir folder
    Kill pdfPath                     ' overwrite today's file if it exists
    On Error GoTo 0

    ThisWorkbook.Worksheets(REPORT_SHEET).ExportAsFixedFormat _
        Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
        IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False

    ExportReportPdf = pdfPath
End Function

Private Function FolderExists(ByVal folder As String) As Boolean
    On Error Resume Next
    FolderExists = (GetAttr(folder) And vbDirectory) = vbDirectory
    On Error GoTo 0
End Function
