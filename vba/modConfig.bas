Attribute VB_Name = "modConfig"
'===============================================================================
' Module : modConfig
' Purpose: Single place for sheet names, column positions and settings read
'          from the Config sheet (named ranges). Every other module goes
'          through here, so a layout change is a one-line edit.
' Python : excel_report.consolidate.ReportConfig / read_config
'===============================================================================
Option Explicit

' --- Sheet names ---------------------------------------------------------------
Public Const SHEET_CONFIG As String = "Config"
Public Const SHEET_CONSOLIDATED As String = "Consolidated"
Public Const SHEET_ISSUES As String = "Issues"
Public Const SHEET_SUMMARY As String = "Summary"

' Monthly sheets are recognised by name, e.g. "2026-01".
Public Const MONTH_SHEET_PATTERN As String = "####-##"

' --- Layout of a monthly sheet (row 1 = headers) -------------------------------
Public Const HEADER_ROW As Long = 1
Public Const FIRST_DATA_ROW As Long = 2
Public Const COL_DATE As Long = 1
Public Const COL_INVOICE As Long = 2
Public Const COL_REGION As Long = 3
Public Const COL_REP As Long = 4
Public Const COL_PRODUCT As Long = 5
Public Const COL_CATEGORY As Long = 6
Public Const COL_QTY As Long = 7
Public Const COL_PRICE As Long = 8
Public Const COL_DISCOUNT As Long = 9
Public Const COL_NET As Long = 10
Public Const RAW_COLUMN_COUNT As Long = 10

' --- Validation severities -----------------------------------------------------
Public Const SEV_ERROR As String = "ERROR"
Public Const SEV_WARNING As String = "WARNING"

'-------------------------------------------------------------------------------
' Settings (named ranges on the Config sheet)
'-------------------------------------------------------------------------------

' Maximum discount allowed by the commercial policy (e.g. 0.3 = 30%).
Public Function MaxDiscount() As Double
    MaxDiscount = CDbl(NamedValue("cfgMaxDiscount"))
End Function

' "a@example.com; b@example.com"
Public Function Recipients() As String
    Recipients = Trim$(CStr(NamedValue("cfgRecipients")))
End Function

Public Function ReportTitle() As String
    ReportTitle = Trim$(CStr(NamedValue("cfgReportTitle")))
    If Len(ReportTitle) = 0 Then ReportTitle = "Monthly Sales Report"
End Function

' Folder for the PDF. Blank means "same folder as this workbook".
Public Function OutputFolder() As String
    Dim folder As String
    folder = Trim$(CStr(NamedValue("cfgOutputFolder")))
    If Len(folder) = 0 Then folder = ThisWorkbook.Path
    If Right$(folder, 1) <> Application.PathSeparator Then
        folder = folder & Application.PathSeparator
    End If
    OutputFolder = folder
End Function

' Valid regions as a case-sensitive dictionary (key = region name) for O(1) lookups.
' Late bound (CreateObject) so no reference to "Microsoft Scripting Runtime" is needed.
Public Function ValidRegions() As Object
    Dim dict As Object
    Dim cell As Range
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbBinaryCompare
    For Each cell In ThisWorkbook.Names("ValidRegions").RefersToRange.Cells
        If Len(Trim$(CStr(cell.Value))) > 0 Then
            If Not dict.Exists(Trim$(CStr(cell.Value))) Then dict.Add Trim$(CStr(cell.Value)), True
        End If
    Next cell
    Set ValidRegions = dict
End Function

' Region names in the order they appear on the Config sheet (used by the summary).
Public Function RegionOrder() As Collection
    Dim result As New Collection
    Dim key As Variant
    For Each key In ValidRegions().Keys
        result.Add CStr(key)
    Next key
    Set RegionOrder = result
End Function

'-------------------------------------------------------------------------------
' Helpers
'-------------------------------------------------------------------------------

Public Function IsMonthSheet(ByVal ws As Worksheet) As Boolean
    IsMonthSheet = (ws.Name Like MONTH_SHEET_PATTERN)
End Function

' Returns the sheet, creating it at the end of the workbook if needed.
' An existing sheet is CLEARED, not deleted, so formulas on other sheets that
' point at it (e.g. the Dashboard table) do not turn into #REF!.
Public Function GetCleanSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    Else
        ws.Cells.Clear
    End If
    Set GetCleanSheet = ws
End Function

' Last used row in a column (works with blanks in the middle of the data).
Public Function LastRow(ByVal ws As Worksheet, ByVal col As Long) As Long
    LastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' Shared header style used by every generated sheet.
Public Sub StyleHeader(ByVal headerRange As Range)
    With headerRange
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
    End With
End Sub

Private Function NamedValue(ByVal rangeName As String) As Variant
    On Error GoTo MissingName
    NamedValue = ThisWorkbook.Names(rangeName).RefersToRange.Cells(1, 1).Value
    Exit Function
MissingName:
    Err.Raise vbObjectError + 513, "modConfig", _
        "Named range '" & rangeName & "' was not found. Check the Config sheet."
End Function
