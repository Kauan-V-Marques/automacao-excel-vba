Attribute VB_Name = "modMain"
'===============================================================================
' Module : modMain
' Purpose: Entry point. Assign RunMonthlyReport to a button or run it with
'          Alt+F8. Steps:
'            1. consolidate + validate the monthly sheets   (modConsolidate)
'            2. write Consolidated and Issues               (modConsolidate/modValidate)
'            3. build the Region x Month summary            (modSummary)
'            4. export the summary to PDF                   (modExport)
'            5. prepare the e-mail (stub)                   (modEmail)
'
' Application settings are always restored, even when a step fails.
'===============================================================================
Option Explicit

Public Sub RunMonthlyReport()
    Dim records As New Collection
    Dim issues As New Collection
    Dim rowsRead As Long, errorCount As Long, warningCount As Long
    Dim pdfPath As String, emailStatus As String
    Dim started As Double
    Dim item As Variant
    Dim prevCalc As XlCalculation

    started = Timer
    prevCalc = Application.Calculation
    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Consolidating monthly sheets..."

    rowsRead = ConsolidateMonthlySheets(records, issues)
    WriteConsolidated records
    WriteIssues issues

    For Each item In issues
        If item(4) = SEV_ERROR Then errorCount = errorCount + 1 Else warningCount = warningCount + 1
    Next item

    Application.StatusBar = "Building summary..."
    BuildSummary records
    Application.Calculation = xlCalculationAutomatic   ' refresh the Dashboard formulas

    Application.StatusBar = "Exporting PDF..."
    pdfPath = ExportSummaryPdf()
    emailStatus = SendReportByEmail(pdfPath, records.Count, errorCount, warningCount)

    RestoreApplication prevCalc
    ThisWorkbook.Worksheets(SHEET_SUMMARY).Activate
    MsgBox "Report finished in " & Format$(Timer - started, "0.0") & " s" & vbCrLf & vbCrLf & _
        "Rows read: " & rowsRead & vbCrLf & _
        "Consolidated: " & records.Count & vbCrLf & _
        "Errors (excluded): " & errorCount & vbCrLf & _
        "Warnings (kept): " & warningCount & vbCrLf & vbCrLf & _
        "PDF: " & pdfPath & vbCrLf & emailStatus, _
        IIf(errorCount > 0, vbExclamation, vbInformation), ReportTitle()
    Exit Sub

Fail:
    RestoreApplication prevCalc
    MsgBox "RunMonthlyReport stopped: " & Err.Description & " (" & Err.Source & ")", vbCritical
End Sub

' Validation only - handy while typing new lines. Does not export or e-mail.
Public Sub ValidateOnly()
    Dim records As New Collection
    Dim issues As New Collection
    On Error GoTo Fail
    Application.ScreenUpdating = False
    ConsolidateMonthlySheets records, issues
    WriteIssues issues
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(SHEET_ISSUES).Activate
    MsgBox issues.Count & " issue(s) found. See the Issues sheet.", vbInformation
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "ValidateOnly stopped: " & Err.Description, vbCritical
End Sub

Private Sub RestoreApplication(ByVal calcMode As XlCalculation)
    Application.Calculation = calcMode
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub
