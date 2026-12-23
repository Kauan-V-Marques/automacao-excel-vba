Attribute VB_Name = "modExport"
'===============================================================================
' Module : modExport
' Purpose: Exports the Summary sheet to PDF next to the workbook (or to the
'          folder in cfgOutputFolder). File name carries the last month found,
'          e.g. "Sales_Summary_2026-06.pdf".
'===============================================================================
Option Explicit

' Returns the full path of the PDF that was written.
Public Function ExportSummaryPdf() As String
    Dim ws As Worksheet
    Dim months As Collection
    Dim lastMonth As String
    Dim pdfPath As String

    If Len(ThisWorkbook.Path) = 0 And Len(Trim$(CStr(ThisWorkbook.Names("cfgOutputFolder").RefersToRange.Value))) = 0 Then
        Err.Raise vbObjectError + 520, "modExport", _
            "Save the workbook first (or fill cfgOutputFolder) so the PDF has a folder."
    End If

    Set ws = ThisWorkbook.Worksheets(SHEET_SUMMARY)
    Set months = MonthSheetNames()
    If months.Count > 0 Then lastMonth = months(months.Count) Else lastMonth = Format$(Date, "yyyy-mm")

    pdfPath = OutputFolder() & "Sales_Summary_" & lastMonth & ".pdf"
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False

    ExportSummaryPdf = pdfPath
End Function
