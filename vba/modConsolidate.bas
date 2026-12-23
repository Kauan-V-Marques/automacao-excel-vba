Attribute VB_Name = "modConsolidate"
'===============================================================================
' Module : modConsolidate
' Purpose: Reads every monthly sheet ("YYYY-MM") in workbook order, validates
'          each line and writes the valid ones to the Consolidated sheet.
' Python : excel_report.consolidate.consolidate
'===============================================================================
Option Explicit

' Fills `records` (valid clsSaleRecord objects) and `issues` (see modValidate).
' Returns the number of non-empty rows read.
Public Function ConsolidateMonthlySheets(ByVal records As Collection, _
                                         ByVal issues As Collection) As Long
    Dim ws As Worksheet
    Dim rec As clsSaleRecord
    Dim seenInvoices As Object
    Dim regions As Object
    Dim maxDisc As Double
    Dim r As Long, lastDataRow As Long, rowsRead As Long

    Set seenInvoices = CreateObject("Scripting.Dictionary")
    seenInvoices.CompareMode = vbBinaryCompare
    Set regions = ValidRegions()
    maxDisc = MaxDiscount()

    For Each ws In ThisWorkbook.Worksheets
        If IsMonthSheet(ws) Then
            ' Columns B (invoice) and A (date) decide where the data ends.
            lastDataRow = Application.WorksheetFunction.Max( _
                LastRow(ws, COL_INVOICE), LastRow(ws, COL_DATE), LastRow(ws, COL_QTY))
            For r = FIRST_DATA_ROW To lastDataRow
                Set rec = New clsSaleRecord
                rec.LoadFromRow ws, r
                If Not rec.IsEmptyRow Then
                    rowsRead = rowsRead + 1
                    If ValidateRecord(rec, seenInvoices, regions, maxDisc, issues) Then
                        records.Add rec
                    End If
                End If
            Next r
        End If
    Next ws

    ConsolidateMonthlySheets = rowsRead
End Function

' Writes the valid records to the Consolidated sheet in one block (array write
' is ~100x faster than cell-by-cell for a few thousand rows).
Public Sub WriteConsolidated(ByVal records As Collection)
    Dim ws As Worksheet
    Dim data() As Variant
    Dim rowValues As Variant
    Dim rec As clsSaleRecord
    Dim i As Long, j As Long
    Const N_COLS As Long = 12

    Set ws = GetCleanSheet(SHEET_CONSOLIDATED)
    ws.Range("A1").Resize(1, N_COLS).Value = Array("SourceSheet", "SourceRow", "Date", "InvoiceID", _
        "Region", "SalesRep", "Product", "Category", "Quantity", "UnitPrice", "Discount", "NetTotal")
    StyleHeader ws.Range("A1").Resize(1, N_COLS)
    ' Text format BEFORE writing, otherwise Excel converts "2026-01" into a date
    ' and the Dashboard SUMPRODUCT (text comparison) would stop matching.
    ws.Columns(1).NumberFormat = "@"

    If records.Count > 0 Then
        ReDim data(1 To records.Count, 1 To N_COLS)
        i = 0
        For Each rec In records
            i = i + 1
            rowValues = rec.ToArray()
            For j = 0 To N_COLS - 1
                data(i, j + 1) = rowValues(j)
            Next j
        Next rec
        ws.Range("A2").Resize(records.Count, N_COLS).Value = data
        ws.Range("C2").Resize(records.Count, 1).NumberFormat = "yyyy-mm-dd"
        ws.Range("J2").Resize(records.Count, 1).NumberFormat = "#,##0.00"
        ws.Range("K2").Resize(records.Count, 1).NumberFormat = "0%"
        ws.Range("L2").Resize(records.Count, 1).NumberFormat = "#,##0.00"
    End If

    ws.Columns("A:L").AutoFit
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub
