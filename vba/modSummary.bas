Attribute VB_Name = "modSummary"
'===============================================================================
' Module : modSummary
' Purpose: Pivot-like summary without a PivotTable: Region x Month matrix of
'          net sales with row/column totals, plus the top products. Built with
'          dictionaries so it works on any Excel version and never needs a
'          "Refresh" click.
' Python : excel_report.consolidate.summarize
'===============================================================================
Option Explicit

Private Const TOP_N As Long = 5
Private Const HEADER_ROW_SUMMARY As Long = 3

Public Sub BuildSummary(ByVal records As Collection)
    Dim ws As Worksheet
    Dim months As Collection, regions As Collection
    Dim totals As Object, byProduct As Object
    Dim rec As clsSaleRecord
    Dim key As String
    Dim i As Long, j As Long, totalRow As Long, totalCol As Long, topRow As Long
    Dim rowSum As Double, colSum As Double, grand As Double, cellValue As Double

    Set months = MonthSheetNames()
    Set regions = RegionOrder()
    Set totals = CreateObject("Scripting.Dictionary")      ' "Region|Month" -> value
    Set byProduct = CreateObject("Scripting.Dictionary")   ' Product -> value

    ' 1. Aggregate ---------------------------------------------------------------
    For Each rec In records
        key = rec.Region & "|" & rec.SourceSheet
        totals(key) = totals(key) + rec.NetTotal
        byProduct(rec.Product) = byProduct(rec.Product) + rec.NetTotal
    Next rec

    ' 2. Matrix --------------------------------------------------------------------
    Set ws = GetCleanSheet(SHEET_SUMMARY)
    ws.Range("A1").Value = "Net sales by region and month (validated rows only)"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14

    totalCol = months.Count + 2
    ws.Rows(HEADER_ROW_SUMMARY).NumberFormat = "@"    ' month labels stay text
    ws.Cells(HEADER_ROW_SUMMARY, 1).Value = "Region"
    For j = 1 To months.Count
        ws.Cells(HEADER_ROW_SUMMARY, j + 1).Value = months(j)
    Next j
    ws.Cells(HEADER_ROW_SUMMARY, totalCol).Value = "Total"
    StyleHeader ws.Range(ws.Cells(HEADER_ROW_SUMMARY, 1), ws.Cells(HEADER_ROW_SUMMARY, totalCol))

    For i = 1 To regions.Count
        ws.Cells(HEADER_ROW_SUMMARY + i, 1).Value = regions(i)
        rowSum = 0
        For j = 1 To months.Count
            key = regions(i) & "|" & months(j)
            cellValue = 0
            If totals.Exists(key) Then cellValue = Round(totals(key), 2)
            ws.Cells(HEADER_ROW_SUMMARY + i, j + 1).Value = cellValue
            rowSum = rowSum + cellValue
        Next j
        ws.Cells(HEADER_ROW_SUMMARY + i, totalCol).Value = Round(rowSum, 2)
    Next i

    ' Column totals (values, not formulas, so the PDF is a frozen snapshot).
    totalRow = HEADER_ROW_SUMMARY + regions.Count + 1
    ws.Cells(totalRow, 1).Value = "Total"
    grand = 0
    For j = 2 To totalCol
        colSum = 0
        For i = 1 To regions.Count
            colSum = colSum + ws.Cells(HEADER_ROW_SUMMARY + i, j).Value
        Next i
        ws.Cells(totalRow, j).Value = Round(colSum, 2)
    Next j
    ws.Rows(totalRow).Font.Bold = True
    ws.Range(ws.Cells(HEADER_ROW_SUMMARY + 1, 2), ws.Cells(totalRow, totalCol)).NumberFormat = "#,##0.00"

    ' Heat map on the matrix body (3-colour scale).
    With ws.Range(ws.Cells(HEADER_ROW_SUMMARY + 1, 2), ws.Cells(totalRow - 1, totalCol - 1))
        .FormatConditions.Delete
        .FormatConditions.AddColorScale ColorScaleType:=3
    End With

    ' 3. Top products ----------------------------------------------------------
    topRow = totalRow + 2
    ws.Cells(topRow, 1).Value = "Top products"
    ws.Cells(topRow, 1).Font.Bold = True
    ws.Cells(topRow + 1, 1).Value = "Product"
    ws.Cells(topRow + 1, 2).Value = "Net sales"
    StyleHeader ws.Range(ws.Cells(topRow + 1, 1), ws.Cells(topRow + 1, 2))
    WriteTopProducts ws, byProduct, topRow + 2

    ws.Columns(1).ColumnWidth = 26
    ws.Range(ws.Columns(2), ws.Columns(totalCol)).ColumnWidth = 14
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHeader = ReportTitle()
        .RightFooter = "Generated " & Format$(Now, "yyyy-mm-dd hh:nn")
    End With
End Sub

' Monthly sheet names in workbook order (same order as the Consolidated data).
Public Function MonthSheetNames() As Collection
    Dim result As New Collection
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsMonthSheet(ws) Then result.Add ws.Name
    Next ws
    Set MonthSheetNames = result
End Function

' Sorts products by value (desc), then name (asc) and writes the first TOP_N.
Private Sub WriteTopProducts(ByVal ws As Worksheet, ByVal byProduct As Object, ByVal firstRow As Long)
    Dim names As Variant, values() As Double
    Dim i As Long, j As Long, n As Long
    Dim tmpName As Variant, tmpValue As Double

    If byProduct.Count = 0 Then Exit Sub
    names = byProduct.Keys
    n = byProduct.Count
    ReDim values(0 To n - 1)
    For i = 0 To n - 1
        values(i) = Round(byProduct(names(i)), 2)
    Next i

    ' Simple selection sort: n is the number of products (tens), not rows.
    For i = 0 To n - 2
        For j = i + 1 To n - 1
            If values(j) > values(i) Or (values(j) = values(i) And names(j) < names(i)) Then
                tmpValue = values(i): values(i) = values(j): values(j) = tmpValue
                tmpName = names(i): names(i) = names(j): names(j) = tmpName
            End If
        Next j
    Next i

    For i = 0 To Application.WorksheetFunction.Min(TOP_N, n) - 1
        ws.Cells(firstRow + i, 1).Value = names(i)
        ws.Cells(firstRow + i, 2).Value = values(i)
        ws.Cells(firstRow + i, 2).NumberFormat = "#,##0.00"
    Next i
End Sub
