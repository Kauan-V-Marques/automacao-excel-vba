VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsSaleRecord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===============================================================================
' Class  : clsSaleRecord
' Purpose: One line of a monthly sheet. Raw cell values are kept as Variant so
'          the validator can tell "blank" from "zero" from "text".
' Python : excel_report.synthetic.SaleRow (raw) / consolidate.Record (valid)
'===============================================================================
Option Explicit

Public SourceSheet As String
Public SourceRow As Long
Public SaleDate As Variant
Public InvoiceID As String
Public Region As String
Public SalesRep As String
Public Product As String
Public Category As String
Public Quantity As Variant
Public UnitPrice As Variant
Public Discount As Variant

' Reads columns A:I of one row. Column J (NetTotal) is NOT read: it is a
' formula on the sheet and is recomputed here so the result never depends on
' calculation mode or on a user overwriting the formula.
Public Sub LoadFromRow(ByVal ws As Worksheet, ByVal rowIndex As Long)
    Dim values As Variant
    values = ws.Range(ws.Cells(rowIndex, COL_DATE), ws.Cells(rowIndex, COL_DISCOUNT)).Value

    SourceSheet = ws.Name
    SourceRow = rowIndex
    SaleDate = values(1, COL_DATE)
    InvoiceID = SafeText(values(1, COL_INVOICE))
    Region = SafeText(values(1, COL_REGION))
    SalesRep = SafeText(values(1, COL_REP))
    Product = SafeText(values(1, COL_PRODUCT))
    Category = SafeText(values(1, COL_CATEGORY))
    Quantity = values(1, COL_QTY)
    UnitPrice = values(1, COL_PRICE)
    Discount = values(1, COL_DISCOUNT)
End Sub

' True when the key columns are all empty (row skipped, not reported).
Public Property Get IsEmptyRow() As Boolean
    IsEmptyRow = Len(SafeText(SaleDate)) = 0 _
        And Len(InvoiceID) = 0 And Len(Region) = 0 And Len(Product) = 0 _
        And Len(SafeText(Quantity)) = 0
End Property

' Same rule as the sheet formula: ROUND(Qty * Price * (1 - Discount), 2).
' WorksheetFunction.Round (half away from zero) is used instead of VBA's Round,
' which is banker's rounding (Round(2.675, 2) can differ from the cell).
' Only call after validation passed (values are numeric).
Public Property Get NetTotal() As Double
    NetTotal = Application.WorksheetFunction.Round( _
        CDbl(Quantity) * CDbl(UnitPrice) * (1 - CDbl(Discount)), 2)
End Property

' Row for the Consolidated sheet (12 columns, same order as the Python port).
Public Function ToArray() As Variant
    ToArray = Array(SourceSheet, SourceRow, CDate(SaleDate), InvoiceID, Region, SalesRep, _
                    Product, Category, CDbl(Quantity), CDbl(UnitPrice), CDbl(Discount), NetTotal)
End Function

' CStr() raises "Type mismatch" on cell errors such as #N/A, so map them to a marker.
Private Function SafeText(ByVal value As Variant) As String
    If IsError(value) Then
        SafeText = "#ERROR"
    Else
        SafeText = Trim$(CStr(value))
    End If
End Function
