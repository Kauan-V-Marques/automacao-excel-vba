Attribute VB_Name = "modValidate"
'===============================================================================
' Module : modValidate
' Purpose: Business rules for one sales line. Each broken rule becomes an
'          issue (ERROR = row excluded, WARNING = row kept but reported).
' Python : excel_report.consolidate.validate_row  (keep both in sync!)
'
' Rules
'   1 Date       ERROR    missing / not a date / outside the sheet month
'   2 InvoiceID  ERROR    blank, or already used on any monthly sheet
'   3 Region     ERROR    not in the ValidRegions named range
'   4 Quantity   ERROR    not a positive whole number
'   5 UnitPrice  ERROR    not a number > 0
'   6 Discount   ERROR    not a number in [0, 1]
'                WARNING  above cfgMaxDiscount (commercial policy)
'===============================================================================
Option Explicit

' Validates one record and appends issues to `issues`.
'   seenInvoices : Scripting.Dictionary invoice -> "sheet!row" of first occurrence
'   regions      : Scripting.Dictionary of valid regions (modConfig.ValidRegions)
' Returns True when the record has no ERROR (warnings do not block it).
Public Function ValidateRecord(ByVal rec As clsSaleRecord, _
                               ByVal seenInvoices As Object, _
                               ByVal regions As Object, _
                               ByVal maxDisc As Double, _
                               ByVal issues As Collection) As Boolean
    Dim hasError As Boolean

    ' 1. Date ------------------------------------------------------------------
    If VarType(rec.SaleDate) <> vbDate Then
        AddIssue issues, rec, "Date", SEV_ERROR, "Date is missing or not a valid date"
        hasError = True
    ElseIf Format$(rec.SaleDate, "yyyy-mm") <> rec.SourceSheet Then
        AddIssue issues, rec, "Date", SEV_ERROR, "Date " & Format$(rec.SaleDate, "yyyy-mm-dd") & _
            " is outside the sheet month " & rec.SourceSheet
        hasError = True
    End If

    ' 2. Invoice id ------------------------------------------------------------
    If Len(rec.InvoiceID) = 0 Then
        AddIssue issues, rec, "InvoiceID", SEV_ERROR, "InvoiceID is blank"
        hasError = True
    ElseIf seenInvoices.Exists(rec.InvoiceID) Then
        AddIssue issues, rec, "InvoiceID", SEV_ERROR, _
            "Duplicate InvoiceID (first seen at " & seenInvoices(rec.InvoiceID) & ")"
        hasError = True
    Else
        seenInvoices.Add rec.InvoiceID, rec.SourceSheet & "!" & rec.SourceRow
    End If

    ' 3. Region ----------------------------------------------------------------
    If Not regions.Exists(rec.Region) Then
        AddIssue issues, rec, "Region", SEV_ERROR, "Region '" & _
            IIf(Len(rec.Region) = 0, "(blank)", rec.Region) & "' is not in the ValidRegions list"
        hasError = True
    End If

    ' 4. Quantity --------------------------------------------------------------
    If Not IsNumberValue(rec.Quantity) Then
        AddIssue issues, rec, "Quantity", SEV_ERROR, "Quantity must be a positive whole number"
        hasError = True
    ElseIf rec.Quantity <= 0 Or rec.Quantity <> Int(rec.Quantity) Then
        AddIssue issues, rec, "Quantity", SEV_ERROR, "Quantity must be a positive whole number"
        hasError = True
    End If

    ' 5. Unit price ------------------------------------------------------------
    If Not IsNumberValue(rec.UnitPrice) Then
        AddIssue issues, rec, "UnitPrice", SEV_ERROR, "UnitPrice must be greater than zero"
        hasError = True
    ElseIf rec.UnitPrice <= 0 Then
        AddIssue issues, rec, "UnitPrice", SEV_ERROR, "UnitPrice must be greater than zero"
        hasError = True
    End If

    ' 6. Discount --------------------------------------------------------------
    If Not IsNumberValue(rec.Discount) Then
        AddIssue issues, rec, "Discount", SEV_ERROR, "Discount must be between 0% and 100%"
        hasError = True
    ElseIf rec.Discount < 0 Or rec.Discount > 1 Then
        AddIssue issues, rec, "Discount", SEV_ERROR, "Discount must be between 0% and 100%"
        hasError = True
    ElseIf rec.Discount > maxDisc + 0.000000001 Then
        AddIssue issues, rec, "Discount", SEV_WARNING, "Discount " & Format$(rec.Discount, "0%") & _
            " is above the policy maximum of " & Format$(maxDisc, "0%")
    End If

    ValidateRecord = Not hasError
End Function

' True only for real numbers stored in the cell. IsNumeric() is avoided on
' purpose: it also accepts numbers typed as text ("12"), which SUM ignores.
Public Function IsNumberValue(ByVal value As Variant) As Boolean
    Select Case VarType(value)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal
            IsNumberValue = True
        Case Else
            IsNumberValue = False
    End Select
End Function

' Issue layout = columns of the Issues sheet: Sheet, Row, InvoiceID, Field, Severity, Message
Private Sub AddIssue(ByVal issues As Collection, ByVal rec As clsSaleRecord, _
                     ByVal fieldName As String, ByVal severity As String, ByVal message As String)
    issues.Add Array(rec.SourceSheet, rec.SourceRow, rec.InvoiceID, fieldName, severity, message)
End Sub

' Writes the collected issues to the Issues sheet, colour-coded by severity.
Public Sub WriteIssues(ByVal issues As Collection)
    Dim ws As Worksheet
    Dim data() As Variant
    Dim i As Long, j As Long
    Dim item As Variant

    Set ws = GetCleanSheet(SHEET_ISSUES)
    ws.Range("A1:F1").Value = Array("Sheet", "Row", "InvoiceID", "Field", "Severity", "Message")
    StyleHeader ws.Range("A1:F1")
    ws.Columns(1).NumberFormat = "@"   ' keep "2026-01" as text, not a date

    If issues.Count > 0 Then
        ReDim data(1 To issues.Count, 1 To 6)
        i = 0
        For Each item In issues
            i = i + 1
            For j = 0 To 5
                data(i, j + 1) = item(j)
            Next j
        Next item
        ws.Range("A2").Resize(issues.Count, 6).Value = data

        With ws.Range("A2").Resize(issues.Count, 6).FormatConditions
            .Delete
            .Add(Type:=xlExpression, Formula1:="=$E2=""ERROR""").Interior.Color = RGB(248, 203, 173)
            .Add(Type:=xlExpression, Formula1:="=$E2=""WARNING""").Interior.Color = RGB(255, 242, 204)
        End With
    End If
    ws.Columns("A:F").AutoFit
End Sub
