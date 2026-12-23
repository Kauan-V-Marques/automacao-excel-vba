Attribute VB_Name = "modEmail"
'===============================================================================
' Module : modEmail
' Purpose: Hand the PDF to the recipients in cfgRecipients.
'
' *** STUB ***  By default (EMAIL_MODE = "LOG") nothing is sent: the message
' that WOULD be sent is printed to the Immediate window (Ctrl+G). Switch to
' "DISPLAY" to open a pre-filled Outlook draft for a human to review and send.
' There is deliberately no automatic .Send - a report should be checked first.
'
' Outlook is late bound (CreateObject), so no library reference is required
' and the workbook still compiles on machines without Outlook.
'===============================================================================
Option Explicit

Public Const EMAIL_MODE As String = "LOG"     ' "LOG" | "DISPLAY"

Public Function SendReportByEmail(ByVal attachmentPath As String, _
                                  ByVal validLines As Long, _
                                  ByVal errorCount As Long, _
                                  ByVal warningCount As Long) As String
    Dim subjectText As String, bodyText As String, toList As String

    toList = Recipients()
    subjectText = ReportTitle() & " - " & Format$(Date, "yyyy-mm-dd")
    bodyText = "Hello," & vbCrLf & vbCrLf & _
        "Please find attached the sales summary." & vbCrLf & _
        "Valid lines: " & validLines & " | Errors: " & errorCount & _
        " | Warnings: " & warningCount & vbCrLf & _
        "Lines with errors were excluded; see the Issues sheet in the workbook." & vbCrLf & vbCrLf & _
        "This message was prepared by the RunMonthlyReport macro."

    Select Case UCase$(EMAIL_MODE)
        Case "DISPLAY"
            DisplayOutlookDraft toList, subjectText, bodyText, attachmentPath
            SendReportByEmail = "Outlook draft opened for " & toList
        Case Else
            Debug.Print String$(60, "-")
            Debug.Print "TO:      " & toList
            Debug.Print "SUBJECT: " & subjectText
            Debug.Print "ATTACH:  " & attachmentPath
            Debug.Print bodyText
            SendReportByEmail = "E-mail logged to the Immediate window (stub mode)"
    End Select
End Function

Private Sub DisplayOutlookDraft(ByVal toList As String, ByVal subjectText As String, _
                                ByVal bodyText As String, ByVal attachmentPath As String)
    Dim outlookApp As Object, mail As Object
    Const OL_MAIL_ITEM As Long = 0

    On Error GoTo NoOutlook
    Set outlookApp = CreateObject("Outlook.Application")
    On Error GoTo 0

    Set mail = outlookApp.CreateItem(OL_MAIL_ITEM)
    With mail
        .To = toList
        .Subject = subjectText
        .Body = bodyText
        If Len(Dir$(attachmentPath)) > 0 Then .Attachments.Add attachmentPath
        .Display            ' never .Send: a person reviews before sending
    End With
    Exit Sub

NoOutlook:
    Err.Raise vbObjectError + 530, "modEmail", "Outlook is not available on this machine."
End Sub
