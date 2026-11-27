Attribute VB_Name = "CsvMailer"
'==========================================================
' CSV -> Outlook Mailer (send now or schedule)
'
' CSV columns (header row required, any order):
'   DMEmail   - To address (required)
'   CCEmail   - CC address (optional; use ; for many)
'   SendTime  - optional, e.g. 2026-11-28 09:30
'               blank = send now, future time = scheduled
'   Any other columns (DMName, EmpName, EmpID ...) can be
'   used in the subject/body as {ColumnName}
'==========================================================
Option Explicit

' ---- EDIT YOUR TEMPLATE HERE ----
Const MAIL_SUBJECT As String = "Employee details - {EmpName} ({EmpID})"
Const MAIL_BODY As String = _
    "Hi {DMName},<br><br>" & _
    "Please find the details below:<br>" & _
    "<b>Employee:</b> {EmpName}<br>" & _
    "<b>Emp ID:</b> {EmpID}<br><br>" & _
    "Regards,<br>Sivamani"

' True  = open each mail for review (you click Send)
' False = send / schedule automatically
Const PREVIEW_ONLY As Boolean = True
' ---------------------------------

Sub SendMailsFromCsv()
    Dim filePath As Variant
    filePath = Application.GetOpenFilename("CSV Files (*.csv),*.csv", , "Select the CSV file")
    If filePath = False Then Exit Sub

    Dim wb As Workbook, ws As Worksheet
    Set wb = Workbooks.Open(filePath, ReadOnly:=True, Local:=True)
    Set ws = wb.Sheets(1)

    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    ' Map header names -> column numbers
    Dim headers As Object: Set headers = CreateObject("Scripting.Dictionary")
    headers.CompareMode = vbTextCompare
    Dim c As Long
    For c = 1 To lastCol
        headers(Trim(CStr(ws.Cells(1, c).Value))) = c
    Next c

    If Not headers.Exists("DMEmail") Then
        MsgBox "CSV must have a 'DMEmail' column.", vbCritical
        wb.Close False: Exit Sub
    End If

    Dim olApp As Object
    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    If olApp Is Nothing Then
        MsgBox "Could not start Outlook.", vbCritical
        wb.Close False: Exit Sub
    End If

    Dim r As Long, sentNow As Long, scheduled As Long, skipped As Long
    Dim mail As Object, toAddr As String, subj As String, body As String
    Dim key As Variant, sendAt As Variant

    For r = 2 To lastRow
        toAddr = Trim(CStr(ws.Cells(r, headers("DMEmail")).Value))
        If toAddr = "" Then
            skipped = skipped + 1
        Else
            subj = MAIL_SUBJECT
            body = MAIL_BODY
            For Each key In headers.Keys
                subj = Replace(subj, "{" & key & "}", CStr(ws.Cells(r, headers(key)).Value), , , vbTextCompare)
                body = Replace(body, "{" & key & "}", CStr(ws.Cells(r, headers(key)).Value), , , vbTextCompare)
            Next key

            Set mail = olApp.CreateItem(0)
            mail.To = toAddr
            If headers.Exists("CCEmail") Then mail.CC = Trim(CStr(ws.Cells(r, headers("CCEmail")).Value))
            mail.Subject = subj
            mail.HTMLBody = body

            sendAt = Empty
            If headers.Exists("SendTime") Then
                If Trim(CStr(ws.Cells(r, headers("SendTime")).Value)) <> "" Then
                    On Error Resume Next
                    sendAt = CDate(ws.Cells(r, headers("SendTime")).Value)
                    On Error GoTo 0
                End If
            End If
            If Not IsEmpty(sendAt) Then
                If sendAt > Now Then mail.DeferredDeliveryTime = sendAt
            End If

            If PREVIEW_ONLY Then
                mail.Display
            Else
                mail.Send
            End If

            If IsEmpty(sendAt) Then
                sentNow = sentNow + 1
            ElseIf sendAt > Now Then
                scheduled = scheduled + 1
            Else
                sentNow = sentNow + 1
            End If
        End If
    Next r

    wb.Close False
    MsgBox IIf(PREVIEW_ONLY, "Mails opened for review: ", "Mails sent now: ") & sentNow & vbCrLf & _
           "Scheduled: " & scheduled & vbCrLf & _
           "Skipped (no DMEmail): " & skipped, vbInformation
End Sub
