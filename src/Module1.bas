Attribute VB_Name = "Module1"
Option Explicit

' ==============================================================================
'  Certificate AutoGen
'  -------------------
'  Generates PDF certificates from Word templates and an Excel table.
'  All local paths are resolved relative to this workbook, so the project can
'  be cloned/moved anywhere. Change the constants below to customise it.
' ==============================================================================

#If VBA7 Then
    Private Declare PtrSafe Function URLDownloadToFile Lib "urlmon" _
        Alias "URLDownloadToFileA" (ByVal pCaller As LongPtr, _
        ByVal szURL As String, ByVal szFileName As String, _
        ByVal dwReserved As Long, ByVal lpfnCB As LongPtr) As Long
#Else
    Private Declare Function URLDownloadToFile Lib "urlmon" _
        Alias "URLDownloadToFileA" (ByVal pCaller As Long, _
        ByVal szURL As String, ByVal szFileName As String, _
        ByVal dwReserved As Long, ByVal lpfnCB As Long) As Long
#End If

' ------------------------------------------------------------------------------
'  CONFIGURATION
' ------------------------------------------------------------------------------

' Public verification page. Every certificate QR code points here + the ID.
Private Const VERIFY_BASE_URL As String = "https://verify.example.com/certificate/"

' QR image service (third-party, needs internet access).
' The macro appends the URL-encoded verification link (VERIFY_BASE_URL & ID)
' to this string and downloads the returned PNG. Any service that returns a
' PNG for a GET request works - change it here, e.g. to a self-hosted one.
' If the download fails, the certificate is still created without a QR code
' and "QR code unavailable" is noted in the Email Status column.
Private Const QR_API_URL As String = "https://api.qrserver.com/v1/create-qr-code/?size=140x140&data="

' Prefix used when a row has no certificate ID yet.
Private Const CERT_ID_PREFIX As String = "CERT"

' Signature used in the optional Outlook email.
Private Const EMAIL_SIGNATURE As String = "Training Department"

' Sheet that holds the certificate rows.
Private Const DATA_SHEET As String = "Certificates"

' Cell that controls email behaviour: DRAFT or SEND.
Private Const EMAIL_MODE_CELL As String = "N1"

' Placeholder in the Word template that is replaced by the QR image.
Private Const QR_PLACEHOLDER As String = "[QRCode]"

' ------------------------------------------------------------------------------
'  1. RUNNER MACROS (assigned to the buttons in the workbook)
' ------------------------------------------------------------------------------

Sub Generate_Participation_Certificates()
    Call Certificate_Engine("COP_TEMPLATE.docx", "Certificate of Participation (COP)")
End Sub

Sub Generate_Completion_Certificates()
    Call Certificate_Engine("COC_TEMPLATE.docx", "Certificate of Completion (COC)")
End Sub

Sub Generate_Training_Certificates()
    Call Certificate_Engine("COT_TEMPLATE.docx", "Certificate of Training (COT)")
End Sub

Sub Generate_Excellence_Certificates()
    Call Certificate_Engine("COE_TEMPLATE.docx", "Certificate of Excellence (COE)")
End Sub

' ------------------------------------------------------------------------------
'  2. CORE ENGINE
' ------------------------------------------------------------------------------

Private Sub Certificate_Engine(ByVal TemplateFileName As String, ByVal CertTypeName As String)
    Dim WordApp As Object, WordDoc As Object, ws As Worksheet
    Dim OutlookApp As Object, MailItem As Object

    Dim LastRow As Long, i As Long
    Dim BaseDir As String, TemplatePath As String
    Dim OutputFolder As String, OutputPDF As String
    Dim CertID As String, TempQR As String

    Dim EmpID As String, EmpName As String, EmpEmail As String
    Dim ProgName As String, CompDate As String, TrainerName As String
    Dim EmailMode As String, QRNote As String

    Dim story As Object, nextStory As Object
    Dim shp As Object, subShp As Object
    Dim qrURL As String, qrTarget As Object, qrFound As Boolean
    Dim encodedData As String

    Dim Completed As Boolean
    Dim ErrNumber As Long, ErrDescription As String

    Const wdExportFormatPDF As Long = 17
    Const wdDoNotSaveChanges As Long = 0
    Const FROM_ACCOUNT As String = ""

    On Error GoTo EngineFail

    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Sheets(DATA_SHEET)

    ' --- Portable paths: everything lives next to this workbook -------------
    BaseDir = ThisWorkbook.Path
    If BaseDir = "" Then BaseDir = Environ("USERPROFILE") & "\Documents"

    TemplatePath = BaseDir & "\templates\" & TemplateFileName

    OutputFolder = BaseDir & "\OutputCert"
    If Right$(OutputFolder, 1) <> "\" Then OutputFolder = OutputFolder & "\"

    TempQR = Environ("TEMP") & "\cert_qr.png"

    ' Headers
    ws.Cells(1, 8).Value = "Certificate Type"
    ws.Cells(1, 9).Value = "PDF Path"
    ws.Cells(1, 10).Value = "Email Status"

    ' Email mode: DRAFT (safe default) or SEND
    EmailMode = UCase$(Trim$(CStr(ws.Range(EMAIL_MODE_CELL).Value)))
    If EmailMode <> "SEND" And EmailMode <> "DRAFT" Then
        EmailMode = "DRAFT"
    End If

    If Dir(TemplatePath) = "" Then
        MsgBox "Template file not found at:" & vbCrLf & TemplatePath, vbCritical, "Error"
        GoTo Cleanup
    End If

    If Dir(OutputFolder, vbDirectory) = "" Then
        On Error Resume Next
        MkDir Left$(OutputFolder, Len(OutputFolder) - 1)
        If Err.Number <> 0 Then
            MsgBox "Could not create the output folder:" & vbCrLf & OutputFolder, vbCritical, "Error"
            Err.Clear
            On Error GoTo EngineFail
            GoTo Cleanup
        End If
        On Error GoTo EngineFail
    End If

    Set WordApp = CreateObject("Word.Application")
    WordApp.Visible = False
    WordApp.DisplayAlerts = 0

    On Error Resume Next
    Set OutlookApp = GetObject(, "Outlook.Application")
    If OutlookApp Is Nothing Then
        Set OutlookApp = CreateObject("Outlook.Application")
    End If
    Err.Clear
    On Error GoTo EngineFail

    LastRow = ws.Cells(ws.Rows.Count, "A").End(-4162).Row
    If LastRow < 2 Then LastRow = 2

    For i = 2 To LastRow
        DoEvents

        Application.StatusBar = "Generating certificate " & (i - 1) & " of " & (LastRow - 1) & "..."

        ' Skip rows that already have a PDF
        If Trim$(CStr(ws.Cells(i, 9).Value)) <> "" Then
            GoTo NextRow
        End If

        EmpName = Trim$(CStr(ws.Cells(i, 2).Text))
        If EmpName = "" Then GoTo NextRow

        EmpID = Trim$(CStr(ws.Cells(i, 1).Text))
        EmpEmail = Trim$(CStr(ws.Cells(i, 3).Text))
        ProgName = Trim$(CStr(ws.Cells(i, 4).Text))
        TrainerName = Trim$(CStr(ws.Cells(i, 7).Text))
        QRNote = ""

        If IsError(ws.Cells(i, 5).Value) Then
            CompDate = "Invalid Date"
        ElseIf Left$(ws.Cells(i, 5).Text, 1) = "#" Then
            CompDate = Application.Text(ws.Cells(i, 5).Value, "yyyy-mm-dd")
        Else
            CompDate = ws.Cells(i, 5).Text
        End If

        CertID = Trim$(CStr(ws.Cells(i, 6).Text))
        If CertID = "" Then
            CertID = CERT_ID_PREFIX & "-" & Format$(Date, "yyyy") & "-" & Format$(i - 1, "0000")
            ws.Cells(i, 6).Value = CertID
        End If

        ' --- Create a fresh copy of the template ----------------------------
        Set WordDoc = WordApp.Documents.Add(TemplatePath)

        For Each story In WordDoc.StoryRanges
            Call ExecuteGlobalReplace(story, EmpName, EmpID, ProgName, CompDate, CertID, TrainerName)
            Set nextStory = story.NextStoryRange
            Do While Not nextStory Is Nothing
                Call ExecuteGlobalReplace(nextStory, EmpName, EmpID, ProgName, CompDate, CertID, TrainerName)
                Set nextStory = nextStory.NextStoryRange
            Loop
        Next story

        On Error Resume Next
        For Each shp In WordDoc.Shapes
            If shp.Type = 6 Then
                For Each subShp In shp.GroupItems
                    If subShp.HasTextFrame Then
                        If subShp.TextFrame.HasText Then
                            Call ExecuteGlobalReplace(subShp.TextFrame.TextRange, EmpName, EmpID, ProgName, CompDate, CertID, TrainerName)
                        End If
                    End If
                Next subShp
            Else
                If shp.HasTextFrame Then
                    If shp.TextFrame.HasText Then
                        Call ExecuteGlobalReplace(shp.TextFrame.TextRange, EmpName, EmpID, ProgName, CompDate, CertID, TrainerName)
                    End If
                End If
            End If
        Next shp
        Err.Clear
        On Error GoTo EngineFail

        ' --- QR code ---------------------------------------------------------
        On Error Resume Next
        encodedData = Application.WorksheetFunction.EncodeURL(VERIFY_BASE_URL & CertID)
        If Err.Number <> 0 Then
            Err.Clear
            encodedData = VERIFY_BASE_URL & CertID
        End If
        On Error GoTo EngineFail

        qrURL = QR_API_URL & encodedData

        ' Remove any QR image left over from a previous row
        On Error Resume Next
        Kill TempQR
        Err.Clear
        On Error GoTo EngineFail

        qrFound = False
        If URLDownloadToFile(0, qrURL, TempQR, 0, 0) = 0 Then
            Set qrTarget = WordDoc.Content

            If qrTarget.Find.Execute(QR_PLACEHOLDER) Then
                qrTarget.Text = ""
                WordDoc.InlineShapes.AddPicture Filename:=TempQR, Range:=qrTarget
                qrFound = True
            End If

            If Not qrFound Then
                On Error Resume Next
                For Each shp In WordDoc.Shapes
                    If shp.Type = 6 Then
                        For Each subShp In shp.GroupItems
                            If subShp.HasTextFrame Then
                                If subShp.TextFrame.HasText Then
                                    Set qrTarget = subShp.TextFrame.TextRange
                                    If qrTarget.Find.Execute(QR_PLACEHOLDER) Then
                                        qrTarget.Text = ""
                                        WordDoc.InlineShapes.AddPicture Filename:=TempQR, Range:=qrTarget
                                        qrFound = True
                                        Exit For
                                    End If
                                End If
                            End If
                        Next subShp
                    Else
                        If shp.HasTextFrame Then
                            If shp.TextFrame.HasText Then
                                Set qrTarget = shp.TextFrame.TextRange
                                If qrTarget.Find.Execute(QR_PLACEHOLDER) Then
                                    qrTarget.Text = ""
                                    WordDoc.InlineShapes.AddPicture Filename:=TempQR, Range:=qrTarget
                                    qrFound = True
                                    Exit For
                                End If
                            End If
                        End If
                    End If
                    If qrFound Then Exit For
                Next shp
                Err.Clear
                On Error GoTo EngineFail
            End If
        Else
            ' Download failed (offline, proxy, service down): do not print the
            ' raw placeholder on the certificate, and record what happened.
            Call ClearQRPlaceholder(WordDoc)
            QRNote = "QR code unavailable (download failed)"
        End If

        ' --- Export PDF ------------------------------------------------------
        OutputPDF = OutputFolder & CertID & ".pdf"
        WordDoc.ExportAsFixedFormat OutputFileName:=OutputPDF, ExportFormat:=wdExportFormatPDF
        WordDoc.Close wdDoNotSaveChanges
        Set WordDoc = Nothing

        ws.Cells(i, 8).Value = CertTypeName
        ws.Cells(i, 9).Formula = "=HYPERLINK(""" & OutputPDF & """, ""View PDF"")"

        ' --- Optional Outlook email -----------------------------------------
        If EmpEmail <> "" And Dir(OutputPDF) <> "" Then
            On Error Resume Next

            If OutlookApp Is Nothing Then
                Set OutlookApp = GetObject(, "Outlook.Application")
            End If

            Set MailItem = OutlookApp.CreateItem(0)

            If Err.Number <> 0 Then
                ws.Cells(i, 10).Value = "Skipped email (Outlook unavailable)"
                Err.Clear
            Else
                With MailItem
                    .To = EmpEmail
                    .Subject = "Your training certificate - " & ProgName & " (" & CertID & ")"
                    .HTMLBody = "<html><body style='font-family:Segoe UI,Calibri,Arial;font-size:11pt;color:#333333;'>" & _
                                "<p>Dear <strong>" & EmpName & "</strong>,</p>" & _
                                "<p>Congratulations on completing the training program: <strong>" & ProgName & "</strong>.</p>" & _
                                "<p>Attached is your official digital <strong>" & CertTypeName & "</strong> (ID: " & CertID & ").</p>" & _
                                "<p>Warm regards,<br><br>" & _
                                "<strong>" & EMAIL_SIGNATURE & "</strong></p>" & _
                                "</body></html>"
                    .Attachments.Add OutputPDF

                    If FROM_ACCOUNT <> "" Then
                        Dim outAcc As Object
                        For Each outAcc In OutlookApp.Session.Accounts
                            If LCase$(outAcc.SmtpAddress) = LCase$(FROM_ACCOUNT) Then
                                Set .SendUsingAccount = outAcc
                                Exit For
                            End If
                        Next outAcc
                    End If

                    If EmailMode = "SEND" Then
                        .Send
                    Else
                        .Save
                    End If
                End With

                If Err.Number <> 0 Then
                    ws.Cells(i, 10).Value = "Failed: " & Err.Description
                    Err.Clear
                Else
                    ws.Cells(i, 10).Value = "Email buffered (" & EmailMode & ")"
                End If
            End If

            Set MailItem = Nothing
            On Error GoTo EngineFail
        Else
            ws.Cells(i, 10).Value = "Missing email address"
        End If

        If QRNote <> "" Then
            ws.Cells(i, 10).Value = ws.Cells(i, 10).Value & " | " & QRNote
        End If

NextRow:
    Next i

    Completed = True

Cleanup:
    ' Always runs: release Word, restore Excel UI state.
    On Error Resume Next
    If Not WordDoc Is Nothing Then WordDoc.Close wdDoNotSaveChanges
    If Not WordApp Is Nothing Then WordApp.Quit
    Set WordDoc = Nothing
    Set WordApp = Nothing
    Set MailItem = Nothing
    Set OutlookApp = Nothing

    If TempQR <> "" Then
        If Dir(TempQR) <> "" Then Kill TempQR
    End If

    Application.StatusBar = False
    Application.ScreenUpdating = True
    On Error GoTo 0

    If ErrNumber <> 0 Then
        MsgBox "Certificate generation stopped at row " & i & "." & vbCrLf & _
               "Error " & ErrNumber & ": " & ErrDescription & vbCrLf & vbCrLf & _
               "Rows above it were processed; fix the problem and run the macro again " & _
               "(rows that already have a PDF are skipped).", vbCritical, "Certificate generation failed"
    ElseIf Completed Then
        MsgBox CertTypeName & " generation complete." & vbCrLf & _
               "Check columns H, I and J for the result.", vbInformation, "Finished"
    End If
    Exit Sub

EngineFail:
    ErrNumber = Err.Number
    ErrDescription = Err.Description
    On Error Resume Next
    If Not ws Is Nothing And i >= 2 Then
        ws.Cells(i, 10).Value = "Error " & ErrNumber & ": " & ErrDescription
    End If
    Resume Cleanup
End Sub

' ------------------------------------------------------------------------------
'  3. HELPERS
' ------------------------------------------------------------------------------

Private Sub ReplaceTag(ByRef TargetRange As Object, ByVal FindText As String, ByVal ReplaceText As String)
    With TargetRange.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = FindText
        .Replacement.Text = ReplaceText
        .Forward = True
        .Wrap = 0
        .MatchWildcards = False
        .Execute Replace:=2
    End With
End Sub

Private Sub ClearQRPlaceholder(ByVal Doc As Object)
    ' Removes the [QRCode] tag from the body, headers/footers and text boxes.
    Dim story As Object, nextStory As Object, shp As Object, subShp As Object

    On Error Resume Next
    For Each story In Doc.StoryRanges
        Call ReplaceTag(story, QR_PLACEHOLDER, "")
        Set nextStory = story.NextStoryRange
        Do While Not nextStory Is Nothing
            Call ReplaceTag(nextStory, QR_PLACEHOLDER, "")
            Set nextStory = nextStory.NextStoryRange
        Loop
    Next story

    For Each shp In Doc.Shapes
        If shp.Type = 6 Then
            For Each subShp In shp.GroupItems
                If subShp.HasTextFrame Then
                    If subShp.TextFrame.HasText Then Call ReplaceTag(subShp.TextFrame.TextRange, QR_PLACEHOLDER, "")
                End If
            Next subShp
        ElseIf shp.HasTextFrame Then
            If shp.TextFrame.HasText Then Call ReplaceTag(shp.TextFrame.TextRange, QR_PLACEHOLDER, "")
        End If
    Next shp
    Err.Clear
End Sub

Private Sub ExecuteGlobalReplace(ByRef TargetRange As Object, ByVal EmpName As String, ByVal EmpID As String, _
                                 ByVal ProgName As String, ByVal CompDate As String, ByVal CertID As String, _
                                 ByVal TrainerName As String)
    Call ReplaceTag(TargetRange, "[EmployeeName]", EmpName)
    Call ReplaceTag(TargetRange, "[EmployeeID]", EmpID)
    Call ReplaceTag(TargetRange, "[ProgramName]", ProgName)
    Call ReplaceTag(TargetRange, "[Trainer]", TrainerName)
    Call ReplaceTag(TargetRange, "[CompletionDate]", CompDate)
    Call ReplaceTag(TargetRange, "[Completion Date]", CompDate)
    Call ReplaceTag(TargetRange, "[CertificateID]", CertID)
    Call ReplaceTag(TargetRange, "[CertificatelD]", CertID)
End Sub
