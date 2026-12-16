Attribute VB_Name = "modVbeBootstrap"
Option Explicit

' =============================================================================
' Module: modVbeBootstrap
' Purpose: Builds all 6 Lakbay-styled MSForms UserForms with native Designer
'          controls, imports all 23 standard .bas modules, wires the 6 existing
'          slide code-behind modules, and exports authentic .frm/.frx files.
' Note:    Uses late-bound VBProject objects (no VBIDE reference required).
'          Can be run once from PowerPoint VBE or automated when AccessVBOM=1.
' =============================================================================

Public Sub RunBootstrapInstall()
    InstallAllLakbayVbaComponents ""
End Sub

Public Sub RebuildAllSixUserFormsInPlace()
    Dim vbp As Object
    Dim baseDir As String
    Dim expDir As String
    Dim frmNames As Variant, fName As Variant

    On Error GoTo ErrHandler
    baseDir = ActivePresentation.Path & "\..\exports\vba_src"
    Set vbp = ActivePresentation.VBProject

    BuildFrmTravelInput vbp, baseDir & "\forms\frmTravelInput.vba"
    BuildFrmMyAccount vbp, baseDir & "\forms\frmMyAccount.vba"
    BuildFrmInquiryManager vbp, baseDir & "\forms\frmInquiryManager.vba"
    BuildFrmReservationManager vbp, baseDir & "\forms\frmReservationManager.vba"
    BuildFrmUserManager vbp, baseDir & "\forms\frmUserManager.vba"
    BuildFrmAdminCenter vbp, baseDir & "\forms\frmAdminCenter.vba"

    expDir = baseDir & "\forms_exported"
    EnsureDir expDir
    frmNames = Array("frmTravelInput", "frmMyAccount", "frmInquiryManager", "frmReservationManager", "frmUserManager", "frmAdminCenter")
    For Each fName In frmNames
        vbp.VBComponents(CStr(fName)).Export expDir & "\" & CStr(fName) & ".frm"
    Next fName
    Exit Sub
ErrHandler:
    MsgBox "VBE Rebuild Error: " & Err.Number & " - " & Err.Description, vbCritical, "Lakbay Voyage Bootstrap"
End Sub

Public Sub InstallAllLakbayVbaComponents(Optional ByVal srcRootPath As String = "")
    Dim vbp As Object
    Dim baseDir As String
    Dim mods As Variant
    Dim mName As Variant
    Dim slideNames As Variant
    Dim sName As Variant

    On Error GoTo ErrHandler
    If Len(Trim$(srcRootPath)) = 0 Then
        baseDir = ActivePresentation.Path & "\..\exports\vba_src"
    Else
        baseDir = srcRootPath
    End If

    Set vbp = ActivePresentation.VBProject

    ' 1. Import/Replace all standard modules
    mods = Array("modConstants", "modUtilities", "modValidation", "modReferenceNumbers", _
                 "modDataStorage", "modAuditLogs", "modRoles", "modAuthentication", _
                 "modUsers", "modNavigation", "modDashboard", "modMain", _
                 "modGuestInquiry", "modInquiryManagement", "modReservations", _
                 "modReservationManagement", "modPayments", "modTourPackages", _
                 "modAirline", "modMaritime", "modHotels", "modReports", "modQATests")

    For Each mName In mods
        RemoveComponentIfExists vbp, CStr(mName)
        vbp.VBComponents.Import baseDir & "\" & CStr(mName) & ".bas"
    Next mName

    ' 2. Build all 6 Lakbay-styled UserForms with native Designer controls
    BuildFrmTravelInput vbp, baseDir & "\forms\frmTravelInput.vba"
    BuildFrmMyAccount vbp, baseDir & "\forms\frmMyAccount.vba"
    BuildFrmInquiryManager vbp, baseDir & "\forms\frmInquiryManager.vba"
    BuildFrmReservationManager vbp, baseDir & "\forms\frmReservationManager.vba"
    BuildFrmUserManager vbp, baseDir & "\forms\frmUserManager.vba"
    BuildFrmAdminCenter vbp, baseDir & "\forms\frmAdminCenter.vba"

    ' 3. Wire existing 6 Slide document code-behind modules (preserving all ActiveX declarations)
    slideNames = Array("Slide20", "Slide43", "Slide46", "Slide49", "Slide51", "Slide56")
    For Each sName In slideNames
        ReplaceSlideCode vbp, CStr(sName), baseDir & "\slides\" & CStr(sName) & ".vba"
    Next sName

    ' 4. Export built native UserForms (.frm + .frx) to exports/vba_src/forms_exported/
    Dim expDir As String
    expDir = baseDir & "\forms_exported"
    EnsureDir expDir
    Dim frmNames As Variant, fName As Variant
    frmNames = Array("frmTravelInput", "frmMyAccount", "frmInquiryManager", "frmReservationManager", "frmUserManager", "frmAdminCenter")
    For Each fName In frmNames
        vbp.VBComponents(CStr(fName)).Export expDir & "\" & CStr(fName) & ".frm"
    Next fName

    Exit Sub
ErrHandler:
    MsgBox "VBE Install Error: " & Err.Number & " - " & Err.Description, vbCritical, "Lakbay Voyage Bootstrap"
End Sub

Private Sub RemoveComponentIfExists(ByVal vbp As Object, ByVal compName As String)
    Dim c As Object
    On Error Resume Next
    Set c = vbp.VBComponents(compName)
    If Not c Is Nothing Then
        vbp.VBComponents.Remove c
    End If
    On Error GoTo 0
End Sub

Private Sub ReplaceSlideCode(ByVal vbp As Object, ByVal slideCodeName As String, ByVal codeFilePath As String)
    Dim c As Object
    Dim cm As Object
    Dim codeTxt As String

    On Error Resume Next
    Set c = vbp.VBComponents(slideCodeName)
    On Error GoTo 0
    If c Is Nothing Then Exit Sub

    codeTxt = ReadPlainFile(codeFilePath)
    Set cm = c.CodeModule
    If cm.CountOfLines > 0 Then
        cm.DeleteLines 1, cm.CountOfLines
    End If
    cm.AddFromString codeTxt
End Sub

Private Function CreateFreshForm(ByVal vbp As Object, ByVal formName As String, ByVal capText As String, _
                                 ByVal w As Single, ByVal h As Single) As Object
    Dim uf As Object
    Dim d As Object
    Dim guard As Long

    On Error Resume Next
    Set uf = vbp.VBComponents(formName)
    On Error GoTo 0

    If uf Is Nothing Then
        Set uf = vbp.VBComponents.Add(3) ' vbext_ct_MSForm
        uf.Properties("Name") = formName
    Else
        Set d = uf.Designer
        On Error Resume Next
        Do While d.Controls.Count > 0 And guard < 200
            guard = guard + 1
            d.Controls.Remove d.Controls(0).Name
        Loop
        On Error GoTo 0
    End If

    uf.Properties("Caption") = capText
    uf.Properties("Width") = w
    uf.Properties("Height") = h
    uf.Properties("StartUpPosition") = 0
    uf.Properties("BackColor") = RGB(255, 249, 238)
    Set CreateFreshForm = uf
End Function

Private Sub LoadFormCode(ByVal uf As Object, ByVal codeFilePath As String)
    Dim cm As Object
    Set cm = uf.CodeModule
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
    cm.AddFromString ReadPlainFile(codeFilePath)
End Sub

Private Function AddLbl(ByVal container As Object, ByVal nm As String, ByVal cap As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                        Optional ByVal fSize As Single = 9.5, Optional ByVal isBold As Boolean = False, _
                        Optional ByVal fName As String = "Calibri", Optional ByVal fg As Long = -1, _
                        Optional ByVal bg As Long = -1) As Object
    Dim c As Object
    Set c = container.Controls.Add("Forms.Label.1", nm, True)
    c.Caption = cap
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    c.Font.Name = fName: c.Font.Size = fSize: c.Font.Bold = isBold
    c.ForeColor = IIf(fg >= 0, fg, RGB(43, 38, 34))
    c.WordWrap = True
    If bg >= 0 Then
        c.BackStyle = 1
        c.BackColor = bg
    Else
        c.BackStyle = 0
    End If
    Set AddLbl = c
End Function

Private Function AddTxt(ByVal container As Object, ByVal nm As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                        Optional ByVal isMulti As Boolean = False, Optional ByVal isLocked As Boolean = False, _
                        Optional ByVal pwdChar As String = "") As Object
    Dim c As Object
    Set c = container.Controls.Add("Forms.TextBox.1", nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    c.Font.Name = "Calibri": c.Font.Size = 10
    c.BackColor = IIf(isLocked, RGB(255, 250, 241), RGB(255, 255, 255))
    c.ForeColor = RGB(43, 38, 34)
    c.SpecialEffect = 0 ' fmSpecialEffectFlat
    c.BorderStyle = 1
    c.BorderColor = RGB(201, 162, 77)
    c.SelectionMargin = False
    If isMulti Then
        c.MultiLine = True
        c.WordWrap = True
        c.ScrollBars = 2 ' fmScrollBarsVertical
    End If
    If isLocked Then c.Locked = True
    If Len(pwdChar) > 0 Then c.PasswordChar = pwdChar
    Set AddTxt = c
End Function

Private Function AddCbo(ByVal container As Object, ByVal nm As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = container.Controls.Add("Forms.ComboBox.1", nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    c.Font.Name = "Calibri": c.Font.Size = 10
    c.Style = 2 ' fmStyleDropDownList
    c.BackColor = RGB(255, 255, 255)
    c.ForeColor = RGB(43, 38, 34)
    c.SpecialEffect = 0 ' fmSpecialEffectFlat
    c.BorderStyle = 1
    c.BorderColor = RGB(201, 162, 77)
    Set AddCbo = c
End Function

Private Function AddLst(ByVal container As Object, ByVal nm As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = container.Controls.Add("Forms.ListBox.1", nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    c.Font.Name = "Calibri": c.Font.Size = 9
    c.BackColor = RGB(255, 255, 255)
    c.ForeColor = RGB(43, 38, 34)
    c.SpecialEffect = 0 ' fmSpecialEffectFlat
    c.BorderStyle = 1
    c.BorderColor = RGB(201, 162, 77)
    Set AddLst = c
End Function

Private Function AddBtn(ByVal container As Object, ByVal nm As String, ByVal cap As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                        Optional ByVal bg As Long = -1, Optional ByVal fg As Long = -1) As Object
    Dim c As Object
    Set c = container.Controls.Add("Forms.CommandButton.1", nm, True)
    c.Caption = cap
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    c.Font.Name = "Calibri": c.Font.Size = 9.5: c.Font.Bold = True
    c.BackColor = IIf(bg >= 0, bg, RGB(143, 106, 42))
    c.ForeColor = IIf(fg >= 0, fg, RGB(255, 255, 255))
    c.TakeFocusOnClick = False
    Set AddBtn = c
End Function

Private Function AddFra(ByVal container As Object, ByVal nm As String, ByVal cap As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = container.Controls.Add("Forms.Frame.1", nm, True)
    c.Caption = cap
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    c.Font.Name = "Georgia": c.Font.Size = 9.5: c.Font.Bold = True
    c.BackColor = RGB(255, 250, 241)
    c.ForeColor = RGB(107, 78, 46)
    c.SpecialEffect = 0 ' fmSpecialEffectFlat
    c.BorderStyle = 1
    c.BorderColor = RGB(201, 162, 77)
    Set AddFra = c
End Function

' --- Form 1: frmTravelInput ---
Private Sub BuildFrmTravelInput(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim i As Long, colIdx As Long, rowIdx As Long, xPos As Single, yPos As Single
    Set uf = CreateFreshForm(vbp, "frmTravelInput", "Lakbay Voyage - Travel Details", 516, 360)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 520, 58, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 58, 520, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Travel Details", 22, 10, 460, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblSubtitle", "Complete the required fields below.", 22, 34, 460, 16, 9, False, "Calibri", RGB(233, 217, 188)

    For i = 1 To 8
        colIdx = (i - 1) Mod 2
        rowIdx = (i - 1) \ 2
        xPos = 22 + colIdx * 238
        yPos = 74 + rowIdx * 50
        AddLbl d, "lblF" & i, "Field " & i, xPos, yPos, 222, 14, 9, True, "Calibri", RGB(107, 78, 46)
        AddTxt d, "txtF" & i, xPos, yPos + 16, 222, 21
    Next i
    AddCbo d, "cboMethod", 22, 90, 222, 21
    For i = 4 To 8
        AddCbo d, "cboF" & i, 22, 90, 222, 21
    Next i

    AddLbl d, "lblFooterDivider", "", 0, 276, 520, 1, 8, False, "Calibri", RGB(233, 217, 188), RGB(233, 217, 188)
    AddLbl d, "lblFooterBg", "", 0, 277, 520, 52, 8, False, "Calibri", RGB(251, 241, 221), RGB(251, 241, 221)
    AddLbl d, "lblNotice", "", 22, 289, 236, 28, 8.5, False, "Calibri", RGB(112, 96, 78)
    AddBtn d, "cmdSubmit", "Submit", 270, 288, 114, 28, RGB(143, 106, 42), RGB(255, 255, 255)
    AddBtn d, "cmdCancel", "Cancel", 394, 288, 88, 28, RGB(255, 255, 255), RGB(43, 38, 34)

    LoadFormCode uf, codePath
End Sub

' --- Form 2: frmMyAccount ---
Private Sub BuildFrmMyAccount(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim f1 As Object, f2 As Object, f3 As Object
    Set uf = CreateFreshForm(vbp, "frmMyAccount", "Lakbay Voyage - My Account", 660, 458)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 660, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 660, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "My Lakbay Voyage Account", 16, 8, 480, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblUserMeta", "", 16, 32, 616, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddBtn d, "cmdTabInq", "My Inquiries", 16, 66, 116, 26, RGB(143, 106, 42), RGB(255, 255, 255)
    AddBtn d, "cmdTabRes", "My Reservations", 138, 66, 126, 26, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdTabProf", "My Profile", 270, 66, 104, 26, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdRefresh", "Refresh", 468, 66, 78, 26, RGB(251, 241, 221), RGB(43, 38, 34)
    AddBtn d, "cmdClose", "Close", 552, 66, 80, 26, RGB(251, 241, 221), RGB(43, 38, 34)

    ' Frame 1: My Inquiries
    Set f1 = AddFra(d, "fraInquiries", "My Inquiry History (Live Status)", 16, 100, 616, 318)
    AddLbl f1, "lblInqHdr", "Ref No.              | Submitted    | Category         | Subject                             | Status", 12, 18, 592, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddLst f1, "lstInquiries", 12, 34, 592, 124
    AddLbl f1, "lblInqDetLbl", "Selected Inquiry Details (Internal staff notes are private and never displayed here):", 12, 164, 592, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddTxt f1, "txtInqDetails", 12, 180, 592, 92, True, True
    AddBtn f1, "cmdNewInquiry", "Submit New Inquiry", 456, 280, 148, 28

    ' Frame 2: My Reservations
    Set f2 = AddFra(d, "fraReservations", "My Reservations and Payment Status", 16, 100, 616, 318)
    AddLbl f2, "lblResHdr", "Ref No.             | Category          | Service                      | Date        | Booking    | Payment", 12, 18, 592, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddLst f2, "lstReservations", 12, 34, 592, 124
    AddLbl f2, "lblResDetLbl", "Selected Reservation Details:", 12, 164, 592, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddTxt f2, "txtResDetails", 12, 180, 592, 92, True, True
    AddBtn f2, "cmdPaySelected", "Pay Selected Reservation", 436, 280, 168, 28

    ' Frame 3: My Profile
    Set f3 = AddFra(d, "fraProfile", "Personal Profile Settings", 16, 100, 616, 318)
    AddLbl f3, "lblP1", "Account / Role", 18, 26, 280, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt f3, "txtProfUsername", 18, 42, 280, 21, False, True
    AddLbl f3, "lblP2", "Full Name *", 318, 26, 280, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt f3, "txtProfFullName", 318, 42, 280, 21
    AddLbl f3, "lblP3", "Email Address *", 18, 80, 280, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt f3, "txtProfEmail", 18, 96, 280, 21
    AddLbl f3, "lblP4", "Contact Number *", 318, 80, 280, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt f3, "txtProfContact", 318, 96, 280, 21
    AddLbl f3, "lblP5", "New Password (Optional, min 6 chars)", 18, 134, 280, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt f3, "txtProfNewPwd", 18, 150, 280, 21, False, False, "*"
    AddLbl f3, "lblP6", "Confirm New Password", 318, 134, 280, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt f3, "txtProfConfirmPwd", 318, 150, 280, 21, False, False, "*"
    AddBtn f3, "cmdSaveProfile", "Save Profile Changes", 18, 194, 172, 28

    LoadFormCode uf, codePath
End Sub

' --- Form 3: frmInquiryManager ---
Private Sub BuildFrmInquiryManager(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Set uf = CreateFreshForm(vbp, "frmInquiryManager", "Lakbay Voyage - Staff Inquiry Management", 708, 492)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 708, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 708, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Customer Inquiry Management Queue", 16, 8, 460, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblRoleBanner", "", 16, 32, 664, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddLbl d, "lblS", "Search:", 16, 69, 40, 15, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt d, "txtSearch", 58, 66, 168, 21
    AddLbl d, "lblSt", "Status:", 236, 69, 38, 15, 9, True, "Calibri", RGB(107, 78, 46)
    AddCbo d, "cboStatusFilter", 276, 66, 118, 21
    AddLbl d, "lblCat", "Category:", 404, 69, 50, 15, 9, True, "Calibri", RGB(107, 78, 46)
    AddCbo d, "cboCatFilter", 456, 66, 128, 21
    AddBtn d, "cmdSearch", "Filter", 592, 65, 88, 23

    AddLbl d, "lblCount", "Showing 0 inquiries", 16, 94, 340, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddLst d, "lstInquiries", 16, 110, 664, 118

    AddLbl d, "lblDet", "Selected Inquiry Full Details", 16, 236, 368, 15, 9.5, True, "Georgia", RGB(43, 38, 34)
    AddTxt d, "txtDetails", 16, 253, 368, 145, True, True

    AddLbl d, "lblNotes", "Internal Staff Notes (Never Shown to Customer)", 398, 236, 282, 15, 9.5, True, "Georgia", RGB(107, 78, 46)
    AddTxt d, "txtNotesHistory", 398, 253, 282, 88, True, True
    AddTxt d, "txtNewNote", 398, 347, 282, 21
    AddBtn d, "cmdAddNote", "Add Internal Note", 548, 372, 132, 26, RGB(107, 78, 46), RGB(255, 255, 255)

    AddBtn d, "cmdInReview", "Mark In Review", 16, 412, 104, 28
    AddBtn d, "cmdNeedInfo", "Request Info", 128, 412, 98, 28, RGB(184, 115, 20), RGB(255, 255, 255)
    AddBtn d, "cmdApprove", "Approve", 234, 412, 90, 28, RGB(91, 122, 83), RGB(255, 255, 255)
    AddBtn d, "cmdReject", "Reject", 332, 412, 84, 28, RGB(158, 59, 51), RGB(255, 255, 255)
    AddBtn d, "cmdCloseInq", "Close Inquiry", 424, 412, 96, 28, RGB(107, 78, 46), RGB(255, 255, 255)
    AddBtn d, "cmdCloseForm", "Exit", 600, 412, 80, 28, RGB(251, 241, 221), RGB(43, 38, 34)

    LoadFormCode uf, codePath
End Sub

' --- Form 4: frmReservationManager ---
Private Sub BuildFrmReservationManager(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim fRes As Object, fPay As Object
    Set uf = CreateFreshForm(vbp, "frmReservationManager", "Lakbay Voyage - Reservations & Payments Console", 724, 506)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 724, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 724, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Reservation Management and Payment Verification", 16, 8, 520, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblRoleBanner", "", 16, 32, 680, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddBtn d, "cmdModeRes", "Reservations Queue", 16, 64, 138, 25
    AddBtn d, "cmdModePay", "Payment Verification", 160, 64, 144, 25, RGB(233, 217, 188), RGB(43, 38, 34)
    AddLbl d, "lblCount", "", 316, 69, 288, 15, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddBtn d, "cmdCloseForm", "Close", 616, 64, 80, 25, RGB(251, 241, 221), RGB(43, 38, 34)

    AddLbl d, "lblS", "Search:", 16, 99, 38, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddTxt d, "txtSearch", 56, 96, 128, 21
    AddLbl d, "lblCat", "Category:", 192, 99, 48, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddCbo d, "cboCatFilter", 242, 96, 114, 21
    AddLbl d, "lblBk", "Booking:", 364, 99, 44, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddCbo d, "cboStatusFilter", 410, 96, 98, 21
    AddLbl d, "lblPy", "Payment:", 516, 99, 46, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddCbo d, "cboPayFilter", 564, 96, 70, 21
    AddBtn d, "cmdSearch", "Apply", 640, 95, 56, 23

    ' Reservations Frame
    Set fRes = AddFra(d, "fraReservations", "Unified Travel Reservations (Tour, General, Airline, Maritime, Hotel)", 16, 124, 680, 342)
    AddLst fRes, "lstReservations", 12, 18, 656, 112
    AddTxt fRes, "txtResDetails", 12, 138, 394, 146, True, True
    AddLbl fRes, "lblRN", "Internal Staff Notes", 418, 138, 250, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddTxt fRes, "txtResNotes", 418, 154, 250, 74, True, True
    AddTxt fRes, "txtNewResNote", 418, 234, 250, 21
    AddBtn fRes, "cmdAddResNote", "Add Note", 548, 260, 120, 24, RGB(107, 78, 46), RGB(255, 255, 255)

    AddBtn fRes, "cmdUnderReview", "Under Review", 12, 298, 100, 28
    AddBtn fRes, "cmdCheckIn", "Check-In", 120, 298, 80, 28
    AddBtn fRes, "cmdCheckOut", "Check-Out", 208, 298, 82, 28, RGB(107, 78, 46), RGB(255, 255, 255)
    AddBtn fRes, "cmdConfirm", "Confirm Booking", 344, 298, 112, 28, RGB(91, 122, 83), RGB(255, 255, 255)
    AddBtn fRes, "cmdReject", "Reject", 464, 298, 90, 28, RGB(158, 59, 51), RGB(255, 255, 255)
    AddBtn fRes, "cmdCancelRes", "Cancel Booking", 562, 298, 106, 28, RGB(107, 78, 46), RGB(255, 255, 255)

    ' Payments Frame
    Set fPay = AddFra(d, "fraPayments", "Demonstration Payment Verification Queue", 16, 124, 680, 342)
    AddLst fPay, "lstPayments", 12, 18, 656, 124
    AddTxt fPay, "txtPayDetails", 12, 148, 656, 104, True, True
    AddLbl fPay, "lblVN", "Verification Notes:", 12, 265, 98, 16, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt fPay, "txtPayVerifyNote", 112, 262, 556, 21
    AddBtn fPay, "cmdPayPaid", "Verify as PAID", 12, 298, 128, 28, RGB(91, 122, 83), RGB(255, 255, 255)
    AddBtn fPay, "cmdPayFailed", "Mark FAILED", 148, 298, 116, 28, RGB(158, 59, 51), RGB(255, 255, 255)
    AddBtn fPay, "cmdPayRefund", "Mark REFUNDED", 272, 298, 128, 28, RGB(184, 115, 20), RGB(255, 255, 255)

    LoadFormCode uf, codePath
End Sub

' --- Form 5: frmUserManager ---
Private Sub BuildFrmUserManager(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim chk As Object
    Set uf = CreateFreshForm(vbp, "frmUserManager", "Lakbay Voyage - User and Role Administration", 686, 478)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 686, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 686, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "User Accounts and Role Management", 16, 8, 460, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblSubtitle", "Administrator Console: Create staff accounts, assign roles, and activate or deactivate users.", 16, 32, 642, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddLbl d, "lblS", "Search:", 16, 69, 40, 15, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt d, "txtSearch", 58, 66, 166, 21
    AddLbl d, "lblR", "Role:", 234, 69, 32, 15, 9, True, "Calibri", RGB(107, 78, 46)
    AddCbo d, "cboRoleFilter", 268, 66, 114, 21
    AddBtn d, "cmdSearch", "Filter", 390, 65, 74, 23
    AddBtn d, "cmdNewUser", "+ New User", 472, 65, 98, 23, RGB(91, 122, 83), RGB(255, 255, 255)
    AddBtn d, "cmdClose", "Close", 578, 65, 80, 23, RGB(251, 241, 221), RGB(43, 38, 34)

    AddLbl d, "lblCount", "", 16, 94, 340, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddLst d, "lstUsers", 16, 110, 642, 126

    AddLbl d, "lblEditorMode", "Account Details", 16, 244, 420, 16, 10, True, "Georgia", RGB(43, 38, 34)
    AddLbl d, "lblU1", "Full Name *", 16, 264, 204, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt d, "txtFullName", 16, 280, 204, 21
    AddLbl d, "lblU2", "Email Address *", 235, 264, 204, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt d, "txtEmail", 235, 280, 204, 21
    AddLbl d, "lblU3", "Contact Number *", 454, 264, 204, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt d, "txtContact", 454, 280, 204, 21

    AddLbl d, "lblU4", "Username *", 16, 312, 204, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt d, "txtUsername", 16, 328, 204, 21
    AddLbl d, "lblU5", "Assigned Role *", 235, 312, 204, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddCbo d, "cboRole", 235, 328, 204, 21

    Set chk = d.Controls.Add("Forms.CheckBox.1", "chkActive", True)
    chk.Caption = "Account Active"
    chk.Left = 454: chk.Top = 330: chk.Width = 150: chk.Height = 20
    chk.Font.Name = "Calibri": chk.Font.Size = 9.5: chk.Font.Bold = True
    chk.BackStyle = 0: chk.ForeColor = RGB(43, 38, 34)

    AddLbl d, "lblPwdHint", "Password:", 16, 362, 340, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt d, "txtPassword", 16, 378, 260, 21, False, False, "*"
    AddBtn d, "cmdSave", "Save User Changes", 484, 374, 174, 28

    LoadFormCode uf, codePath
End Sub

' --- Form 6: frmAdminCenter ---
Private Sub BuildFrmAdminCenter(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim fRep As Object, fAud As Object, fSet As Object, fCat As Object
    Set uf = CreateFreshForm(vbp, "frmAdminCenter", "Lakbay Voyage - Reports, Audit Logs & Administration", 708, 492)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 708, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 708, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Operations Reports, Audit Logs and System Administration", 16, 8, 580, 22, 13.5, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblRoleBanner", "", 16, 32, 664, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddBtn d, "cmdTabReports", "Reports & Stats", 16, 64, 122, 25
    AddBtn d, "cmdTabAudit", "Audit Logs", 144, 64, 104, 25, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdTabSettings", "System Settings", 254, 64, 118, 25, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdTabCatalog", "Reference Data", 378, 64, 114, 25, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdClose", "Close", 600, 64, 80, 25, RGB(251, 241, 221), RGB(43, 38, 34)

    ' Reports Frame
    Set fRep = AddFra(d, "fraReports", "Operational Statistics and Demo Revenue Summary", 16, 96, 664, 354)
    AddTxt fRep, "txtReportBody", 12, 18, 640, 284, True, True
    fRep.Controls("txtReportBody").Font.Name = "Consolas"
    fRep.Controls("txtReportBody").Font.Size = 9
    AddBtn fRep, "cmdRefreshReport", "Refresh Stats", 12, 312, 118, 28, RGB(251, 241, 221), RGB(43, 38, 34)
    AddBtn fRep, "cmdExportReport", "Export TXT & CSV Report", 472, 312, 180, 28

    ' Audit Logs Frame
    Set fAud = AddFra(d, "fraAudit", "System Audit Trail (Most Recent First)", 16, 96, 664, 354)
    AddLbl fAud, "lblAS", "Search:", 12, 25, 42, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt fAud, "txtAuditSearch", 56, 22, 226, 21
    AddLbl fAud, "lblAR", "Actor Role:", 292, 25, 62, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddCbo fAud, "cboAuditRole", 358, 22, 126, 21
    AddBtn fAud, "cmdAuditSearch", "Filter Logs", 492, 21, 96, 23
    AddLbl fAud, "lblAuditCount", "", 12, 50, 340, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddLst fAud, "lstAudit", 12, 66, 640, 274

    ' System Settings Frame
    Set fSet = AddFra(d, "fraSettings", "Lakbay Voyage System Settings (Administrator Only)", 16, 96, 664, 354)
    AddLbl fSet, "lblS1", "Company Name *", 16, 26, 304, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt fSet, "txtSetCompany", 16, 42, 304, 21
    AddLbl fSet, "lblS2", "Contact Email *", 336, 26, 304, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt fSet, "txtSetEmail", 336, 42, 304, 21
    AddLbl fSet, "lblS3", "Contact Phone", 16, 80, 304, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt fSet, "txtSetPhone", 16, 96, 304, 21
    AddLbl fSet, "lblS4", "Office Address", 336, 80, 304, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt fSet, "txtSetAddress", 336, 96, 304, 21
    AddLbl fSet, "lblS5", "Office Hours", 16, 134, 304, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt fSet, "txtSetHours", 16, 150, 304, 21
    AddLbl fSet, "lblS6", "Default Tax / Service Fee (%)", 336, 134, 304, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddTxt fSet, "txtSetTax", 336, 150, 120, 21
    AddBtn fSet, "cmdSaveSettings", "Save Settings", 16, 198, 146, 28
    AddBtn fSet, "cmdBackupNow", "Create Full Backup Now", 174, 198, 178, 28, RGB(107, 78, 46), RGB(255, 255, 255)

    ' Reference Data Catalog Frame
    Set fCat = AddFra(d, "fraCatalog", "Reference Data Catalog (Hotels, Flights, Vessels)", 16, 96, 664, 354)
    AddTxt fCat, "txtCatalogView", 12, 18, 640, 284, True, True
    fCat.Controls("txtCatalogView").Font.Name = "Consolas"
    fCat.Controls("txtCatalogView").Font.Size = 9
    AddBtn fCat, "cmdAddHotel", "+ Add Partner Hotel", 488, 312, 164, 28, RGB(91, 122, 83), RGB(255, 255, 255)

    LoadFormCode uf, codePath
End Sub

Private Function ReadPlainFile(ByVal filePath As String) As String
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile filePath
    ReadPlainFile = stm.ReadText(-1)
    stm.Close
    If Len(ReadPlainFile) > 0 Then
        If AscW(Left$(ReadPlainFile, 1)) = &HFEFF Then ReadPlainFile = Mid$(ReadPlainFile, 2)
    End If
End Function

Private Sub EnsureDir(ByVal dirPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(dirPath) Then fso.CreateFolder dirPath
End Sub
