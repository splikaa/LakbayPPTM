Attribute VB_Name = "modVbeBootstrap"
Option Explicit

' =============================================================================
' Module: modVbeBootstrap
' Purpose: Imports class modules and standard .bas modules, builds all 7
'          Lakbay-styled MSForms UserForms with vertical-middle inputs and
'          aligned headers, wires slide code-behind, and exports .frm/.frx.
' =============================================================================

Public Sub RunBootstrapInstall()
    InstallAllLakbayVbaComponents ""
End Sub

Public Sub RebuildAllUserFormsInPlace()
    Dim vbp As Object
    Dim baseDir As String
    Dim expDir As String
    Dim frmNames As Variant, fName As Variant

    On Error GoTo ErrHandler
    baseDir = ActivePresentation.Path & "\..\exports\vba_src"
    Set vbp = ActivePresentation.VBProject

    BuildFrmTravelInput vbp, baseDir & "\forms\frmTravelInput.vba"
    BuildFrmDatePicker vbp, baseDir & "\forms\frmDatePicker.vba"
    BuildFrmMyAccount vbp, baseDir & "\forms\frmMyAccount.vba"
    BuildFrmInquiryManager vbp, baseDir & "\forms\frmInquiryManager.vba"
    BuildFrmReservationManager vbp, baseDir & "\forms\frmReservationManager.vba"
    BuildFrmUserManager vbp, baseDir & "\forms\frmUserManager.vba"
    BuildFrmAdminCenter vbp, baseDir & "\forms\frmAdminCenter.vba"

    expDir = baseDir & "\forms_exported"
    EnsureDir expDir
    frmNames = Array("frmTravelInput", "frmDatePicker", "frmMyAccount", "frmInquiryManager", "frmReservationManager", "frmUserManager", "frmAdminCenter")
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
    Dim clsMods As Variant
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

    ' 1. Import/Replace helper class modules
    clsMods = Array("clsInputBoxFocus", "clsCalDayBtn")
    For Each mName In clsMods
        RemoveComponentIfExists vbp, CStr(mName)
        vbp.VBComponents.Import baseDir & "\" & CStr(mName) & ".cls"
    Next mName

    ' 2. Import/Replace all standard modules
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

    ' 3. Build all 7 Lakbay-styled UserForms with native Designer controls
    BuildFrmTravelInput vbp, baseDir & "\forms\frmTravelInput.vba"
    BuildFrmDatePicker vbp, baseDir & "\forms\frmDatePicker.vba"
    BuildFrmMyAccount vbp, baseDir & "\forms\frmMyAccount.vba"
    BuildFrmInquiryManager vbp, baseDir & "\forms\frmInquiryManager.vba"
    BuildFrmReservationManager vbp, baseDir & "\forms\frmReservationManager.vba"
    BuildFrmUserManager vbp, baseDir & "\forms\frmUserManager.vba"
    BuildFrmAdminCenter vbp, baseDir & "\forms\frmAdminCenter.vba"

    ' 4. Wire existing 6 Slide document code-behind modules (preserving ActiveX declarations)
    slideNames = Array("Slide20", "Slide43", "Slide46", "Slide49", "Slide51", "Slide56")
    For Each sName In slideNames
        ReplaceSlideCode vbp, CStr(sName), baseDir & "\slides\" & CStr(sName) & ".vba"
    Next sName

    ' 5. Export built native UserForms (.frm + .frx) to exports/vba_src/forms_exported/
    Dim expDir As String
    expDir = baseDir & "\forms_exported"
    EnsureDir expDir
    Dim frmNames As Variant, fName As Variant
    frmNames = Array("frmTravelInput", "frmDatePicker", "frmMyAccount", "frmInquiryManager", "frmReservationManager", "frmUserManager", "frmAdminCenter")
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
        Do While d.Controls.Count > 0 And guard < 300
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

Private Function AddInputBox(ByVal container As Object, ByVal nm As String, _
                             ByVal l As Single, ByVal t As Single, ByVal w As Single, _
                             Optional ByVal h As Single = 24!, _
                             Optional ByVal isMulti As Boolean = False, _
                             Optional ByVal isLocked As Boolean = False, _
                             Optional ByVal pwdChar As String = "") As Object
    Dim bgLbl As Object
    Dim c As Object
    Dim bgCol As Long

    bgCol = IIf(isLocked, RGB(255, 250, 241), RGB(255, 255, 255))

    Set bgLbl = container.Controls.Add("Forms.Label.1", "lblBg_" & nm, True)
    bgLbl.Caption = ""
    bgLbl.Left = l: bgLbl.Top = t: bgLbl.Width = w: bgLbl.Height = h
    bgLbl.BackStyle = 1
    bgLbl.BackColor = bgCol
    bgLbl.SpecialEffect = 0
    bgLbl.BorderStyle = 1
    bgLbl.BorderColor = RGB(201, 162, 77)

    Set c = container.Controls.Add("Forms.TextBox.1", nm, True)
    c.Font.Name = "Calibri": c.Font.Size = 10
    c.BackColor = bgCol
    c.ForeColor = RGB(43, 38, 34)
    c.SpecialEffect = 0
    c.BorderStyle = 0
    c.SelectionMargin = False
    If isMulti Then
        c.Left = l + 5!: c.Top = t + 4!: c.Width = w - 10!: c.Height = h - 8!
        c.MultiLine = True
        c.WordWrap = True
        c.ScrollBars = 2
    Else
        c.Left = l + 6!: c.Top = t + ((h - 14.5!) / 2!): c.Width = w - 12!: c.Height = 14.5!
    End If
    If isLocked Then c.Locked = True
    If Len(pwdChar) > 0 Then c.PasswordChar = pwdChar
    c.ZOrder 0
    Set AddInputBox = c
End Function

Private Function AddComboBoxBox(ByVal container As Object, ByVal nm As String, _
                                ByVal l As Single, ByVal t As Single, ByVal w As Single, _
                                Optional ByVal h As Single = 24!) As Object
    Dim bgLbl As Object
    Dim c As Object

    Set bgLbl = container.Controls.Add("Forms.Label.1", "lblBg_" & nm, True)
    bgLbl.Caption = ""
    bgLbl.Left = l: bgLbl.Top = t: bgLbl.Width = w: bgLbl.Height = h
    bgLbl.BackStyle = 1
    bgLbl.BackColor = RGB(255, 255, 255)
    bgLbl.SpecialEffect = 0
    bgLbl.BorderStyle = 1
    bgLbl.BorderColor = RGB(201, 162, 77)

    Set c = container.Controls.Add("Forms.ComboBox.1", nm, True)
    c.Left = l + 3!: c.Top = t + ((h - 17.5!) / 2!): c.Width = w - 5!: c.Height = 17.5!
    c.Font.Name = "Calibri": c.Font.Size = 10
    c.Style = 2 ' fmStyleDropDownList
    c.BackColor = RGB(255, 255, 255)
    c.ForeColor = RGB(43, 38, 34)
    c.SpecialEffect = 0
    c.BorderStyle = 0
    c.ZOrder 0
    Set AddComboBoxBox = c
End Function

Private Sub AddTableHeaderRow(ByVal container As Object, ByVal prefix As String, _
                              ByVal l As Single, ByVal t As Single, ByVal w As Single, _
                              ByVal headersArr As Variant, ByVal widthsArr As Variant)
    Dim bg As Object
    Dim i As Long
    Dim curX As Single
    Dim colW As Single
    Dim lbl As Object

    Set bg = container.Controls.Add("Forms.Label.1", "lblHdrBg_" & prefix, True)
    bg.Caption = ""
    bg.Left = l: bg.Top = t: bg.Width = w: bg.Height = 18!
    bg.BackStyle = 1
    bg.BackColor = RGB(243, 232, 210)
    bg.SpecialEffect = 0
    bg.BorderStyle = 1
    bg.BorderColor = RGB(201, 162, 77)

    curX = l + 4!
    For i = LBound(headersArr) To UBound(headersArr)
        colW = CSng(widthsArr(i))
        Set lbl = AddLbl(container, prefix & "_" & CStr(i), CStr(headersArr(i)), curX, t + 2.5!, colW - 2!, 13!, 8.5, True, "Calibri", RGB(107, 78, 46))
        lbl.WordWrap = False
        lbl.ZOrder 0
        curX = curX + colW
    Next i
End Sub

Private Function AddLst(ByVal container As Object, ByVal nm As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = container.Controls.Add("Forms.ListBox.1", nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    c.Font.Name = "Calibri": c.Font.Size = 9.5
    c.BackColor = RGB(255, 255, 255)
    c.ForeColor = RGB(43, 38, 34)
    c.SpecialEffect = 0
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
    c.SpecialEffect = 0
    c.BorderStyle = 1
    c.BorderColor = RGB(201, 162, 77)
    Set AddFra = c
End Function

' --- Form 1: frmTravelInput ---
Private Sub BuildFrmTravelInput(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim i As Long, colIdx As Long, rowIdx As Long, xPos As Single, yPos As Single
    Dim boxLbl As Object, tb As Object, cbo As Object, dateLbl As Object, dateBtn As Object

    Set uf = CreateFreshForm(vbp, "frmTravelInput", "Lakbay Voyage - Travel Details", 596, 390)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 600, 58, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 58, 600, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Travel Details", 22, 10, 500, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblSubtitle", "Complete the required fields below.", 22, 34, 500, 16, 9, False, "Calibri", RGB(233, 217, 188)

    For i = 1 To 8
        colIdx = (i - 1) Mod 2
        rowIdx = (i - 1) \ 2
        xPos = 22 + colIdx * 258
        yPos = 74 + rowIdx * 54
        AddLbl d, "lblF" & i, "Field " & i, xPos, yPos, 242, 14, 9, True, "Calibri", RGB(107, 78, 46)

        Set boxLbl = d.Controls.Add("Forms.Label.1", "lblBoxF" & i, True)
        boxLbl.Caption = ""
        boxLbl.Left = xPos: boxLbl.Top = yPos + 16: boxLbl.Width = 242: boxLbl.Height = 24
        boxLbl.BackStyle = 1
        boxLbl.BackColor = RGB(255, 255, 255)
        boxLbl.SpecialEffect = 0
        boxLbl.BorderStyle = 1
        boxLbl.BorderColor = RGB(201, 162, 77)

        Set tb = d.Controls.Add("Forms.TextBox.1", "txtF" & i, True)
        tb.Left = xPos + 6: tb.Top = yPos + 21.25: tb.Width = 230: tb.Height = 14.5
        tb.Font.Name = "Calibri": tb.Font.Size = 10
        tb.BackColor = RGB(255, 255, 255): tb.ForeColor = RGB(43, 38, 34)
        tb.SpecialEffect = 0: tb.BorderStyle = 0: tb.SelectionMargin = False

        Set cbo = d.Controls.Add("Forms.ComboBox.1", "cboF" & i, True)
        cbo.Left = xPos + 3: cbo.Top = yPos + 19.5: cbo.Width = 237: cbo.Height = 17.5
        cbo.Font.Name = "Calibri": cbo.Font.Size = 10
        cbo.Style = 2: cbo.BackColor = RGB(255, 255, 255): cbo.ForeColor = RGB(43, 38, 34)
        cbo.SpecialEffect = 0: cbo.BorderStyle = 0

        Set dateLbl = AddLbl(d, "lblDateVal" & i, "", xPos + 7, yPos + 21.25, 188, 14.5, 10, False, "Calibri", RGB(43, 38, 34))
        dateLbl.WordWrap = False
        Set dateBtn = AddBtn(d, "cmdDate" & i, "Pick", xPos + 199, yPos + 17.5, 41.5, 21, RGB(143, 106, 42), RGB(255, 255, 255))
        dateBtn.Font.Size = 8.5
    Next i

    AddLbl d, "lblFooterDivider", "", 0, 300, 600, 1, 8, False, "Calibri", RGB(233, 217, 188), RGB(233, 217, 188)
    AddLbl d, "lblFooterBg", "", 0, 301, 600, 52, 8, False, "Calibri", RGB(251, 241, 221), RGB(251, 241, 221)
    AddLbl d, "lblNotice", "", 22, 313, 260, 28, 8.5, False, "Calibri", RGB(112, 96, 78)
    AddBtn d, "cmdSubmit", "Submit", 298, 312, 124, 28, RGB(143, 106, 42), RGB(255, 255, 255)
    AddBtn d, "cmdCancel", "Cancel", 432, 312, 90, 28, RGB(255, 255, 255), RGB(43, 38, 34)

    LoadFormCode uf, codePath
End Sub

' --- Form 2: frmDatePicker ---
Private Sub BuildFrmDatePicker(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim colIdx As Long, rowIdx As Long, idx As Long
    Dim dowNames As Variant
    Dim btn As Object

    Set uf = CreateFreshForm(vbp, "frmDatePicker", "Lakbay Voyage - Select Date", 326, 342)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 330, 52, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 52, 330, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Select Date", 14, 8, 286, 20, 12.5, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblSubtitle", "Calendar", 14, 29, 286, 15, 9, False, "Calibri", RGB(233, 217, 188)

    AddBtn d, "cmdPrevMonth", "<", 15, 62, 26, 24, RGB(251, 241, 221), RGB(43, 38, 34)
    AddComboBoxBox d, "cboMonth", 47, 62, 130, 24
    AddComboBoxBox d, "cboYear", 183, 62, 84, 24
    AddBtn d, "cmdNextMonth", ">", 273, 62, 26, 24, RGB(251, 241, 221), RGB(43, 38, 34)

    dowNames = Array("Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat")
    For colIdx = 0 To 6
        Set btn = AddLbl(d, "lblDow" & (colIdx + 1), CStr(dowNames(colIdx)), 15 + colIdx * 41, 92, 38, 15, 8.5, True, "Calibri", RGB(107, 78, 46))
        btn.TextAlign = 2
    Next colIdx

    idx = 0
    For rowIdx = 0 To 5
        For colIdx = 0 To 6
            idx = idx + 1
            Set btn = AddBtn(d, "cmdDay" & idx, CStr(idx), 15 + colIdx * 41, 110 + rowIdx * 25, 38, 22, RGB(255, 255, 255), RGB(43, 38, 34))
            btn.Font.Size = 9
            btn.Font.Bold = False
        Next colIdx
    Next rowIdx

    AddLbl d, "lblFooterDivider", "", 0, 266, 330, 1, 8, False, "Calibri", RGB(233, 217, 188), RGB(233, 217, 188)
    AddLbl d, "lblFooterBg", "", 0, 267, 330, 44, 8, False, "Calibri", RGB(251, 241, 221), RGB(251, 241, 221)
    AddBtn d, "cmdToday", "Today", 15, 276, 68, 25, RGB(143, 106, 42), RGB(255, 255, 255)
    AddBtn d, "cmdClear", "Clear", 159, 276, 66, 25, RGB(255, 255, 255), RGB(43, 38, 34)
    AddBtn d, "cmdCancel", "Cancel", 231, 276, 68, 25, RGB(255, 255, 255), RGB(43, 38, 34)

    LoadFormCode uf, codePath
End Sub

' --- Form 3: frmMyAccount ---
Private Sub BuildFrmMyAccount(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim f1 As Object, f2 As Object, f3 As Object

    Set uf = CreateFreshForm(vbp, "frmMyAccount", "Lakbay Voyage - My Account", 740, 494)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 744, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 744, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "My Account", 16, 8, 520, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblUserMeta", "", 16, 32, 696, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddBtn d, "cmdTabInq", "My Inquiries", 16, 66, 118, 26, RGB(143, 106, 42), RGB(255, 255, 255)
    AddBtn d, "cmdTabRes", "My Reservations", 140, 66, 130, 26, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdTabProf", "My Profile", 276, 66, 104, 26, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdRefresh", "Refresh", 544, 66, 80, 26, RGB(251, 241, 221), RGB(43, 38, 34)
    AddBtn d, "cmdClose", "Close", 632, 66, 80, 26, RGB(251, 241, 221), RGB(43, 38, 34)

    ' Frame 1: My Inquiries
    Set f1 = AddFra(d, "fraInquiries", "My Inquiries", 16, 100, 696, 348)
    AddTableHeaderRow f1, "hdrInq", 12, 20, 672, Array("Reference", "Submitted", "Category", "Subject", "Status"), Array(96, 82, 112, 268, 94)
    AddLst f1, "lstInquiries", 12, 38, 672, 128
    AddLbl f1, "lblInqDetLbl", "Inquiry Details", 12, 174, 672, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox f1, "txtInqDetails", 12, 190, 672, 108, True, True
    AddBtn f1, "cmdNewInquiry", "Submit New Inquiry", 536, 308, 148, 28

    ' Frame 2: My Reservations
    Set f2 = AddFra(d, "fraReservations", "My Reservations", 16, 100, 696, 348)
    AddTableHeaderRow f2, "hdrRes", 12, 20, 672, Array("Reference", "Category", "Service", "Date", "Booking", "Payment"), Array(96, 112, 192, 74, 86, 92)
    AddLst f2, "lstReservations", 12, 38, 672, 128
    AddLbl f2, "lblResDetLbl", "Reservation Details", 12, 174, 672, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox f2, "txtResDetails", 12, 190, 672, 108, True, True
    AddBtn f2, "cmdPaySelected", "Pay Selected Reservation", 516, 308, 168, 28

    ' Frame 3: My Profile
    Set f3 = AddFra(d, "fraProfile", "Profile", 16, 100, 696, 348)
    AddLbl f3, "lblP1", "Account", 18, 26, 318, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox f3, "txtProfUsername", 18, 42, 318, 24, False, True
    AddLbl f3, "lblP2", "Full Name *", 356, 26, 318, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox f3, "txtProfFullName", 356, 42, 318, 24
    AddLbl f3, "lblP3", "Email Address *", 18, 82, 318, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox f3, "txtProfEmail", 18, 98, 318, 24
    AddLbl f3, "lblP4", "Contact Number *", 356, 82, 318, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox f3, "txtProfContact", 356, 98, 318, 24
    AddLbl f3, "lblP5", "New Password (Optional, min 6 chars)", 18, 138, 318, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox f3, "txtProfNewPwd", 18, 154, 318, 24, False, False, "*"
    AddLbl f3, "lblP6", "Confirm New Password", 356, 138, 318, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox f3, "txtProfConfirmPwd", 356, 154, 318, 24, False, False, "*"
    AddBtn f3, "cmdSaveProfile", "Save Changes", 18, 202, 174, 28

    LoadFormCode uf, codePath
End Sub

' --- Form 4: frmInquiryManager ---
Private Sub BuildFrmInquiryManager(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object

    Set uf = CreateFreshForm(vbp, "frmInquiryManager", "Lakbay Voyage - Inquiry Queue", 780, 532)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 784, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 784, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Inquiry Queue", 16, 8, 520, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblRoleBanner", "", 16, 32, 736, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddLbl d, "lblS", "Search:", 16, 71.5, 40, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtSearch", 58, 66, 186, 24
    AddLbl d, "lblSt", "Status:", 254, 71.5, 40, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddComboBoxBox d, "cboStatusFilter", 296, 66, 130, 24
    AddLbl d, "lblCat", "Category:", 436, 71.5, 52, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddComboBoxBox d, "cboCatFilter", 490, 66, 158, 24
    AddBtn d, "cmdSearch", "Filter", 658, 66, 94, 24

    AddLbl d, "lblCount", "0 inquiries", 16, 98, 360, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddTableHeaderRow d, "hdrInqMgr", 16, 116, 736, Array("Reference", "Customer", "Category", "Subject", "Submitted", "Status"), Array(96, 124, 104, 214, 76, 102)
    AddLst d, "lstInquiries", 16, 134, 736, 124

    AddLbl d, "lblDet", "Inquiry Details", 16, 266, 412, 15, 9.5, True, "Georgia", RGB(43, 38, 34)
    AddInputBox d, "txtDetails", 16, 284, 412, 156, True, True

    AddLbl d, "lblNotes", "Internal Staff Notes", 442, 266, 310, 15, 9.5, True, "Georgia", RGB(107, 78, 46)
    AddInputBox d, "txtNotesHistory", 442, 284, 310, 92, True, True
    AddLbl d, "lblNewNote", "New Note", 442, 381, 310, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtNewNote", 442, 396, 310, 24
    AddBtn d, "cmdAddNote", "Add Internal Note", 620, 424, 132, 24, RGB(107, 78, 46), RGB(255, 255, 255)

    AddBtn d, "cmdInReview", "Mark In Review", 16, 458, 104, 28
    AddBtn d, "cmdNeedInfo", "Request Info", 128, 458, 98, 28, RGB(184, 115, 20), RGB(255, 255, 255)
    AddBtn d, "cmdApprove", "Approve", 234, 458, 90, 28, RGB(91, 122, 83), RGB(255, 255, 255)
    AddBtn d, "cmdReject", "Reject", 332, 458, 84, 28, RGB(158, 59, 51), RGB(255, 255, 255)
    AddBtn d, "cmdCloseInq", "Close Inquiry", 424, 458, 96, 28, RGB(107, 78, 46), RGB(255, 255, 255)
    AddBtn d, "cmdCloseForm", "Exit", 666, 458, 86, 28, RGB(251, 241, 221), RGB(43, 38, 34)

    LoadFormCode uf, codePath
End Sub

' --- Form 5: frmReservationManager ---
Private Sub BuildFrmReservationManager(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim fRes As Object, fPay As Object

    Set uf = CreateFreshForm(vbp, "frmReservationManager", "Lakbay Voyage - Reservations & Payments", 820, 544)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 824, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 824, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Reservations & Payments", 16, 8, 540, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblRoleBanner", "", 16, 32, 776, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddBtn d, "cmdModeRes", "Reservations", 16, 64, 120, 26
    AddBtn d, "cmdModePay", "Payments", 142, 64, 112, 26, RGB(233, 217, 188), RGB(43, 38, 34)
    AddLbl d, "lblCount", "", 268, 70, 340, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddBtn d, "cmdRefresh", "Refresh", 622, 64, 82, 26, RGB(251, 241, 221), RGB(43, 38, 34)
    AddBtn d, "cmdCloseForm", "Close", 712, 64, 80, 26, RGB(251, 241, 221), RGB(43, 38, 34)

    AddLbl d, "lblS", "Search:", 16, 103.5, 40, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtSearch", 58, 98, 168, 24
    AddLbl d, "lblCat", "Category:", 236, 103.5, 50, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddComboBoxBox d, "cboCatFilter", 288, 98, 134, 24
    AddLbl d, "lblBk", "Booking:", 432, 103.5, 44, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddComboBoxBox d, "cboStatusFilter", 478, 98, 108, 24
    AddLbl d, "lblPy", "Payment:", 596, 103.5, 48, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddComboBoxBox d, "cboPayFilter", 646, 98, 84, 24
    AddBtn d, "cmdSearch", "Apply", 738, 98, 54, 24

    ' Reservations Frame
    Set fRes = AddFra(d, "fraReservations", "Reservations", 16, 128, 776, 374)
    AddTableHeaderRow fRes, "hdrResMgr", 12, 18, 752, Array("Reference", "Guest", "Category", "Service", "Date", "Booking", "Payment"), Array(94, 118, 110, 166, 68, 82, 94)
    AddLst fRes, "lstReservations", 12, 36, 752, 112

    AddLbl fRes, "lblResDetHdr", "Reservation Details", 12, 154, 438, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fRes, "txtResDetails", 12, 170, 438, 154, True, True

    AddLbl fRes, "lblRN", "Internal Staff Notes", 462, 154, 302, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fRes, "txtResNotes", 462, 170, 302, 82, True, True
    AddLbl fRes, "lblNewRN", "New Note", 462, 258, 302, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fRes, "txtNewResNote", 462, 274, 302, 24
    AddBtn fRes, "cmdAddResNote", "Add Note", 644, 302, 120, 24, RGB(107, 78, 46), RGB(255, 255, 255)

    AddBtn fRes, "cmdUnderReview", "Under Review", 12, 334, 96, 28
    AddBtn fRes, "cmdCheckIn", "Check-In", 114, 334, 78, 28
    AddBtn fRes, "cmdCheckOut", "Check-Out", 198, 334, 82, 28, RGB(107, 78, 46), RGB(255, 255, 255)
    AddBtn fRes, "cmdConfirm", "Confirm", 448, 334, 102, 28, RGB(91, 122, 83), RGB(255, 255, 255)
    AddBtn fRes, "cmdReject", "Reject", 556, 334, 96, 28, RGB(158, 59, 51), RGB(255, 255, 255)
    AddBtn fRes, "cmdCancelRes", "Cancel", 658, 334, 106, 28, RGB(107, 78, 46), RGB(255, 255, 255)

    ' Payments Frame
    Set fPay = AddFra(d, "fraPayments", "Payments", 16, 128, 776, 374)
    AddTableHeaderRow fPay, "hdrPayMgr", 12, 18, 752, Array("Payment Ref", "Booking Ref", "Guest", "Method", "Transaction Ref", "Amount", "Status"), Array(94, 94, 118, 82, 128, 82, 134)
    AddLst fPay, "lstPayments", 12, 36, 752, 124
    AddLbl fPay, "lblPayDetHdr", "Payment Details", 12, 166, 752, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fPay, "txtPayDetails", 12, 182, 752, 104, True, True
    AddLbl fPay, "lblVN", "Verification Notes:", 12, 297.5, 104, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fPay, "txtPayVerifyNote", 120, 292, 644, 24
    AddBtn fPay, "cmdPayPaid", "Verify Paid", 12, 334, 118, 28, RGB(91, 122, 83), RGB(255, 255, 255)
    AddBtn fPay, "cmdPayFailed", "Mark Failed", 138, 334, 114, 28, RGB(158, 59, 51), RGB(255, 255, 255)
    AddBtn fPay, "cmdPayRefund", "Mark Refunded", 260, 334, 126, 28, RGB(184, 115, 20), RGB(255, 255, 255)

    LoadFormCode uf, codePath
End Sub

' --- Form 6: frmUserManager ---
Private Sub BuildFrmUserManager(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim chk As Object

    Set uf = CreateFreshForm(vbp, "frmUserManager", "Lakbay Voyage - User & Role Management", 780, 516)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 784, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 784, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "User & Role Management", 16, 8, 500, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblSubtitle", "Manage accounts, roles, and access.", 16, 32, 736, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddLbl d, "lblS", "Search:", 16, 71.5, 40, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtSearch", 58, 66, 190, 24
    AddLbl d, "lblR", "Role:", 258, 71.5, 32, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddComboBoxBox d, "cboRoleFilter", 292, 66, 130, 24
    AddBtn d, "cmdSearch", "Filter", 430, 66, 76, 24
    AddBtn d, "cmdNewUser", "+ New User", 554, 66, 104, 24, RGB(91, 122, 83), RGB(255, 255, 255)
    AddBtn d, "cmdClose", "Close", 666, 66, 86, 24, RGB(251, 241, 221), RGB(43, 38, 34)

    AddLbl d, "lblCount", "", 16, 98, 360, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddTableHeaderRow d, "hdrUsrMgr", 16, 116, 736, Array("User ID", "Full Name", "Username", "Email", "Role", "Status"), Array(78, 154, 96, 196, 94, 96)
    AddLst d, "lstUsers", 16, 134, 736, 128

    AddLbl d, "lblEditorMode", "Account Details", 16, 272, 420, 16, 10, True, "Georgia", RGB(43, 38, 34)
    AddLbl d, "lblU1", "Full Name *", 16, 294, 234, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtFullName", 16, 310, 234, 24
    AddLbl d, "lblU2", "Email Address *", 267, 294, 234, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtEmail", 267, 310, 234, 24
    AddLbl d, "lblU3", "Contact Number *", 518, 294, 234, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtContact", 518, 310, 234, 24

    AddLbl d, "lblU4", "Username *", 16, 346, 234, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtUsername", 16, 362, 234, 24
    AddLbl d, "lblU5", "Assigned Role *", 267, 346, 234, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddComboBoxBox d, "cboRole", 267, 362, 234, 24

    Set chk = d.Controls.Add("Forms.CheckBox.1", "chkActive", True)
    chk.Caption = "Account Active"
    chk.Left = 518: chk.Top = 365: chk.Width = 160: chk.Height = 20
    chk.Font.Name = "Calibri": chk.Font.Size = 9.5: chk.Font.Bold = True
    chk.BackStyle = 0: chk.ForeColor = RGB(43, 38, 34)

    AddLbl d, "lblPwdHint", "Password:", 16, 398, 340, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox d, "txtPassword", 16, 414, 300, 24, False, False, "*"
    AddBtn d, "cmdSave", "Save User Changes", 578, 412, 174, 28

    LoadFormCode uf, codePath
End Sub

' --- Form 7: frmAdminCenter ---
Private Sub BuildFrmAdminCenter(ByVal vbp As Object, ByVal codePath As String)
    Dim uf As Object, d As Object
    Dim fRep As Object, fAud As Object, fSet As Object, fCat As Object

    Set uf = CreateFreshForm(vbp, "frmAdminCenter", "Lakbay Voyage - Operations & Administration", 780, 524)
    Set d = uf.Designer

    AddLbl d, "lblHeaderBg", "", 0, 0, 784, 54, 10, False, "Calibri", RGB(255, 255, 255), RGB(54, 43, 34)
    AddLbl d, "lblHeaderAccent", "", 0, 54, 784, 2.5, 8, False, "Calibri", RGB(201, 162, 77), RGB(201, 162, 77)
    AddLbl d, "lblTitle", "Operations & Administration", 16, 8, 580, 22, 14, True, "Georgia", RGB(255, 255, 255)
    AddLbl d, "lblRoleBanner", "", 16, 32, 736, 16, 9, False, "Calibri", RGB(233, 217, 188)

    AddBtn d, "cmdTabReports", "Reports & Stats", 16, 64, 124, 26
    AddBtn d, "cmdTabAudit", "Audit Logs", 146, 64, 108, 26, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdTabSettings", "System Settings", 260, 64, 122, 26, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdTabCatalog", "Reference Data", 388, 64, 120, 26, RGB(233, 217, 188), RGB(43, 38, 34)
    AddBtn d, "cmdClose", "Close", 672, 64, 80, 26, RGB(251, 241, 221), RGB(43, 38, 34)

    ' Reports Frame
    Set fRep = AddFra(d, "fraReports", "Operational Summary", 16, 98, 736, 382)
    AddInputBox fRep, "txtReportBody", 12, 20, 712, 310, True, True
    fRep.Controls("txtReportBody").Font.Name = "Consolas"
    fRep.Controls("txtReportBody").Font.Size = 9
    AddBtn fRep, "cmdRefreshReport", "Refresh Stats", 12, 340, 122, 28, RGB(251, 241, 221), RGB(43, 38, 34)
    AddBtn fRep, "cmdExportReport", "Export TXT & CSV Report", 544, 340, 180, 28

    ' Audit Logs Frame
    Set fAud = AddFra(d, "fraAudit", "Audit Trail", 16, 98, 736, 382)
    AddLbl fAud, "lblAS", "Search:", 12, 27.5, 42, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fAud, "txtAuditSearch", 56, 22, 250, 24
    AddLbl fAud, "lblAR", "Actor Role:", 318, 27.5, 62, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddComboBoxBox fAud, "cboAuditRole", 384, 22, 146, 24
    AddBtn fAud, "cmdAuditSearch", "Filter Logs", 540, 22, 100, 24
    AddLbl fAud, "lblAuditCount", "", 12, 54, 360, 14, 8.5, True, "Calibri", RGB(107, 78, 46)
    AddTableHeaderRow fAud, "hdrAud", 12, 72, 712, Array("Audit ID", "Timestamp", "User", "Role", "Action", "Details"), Array(72, 114, 76, 76, 124, 230)
    AddLst fAud, "lstAudit", 12, 90, 712, 278

    ' System Settings Frame
    Set fSet = AddFra(d, "fraSettings", "System Settings", 16, 98, 736, 382)
    AddLbl fSet, "lblS1", "Company Name *", 16, 26, 342, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fSet, "txtSetCompany", 16, 42, 342, 24
    AddLbl fSet, "lblS2", "Contact Email *", 378, 26, 342, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fSet, "txtSetEmail", 378, 42, 342, 24
    AddLbl fSet, "lblS3", "Contact Phone", 16, 82, 342, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fSet, "txtSetPhone", 16, 98, 342, 24
    AddLbl fSet, "lblS4", "Office Address", 378, 82, 342, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fSet, "txtSetAddress", 378, 98, 342, 24
    AddLbl fSet, "lblS5", "Office Hours", 16, 138, 342, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fSet, "txtSetHours", 16, 154, 342, 24
    AddLbl fSet, "lblS6", "Default Tax / Service Fee (%)", 378, 138, 342, 14, 9, True, "Calibri", RGB(107, 78, 46)
    AddInputBox fSet, "txtSetTax", 378, 154, 140, 24
    AddBtn fSet, "cmdSaveSettings", "Save Settings", 16, 206, 150, 28
    AddBtn fSet, "cmdBackupNow", "Create Backup Now", 178, 206, 174, 28, RGB(107, 78, 46), RGB(255, 255, 255)

    ' Reference Data Catalog Frame
    Set fCat = AddFra(d, "fraCatalog", "Reference Catalog", 16, 98, 736, 382)
    AddInputBox fCat, "txtCatalogView", 12, 20, 712, 310, True, True
    fCat.Controls("txtCatalogView").Font.Name = "Consolas"
    fCat.Controls("txtCatalogView").Font.Size = 9
    AddBtn fCat, "cmdAddHotel", "+ Add Partner Hotel", 560, 340, 164, 28, RGB(91, 122, 83), RGB(255, 255, 255)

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
