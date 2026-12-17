VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTravelInput 
   Caption         =   "Lakbay Voyage - Travel Details"
   ClientHeight    =   7215
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11685
   OleObjectBlob   =   "frmTravelInput.frx":0000
End
Attribute VB_Name = "frmTravelInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' UserForm: frmTravelInput
' Purpose: Travel search, passenger/guest details, inquiry, auth, and
'          payment input modal with centered text, sorted search dropdowns,
'          and clickable calendar date pickers.
' =============================================================================

Public WasSubmitted As Boolean
Public OutField1 As String
Public OutField2 As String
Public OutField3 As String
Public OutField4 As String
Public OutField5 As String
Public OutField6 As String
Public OutField7 As String
Public OutField8 As String

Private Const SLOT_NONE As Long = 0
Private Const SLOT_TEXT As Long = 1
Private Const SLOT_DROPDOWN As Long = 2
Private Const SLOT_SEARCHABLE As Long = 3
Private Const SLOT_DATE As Long = 4

Private mMode As String
Private mSlotMode(1 To 8) As Long
Private mMasterChoices(1 To 8) As Variant
Private mDateValues(1 To 8) As String
Private mDateMin(1 To 8) As Date
Private mDateMax(1 To 8) As Date
Private mDateAllowClear(1 To 8) As Boolean
Private mSlotProxies(1 To 8) As clsInputBoxFocus
Private mFilteringCombo As Boolean

Private Sub UserForm_Initialize()
    Dim i As Long

    Me.BackColor = modConstants.LVColorIvory()
    lblHeaderBg.BackColor = modConstants.LVColorDarkEspresso()
    lblHeaderAccent.BackColor = modConstants.LVColorGoldBorder()
    lblTitle.ForeColor = modConstants.LVColorWhite()
    lblSubtitle.ForeColor = modConstants.LVColorSand()
    lblFooterDivider.BackColor = modConstants.LVColorSand()
    lblFooterBg.BackColor = modConstants.LVColorSoftSand()
    lblNotice.ForeColor = modConstants.LVColorMuted()

    cmdSubmit.BackColor = modConstants.LVColorGold()
    cmdSubmit.ForeColor = modConstants.LVColorWhite()
    cmdCancel.BackColor = modConstants.LVColorWhite()
    cmdCancel.ForeColor = modConstants.LVColorInk()

    For i = 1 To 8
        Set mSlotProxies(i) = New clsInputBoxFocus
        Set mSlotProxies(i).ParentForm = Me
        Set mSlotProxies(i).BoxBg = Me.Controls("lblBoxF" & CStr(i))
        Set mSlotProxies(i).DateValLbl = Me.Controls("lblDateVal" & CStr(i))
        Set mSlotProxies(i).TargetTextBox = Me.Controls("txtF" & CStr(i))
        Set mSlotProxies(i).TargetComboBox = Me.Controls("cboF" & CStr(i))
        mSlotProxies(i).DateSlotIndex = 0
    Next i
End Sub

Private Sub UserForm_Activate()
    modUtilities.LockAndCenterUserForm Me
    On Error Resume Next
    If cboF1.Visible Then
        cboF1.SetFocus
    ElseIf txtF1.Visible Then
        txtF1.SetFocus
    End If
    On Error GoTo 0
End Sub

Private Function GetComboCtrl(ByVal idx As Long) As MSForms.ComboBox
    If idx >= 1 And idx <= 8 Then
        Set GetComboCtrl = Me.Controls("cboF" & CStr(idx))
    End If
End Function

Private Function ResolveSearchableText(ByVal idx As Long) As String
    Dim cbo As MSForms.ComboBox
    Dim rawText As String
    Dim matches As Variant

    Set cbo = GetComboCtrl(idx)
    If cbo Is Nothing Then Exit Function

    rawText = Trim$(CStr(cbo.Text))
    If Len(rawText) = 0 Then Exit Function

    If cbo.ListIndex >= 0 Then
        ResolveSearchableText = rawText
        Exit Function
    End If

    If IsArray(mMasterChoices(idx)) Then
        matches = modUtilities.FilterAndSortChoices(mMasterChoices(idx), rawText)
        If Not IsEmpty(matches) Then
            If UBound(matches) >= LBound(matches) Then
                ResolveSearchableText = CStr(matches(LBound(matches)))
                Exit Function
            End If
        End If
    End If

    ResolveSearchableText = rawText
End Function

Private Function GetFieldValue(ByVal idx As Long) As String
    Dim cbo As MSForms.ComboBox
    If idx < 1 Or idx > 8 Then Exit Function

    Select Case mSlotMode(idx)
        Case SLOT_DROPDOWN
            Set cbo = GetComboCtrl(idx)
            If Not cbo Is Nothing Then GetFieldValue = Trim$(CStr(cbo.Text))
        Case SLOT_SEARCHABLE
            GetFieldValue = ResolveSearchableText(idx)
        Case SLOT_DATE
            GetFieldValue = Trim$(mDateValues(idx))
        Case Else
            GetFieldValue = Trim$(CStr(Me.Controls("txtF" & CStr(idx)).Text))
    End Select
End Function

Private Sub ResetAllInputs()
    Dim i As Long
    Dim tb As MSForms.TextBox
    Dim cbo As MSForms.ComboBox
    Dim boxLbl As MSForms.Label
    Dim dateLbl As MSForms.Label
    Dim dateBtn As MSForms.CommandButton

    WasSubmitted = False
    OutField1 = "": OutField2 = "": OutField3 = "": OutField4 = ""
    OutField5 = "": OutField6 = "": OutField7 = "": OutField8 = ""

    mFilteringCombo = True
    For i = 1 To 8
        mSlotMode(i) = SLOT_NONE
        mMasterChoices(i) = Empty
        mDateValues(i) = ""
        mDateMin(i) = Date
        mDateMax(i) = 0
        mDateAllowClear(i) = False
        mSlotProxies(i).DateSlotIndex = 0

        Me.Controls("lblF" & CStr(i)).Visible = False

        Set boxLbl = Me.Controls("lblBoxF" & CStr(i))
        boxLbl.Visible = False
        boxLbl.BackColor = modConstants.LVColorWhite()

        Set tb = Me.Controls("txtF" & CStr(i))
        tb.Visible = False
        tb.Text = ""
        tb.PasswordChar = ""
        tb.MultiLine = False
        tb.WordWrap = False
        tb.ScrollBars = 0
        tb.SelectionMargin = False
        tb.SpecialEffect = 0
        tb.BorderStyle = 0
        tb.BackColor = modConstants.LVColorWhite()

        Set cbo = GetComboCtrl(i)
        cbo.Visible = False
        cbo.Clear
        cbo.Style = 2
        cbo.MatchEntry = 0
        cbo.ListWidth = 0
        cbo.ListRows = 8
        cbo.SpecialEffect = 0
        cbo.BorderStyle = 0
        cbo.BackColor = modConstants.LVColorWhite()

        Set dateLbl = Me.Controls("lblDateVal" & CStr(i))
        dateLbl.Visible = False
        dateLbl.Caption = ""
        dateLbl.ForeColor = modConstants.LVColorInk()

        Set dateBtn = Me.Controls("cmdDate" & CStr(i))
        dateBtn.Visible = False
    Next i
    mFilteringCombo = False
    lblNotice.Caption = ""
End Sub

Private Sub ShowField(ByVal idx As Long, ByVal captionText As String, ByVal defaultVal As String)
    mSlotMode(idx) = SLOT_TEXT
    Me.Controls("lblF" & CStr(idx)).Caption = captionText
    Me.Controls("lblF" & CStr(idx)).Visible = True
    Me.Controls("lblBoxF" & CStr(idx)).Visible = True
    Me.Controls("txtF" & CStr(idx)).Text = defaultVal
    Me.Controls("txtF" & CStr(idx)).Visible = True
End Sub

Private Sub ShowDropdown(ByVal idx As Long, ByVal captionText As String, ByVal items As Variant, ByVal defaultVal As String)
    Dim cbo As MSForms.ComboBox
    Dim itm As Variant
    Dim matchIdx As Long
    Dim k As Long

    Set cbo = GetComboCtrl(idx)
    If cbo Is Nothing Then
        ShowField idx, captionText, defaultVal
        Exit Sub
    End If

    mSlotMode(idx) = SLOT_DROPDOWN
    Me.Controls("lblF" & CStr(idx)).Caption = captionText
    Me.Controls("lblF" & CStr(idx)).Visible = True
    Me.Controls("lblBoxF" & CStr(idx)).Visible = True
    Me.Controls("txtF" & CStr(idx)).Visible = False

    mFilteringCombo = True
    cbo.Clear
    cbo.Style = 2
    cbo.MatchEntry = 0
    matchIdx = -1
    k = 0
    For Each itm In items
        cbo.AddItem CStr(itm)
        If StrComp(Trim$(CStr(itm)), Trim$(defaultVal), vbTextCompare) = 0 Then
            matchIdx = k
        End If
        k = k + 1
    Next itm

    If matchIdx < 0 And Len(Trim$(defaultVal)) > 0 Then
        cbo.AddItem Trim$(defaultVal)
        matchIdx = cbo.ListCount - 1
    End If
    If matchIdx < 0 And cbo.ListCount > 0 Then matchIdx = 0
    If matchIdx >= 0 Then cbo.ListIndex = matchIdx
    mFilteringCombo = False
    cbo.Visible = True
End Sub

Private Sub ShowSearchableDropdown(ByVal idx As Long, ByVal captionText As String, ByVal items As Variant, ByVal defaultVal As String)
    Dim cbo As MSForms.ComboBox
    Dim sortedItems As Variant
    Dim itm As Variant
    Dim matchIdx As Long
    Dim k As Long

    Set cbo = GetComboCtrl(idx)
    If cbo Is Nothing Then
        ShowField idx, captionText, defaultVal
        Exit Sub
    End If

    sortedItems = modUtilities.FilterAndSortChoices(items, "")
    mSlotMode(idx) = SLOT_SEARCHABLE
    mMasterChoices(idx) = sortedItems

    Me.Controls("lblF" & CStr(idx)).Caption = captionText
    Me.Controls("lblF" & CStr(idx)).Visible = True
    Me.Controls("lblBoxF" & CStr(idx)).Visible = True
    Me.Controls("txtF" & CStr(idx)).Visible = False

    mFilteringCombo = True
    cbo.Clear
    cbo.Style = 0
    cbo.MatchEntry = 2
    cbo.ListWidth = 370!
    cbo.ListRows = 10
    matchIdx = -1
    k = 0
    For Each itm In sortedItems
        cbo.AddItem CStr(itm)
        If StrComp(Trim$(CStr(itm)), Trim$(defaultVal), vbTextCompare) = 0 Then
            matchIdx = k
        End If
        k = k + 1
    Next itm

    If matchIdx >= 0 Then
        cbo.ListIndex = matchIdx
    ElseIf Len(Trim$(defaultVal)) > 0 Then
        cbo.Text = Trim$(defaultVal)
    ElseIf cbo.ListCount > 0 Then
        cbo.ListIndex = 0
    End If
    mFilteringCombo = False
    cbo.Visible = True
End Sub

Private Sub ShowDateField(ByVal idx As Long, ByVal captionText As String, ByVal defaultIso As String, _
                          ByVal minDt As Date, ByVal maxDt As Date, ByVal allowClear As Boolean)
    Dim cleanIso As String
    Dim parsedDt As Date

    mSlotMode(idx) = SLOT_DATE
    mDateMin(idx) = IIf(minDt = 0, Date, DateValue(minDt))
    mDateMax(idx) = IIf(maxDt = 0, DateAdd("yyyy", 3, Date), DateValue(maxDt))
    mDateAllowClear(idx) = allowClear
    mSlotProxies(idx).DateSlotIndex = idx

    cleanIso = Trim$(defaultIso)
    If Len(cleanIso) > 0 And IsDate(cleanIso) Then
        parsedDt = DateValue(CDate(cleanIso))
        If parsedDt < mDateMin(idx) Then parsedDt = mDateMin(idx)
        If parsedDt > mDateMax(idx) Then parsedDt = mDateMax(idx)
        cleanIso = Format$(parsedDt, "yyyy-mm-dd")
    Else
        cleanIso = ""
    End If

    mDateValues(idx) = cleanIso
    Me.Controls("txtF" & CStr(idx)).Text = cleanIso
    Me.Controls("txtF" & CStr(idx)).Visible = False
    Me.Controls("cboF" & CStr(idx)).Visible = False

    Me.Controls("lblF" & CStr(idx)).Caption = captionText
    Me.Controls("lblF" & CStr(idx)).Visible = True
    Me.Controls("lblBoxF" & CStr(idx)).Visible = True
    Me.Controls("lblDateVal" & CStr(idx)).Visible = True
    Me.Controls("cmdDate" & CStr(idx)).Visible = True
    UpdateDateDisplay idx
End Sub

Private Sub UpdateDateDisplay(ByVal idx As Long)
    Dim dateLbl As MSForms.Label
    Dim iso As String
    Dim disp As String

    Set dateLbl = Me.Controls("lblDateVal" & CStr(idx))
    iso = Trim$(mDateValues(idx))
    If Len(iso) > 0 Then
        disp = modUtilities.FormatDisplayDate(iso)
        dateLbl.Caption = IIf(Len(disp) > 0, disp, iso)
        dateLbl.ForeColor = modConstants.LVColorInk()
    Else
        If idx = 4 And (mMode = "FLIGHT_SEARCH" Or mMode = "VESSEL_SEARCH") Then
            If StrComp(GetFieldValue(IIf(mMode = "FLIGHT_SEARCH", 5, 7)), "One way", vbTextCompare) = 0 Then
                dateLbl.Caption = "Not required (One way)"
            Else
                dateLbl.Caption = "Select return date"
            End If
        Else
            dateLbl.Caption = "Select date"
        End If
        dateLbl.ForeColor = modConstants.LVColorMuted()
    End If
End Sub

Public Sub OpenDatePickerForSlot(ByVal idx As Long)
    Dim minDt As Date
    Dim maxDt As Date
    Dim titleTxt As String
    Dim depDt As Date
    Dim retDt As Date
    Dim ciDt As Date
    Dim coDt As Date

    If idx < 1 Or idx > 8 Then Exit Sub
    If mSlotMode(idx) <> SLOT_DATE Then Exit Sub

    minDt = mDateMin(idx)
    maxDt = mDateMax(idx)
    titleTxt = Replace$(Me.Controls("lblF" & CStr(idx)).Caption, " *", "")

    If (mMode = "FLIGHT_SEARCH" Or mMode = "VESSEL_SEARCH") And idx = 4 Then
        If IsDate(mDateValues(3)) Then
            depDt = DateValue(CDate(mDateValues(3)))
            If depDt > minDt Then minDt = depDt
        End If
    ElseIf mMode = "HOTEL_SEARCH" And idx = 3 Then
        If IsDate(mDateValues(2)) Then
            ciDt = DateValue(CDate(mDateValues(2)))
            If DateAdd("d", 1, ciDt) > minDt Then minDt = DateAdd("d", 1, ciDt)
        End If
    End If

    frmDatePicker.ConfigureDatePicker titleTxt, mDateValues(idx), minDt, maxDt, mDateAllowClear(idx)
    frmDatePicker.Show vbModal
    If Not frmDatePicker.WasSelected Then Exit Sub

    If frmDatePicker.WasCleared Then
        mDateValues(idx) = ""
    Else
        mDateValues(idx) = frmDatePicker.SelectedIso
    End If
    Me.Controls("txtF" & CStr(idx)).Text = mDateValues(idx)
    UpdateDateDisplay idx

    ' Keep linked return/check-out date valid when departure/check-in moves forward
    If (mMode = "FLIGHT_SEARCH" Or mMode = "VESSEL_SEARCH") And idx = 3 And IsDate(mDateValues(3)) Then
        depDt = DateValue(CDate(mDateValues(3)))
        If Len(mDateValues(4)) > 0 And IsDate(mDateValues(4)) Then
            retDt = DateValue(CDate(mDateValues(4)))
            If retDt < depDt Then
                mDateValues(4) = Format$(DateAdd("d", 3, depDt), "yyyy-mm-dd")
                Me.Controls("txtF4").Text = mDateValues(4)
                UpdateDateDisplay 4
            End If
        End If
    ElseIf mMode = "HOTEL_SEARCH" And idx = 2 And IsDate(mDateValues(2)) Then
        ciDt = DateValue(CDate(mDateValues(2)))
        If IsDate(mDateValues(3)) Then
            coDt = DateValue(CDate(mDateValues(3)))
            If coDt <= ciDt Then
                mDateValues(3) = Format$(DateAdd("d", 1, ciDt), "yyyy-mm-dd")
                Me.Controls("txtF3").Text = mDateValues(3)
                UpdateDateDisplay 3
            End If
        End If
    End If
End Sub

Private Sub HandleComboChange(ByVal idx As Long)
    Dim cbo As MSForms.ComboBox
    Dim typed As String
    Dim filtered As Variant
    Dim itm As Variant
    Dim tripVal As String

    If mFilteringCombo Then Exit Sub
    Set cbo = GetComboCtrl(idx)
    If cbo Is Nothing Then Exit Sub

    If mSlotMode(idx) = SLOT_SEARCHABLE Then
        If cbo.ListIndex < 0 Then
            typed = CStr(cbo.Text)
            If IsArray(mMasterChoices(idx)) Then
                filtered = modUtilities.FilterAndSortChoices(mMasterChoices(idx), typed)
                mFilteringCombo = True
                cbo.Clear
                If Not IsEmpty(filtered) Then
                    For Each itm In filtered
                        cbo.AddItem CStr(itm)
                    Next itm
                End If
                cbo.Text = typed
                cbo.SelStart = Len(typed)
                cbo.SelLength = 0
                mFilteringCombo = False
                If Len(Trim$(typed)) > 0 And cbo.ListCount > 0 And cbo.Visible Then
                    On Error Resume Next
                    cbo.DropDown
                    On Error GoTo 0
                End If
            End If
        End If
    End If

    If (mMode = "FLIGHT_SEARCH" And idx = 5) Or (mMode = "VESSEL_SEARCH" And idx = 7) Then
        tripVal = GetFieldValue(idx)
        If StrComp(tripVal, "One way", vbTextCompare) = 0 Then
            mDateValues(4) = ""
            txtF4.Text = ""
            UpdateDateDisplay 4
        ElseIf StrComp(tripVal, "Round trip", vbTextCompare) = 0 Then
            If Len(mDateValues(4)) = 0 And IsDate(mDateValues(3)) Then
                mDateValues(4) = Format$(DateAdd("d", 3, CDate(mDateValues(3))), "yyyy-mm-dd")
                txtF4.Text = mDateValues(4)
                UpdateDateDisplay 4
            End If
        End If
    End If
End Sub

Private Sub ApplyFormLayout(ByVal fieldCount As Long, _
                            Optional ByVal singleCol As Boolean = False, _
                            Optional ByVal fullWidthStartIdx As Long = 0, _
                            Optional ByVal multiLineIdx As Long = 0, _
                            Optional ByVal noticeAboveFooter As Boolean = False)
    Dim chromeW As Single, chromeH As Single
    Dim insideW As Single, marginX As Single, gutterX As Single
    Dim fullW As Single, colW As Single
    Dim curY As Single, i As Long
    Dim colSlot As Long
    Dim isFull As Boolean, fieldH As Single
    Dim xPos As Single, wPos As Single
    Dim lblCtrl As MSForms.Label, boxCtrl As MSForms.Label
    Dim txtCtrl As MSForms.TextBox, cboCtrl As MSForms.ComboBox
    Dim dateLbl As MSForms.Label, dateBtn As MSForms.CommandButton
    Dim footerTop As Single, footerH As Single, btnTop As Single
    Dim cancelLeft As Single, submitLeft As Single

    chromeW = Me.width - Me.InsideWidth
    chromeH = Me.Height - Me.InsideHeight
    If chromeW < 6! Or chromeW > 30! Then chromeW = 12!
    If chromeH < 20! Or chromeH > 60! Then chromeH = 30!

    marginX = 22!
    gutterX = 16!
    If singleCol Then
        insideW = 432!
    Else
        insideW = 584!
    End If
    fullW = insideW - (2! * marginX)
    colW = (fullW - gutterX) / 2!

    lblHeaderBg.Left = 0!: lblHeaderBg.Top = 0!: lblHeaderBg.width = insideW + 4!: lblHeaderBg.Height = 58!
    lblHeaderAccent.Left = 0!: lblHeaderAccent.Top = 58!: lblHeaderAccent.width = insideW + 4!: lblHeaderAccent.Height = 2.5!
    lblTitle.Left = marginX: lblTitle.Top = 10!: lblTitle.width = fullW: lblTitle.Height = 22!
    lblSubtitle.Left = marginX: lblSubtitle.Top = 34!: lblSubtitle.width = fullW: lblSubtitle.Height = 16!

    curY = 74!
    colSlot = 0
    For i = 1 To fieldCount
        isFull = singleCol Or (fullWidthStartIdx > 0 And i >= fullWidthStartIdx)
        If isFull And colSlot = 1 Then
            curY = curY + 54!
            colSlot = 0
        End If

        If isFull Then
            xPos = marginX
            wPos = fullW
        Else
            xPos = IIf(colSlot = 0, marginX, marginX + colW + gutterX)
            wPos = colW
        End If

        If i = multiLineIdx Then
            fieldH = 54!
        Else
            fieldH = 24!
        End If

        Set lblCtrl = Me.Controls("lblF" & CStr(i))
        Set boxCtrl = Me.Controls("lblBoxF" & CStr(i))
        Set txtCtrl = Me.Controls("txtF" & CStr(i))
        Set cboCtrl = GetComboCtrl(i)
        Set dateLbl = Me.Controls("lblDateVal" & CStr(i))
        Set dateBtn = Me.Controls("cmdDate" & CStr(i))

        lblCtrl.Left = xPos: lblCtrl.Top = curY: lblCtrl.width = wPos: lblCtrl.Height = 14!
        boxCtrl.Left = xPos: boxCtrl.Top = curY + 16!: boxCtrl.width = wPos: boxCtrl.Height = fieldH
        boxCtrl.Visible = True

        Select Case mSlotMode(i)
            Case SLOT_DROPDOWN, SLOT_SEARCHABLE
                txtCtrl.Visible = False
                dateLbl.Visible = False
                dateBtn.Visible = False
                cboCtrl.Left = xPos + 3!: cboCtrl.Top = curY + 19.5!: cboCtrl.width = wPos - 5!: cboCtrl.Height = 17.5!
                cboCtrl.Visible = True
                cboCtrl.ZOrder 0

            Case SLOT_DATE
                txtCtrl.Visible = False
                cboCtrl.Visible = False
                dateLbl.Left = xPos + 7!: dateLbl.Top = curY + 21.25!: dateLbl.width = wPos - 54!: dateLbl.Height = 14.5!
                dateBtn.Left = xPos + wPos - 43!: dateBtn.Top = curY + 17.5!: dateBtn.width = 41.5!: dateBtn.Height = 21!
                dateLbl.Visible = True
                dateBtn.Visible = True
                dateLbl.ZOrder 0
                dateBtn.ZOrder 0

            Case Else
                cboCtrl.Visible = False
                dateLbl.Visible = False
                dateBtn.Visible = False
                If i = multiLineIdx Then
                    txtCtrl.MultiLine = True
                    txtCtrl.WordWrap = True
                    txtCtrl.ScrollBars = 2
                    txtCtrl.Left = xPos + 5!: txtCtrl.Top = curY + 20!: txtCtrl.width = wPos - 10!: txtCtrl.Height = fieldH - 8!
                Else
                    txtCtrl.Left = xPos + 6!: txtCtrl.Top = curY + 21.25!: txtCtrl.width = wPos - 12!: txtCtrl.Height = 14.5!
                End If
                txtCtrl.Visible = True
                txtCtrl.ZOrder 0
        End Select

        If isFull Then
            curY = curY + 16! + fieldH + 14!
            colSlot = 0
        ElseIf colSlot = 0 Then
            If i = fieldCount Then
                curY = curY + 16! + fieldH + 14!
            Else
                colSlot = 1
            End If
        Else
            curY = curY + 16! + fieldH + 14!
            colSlot = 0
        End If
    Next i

    cancelLeft = marginX + fullW - 90!
    submitLeft = cancelLeft - 10! - 124!

    If noticeAboveFooter Then
        lblNotice.Left = marginX
        lblNotice.Top = curY + 2!
        lblNotice.width = fullW
        lblNotice.Height = 26!
        lblNotice.BackStyle = 0
        footerTop = curY + 34!
        footerH = 48!
        btnTop = footerTop + 10!
    Else
        footerTop = curY + 4!
        footerH = 52!
        btnTop = footerTop + 12!
        lblNotice.Left = marginX
        lblNotice.Top = footerTop + 12!
        lblNotice.width = submitLeft - marginX - 14!
        lblNotice.Height = 28!
        lblNotice.BackStyle = 0
    End If

    lblFooterDivider.Left = 0!: lblFooterDivider.Top = footerTop: lblFooterDivider.width = insideW + 4!: lblFooterDivider.Height = 1!
    lblFooterBg.Left = 0!: lblFooterBg.Top = footerTop + 1!: lblFooterBg.width = insideW + 4!: lblFooterBg.Height = footerH
    cmdSubmit.Left = submitLeft: cmdSubmit.Top = btnTop: cmdSubmit.width = 124!: cmdSubmit.Height = 28!
    cmdCancel.Left = cancelLeft: cmdCancel.Top = btnTop: cmdCancel.width = 90!: cmdCancel.Height = 28!

    lblNotice.ZOrder 0
    cmdSubmit.ZOrder 0
    cmdCancel.ZOrder 0

    Me.width = insideW + chromeW
    Me.Height = footerTop + footerH + 1! + chromeH
End Sub

Public Sub ConfigureFlightSearch(ByVal origin As String, ByVal dest As String, ByVal depDate As String, _
                                 ByVal retDate As String, ByVal tripType As String, ByVal pax As String, _
                                 ByVal cabin As String, ByVal airline As String)
    Dim initRet As String
    ResetAllInputs
    mMode = "FLIGHT_SEARCH"
    Me.Caption = APP_NAME & " - Airline Flight Search"
    lblTitle.Caption = "Airline Flight Search"
    lblSubtitle.Caption = "Route, dates, passengers, and cabin"
    ShowSearchableDropdown 1, "Origin *", modUtilities.GetAirlineAirportList(), origin
    ShowSearchableDropdown 2, "Destination *", modUtilities.GetAirlineAirportList(), dest
    ShowDateField 3, "Departure Date *", depDate, Date, 0, False
    initRet = IIf(StrComp(Trim$(tripType), "One way", vbTextCompare) = 0, "", retDate)
    ShowDateField 4, "Return Date", initRet, Date, 0, True
    ShowDropdown 5, "Trip Type *", Array("Round trip", "One way"), IIf(Len(tripType) > 0, tripType, "Round trip")
    ShowField 6, "Passengers (1 to 20) *", pax
    ShowDropdown 7, "Cabin Class *", Array("Economy", "Business"), IIf(Len(cabin) > 0, cabin, "Economy")
    ShowDropdown 8, "Airline", Array("Any airline", "Philippine Airlines", "Cebu Pacific", "AirAsia Philippines", "PAL Express", "Sunlight Air", "AirSWIFT", "Sampaguita Air", "Island Wings", "Pearl Pacific"), IIf(Len(airline) > 0, airline, "Any airline")
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Search Flights"
    ApplyFormLayout 8, False, 0, 0, False
End Sub

Public Sub ConfigureVesselSearch(ByVal depPort As String, ByVal arrPort As String, ByVal depDate As String, _
                                 ByVal retDate As String, ByVal pax As String, ByVal accom As String, _
                                 ByVal tripType As String, ByVal shippingLine As String)
    Dim initRet As String
    ResetAllInputs
    mMode = "VESSEL_SEARCH"
    Me.Caption = APP_NAME & " - Maritime Vessel Search"
    lblTitle.Caption = "Maritime Vessel Search"
    lblSubtitle.Caption = "Ports, sailing dates, and class"
    ShowSearchableDropdown 1, "Departure Port *", modUtilities.GetMaritimePortList(), depPort
    ShowSearchableDropdown 2, "Arrival Port *", modUtilities.GetMaritimePortList(), arrPort
    ShowDateField 3, "Departure Date *", depDate, Date, 0, False
    initRet = IIf(StrComp(Trim$(tripType), "One way", vbTextCompare) = 0, "", retDate)
    ShowDateField 4, "Return Date", initRet, Date, 0, True
    ShowField 5, "Passengers (1 to 20) *", pax
    ShowDropdown 6, "Accommodation *", Array("Tourist Class", "Business Class", "Cabin Suite"), IIf(Len(accom) > 0, accom, "Tourist Class")
    ShowDropdown 7, "Trip Type *", Array("One way", "Round trip"), IIf(Len(tripType) > 0, tripType, "One way")
    ShowDropdown 8, "Shipping Line", Array("Any operator", "2GO Travel", "OceanJet", "SuperCat", "Cokaliong Shipping", "Trans-Asia Shipping", "Lite Ferries", "Starlite Ferries", "Montenegro Lines", "MV Sample Voyager"), IIf(Len(shippingLine) > 0, shippingLine, "Any operator")
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Search Vessels"
    ApplyFormLayout 8, False, 0, 0, False
End Sub

Public Sub ConfigureHotelSearch(ByVal location As String, ByVal checkIn As String, ByVal checkOut As String, _
                                ByVal guests As String, ByVal rooms As String, ByVal roomPref As String)
    ResetAllInputs
    mMode = "HOTEL_SEARCH"
    Me.Caption = APP_NAME & " - Hotel Search"
    lblTitle.Caption = "Hotel Search"
    lblSubtitle.Caption = "Destination, stay dates, guests, and room"
    ShowSearchableDropdown 1, "Destination *", modUtilities.GetHotelDestinationList(), location
    ShowDateField 2, "Check-in Date *", checkIn, Date, 0, False
    ShowDateField 3, "Check-out Date *", checkOut, DateAdd("d", 1, Date), 0, False
    ShowField 4, "Guests (1 to 20) *", guests
    ShowField 5, "Rooms (1 to 10) *", rooms
    ShowDropdown 6, "Room Type", Array("Deluxe Room", "Superior Room", "Family Suite", "Ocean View Suite"), IIf(Len(roomPref) > 0, roomPref, "Deluxe Room")
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Search Hotels"
    ApplyFormLayout 6, False, 0, 0, False
End Sub

Public Sub ConfigurePassengerDetails(ByVal formHeading As String, ByVal firstName As String, ByVal lastName As String, _
                                     ByVal dob As String, ByVal gender As String, ByVal email As String, ByVal mobile As String)
    ResetAllInputs
    mMode = "PASSENGER"
    Me.Caption = APP_NAME & " - " & formHeading
    lblTitle.Caption = formHeading
    lblSubtitle.Caption = "Passenger details for booking"
    ShowField 1, "First Name *", firstName
    ShowField 2, "Last Name *", lastName
    ShowDateField 3, "Date of Birth", IIf(Len(dob) > 0, dob, "1995-05-15"), DateSerial(1920, 1, 1), Date, True
    ShowDropdown 4, "Gender", Array("Prefer not to say", "Male", "Female"), IIf(Len(gender) > 0, gender, "Prefer not to say")
    ShowField 5, "Email Address *", email
    ShowField 6, "Mobile Number *", mobile
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Save Details"
    ApplyFormLayout 6, False, 0, 0, False
End Sub

Public Sub ConfigureHotelGuestDetails(ByVal guestName As String, ByVal email As String, ByVal contact As String, _
                                      ByVal addOns As String, ByVal specialReq As String)
    ResetAllInputs
    mMode = "HOTEL_GUEST"
    Me.Caption = APP_NAME & " - Hotel Guest Details"
    lblTitle.Caption = "Hotel Guest Details"
    lblSubtitle.Caption = "Confirm guest contact details and add-ons."
    ShowField 1, "Guest Full Name *", guestName
    ShowField 2, "Email Address *", email
    ShowField 3, "Contact Number *", contact
    ShowDropdown 4, "Add-ons", Array("None", "Airport Transfer", "Spa", "Extra Bed", "Airport Transfer + Spa", "Airport Transfer + Spa + Extra Bed"), IIf(Len(addOns) > 0, addOns, "None")
    ShowField 5, "Special Requests", specialReq
    lblNotice.Caption = "Add-ons: Airport Transfer (+PHP 1,200), Spa (+PHP 1,500), Extra Bed (+PHP 900)."
    cmdSubmit.Caption = "Save Details"
    ApplyFormLayout 5, False, 5, 5, False
End Sub

Public Sub ConfigurePaymentMode(ByVal resDict As Object)
    ResetAllInputs
    mMode = "PAYMENT"
    Me.Caption = APP_NAME & " - Payment Submission"
    lblTitle.Caption = "Payment Submission"
    lblSubtitle.Caption = "Booking: " & modUtilities.SafeDictStr(resDict, "reservationRef") & _
                          "  |  Due: " & modUtilities.FormatPhp(modUtilities.SafeDictDbl(resDict, "totalAmount", 0#))

    ShowDropdown 1, "Payment Method *", Array(PAY_METHOD_GCASH, PAY_METHOD_MAYA, PAY_METHOD_BANK, PAY_METHOD_CASH), PAY_METHOD_GCASH
    ShowField 2, "Account / Payer Name *", modUtilities.SafeDictStr(resDict, "customerName")
    ShowField 3, "Transaction Reference *", "REF-" & Format$(Now, "mmddhhnn")
    ShowField 4, "Notes", ""
    lblNotice.Caption = "Do not enter real card numbers, CVVs, PINs, or OTPs. Status starts as PENDING VERIFICATION."
    cmdSubmit.Caption = "Submit Payment"
    ApplyFormLayout 4, False, 0, 0, True
End Sub

Public Sub ConfigureLoginMode()
    ResetAllInputs
    mMode = "LOGIN"
    Me.Caption = APP_NAME & " - Account Login"
    lblTitle.Caption = "Account Login"
    lblSubtitle.Caption = "Sign in to access your Lakbay Voyage account."
    ShowField 1, "Username or Email *", ""
    ShowField 2, "Password *", ""
    txtF2.PasswordChar = "*"
    lblNotice.Caption = "Accounts: admin / Admin@123  |  manager / Manager@123" & vbCrLf & "frontdesk / Staff@123  |  juan.dela / Guest@123"
    cmdSubmit.Caption = "Log In"
    ApplyFormLayout 2, True, 0, 0, True
End Sub

Public Sub ConfigureRegistrationMode()
    ResetAllInputs
    mMode = "REGISTER"
    Me.Caption = APP_NAME & " - Create Account"
    lblTitle.Caption = "Create Account"
    lblSubtitle.Caption = "Customer account registration"
    ShowField 1, "Full Name *", ""
    ShowField 2, "Email Address *", ""
    ShowField 3, "Contact Number *", ""
    ShowField 4, "Username (3 to 32 chars) *", ""
    ShowField 5, "Password (min 6 chars) *", ""
    ShowField 6, "Confirm Password *", ""
    txtF5.PasswordChar = "*"
    txtF6.PasswordChar = "*"
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Create Account"
    ApplyFormLayout 6, False, 0, 0, False
End Sub

Public Sub ConfigureGuestInquiryMode(ByVal defaultCategory As String, ByVal defName As String, _
                                     ByVal defEmail As String, ByVal defContact As String)
    ResetAllInputs
    mMode = "GUEST_INQUIRY"
    Me.Caption = APP_NAME & " - Guest Inquiry"
    lblTitle.Caption = "Guest Inquiry"
    lblSubtitle.Caption = "Submit a question or quote request"
    ShowField 1, "Full Name *", defName
    ShowField 2, "Email Address *", defEmail
    ShowField 3, "Contact Number *", defContact
    ShowDropdown 4, "Category *", Array(INQ_CAT_GENERAL, INQ_CAT_TOUR, INQ_CAT_AIRLINE, INQ_CAT_MARITIME, INQ_CAT_HOTEL), IIf(Len(defaultCategory) > 0, defaultCategory, INQ_CAT_GENERAL)
    ShowField 5, "Subject *", ""
    ShowField 6, "Message *", ""
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Submit Inquiry"
    ApplyFormLayout 6, False, 5, 6, False
End Sub

Public Sub ConfigureTravelerInfoMode(ByVal headingText As String, ByVal defName As String, _
                                     ByVal defContact As String, ByVal defEmail As String, _
                                     ByVal defPax As String, ByVal defRequests As String)
    ResetAllInputs
    mMode = "TRAVELER_INFO"
    Me.Caption = APP_NAME & " - " & headingText
    lblTitle.Caption = headingText
    lblSubtitle.Caption = "Traveler contact details"
    ShowField 1, "Full Name *", defName
    ShowField 2, "Contact Number *", defContact
    ShowField 3, "Email Address *", defEmail
    ShowField 4, "Travelers (1 to 50) *", IIf(Len(defPax) > 0, defPax, "1")
    ShowField 5, "Special Requests", defRequests
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Continue"
    ApplyFormLayout 5, False, 5, 5, False
End Sub

Public Sub ConfigureTourBookingMode(ByVal defName As String, ByVal defContact As String, _
                                    ByVal defEmail As String, ByVal defPax As String, _
                                    ByVal defaultDate As String, ByVal pkgItems As Variant, _
                                    ByVal defPkgLabel As String, ByVal defRequests As String)
    ResetAllInputs
    mMode = "TOUR_BOOKING"
    Me.Caption = APP_NAME & " - Tour Package Booking"
    lblTitle.Caption = "Tour Package Booking"
    lblSubtitle.Caption = "Traveler details, travel date, and package"
    ShowField 1, "Full Name *", defName
    ShowField 2, "Contact Number *", defContact
    ShowField 3, "Email Address *", defEmail
    ShowField 4, "Travelers (1 to 50) *", IIf(Len(defPax) > 0, defPax, "1")
    ShowDateField 5, "Travel Date *", IIf(Len(defaultDate) > 0, defaultDate, Format$(Date + 14, "yyyy-mm-dd")), Date, 0, False
    ShowSearchableDropdown 6, "Tour Package *", pkgItems, defPkgLabel
    ShowField 7, "Special Requests", defRequests
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Continue"
    ApplyFormLayout 7, False, 7, 7, False
End Sub

Public Sub ConfigureGeneralReservationMode(ByVal defName As String, ByVal defContact As String, _
                                           ByVal defEmail As String, ByVal defGuests As String, _
                                           ByVal defaultDate As String, ByVal defService As String, _
                                           ByVal defRequests As String)
    ResetAllInputs
    mMode = "GENERAL_RES"
    Me.Caption = APP_NAME & " - Booking Reservation"
    lblTitle.Caption = "General Reservation"
    lblSubtitle.Caption = "Guest details, date, and service"
    ShowField 1, "Full Name *", defName
    ShowField 2, "Contact Number *", defContact
    ShowField 3, "Email Address *", defEmail
    ShowField 4, "Guests (1 to 50) *", IIf(Len(defGuests) > 0, defGuests, "1")
    ShowDateField 5, "Reservation Date *", IIf(Len(defaultDate) > 0, defaultDate, Format$(Date + 7, "yyyy-mm-dd")), Date, 0, False
    ShowDropdown 6, "Service Type *", _
        Array("Custom Travel & Consultation", "Group Tour Coordination", "Airport & Ground Transfers", "Corporate Travel Booking", "General Travel Assistance"), _
        IIf(Len(defService) > 0, defService, "Custom Travel & Consultation")
    ShowField 7, "Additional Requests", defRequests
    lblNotice.Caption = ""
    cmdSubmit.Caption = "Continue"
    ApplyFormLayout 7, False, 7, 7, False
End Sub

Public Sub ConfigureSingleInputMode(ByVal headingText As String, ByVal subtitleText As String, _
                                    ByVal fieldLabel As String, ByVal defaultVal As String, _
                                    ByVal submitLabel As String, ByVal noticeText As String)
    ResetAllInputs
    mMode = "SINGLE_INPUT"
    Me.Caption = APP_NAME & " - " & headingText
    lblTitle.Caption = headingText
    lblSubtitle.Caption = subtitleText
    ShowField 1, fieldLabel, defaultVal
    lblNotice.Caption = noticeText
    cmdSubmit.Caption = submitLabel
    ApplyFormLayout 1, True, 0, 0, True
End Sub

Private Sub cmdSubmit_Click()
    Dim dt1 As Date, dt2 As Date
    Dim n As Long
    Dim refErr As String
    Dim v1 As String, v2 As String

    Select Case mMode
        Case "FLIGHT_SEARCH"
            v1 = GetFieldValue(1): v2 = GetFieldValue(2)
            If Not modValidation.IsRequiredFilled(v1) Or Not modValidation.IsRequiredFilled(v2) Then
                MsgBox "Origin and Destination are required.", vbExclamation, APP_NAME: Exit Sub
            End If
            If StrComp(v1, v2, vbTextCompare) = 0 Then
                MsgBox "Origin and Destination must be different.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidDateInput(GetFieldValue(3), True, dt1) Then
                MsgBox "Select a Departure Date today or in the future.", vbExclamation, APP_NAME: Exit Sub
            End If
            If StrComp(GetFieldValue(5), "Round trip", vbTextCompare) = 0 And Len(GetFieldValue(4)) > 0 Then
                If Not modValidation.IsValidDateInput(GetFieldValue(4), True, dt2) Or dt2 < dt1 Then
                    MsgBox "Return Date must be on or after Departure Date.", vbExclamation, APP_NAME: Exit Sub
                End If
                OutField4 = Format$(dt2, "yyyy-mm-dd")
            Else
                OutField4 = ""
            End If
            If Not modValidation.IsValidPositiveInt(GetFieldValue(6), 1, 20, n) Then
                MsgBox "Passengers must be between 1 and 20.", vbExclamation, APP_NAME: Exit Sub
            End If
            OutField1 = v1: OutField2 = v2
            OutField3 = Format$(dt1, "yyyy-mm-dd")
            OutField5 = IIf(Len(GetFieldValue(5)) > 0, GetFieldValue(5), "Round trip")
            OutField6 = CStr(n)
            OutField7 = IIf(Len(GetFieldValue(7)) > 0, GetFieldValue(7), "Economy")
            OutField8 = IIf(Len(GetFieldValue(8)) > 0, GetFieldValue(8), "Any airline")

        Case "VESSEL_SEARCH"
            v1 = GetFieldValue(1): v2 = GetFieldValue(2)
            If Not modValidation.IsRequiredFilled(v1) Or Not modValidation.IsRequiredFilled(v2) Then
                MsgBox "Departure and Arrival ports are required.", vbExclamation, APP_NAME: Exit Sub
            End If
            If StrComp(v1, v2, vbTextCompare) = 0 Then
                MsgBox "Departure and Arrival ports must be different.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidDateInput(GetFieldValue(3), True, dt1) Then
                MsgBox "Select a Departure Date today or in the future.", vbExclamation, APP_NAME: Exit Sub
            End If
            If StrComp(GetFieldValue(7), "Round trip", vbTextCompare) = 0 And Len(GetFieldValue(4)) > 0 Then
                If Not modValidation.IsValidDateInput(GetFieldValue(4), True, dt2) Or dt2 < dt1 Then
                    MsgBox "Return Date must be on or after Departure Date.", vbExclamation, APP_NAME: Exit Sub
                End If
                OutField4 = Format$(dt2, "yyyy-mm-dd")
            Else
                OutField4 = ""
            End If
            If Not modValidation.IsValidPositiveInt(GetFieldValue(5), 1, 20, n) Then
                MsgBox "Passengers must be between 1 and 20.", vbExclamation, APP_NAME: Exit Sub
            End If
            OutField1 = v1: OutField2 = v2
            OutField3 = Format$(dt1, "yyyy-mm-dd")
            OutField5 = CStr(n)
            OutField6 = IIf(Len(GetFieldValue(6)) > 0, GetFieldValue(6), "Tourist Class")
            OutField7 = IIf(Len(GetFieldValue(7)) > 0, GetFieldValue(7), "One way")
            OutField8 = IIf(Len(GetFieldValue(8)) > 0, GetFieldValue(8), "Any operator")

        Case "HOTEL_SEARCH"
            v1 = GetFieldValue(1)
            If Not modValidation.IsRequiredFilled(v1) Then MsgBox "Destination is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidDateInput(GetFieldValue(2), True, dt1) Then MsgBox "Select a Check-in Date today or in the future.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidDateInput(GetFieldValue(3), True, dt2) Or dt2 <= dt1 Then
                MsgBox "Check-out Date must be after Check-in Date.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidPositiveInt(GetFieldValue(4), 1, 20, n) Then MsgBox "Guests must be 1 to 20.", vbExclamation, APP_NAME: Exit Sub
            OutField4 = CStr(n)
            If Not modValidation.IsValidPositiveInt(GetFieldValue(5), 1, 10, n) Then MsgBox "Rooms must be 1 to 10.", vbExclamation, APP_NAME: Exit Sub
            OutField5 = CStr(n)
            OutField1 = v1
            OutField2 = Format$(dt1, "yyyy-mm-dd")
            OutField3 = Format$(dt2, "yyyy-mm-dd")
            OutField6 = IIf(Len(GetFieldValue(6)) > 0, GetFieldValue(6), "Deluxe Room")

        Case "PASSENGER"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Or Not modValidation.IsRequiredFilled(txtF2.Text) Then
                MsgBox "First Name and Last Name are required.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidEmail(txtF5.Text) Then MsgBox "Valid Email Address is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidContactNumber(txtF6.Text) Then MsgBox "Valid Mobile Number is required.", vbExclamation, APP_NAME: Exit Sub
            OutField1 = GetFieldValue(1): OutField2 = GetFieldValue(2)
            OutField3 = GetFieldValue(3): OutField4 = GetFieldValue(4)
            OutField5 = GetFieldValue(5): OutField6 = GetFieldValue(6)

        Case "HOTEL_GUEST"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Then MsgBox "Guest Full Name is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidEmail(txtF2.Text) Then MsgBox "Valid Email Address is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidContactNumber(txtF3.Text) Then MsgBox "Valid Contact Number is required.", vbExclamation, APP_NAME: Exit Sub
            OutField1 = GetFieldValue(1): OutField2 = GetFieldValue(2): OutField3 = GetFieldValue(3)
            OutField4 = IIf(StrComp(GetFieldValue(4), "None", vbTextCompare) = 0, "", GetFieldValue(4))
            OutField5 = GetFieldValue(5)

        Case "PAYMENT"
            If Not modValidation.IsValidPaymentMethod(GetFieldValue(1)) Then
                MsgBox "Select a valid payment method.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsRequiredFilled(txtF2.Text) Then
                MsgBox "Account / Payer Name is required.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidPaymentReference(txtF3.Text, refErr) Then
                MsgBox refErr, vbExclamation, APP_NAME: Exit Sub
            End If
            OutField1 = GetFieldValue(1)
            OutField2 = GetFieldValue(2)
            OutField3 = GetFieldValue(3)
            OutField4 = GetFieldValue(4)

        Case "LOGIN"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Or Not modValidation.IsRequiredFilled(txtF2.Text) Then
                MsgBox "Username/email and password are required.", vbExclamation, APP_NAME: Exit Sub
            End If
            OutField1 = Trim$(txtF1.Text)
            OutField2 = txtF2.Text

        Case "REGISTER"
            OutField1 = Trim$(txtF1.Text): OutField2 = Trim$(txtF2.Text): OutField3 = Trim$(txtF3.Text)
            OutField4 = Trim$(txtF4.Text): OutField5 = txtF5.Text: OutField6 = txtF6.Text

        Case "GUEST_INQUIRY"
            OutField1 = GetFieldValue(1): OutField2 = GetFieldValue(2): OutField3 = GetFieldValue(3)
            OutField4 = GetFieldValue(4): OutField5 = GetFieldValue(5): OutField6 = GetFieldValue(6)

        Case "TRAVELER_INFO"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Then MsgBox "Full Name is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidContactNumber(txtF2.Text) Then MsgBox "Valid Contact Number is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidEmail(txtF3.Text) Then MsgBox "Valid Email Address is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidPositiveInt(txtF4.Text, 1, 50, n) Then MsgBox "Travelers must be 1 to 50.", vbExclamation, APP_NAME: Exit Sub
            OutField1 = Trim$(txtF1.Text): OutField2 = Trim$(txtF2.Text): OutField3 = Trim$(txtF3.Text)
            OutField4 = CStr(n): OutField5 = Trim$(txtF5.Text)

        Case "TOUR_BOOKING", "GENERAL_RES"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Then MsgBox "Full Name is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidContactNumber(txtF2.Text) Then MsgBox "Valid Contact Number is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidEmail(txtF3.Text) Then MsgBox "Valid Email Address is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidPositiveInt(txtF4.Text, 1, 50, n) Then MsgBox "Travelers / Guests must be 1 to 50.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidDateInput(GetFieldValue(5), True, dt1) Then MsgBox "Select a valid date today or in the future.", vbExclamation, APP_NAME: Exit Sub
            OutField1 = GetFieldValue(1): OutField2 = GetFieldValue(2): OutField3 = GetFieldValue(3)
            OutField4 = CStr(n): OutField5 = Format$(dt1, "yyyy-mm-dd")
            OutField6 = GetFieldValue(6): OutField7 = GetFieldValue(7)

        Case "SINGLE_INPUT"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Then MsgBox "This field is required.", vbExclamation, APP_NAME: Exit Sub
            OutField1 = GetFieldValue(1)
    End Select

    WasSubmitted = True
    Me.Hide
End Sub

Private Sub cmdCancel_Click()
    WasSubmitted = False
    Me.Hide
End Sub

Private Sub cmdDate1_Click(): OpenDatePickerForSlot 1: End Sub
Private Sub cmdDate2_Click(): OpenDatePickerForSlot 2: End Sub
Private Sub cmdDate3_Click(): OpenDatePickerForSlot 3: End Sub
Private Sub cmdDate4_Click(): OpenDatePickerForSlot 4: End Sub
Private Sub cmdDate5_Click(): OpenDatePickerForSlot 5: End Sub
Private Sub cmdDate6_Click(): OpenDatePickerForSlot 6: End Sub
Private Sub cmdDate7_Click(): OpenDatePickerForSlot 7: End Sub
Private Sub cmdDate8_Click(): OpenDatePickerForSlot 8: End Sub

Private Sub cboF1_Change(): HandleComboChange 1: End Sub
Private Sub cboF2_Change(): HandleComboChange 2: End Sub
Private Sub cboF3_Change(): HandleComboChange 3: End Sub
Private Sub cboF4_Change(): HandleComboChange 4: End Sub
Private Sub cboF5_Change(): HandleComboChange 5: End Sub
Private Sub cboF6_Change(): HandleComboChange 6: End Sub
Private Sub cboF7_Change(): HandleComboChange 7: End Sub
Private Sub cboF8_Change(): HandleComboChange 8: End Sub


