VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTravelInput 
   Caption         =   "Lakbay Voyage - Travel Details"
   ClientHeight    =   6615
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10080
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
' Purpose: Reusable Lakbay-styled modal for Flight/Vessel/Hotel search input,
'          passenger/guest details, and demonstration payment submission.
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

Private mMode As String
Private mDropdownSlots(1 To 8) As Boolean

Private Sub UserForm_Initialize()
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
End Sub

Private Sub UserForm_Activate()
    modUtilities.LockAndCenterUserForm Me
    On Error Resume Next
    If cboMethod.Visible Then
        cboMethod.SetFocus
    ElseIf txtF1.Visible Then
        txtF1.SetFocus
    End If
    On Error GoTo 0
End Sub

Private Function GetDropdownCtrl(ByVal idx As Long) As Object
    If idx = 1 Then
        Set GetDropdownCtrl = cboMethod
    ElseIf idx >= 4 And idx <= 8 Then
        Set GetDropdownCtrl = Me.Controls("cboF" & idx)
    End If
End Function

Private Function GetFieldValue(ByVal idx As Long) As String
    Dim cbo As Object
    If idx >= 1 And idx <= 8 Then
        If mDropdownSlots(idx) Then
            Set cbo = GetDropdownCtrl(idx)
            If Not cbo Is Nothing Then GetFieldValue = Trim$(CStr(cbo.Text))
        Else
            GetFieldValue = Trim$(CStr(Me.Controls("txtF" & idx).Text))
        End If
    End If
End Function

Private Sub ResetAllInputs()
    Dim i As Long
    Dim tb As Object
    Dim cbo As Object
    WasSubmitted = False
    OutField1 = "": OutField2 = "": OutField3 = "": OutField4 = ""
    OutField5 = "": OutField6 = "": OutField7 = "": OutField8 = ""
    For i = 1 To 8
        mDropdownSlots(i) = False
        Me.Controls("lblF" & i).Visible = False
        Set tb = Me.Controls("txtF" & i)
        tb.Visible = False
        tb.Text = ""
        tb.PasswordChar = ""
        tb.MultiLine = False
        tb.WordWrap = False
        tb.ScrollBars = 0
        tb.SelectionMargin = False
        tb.SpecialEffect = 0
        Set cbo = GetDropdownCtrl(i)
        If Not cbo Is Nothing Then
            cbo.Visible = False
            cbo.Clear
        End If
    Next i
    lblNotice.Caption = ""
End Sub

Private Sub ShowField(ByVal idx As Long, ByVal captionText As String, ByVal defaultVal As String)
    mDropdownSlots(idx) = False
    Me.Controls("lblF" & idx).Caption = captionText
    Me.Controls("lblF" & idx).Visible = True
    Me.Controls("txtF" & idx).Text = defaultVal
    Me.Controls("txtF" & idx).Visible = True
End Sub

Private Sub ShowDropdown(ByVal idx As Long, ByVal captionText As String, ByVal items As Variant, ByVal defaultVal As String)
    Dim cbo As Object
    Dim itm As Variant
    Dim matchIdx As Long
    Dim k As Long

    Set cbo = GetDropdownCtrl(idx)
    If cbo Is Nothing Then
        ShowField idx, captionText, defaultVal
        Exit Sub
    End If

    mDropdownSlots(idx) = True
    Me.Controls("lblF" & idx).Caption = captionText
    Me.Controls("lblF" & idx).Visible = True
    Me.Controls("txtF" & idx).Visible = False

    cbo.Clear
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
    cbo.Visible = True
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
    Dim lblCtrl As Object, txtCtrl As Object, cboCtrl As Object
    Dim footerTop As Single, footerH As Single, btnTop As Single
    Dim cancelLeft As Single, submitLeft As Single

    chromeW = Me.width - Me.InsideWidth
    chromeH = Me.Height - Me.InsideHeight
    If chromeW < 6! Or chromeW > 30! Then chromeW = 12!
    If chromeH < 20! Or chromeH > 60! Then chromeH = 30!

    marginX = 22!
    gutterX = 16!
    If singleCol Then
        insideW = 416!
    Else
        insideW = 504!
    End If
    fullW = insideW - (2! * marginX)
    colW = (fullW - gutterX) / 2!

    ' Header banner & gold accent bar
    lblHeaderBg.Left = 0!: lblHeaderBg.Top = 0!: lblHeaderBg.width = insideW + 4!: lblHeaderBg.Height = 58!
    lblHeaderAccent.Left = 0!: lblHeaderAccent.Top = 58!: lblHeaderAccent.width = insideW + 4!: lblHeaderAccent.Height = 2.5!
    lblTitle.Left = marginX: lblTitle.Top = 10!: lblTitle.width = fullW: lblTitle.Height = 22!
    lblSubtitle.Left = marginX: lblSubtitle.Top = 34!: lblSubtitle.width = fullW: lblSubtitle.Height = 16!

    ' Dynamic field grid
    curY = 74!
    colSlot = 0
    For i = 1 To fieldCount
        isFull = singleCol Or (fullWidthStartIdx > 0 And i >= fullWidthStartIdx)
        If isFull And colSlot = 1 Then
            curY = curY + 50!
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
            fieldH = 50!
        Else
            fieldH = 21!
        End If

        Set lblCtrl = Me.Controls("lblF" & i)
        Set txtCtrl = Me.Controls("txtF" & i)
        lblCtrl.Left = xPos: lblCtrl.Top = curY: lblCtrl.width = wPos: lblCtrl.Height = 14!

        If mDropdownSlots(i) Then
            Set cboCtrl = GetDropdownCtrl(i)
            If Not cboCtrl Is Nothing Then
                cboCtrl.Left = xPos: cboCtrl.Top = curY + 16!: cboCtrl.width = wPos: cboCtrl.Height = 21!
                cboCtrl.Visible = True
            End If
            txtCtrl.Visible = False
        Else
            txtCtrl.Left = xPos: txtCtrl.Top = curY + 16!: txtCtrl.width = wPos: txtCtrl.Height = fieldH
            If i = multiLineIdx Then
                txtCtrl.MultiLine = True
                txtCtrl.WordWrap = True
                txtCtrl.ScrollBars = 2
            End If
        End If

        If isFull Then
            curY = curY + 16! + fieldH + 13!
            colSlot = 0
        ElseIf colSlot = 0 Then
            If i = fieldCount Then
                curY = curY + 16! + fieldH + 13!
            Else
                colSlot = 1
            End If
        Else
            curY = curY + 16! + fieldH + 13!
            colSlot = 0
        End If
    Next i

    ' Footer & notice placement
    cancelLeft = marginX + fullW - 88!
    submitLeft = cancelLeft - 10! - 114!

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
    cmdSubmit.Left = submitLeft: cmdSubmit.Top = btnTop: cmdSubmit.width = 114!: cmdSubmit.Height = 28!
    cmdCancel.Left = cancelLeft: cmdCancel.Top = btnTop: cmdCancel.width = 88!: cmdCancel.Height = 28!

    ' Keep notice and buttons visually in front of footer background
    lblNotice.ZOrder 0
    cmdSubmit.ZOrder 0
    cmdCancel.ZOrder 0

    Me.width = insideW + chromeW
    Me.Height = footerTop + footerH + 1! + chromeH
End Sub

Public Sub ConfigureFlightSearch(ByVal origin As String, ByVal dest As String, ByVal depDate As String, _
                                 ByVal retDate As String, ByVal tripType As String, ByVal pax As String, _
                                 ByVal cabin As String, ByVal airline As String)
    ResetAllInputs
    mMode = "FLIGHT_SEARCH"
    Me.Caption = APP_NAME & " - Airline Flight Search"
    lblTitle.Caption = "Airline Flight Search"
    lblSubtitle.Caption = "Customize your route, travel dates, passengers, and cabin class."
    ShowField 1, "From / Origin *", origin
    ShowField 2, "To / Destination *", dest
    ShowField 3, "Departure Date (YYYY-MM-DD) *", depDate
    ShowField 4, "Return Date (Optional)", retDate
    ShowDropdown 5, "Trip Type *", Array("Round trip", "One way"), IIf(Len(tripType) > 0, tripType, "Round trip")
    ShowField 6, "Passengers (1 to 20) *", pax
    ShowDropdown 7, "Cabin Class *", Array("Economy", "Business"), IIf(Len(cabin) > 0, cabin, "Economy")
    ShowDropdown 8, "Preferred Airline", Array("Any airline", "Philippine Airlines", "Cebu Pacific", "AirAsia Philippines", "Sampaguita Air"), IIf(Len(airline) > 0, airline, "Any airline")
    lblNotice.Caption = "Sample fares adjust dynamically by passenger count and cabin class."
    cmdSubmit.Caption = "Search Flights"
    ApplyFormLayout 8, False, 0, 0, False
End Sub

Public Sub ConfigureVesselSearch(ByVal depPort As String, ByVal arrPort As String, ByVal depDate As String, _
                                 ByVal retDate As String, ByVal pax As String, ByVal accom As String, _
                                 ByVal tripType As String, ByVal shippingLine As String)
    ResetAllInputs
    mMode = "VESSEL_SEARCH"
    Me.Caption = APP_NAME & " - Maritime Vessel Search"
    lblTitle.Caption = "Maritime Vessel Search"
    lblSubtitle.Caption = "Enter your departure port, arrival port, sailing date, and accommodation."
    ShowField 1, "Departure Port *", depPort
    ShowField 2, "Arrival Port *", arrPort
    ShowField 3, "Departure Date (YYYY-MM-DD) *", depDate
    ShowField 4, "Return Date (Optional)", retDate
    ShowField 5, "Passengers (1 to 20) *", pax
    ShowDropdown 6, "Accommodation *", Array("Tourist Class", "Business Class", "Cabin Suite"), IIf(Len(accom) > 0, accom, "Tourist Class")
    ShowDropdown 7, "Trip Type *", Array("One way", "Round trip"), IIf(Len(tripType) > 0, tripType, "One way")
    ShowDropdown 8, "Preferred Shipping Line", Array("Any operator", "2GO Travel", "OceanJet", "SuperCat", "MV Sample Voyager"), IIf(Len(shippingLine) > 0, shippingLine, "Any operator")
    lblNotice.Caption = "Select a sailing schedule on the next screen to continue booking."
    cmdSubmit.Caption = "Search Vessels"
    ApplyFormLayout 8, False, 0, 0, False
End Sub

Public Sub ConfigureHotelSearch(ByVal location As String, ByVal checkIn As String, ByVal checkOut As String, _
                                ByVal guests As String, ByVal rooms As String, ByVal roomPref As String)
    ResetAllInputs
    mMode = "HOTEL_SEARCH"
    Me.Caption = APP_NAME & " - Hotel Inquiry and Search"
    lblTitle.Caption = "Hotel Search Criteria"
    lblSubtitle.Caption = "Choose destination, stay dates, guests, and preferred room type."
    ShowField 1, "Destination / City *", location
    ShowField 2, "Check-in Date (YYYY-MM-DD) *", checkIn
    ShowField 3, "Check-out Date (YYYY-MM-DD) *", checkOut
    ShowField 4, "Number of Guests (1 to 20) *", guests
    ShowField 5, "Number of Rooms (1 to 10) *", rooms
    ShowDropdown 6, "Preferred Room Type", Array("Deluxe Room", "Superior Room", "Family Suite", "Ocean View Suite"), IIf(Len(roomPref) > 0, roomPref, "Deluxe Room")
    lblNotice.Caption = "Matching partner hotels will be displayed on the Hotel Results page."
    cmdSubmit.Caption = "Search Hotels"
    ApplyFormLayout 6, False, 0, 0, False
End Sub

Public Sub ConfigurePassengerDetails(ByVal formHeading As String, ByVal firstName As String, ByVal lastName As String, _
                                     ByVal dob As String, ByVal gender As String, ByVal email As String, ByVal mobile As String)
    ResetAllInputs
    mMode = "PASSENGER"
    Me.Caption = APP_NAME & " - " & formHeading
    lblTitle.Caption = formHeading
    lblSubtitle.Caption = "Enter lead passenger details exactly as shown on valid travel ID."
    ShowField 1, "First Name *", firstName
    ShowField 2, "Last Name *", lastName
    ShowField 3, "Date of Birth (YYYY-MM-DD)", IIf(Len(dob) > 0, dob, "1995-05-15")
    ShowDropdown 4, "Gender (Optional)", Array("Prefer not to say", "Male", "Female"), IIf(Len(gender) > 0, gender, "Prefer not to say")
    ShowField 5, "Email Address *", email
    ShowField 6, "Mobile Number *", mobile
    lblNotice.Caption = "Your reservation will be linked to your account and visible in My Reservations."
    cmdSubmit.Caption = "Save Details"
    ApplyFormLayout 6, False, 0, 0, False
End Sub

Public Sub ConfigureHotelGuestDetails(ByVal guestName As String, ByVal email As String, ByVal contact As String, _
                                      ByVal addOns As String, ByVal specialReq As String)
    ResetAllInputs
    mMode = "HOTEL_GUEST"
    Me.Caption = APP_NAME & " - Hotel Guest Details"
    lblTitle.Caption = "Hotel Guest Details"
    lblSubtitle.Caption = "Confirm guest contact information and optional hotel add-ons."
    ShowField 1, "Guest Full Name *", guestName
    ShowField 2, "Email Address *", email
    ShowField 3, "Contact Number *", contact
    ShowDropdown 4, "Optional Add-ons", Array("None", "Airport Transfer", "Spa", "Extra Bed", "Airport Transfer + Spa", "Airport Transfer + Spa + Extra Bed"), IIf(Len(addOns) > 0, addOns, "None")
    ShowField 5, "Special Requests (Optional)", specialReq
    lblNotice.Caption = "Add-ons: Airport Transfer (+PHP 1,200), Spa (+PHP 1,500), Extra Bed (+PHP 900)."
    cmdSubmit.Caption = "Save Guest Details"
    ApplyFormLayout 5, False, 5, 5, False
End Sub

Public Sub ConfigurePaymentMode(ByVal resDict As Object)
    ResetAllInputs
    mMode = "PAYMENT"
    Me.Caption = APP_NAME & " - Demonstration Payment"
    lblTitle.Caption = "Demonstration Payment Submission"
    lblSubtitle.Caption = "Booking: " & modUtilities.SafeDictStr(resDict, "reservationRef") & _
                          "  |  Amount Due: " & modUtilities.FormatPhp(modUtilities.SafeDictDbl(resDict, "totalAmount", 0#))

    ShowDropdown 1, "Payment Method (Demo) *", Array(PAY_METHOD_GCASH, PAY_METHOD_MAYA, PAY_METHOD_BANK, PAY_METHOD_CASH), PAY_METHOD_GCASH

    ShowField 2, "Account / Payer Name *", modUtilities.SafeDictStr(resDict, "customerName")
    ShowField 3, "Transaction Reference Number *", "DEMO-" & Format$(Now, "mmddhhnn")
    ShowField 4, "Payment Notes (Optional)", ""
    lblNotice.Caption = "DEMONSTRATION ONLY: Never enter real card numbers, CVVs, banking passwords, PINs, or OTPs. Status starts as PENDING VERIFICATION."
    cmdSubmit.Caption = "Submit Payment"
    ApplyFormLayout 4, False, 0, 0, True
End Sub

Public Sub ConfigureLoginMode()
    ResetAllInputs
    mMode = "LOGIN"
    Me.Caption = APP_NAME & " - Account Login"
    lblTitle.Caption = "Account Login"
    lblSubtitle.Caption = "Sign in as Guest, Front Desk Staff, Manager, or Administrator."
    ShowField 1, "Username or Email Address *", ""
    ShowField 2, "Password *", ""
    txtF2.PasswordChar = "*"
    lblNotice.Caption = "Demo accounts: admin / Admin@123  |  manager / Manager@123" & vbCrLf & "frontdesk / Staff@123  |  juan.dela / Guest@123"
    cmdSubmit.Caption = "Log In"
    ApplyFormLayout 2, True, 0, 0, True
End Sub

Public Sub ConfigureRegistrationMode()
    ResetAllInputs
    mMode = "REGISTER"
    Me.Caption = APP_NAME & " - Create Your Account"
    lblTitle.Caption = "Create Your Account"
    lblSubtitle.Caption = "Register a Guest / Customer account to track inquiries and bookings."
    ShowField 1, "Full Name *", ""
    ShowField 2, "Email Address *", ""
    ShowField 3, "Contact Number *", ""
    ShowField 4, "Username (3 to 32 chars) *", ""
    ShowField 5, "Password (min 6 chars) *", ""
    ShowField 6, "Confirm Password *", ""
    txtF5.PasswordChar = "*"
    txtF6.PasswordChar = "*"
    lblNotice.Caption = "New registrations are assigned the Guest / Customer role."
    cmdSubmit.Caption = "Create Account"
    ApplyFormLayout 6, False, 0, 0, False
End Sub

Public Sub ConfigureGuestInquiryMode(ByVal defaultCategory As String, ByVal defName As String, _
                                     ByVal defEmail As String, ByVal defContact As String)
    ResetAllInputs
    mMode = "GUEST_INQUIRY"
    Me.Caption = APP_NAME & " - Submit Guest Inquiry"
    lblTitle.Caption = "Guest Inquiry Form"
    lblSubtitle.Caption = "Your inquiry will be saved and routed directly to Lakbay Voyage staff."
    ShowField 1, "Full Name *", defName
    ShowField 2, "Email Address *", defEmail
    ShowField 3, "Contact Number *", defContact
    ShowDropdown 4, "Inquiry Category *", Array(INQ_CAT_GENERAL, INQ_CAT_TOUR, INQ_CAT_AIRLINE, INQ_CAT_MARITIME, INQ_CAT_HOTEL), IIf(Len(defaultCategory) > 0, defaultCategory, INQ_CAT_GENERAL)
    ShowField 5, "Subject *", ""
    ShowField 6, "Message *", ""
    lblNotice.Caption = "Your inquiry starts with status NEW and is tracked in My Inquiries."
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
    lblSubtitle.Caption = "Confirm traveler contact details before proceeding to Booking Review."
    ShowField 1, "Full Name *", defName
    ShowField 2, "Contact Number *", defContact
    ShowField 3, "Email Address *", defEmail
    ShowField 4, "Number of Travelers / Guests (1 to 50) *", IIf(Len(defPax) > 0, defPax, "1")
    ShowField 5, "Special Requests (Optional)", defRequests
    lblNotice.Caption = "Your booking will be saved to Lakbay Voyage's persistent reservation queue."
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
    lblTitle.Caption = "Tour Package Booking Form"
    lblSubtitle.Caption = "Complete traveler details, travel date, and package selection in one step."
    ShowField 1, "Full Name *", defName
    ShowField 2, "Contact Number *", defContact
    ShowField 3, "Email Address *", defEmail
    ShowField 4, "Number of Travelers (1 to 50) *", IIf(Len(defPax) > 0, defPax, "1")
    ShowField 5, "Preferred Travel Date (YYYY-MM-DD) *", IIf(Len(defaultDate) > 0, defaultDate, Format$(Date + 14, "yyyy-mm-dd"))
    ShowDropdown 6, "Select Tour Package *", pkgItems, defPkgLabel
    ShowField 7, "Special Requests (Optional)", defRequests
    lblNotice.Caption = "Your booking proceeds to Review before saving to Lakbay Voyage."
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
    lblTitle.Caption = "General Booking Reservation"
    lblSubtitle.Caption = "Enter guest details, reservation date, service type, and requests."
    ShowField 1, "Full Name *", defName
    ShowField 2, "Contact Number *", defContact
    ShowField 3, "Email Address *", defEmail
    ShowField 4, "Number of Guests (1 to 50) *", IIf(Len(defGuests) > 0, defGuests, "1")
    ShowField 5, "Reservation Date (YYYY-MM-DD) *", IIf(Len(defaultDate) > 0, defaultDate, Format$(Date + 7, "yyyy-mm-dd"))
    ShowDropdown 6, "Service / Consultation Type *", _
        Array("Custom Travel & Consultation", "Group Tour Coordination", "Airport & Ground Transfers", "Corporate Travel Booking", "General Travel Assistance"), _
        IIf(Len(defService) > 0, defService, "Custom Travel & Consultation")
    ShowField 7, "Additional Requests (Optional)", defRequests
    lblNotice.Caption = "Your reservation proceeds to Review before saving to Lakbay Voyage."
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

    Select Case mMode
        Case "FLIGHT_SEARCH"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Or Not modValidation.IsRequiredFilled(txtF2.Text) Then
                MsgBox "Origin and Destination are required.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidDateInput(txtF3.Text, True, dt1) Then
                MsgBox "Enter a valid future Departure Date (YYYY-MM-DD).", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidPositiveInt(txtF6.Text, 1, 20, n) Then
                MsgBox "Passengers must be between 1 and 20.", vbExclamation, APP_NAME: Exit Sub
            End If
            OutField1 = GetFieldValue(1): OutField2 = GetFieldValue(2)
            OutField3 = Format$(dt1, "yyyy-mm-dd"): OutField4 = GetFieldValue(4)
            OutField5 = IIf(Len(GetFieldValue(5)) > 0, GetFieldValue(5), "Round trip")
            OutField6 = CStr(n)
            OutField7 = IIf(Len(GetFieldValue(7)) > 0, GetFieldValue(7), "Economy")
            OutField8 = IIf(Len(GetFieldValue(8)) > 0, GetFieldValue(8), "Any airline")

        Case "VESSEL_SEARCH"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Or Not modValidation.IsRequiredFilled(txtF2.Text) Then
                MsgBox "Departure and Arrival ports are required.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidDateInput(txtF3.Text, True, dt1) Then
                MsgBox "Enter a valid future Departure Date (YYYY-MM-DD).", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidPositiveInt(txtF5.Text, 1, 20, n) Then
                MsgBox "Passengers must be between 1 and 20.", vbExclamation, APP_NAME: Exit Sub
            End If
            OutField1 = GetFieldValue(1): OutField2 = GetFieldValue(2)
            OutField3 = Format$(dt1, "yyyy-mm-dd"): OutField4 = GetFieldValue(4)
            OutField5 = CStr(n)
            OutField6 = IIf(Len(GetFieldValue(6)) > 0, GetFieldValue(6), "Tourist Class")
            OutField7 = IIf(Len(GetFieldValue(7)) > 0, GetFieldValue(7), "One way")
            OutField8 = IIf(Len(GetFieldValue(8)) > 0, GetFieldValue(8), "Any operator")

        Case "HOTEL_SEARCH"
            If Not modValidation.IsRequiredFilled(txtF1.Text) Then MsgBox "Destination is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidDateInput(txtF2.Text, True, dt1) Then MsgBox "Valid future Check-in Date is required.", vbExclamation, APP_NAME: Exit Sub
            If Not modValidation.IsValidDateInput(txtF3.Text, True, dt2) Or dt2 <= dt1 Then
                MsgBox "Check-out Date must be after Check-in Date.", vbExclamation, APP_NAME: Exit Sub
            End If
            If Not modValidation.IsValidPositiveInt(txtF4.Text, 1, 20, n) Then MsgBox "Guests must be 1 to 20.", vbExclamation, APP_NAME: Exit Sub
            OutField4 = CStr(n)
            If Not modValidation.IsValidPositiveInt(txtF5.Text, 1, 10, n) Then MsgBox "Rooms must be 1 to 10.", vbExclamation, APP_NAME: Exit Sub
            OutField5 = CStr(n)
            OutField1 = GetFieldValue(1)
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
                MsgBox "Select a valid demonstration payment method.", vbExclamation, APP_NAME: Exit Sub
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
            If Not modValidation.IsValidDateInput(txtF5.Text, True, dt1) Then MsgBox "Enter a valid today or future date (YYYY-MM-DD).", vbExclamation, APP_NAME: Exit Sub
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


