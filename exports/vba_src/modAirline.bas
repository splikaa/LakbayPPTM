Attribute VB_Name = "modAirline"
Option Explicit

' =============================================================================
' Module: modAirline
' Purpose: Interactive Airline Flight Inquiry, Results, Passenger Details,
'          Review, Payment, Confirmation, and Printable Ticket Export
'          (Slides 39 to 44).
' =============================================================================

Private mOrigin As String
Private mDestination As String
Private mDepDate As String
Private mRetDate As String
Private mTripType As String
Private mPaxCount As Long
Private mCabinClass As String
Private mPrefAirline As String

Private mSelAirline As String
Private mSelFlightNo As String
Private mSelDepTime As String
Private mSelArrTime As String
Private mSelBaseFare As Double
Private mSelTaxFee As Double

Private mFirstName As String
Private mLastName As String
Private mDob As String
Private mGender As String
Private mEmail As String
Private mMobile As String

Private mSavedResRef As String
Private mLastPayMethod As String
Private mLastPayRef As String

Private mCardAirline(1 To 3) As String
Private mCardFlightNo(1 To 3) As String
Private mCardDepTime(1 To 3) As String
Private mCardArrTime(1 To 3) As String
Private mCardBaseFare(1 To 3) As Double
Private mCardTaxFee(1 To 3) As Double

Public Sub EnsureDefaultFlightContext()
    If Len(mOrigin) > 0 Then Exit Sub
    mOrigin = "Manila - Ninoy Aquino International Airport (MNL)"
    mDestination = "Cebu - Mactan-Cebu International Airport (CEB)"
    mDepDate = Format$(Date + 14, "yyyy-mm-dd")
    mRetDate = Format$(Date + 18, "yyyy-mm-dd")
    mTripType = "Round trip"
    mPaxCount = 1
    mCabinClass = "Economy"
    mPrefAirline = "Any airline"
    ResetDefaultCards
    mSelAirline = mCardAirline(1)
    mSelFlightNo = mCardFlightNo(1)
    mSelDepTime = mCardDepTime(1)
    mSelArrTime = mCardArrTime(1)
    mSelBaseFare = mCardBaseFare(1)
    mSelTaxFee = mCardTaxFee(1)
End Sub

Private Sub ResetDefaultCards()
    mCardAirline(1) = "Sampaguita Air": mCardFlightNo(1) = "SA 101": mCardDepTime(1) = "06:30": mCardArrTime(1) = "08:00": mCardBaseFare(1) = 3450#: mCardTaxFee(1) = 350#
    mCardAirline(2) = "Island Wings":   mCardFlightNo(2) = "IW 205": mCardDepTime(2) = "10:15": mCardArrTime(2) = "11:50": mCardBaseFare(2) = 2980#: mCardTaxFee(2) = 320#
    mCardAirline(3) = "Pearl Pacific":  mCardFlightNo(3) = "PP 330": mCardDepTime(3) = "15:40": mCardArrTime(3) = "17:10": mCardBaseFare(3) = 3890#: mCardTaxFee(3) = 380#
End Sub

Public Sub RefreshFlightSearchSlide()
    Dim sl As Slide
    EnsureDefaultFlightContext
    Set sl = modNavigation.GetSlideByTag(TAG_FLIGHT_SEARCH)
    If sl Is Nothing Then Exit Sub

    modUtilities.SetShapeTextSafe sl, "TextBox 3271", modUtilities.FormatShortPlaceLabel(mOrigin)
    modUtilities.SetShapeTextSafe sl, "TextBox 3277", modUtilities.FormatShortPlaceLabel(mDestination)
    modUtilities.SetShapeTextSafe sl, "TextBox 3283", mDepDate
    modUtilities.SetShapeTextSafe sl, "TextBox 3289", IIf(Len(mRetDate) > 0, mRetDate, "One way")
    modUtilities.SetShapeTextSafe sl, "TextBox 3295", mTripType
    modUtilities.SetShapeTextSafe sl, "TextBox 3301", CStr(mPaxCount) & IIf(mPaxCount = 1, " Adult", " Adults")
    modUtilities.SetShapeTextSafe sl, "TextBox 3307", mCabinClass
    modUtilities.SetShapeTextSafe sl, "TextBox 3313", mPrefAirline
End Sub

Public Sub Airline_EditSearchCriteria()
    EnsureDefaultFlightContext
    frmTravelInput.ConfigureFlightSearch mOrigin, mDestination, mDepDate, mRetDate, mTripType, CStr(mPaxCount), mCabinClass, mPrefAirline
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    mOrigin = frmTravelInput.OutField1
    mDestination = frmTravelInput.OutField2
    mDepDate = frmTravelInput.OutField3
    mRetDate = frmTravelInput.OutField4
    mTripType = frmTravelInput.OutField5
    mPaxCount = CLng(Val(frmTravelInput.OutField6))
    If mPaxCount < 1 Then mPaxCount = 1
    mCabinClass = frmTravelInput.OutField7
    mPrefAirline = frmTravelInput.OutField8
    mSavedResRef = ""

    RefreshFlightSearchSlide
    Airline_SearchFlights
End Sub

Public Sub Airline_SearchFlights()
    Dim sl As Slide
    Dim mult As Double
    Dim origCode As String, destCode As String
    Dim i As Long, j As Long
    Dim sAir As String, sNo As String, sDep As String, sArr As String
    Dim dBase As Double, dTax As Double
    Dim scoreI As Long, scoreJ As Long

    EnsureDefaultFlightContext
    ResetDefaultCards

    ' Prioritize matching preferred airline first when selected
    If Len(mPrefAirline) > 0 And StrComp(mPrefAirline, "Any airline", vbTextCompare) <> 0 Then
        Select Case LCase$(Trim$(mPrefAirline))
            Case "philippine airlines"
                mCardAirline(1) = "Philippine Airlines": mCardFlightNo(1) = "PR 184": mCardDepTime(1) = "07:00": mCardArrTime(1) = "08:30": mCardBaseFare(1) = 3650#: mCardTaxFee(1) = 360#
            Case "cebu pacific"
                mCardAirline(1) = "Cebu Pacific": mCardFlightNo(1) = "5J 561": mCardDepTime(1) = "09:20": mCardArrTime(1) = "10:55": mCardBaseFare(1) = 2890#: mCardTaxFee(1) = 320#
            Case "airasia philippines"
                mCardAirline(1) = "AirAsia Philippines": mCardFlightNo(1) = "Z2 775": mCardDepTime(1) = "12:15": mCardArrTime(1) = "13:50": mCardBaseFare(1) = 2790#: mCardTaxFee(1) = 310#
            Case "pal express"
                mCardAirline(1) = "PAL Express": mCardFlightNo(1) = "2P 2145": mCardDepTime(1) = "08:40": mCardArrTime(1) = "10:15": mCardBaseFare(1) = 3350#: mCardTaxFee(1) = 350#
            Case "sunlight air"
                mCardAirline(1) = "Sunlight Air": mCardFlightNo(1) = "2R 882": mCardDepTime(1) = "11:10": mCardArrTime(1) = "12:40": mCardBaseFare(1) = 3190#: mCardTaxFee(1) = 330#
            Case "airswift"
                mCardAirline(1) = "AirSWIFT": mCardFlightNo(1) = "T6 112": mCardDepTime(1) = "13:25": mCardArrTime(1) = "14:55": mCardBaseFare(1) = 3950#: mCardTaxFee(1) = 380#
            Case Else
                For i = 1 To 2
                    For j = i + 1 To 3
                        scoreI = IIf(StrComp(mCardAirline(i), mPrefAirline, vbTextCompare) = 0, 0, 1)
                        scoreJ = IIf(StrComp(mCardAirline(j), mPrefAirline, vbTextCompare) = 0, 0, 1)
                        If scoreJ < scoreI Then
                            sAir = mCardAirline(i): sNo = mCardFlightNo(i): sDep = mCardDepTime(i): sArr = mCardArrTime(i): dBase = mCardBaseFare(i): dTax = mCardTaxFee(i)
                            mCardAirline(i) = mCardAirline(j): mCardFlightNo(i) = mCardFlightNo(j): mCardDepTime(i) = mCardDepTime(j): mCardArrTime(i) = mCardArrTime(j): mCardBaseFare(i) = mCardBaseFare(j): mCardTaxFee(i) = mCardTaxFee(j)
                            mCardAirline(j) = sAir: mCardFlightNo(j) = sNo: mCardDepTime(j) = sDep: mCardArrTime(j) = sArr: mCardBaseFare(j) = dBase: mCardTaxFee(j) = dTax
                        End If
                    Next j
                Next i
        End Select
    End If

    mult = CabinMultiplier(mCabinClass)
    origCode = modUtilities.ExtractAirportCode(mOrigin)
    destCode = modUtilities.ExtractAirportCode(mDestination)

    Set sl = modNavigation.GetSlideByTag(TAG_FLIGHT_RESULTS)
    If Not sl Is Nothing Then
        modUtilities.SetShapeTextSafe sl, "Google Shape;3297;p84", _
            modUtilities.FormatShortPlaceLabel(mOrigin) & " to " & modUtilities.FormatShortPlaceLabel(mDestination) & "  |  " & mDepDate & "  |  " & CStr(mPaxCount) & IIf(mPaxCount = 1, " passenger", " passengers") & "  |  " & mCabinClass & " (" & mTripType & ")"

        modUtilities.SetShapeTextSafe sl, "Google Shape;3305;p84", mCardAirline(1)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3306;p84", "Flight " & mCardFlightNo(1)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3307;p84", mCardDepTime(1)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3308;p84", origCode
        modUtilities.SetShapeTextSafe sl, "Google Shape;3311;p84", mCardArrTime(1)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3312;p84", destCode
        modUtilities.SetShapeTextSafe sl, "Google Shape;3313;p84", modUtilities.FormatPhpWhole(mCardBaseFare(1) * mult)

        modUtilities.SetShapeTextSafe sl, "Google Shape;3316;p84", mCardAirline(2)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3317;p84", "Flight " & mCardFlightNo(2)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3318;p84", mCardDepTime(2)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3319;p84", origCode
        modUtilities.SetShapeTextSafe sl, "Google Shape;3322;p84", mCardArrTime(2)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3323;p84", destCode
        modUtilities.SetShapeTextSafe sl, "Google Shape;3324;p84", modUtilities.FormatPhpWhole(mCardBaseFare(2) * mult)

        modUtilities.SetShapeTextSafe sl, "Google Shape;3327;p84", mCardAirline(3)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3328;p84", "Flight " & mCardFlightNo(3)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3329;p84", mCardDepTime(3)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3330;p84", origCode
        modUtilities.SetShapeTextSafe sl, "Google Shape;3333;p84", mCardArrTime(3)
        modUtilities.SetShapeTextSafe sl, "Google Shape;3334;p84", destCode
        modUtilities.SetShapeTextSafe sl, "Google Shape;3335;p84", modUtilities.FormatPhpWhole(mCardBaseFare(3) * mult)
    End If

    modAuditLogs.WriteAuditLog "FLIGHT_INQUIRY", "AIRLINE", mOrigin & "->" & mDestination, "", mCabinClass, _
        "Date: " & mDepDate & " | Pax: " & CStr(mPaxCount)
    modNavigation.GoToPage TAG_FLIGHT_RESULTS
End Sub

Private Function CabinMultiplier(ByVal cabin As String) As Double
    Select Case LCase$(Trim$(cabin))
        Case "business", "business class": CabinMultiplier = 1.75
        Case "premium economy": CabinMultiplier = 1.3
        Case Else: CabinMultiplier = 1#
    End Select
End Function

Public Sub Airline_SelectFlight1()
    EnsureDefaultFlightContext
    If Len(mCardAirline(1)) = 0 Then ResetDefaultCards
    SelectFlightInternal mCardAirline(1), mCardFlightNo(1), mCardDepTime(1), mCardArrTime(1), mCardBaseFare(1), mCardTaxFee(1)
End Sub

Public Sub Airline_SelectFlight2()
    EnsureDefaultFlightContext
    If Len(mCardAirline(2)) = 0 Then ResetDefaultCards
    SelectFlightInternal mCardAirline(2), mCardFlightNo(2), mCardDepTime(2), mCardArrTime(2), mCardBaseFare(2), mCardTaxFee(2)
End Sub

Public Sub Airline_SelectFlight3()
    EnsureDefaultFlightContext
    If Len(mCardAirline(3)) = 0 Then ResetDefaultCards
    SelectFlightInternal mCardAirline(3), mCardFlightNo(3), mCardDepTime(3), mCardArrTime(3), mCardBaseFare(3), mCardTaxFee(3)
End Sub

Private Sub SelectFlightInternal(ByVal airlineName As String, ByVal fltNo As String, _
                                 ByVal depT As String, ByVal arrT As String, _
                                 ByVal unitBase As Double, ByVal unitTax As Double)
    Dim mult As Double
    If Not modRoles.RequireLoginForBooking("Airline Flight Booking") Then Exit Sub
    EnsureDefaultFlightContext
    mult = CabinMultiplier(mCabinClass)

    mSelAirline = airlineName
    mSelFlightNo = fltNo
    mSelDepTime = depT
    mSelArrTime = arrT
    mSelBaseFare = Round(unitBase * mult * mPaxCount, 2)
    mSelTaxFee = Round(unitTax * mPaxCount, 2)
    mSavedResRef = ""

    ' Pre-fill passenger from logged-in user if blank
    If Len(mFirstName) = 0 And modAuthentication.IsLoggedIn() Then
        Dim parts() As String
        parts = Split(Trim$(modAuthentication.GetCurrentUserFullName()), " ")
        If UBound(parts) >= 0 Then mFirstName = parts(0)
        If UBound(parts) >= 1 Then mLastName = Trim$(Mid$(modAuthentication.GetCurrentUserFullName(), Len(parts(0)) + 2))
        mEmail = modAuthentication.GetCurrentUserEmail()
        mMobile = modAuthentication.GetCurrentUserContact()
    End If

    RefreshFlightDetailsSlide
    modNavigation.GoToPage TAG_FLIGHT_DETAILS
End Sub

Public Sub RefreshFlightDetailsSlide()
    Dim sl As Slide
    Set sl = modNavigation.GetSlideByTag(TAG_FLIGHT_DETAILS)
    If sl Is Nothing Then Exit Sub

    Dim fn As String, ln As String, em As String, mo As String
    fn = IIf(Len(mFirstName) > 0, mFirstName, "Click 'Edit Passenger Details'")
    ln = IIf(Len(mLastName) > 0, mLastName, "-")
    em = IIf(Len(mEmail) > 0, mEmail, "name@email.com")
    mo = IIf(Len(mMobile) > 0, mMobile, "+63 9XX XXX XXXX")

    ' Update both shape layers on Slide 41 for clean visual parity
    modUtilities.SetShapeTextSafe sl, "TextBox 35", fn
    modUtilities.SetShapeTextSafe sl, "TextBox 99", fn
    modUtilities.SetShapeTextSafe sl, "TextBox 38", ln
    modUtilities.SetShapeTextSafe sl, "TextBox 105", ln
    modUtilities.SetShapeTextSafe sl, "TextBox 41", IIf(Len(mDob) > 0, mDob, "1995-05-15")
    modUtilities.SetShapeTextSafe sl, "TextBox 111", IIf(Len(mDob) > 0, mDob, "1995-05-15")
    modUtilities.SetShapeTextSafe sl, "TextBox 44", IIf(Len(mGender) > 0, mGender, "Unspecified")
    modUtilities.SetShapeTextSafe sl, "TextBox 117", IIf(Len(mGender) > 0, mGender, "Unspecified")
    modUtilities.SetShapeTextSafe sl, "TextBox 47", em
    modUtilities.SetShapeTextSafe sl, "TextBox 123", em
    modUtilities.SetShapeTextSafe sl, "TextBox 50", mo
    modUtilities.SetShapeTextSafe sl, "TextBox 129", mo

    modUtilities.SetShapeTextSafe sl, "TextBox 53", mSelAirline & " | " & mSelFlightNo
    modUtilities.SetShapeTextSafe sl, "TextBox 137", mSelAirline & " | " & mSelFlightNo
    modUtilities.SetShapeTextSafe sl, "TextBox 55", modUtilities.FormatShortPlaceLabel(mOrigin) & " -> " & modUtilities.FormatShortPlaceLabel(mDestination)
    modUtilities.SetShapeTextSafe sl, "TextBox 141", modUtilities.FormatShortPlaceLabel(mOrigin) & " -> " & modUtilities.FormatShortPlaceLabel(mDestination)
    modUtilities.SetShapeTextSafe sl, "TextBox 57", mDepDate
    modUtilities.SetShapeTextSafe sl, "TextBox 145", mDepDate
    modUtilities.SetShapeTextSafe sl, "TextBox 59", CStr(mPaxCount) & " Adult(s) | " & mCabinClass
    modUtilities.SetShapeTextSafe sl, "TextBox 149", CStr(mPaxCount) & " Adult(s) | " & mCabinClass
End Sub

Public Sub Airline_EditPassengerDetails()
    If Not modRoles.RequireLoginForBooking("Airline Flight Booking") Then Exit Sub
    EnsureDefaultFlightContext
    frmTravelInput.ConfigurePassengerDetails "Airline Passenger Details", mFirstName, mLastName, mDob, mGender, mEmail, mMobile
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    mFirstName = frmTravelInput.OutField1
    mLastName = frmTravelInput.OutField2
    mDob = frmTravelInput.OutField3
    mGender = frmTravelInput.OutField4
    mEmail = frmTravelInput.OutField5
    mMobile = frmTravelInput.OutField6
    RefreshFlightDetailsSlide
End Sub

Public Sub Airline_ContinueToReview()
    Dim sl As Slide
    If Not modRoles.RequireLoginForBooking("Airline Flight Booking") Then Exit Sub
    EnsureDefaultFlightContext

    If Not modValidation.IsRequiredFilled(mFirstName) Or Not modValidation.IsRequiredFilled(mLastName) Or _
       Not modValidation.IsValidEmail(mEmail) Or Not modValidation.IsValidContactNumber(mMobile) Then
        Airline_EditPassengerDetails
        If Not modValidation.IsRequiredFilled(mFirstName) Or Not modValidation.IsValidEmail(mEmail) Then Exit Sub
    End If

    Set sl = modNavigation.GetSlideByTag(TAG_FLIGHT_REVIEW)
    If Not sl Is Nothing Then
        modUtilities.SetShapeTextSafe sl, "TextBox 47", mSelAirline & " | Flight " & mSelFlightNo & " (" & mCabinClass & ")"
        modUtilities.SetShapeTextSafe sl, "TextBox 49", mSelDepTime & "  |  " & modUtilities.FormatShortPlaceLabel(mOrigin)
        modUtilities.SetShapeTextSafe sl, "TextBox 51", mSelArrTime & "  |  " & modUtilities.FormatShortPlaceLabel(mDestination)
        modUtilities.SetShapeTextSafe sl, "TextBox 54", mDepDate
        modUtilities.SetShapeTextSafe sl, "TextBox 56", Trim$(mFirstName & " " & mLastName) & " | " & CStr(mPaxCount) & " Passenger(s)"
        modUtilities.SetShapeTextSafe sl, "TextBox 58", mEmail & " | " & mMobile
        modUtilities.SetShapeTextSafe sl, "TextBox 62", modUtilities.FormatPhp(mSelBaseFare)
        modUtilities.SetShapeTextSafe sl, "TextBox 64", modUtilities.FormatPhp(mSelTaxFee)
        modUtilities.SetShapeTextSafe sl, "TextBox 66", modUtilities.FormatPhp(0#)
        modUtilities.SetShapeTextSafe sl, "TextBox 68", modUtilities.FormatPhp(mSelBaseFare + mSelTaxFee)
    End If
    modNavigation.GoToPage TAG_FLIGHT_REVIEW
End Sub

Public Sub Airline_ProceedToPayment()
    Dim errMsg As String
    Dim slPay As Slide
    Dim fullName As String

    If Not modRoles.RequireLoginForBooking("Airline Flight Booking") Then Exit Sub
    EnsureDefaultFlightContext
    fullName = Trim$(mFirstName & " " & mLastName)

    If Len(mSavedResRef) = 0 Then
        If Not modReservations.CreateReservationRecord( _
            fullName, mEmail, mMobile, CAT_AIRLINE, _
            mSelAirline & " Flight " & mSelFlightNo, _
            mOrigin & " -> " & mDestination & " | " & mSelDepTime & "-" & mSelArrTime & " | " & mCabinClass & " | " & mTripType, _
            mDepDate, mRetDate, mPaxCount, mSelBaseFare, mSelTaxFee, 0#, _
            "DOB: " & mDob & " | Gender: " & mGender, mSavedResRef, errMsg) Then
            MsgBox "Could not save airline booking:" & vbCrLf & errMsg, vbExclamation, APP_NAME
            Exit Sub
        End If
    End If

    Set slPay = modNavigation.GetSlideByTag(TAG_FLIGHT_PAY)
    If Not slPay Is Nothing Then
        modUtilities.SetShapeTextSafe slPay, "TextBox 92", modUtilities.FormatPhp(mSelBaseFare + mSelTaxFee)
        modUtilities.SetShapeTextSafe slPay, "TextBox 96", "Booking Ref: " & mSavedResRef & " | Payment Status: " & PAY_UNPAID
    End If
    modNavigation.GoToPage TAG_FLIGHT_PAY
End Sub

Public Sub Airline_SubmitPayment()
    Dim res As Object
    Dim payRef As String
    Dim errMsg As String
    Dim slDone As Slide
    Dim slPay As Slide

    If Not modRoles.RequireLoginForBooking("Airline Payment") Then Exit Sub

    If Len(mSavedResRef) = 0 Then
        Airline_ProceedToPayment
        If Len(mSavedResRef) = 0 Then Exit Sub
    End If

    Set res = modReservations.FindReservationByRef(mSavedResRef, False)
    If res Is Nothing Then
        MsgBox "Airline reservation could not be loaded.", vbExclamation, APP_NAME
        Exit Sub
    End If

    frmTravelInput.ConfigurePaymentMode res
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    If Not modPayments.SubmitDemoPayment(mSavedResRef, frmTravelInput.OutField1, frmTravelInput.OutField2, _
                                         frmTravelInput.OutField3, frmTravelInput.OutField4, payRef, errMsg) Then
        MsgBox "Payment could not be recorded:" & vbCrLf & errMsg, vbExclamation, APP_NAME
        Exit Sub
    End If

    mLastPayMethod = frmTravelInput.OutField1
    mLastPayRef = payRef

    Set slPay = modNavigation.GetSlideByTag(TAG_FLIGHT_PAY)
    If Not slPay Is Nothing Then
        modUtilities.SetShapeTextSafe slPay, "TextBox 66", frmTravelInput.OutField1
        modUtilities.SetShapeTextSafe slPay, "TextBox 72", frmTravelInput.OutField2
        modUtilities.SetShapeTextSafe slPay, "TextBox 78", frmTravelInput.OutField3
        modUtilities.SetShapeTextSafe slPay, "TextBox 84", frmTravelInput.OutField4
        modUtilities.SetShapeTextSafe slPay, "TextBox 96", "Payment Status: " & PAY_PENDING & " (" & payRef & ")"
    End If

    Set slDone = modNavigation.GetSlideByTag(TAG_FLIGHT_DONE)
    If Not slDone Is Nothing Then
        modUtilities.SetShapeTextSafe slDone, "TextBox 70", mSavedResRef
        modUtilities.SetShapeTextSafe slDone, "TextBox 72", _
            mSelAirline & " " & mSelFlightNo & " | " & mOrigin & " -> " & mDestination & " | " & mDepDate & " | " & modUtilities.FormatPhp(mSelBaseFare + mSelTaxFee)
        modUtilities.SetShapeTextSafe slDone, "TextBox 74", _
            "Passenger: " & Trim$(mFirstName & " " & mLastName) & "  |  Booking: " & RES_SUBMITTED & "  |  Payment: " & PAY_PENDING & " (" & payRef & ")"
    End If

    modNavigation.GoToPage TAG_FLIGHT_DONE
End Sub

Public Sub Airline_PrintTicket()
    Dim outPath As String
    Dim txt As String

    If Len(mSavedResRef) = 0 Then
        MsgBox "No completed airline reservation is loaded to export.", vbInformation, APP_NAME
        Exit Sub
    End If

    modUtilities.EnsureFolderExists modUtilities.GetReportsFolderPath()
    outPath = modUtilities.GetReportsFolderPath() & "\ticket_" & mSavedResRef & ".txt"
    txt = "LAKBAY VOYAGE - AIRLINE BOOKING RECEIPT (DEMONSTRATION)" & vbCrLf & _
          String$(58, "=") & vbCrLf & _
          "Booking Reference : " & mSavedResRef & vbCrLf & _
          "Payment Reference : " & mLastPayRef & " (" & mLastPayMethod & ")" & vbCrLf & _
          "Passenger         : " & Trim$(mFirstName & " " & mLastName) & vbCrLf & _
          "Email / Mobile    : " & mEmail & " / " & mMobile & vbCrLf & _
          "Flight            : " & mSelAirline & " " & mSelFlightNo & " (" & mCabinClass & ")" & vbCrLf & _
          "Route             : " & mOrigin & " -> " & mDestination & vbCrLf & _
          "Schedule          : " & mDepDate & " (" & mSelDepTime & " - " & mSelArrTime & ")" & vbCrLf & _
          "Passengers        : " & CStr(mPaxCount) & vbCrLf & _
          "Total Amount      : " & modUtilities.FormatPhp(mSelBaseFare + mSelTaxFee) & vbCrLf & _
          "Booking Status    : " & RES_SUBMITTED & vbCrLf & _
          "Payment Status    : " & PAY_PENDING & vbCrLf & _
          "Generated At      : " & modUtilities.NowIso() & vbCrLf

    If modDataStorage.ExportTextFileUtf8(outPath, txt) Then
        MsgBox "Ticket receipt saved to:" & vbCrLf & outPath, vbInformation, APP_NAME
    End If
End Sub

Public Sub Airline_BackToSearch(): modNavigation.GoToPage TAG_FLIGHT_SEARCH: End Sub
Public Sub Airline_BackToResults(): modNavigation.GoToPage TAG_FLIGHT_RESULTS: End Sub
Public Sub Airline_BackToDetails(): modNavigation.GoToPage TAG_FLIGHT_DETAILS: End Sub
Public Sub Airline_BackToReview(): modNavigation.GoToPage TAG_FLIGHT_REVIEW: End Sub
