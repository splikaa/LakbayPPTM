Attribute VB_Name = "modMaritime"
Option Explicit

' =============================================================================
' Module: modMaritime
' Purpose: Interactive Maritime Vessel Booking, Selection, Passenger Details,
'          Review, Ticket Payment, Confirmation, and Printable Ticket Export
'          (Slides 45 to 50).
' =============================================================================

Private mDepPort As String
Private mArrPort As String
Private mDepDate As String
Private mRetDate As String
Private mPaxCount As Long
Private mAccommodation As String
Private mTripType As String
Private mOperator As String

Private mSelVessel As String
Private mSelClass As String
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

Private mCardVessel(1 To 3) As String
Private mCardClass(1 To 3) As String
Private mCardDepTime(1 To 3) As String
Private mCardArrTime(1 To 3) As String
Private mCardBaseFare(1 To 3) As Double
Private mCardTaxFee(1 To 3) As Double

Public Sub EnsureDefaultVesselContext()
    If Len(mDepPort) > 0 Then Exit Sub
    mDepPort = "Cebu - Pier 1"
    mArrPort = "Tagbilaran / Panglao - Port of Tagbilaran"
    mDepDate = Format$(Date + 14, "yyyy-mm-dd")
    mRetDate = Format$(Date + 16, "yyyy-mm-dd")
    mPaxCount = 1
    mAccommodation = "Tourist Class"
    mTripType = "One way"
    mOperator = "Any operator"
    ResetDefaultVesselCards
    mSelVessel = mCardVessel(1)
    mSelClass = mCardClass(1)
    mSelDepTime = mCardDepTime(1)
    mSelArrTime = mCardArrTime(1)
    mSelBaseFare = mCardBaseFare(1)
    mSelTaxFee = mCardTaxFee(1)
End Sub

Private Sub ResetDefaultVesselCards()
    mCardVessel(1) = "MV Sample Voyager": mCardClass(1) = "Deck / Tourist Class": mCardDepTime(1) = "06:00": mCardArrTime(1) = "08:00": mCardBaseFare(1) = 650#: mCardTaxFee(1) = 50#
    mCardVessel(2) = "MV Dagat Demo":     mCardClass(2) = "Tourist Class":        mCardDepTime(2) = "09:30": mCardArrTime(2) = "11:40": mCardBaseFare(2) = 720#: mCardTaxFee(2) = 50#
    mCardVessel(3) = "MV Pearl Sample":   mCardClass(3) = "Business Class":       mCardDepTime(3) = "14:00": mCardArrTime(3) = "16:00": mCardBaseFare(3) = 890#: mCardTaxFee(3) = 60#
End Sub

Public Sub RefreshVesselSearchSlide()
    Dim sl As Slide
    EnsureDefaultVesselContext
    Set sl = modNavigation.GetSlideByTag(TAG_VESSEL_SEARCH)
    If sl Is Nothing Then Exit Sub

    modUtilities.SetShapeTextSafe sl, "TextBox 68", modUtilities.FormatShortPlaceLabel(mDepPort)
    modUtilities.SetShapeTextSafe sl, "TextBox 74", modUtilities.FormatShortPlaceLabel(mArrPort)
    modUtilities.SetShapeTextSafe sl, "TextBox 80", mDepDate
    modUtilities.SetShapeTextSafe sl, "TextBox 86", IIf(Len(mRetDate) > 0, mRetDate, "One way")
    modUtilities.SetShapeTextSafe sl, "TextBox 92", CStr(mPaxCount) & IIf(mPaxCount = 1, " Adult", " Adults")
    modUtilities.SetShapeTextSafe sl, "TextBox 98", mAccommodation
    modUtilities.SetShapeTextSafe sl, "TextBox 104", mTripType
    modUtilities.SetShapeTextSafe sl, "TextBox 110", mOperator
End Sub

Public Sub Maritime_EditSearchCriteria()
    EnsureDefaultVesselContext
    frmTravelInput.ConfigureVesselSearch mDepPort, mArrPort, mDepDate, mRetDate, CStr(mPaxCount), mAccommodation, mTripType, mOperator
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    mDepPort = frmTravelInput.OutField1
    mArrPort = frmTravelInput.OutField2
    mDepDate = frmTravelInput.OutField3
    mRetDate = frmTravelInput.OutField4
    mPaxCount = CLng(Val(frmTravelInput.OutField5))
    If mPaxCount < 1 Then mPaxCount = 1
    mAccommodation = frmTravelInput.OutField6
    mTripType = frmTravelInput.OutField7
    mOperator = frmTravelInput.OutField8
    mSavedResRef = ""

    RefreshVesselSearchSlide
    Maritime_SearchVessels
End Sub

Public Sub Maritime_SearchVessels()
    Dim sl As Slide
    Dim depCity As String, arrCity As String
    EnsureDefaultVesselContext
    ResetDefaultVesselCards

    If Len(mOperator) > 0 And StrComp(mOperator, "Any operator", vbTextCompare) <> 0 Then
        Select Case LCase$(Trim$(mOperator))
            Case "2go travel"
                mCardVessel(1) = "2GO Travel - St. Michael": mCardClass(1) = mAccommodation: mCardDepTime(1) = "06:00": mCardArrTime(1) = "08:30": mCardBaseFare(1) = 950#: mCardTaxFee(1) = 75#
            Case "oceanjet"
                mCardVessel(1) = "OceanJet Fastcraft": mCardClass(1) = mAccommodation: mCardDepTime(1) = "07:30": mCardArrTime(1) = "09:30": mCardBaseFare(1) = 800#: mCardTaxFee(1) = 60#
            Case "supercat"
                mCardVessel(1) = "SuperCat Fast Ferry": mCardClass(1) = mAccommodation: mCardDepTime(1) = "08:15": mCardArrTime(1) = "10:15": mCardBaseFare(1) = 820#: mCardTaxFee(1) = 60#
            Case "cokaliong shipping"
                mCardVessel(1) = "Cokaliong Shipping": mCardClass(1) = mAccommodation: mCardDepTime(1) = "19:00": mCardArrTime(1) = "05:00": mCardBaseFare(1) = 780#: mCardTaxFee(1) = 60#
            Case "trans-asia shipping"
                mCardVessel(1) = "Trans-Asia Shipping": mCardClass(1) = mAccommodation: mCardDepTime(1) = "20:00": mCardArrTime(1) = "06:00": mCardBaseFare(1) = 840#: mCardTaxFee(1) = 65#
            Case "lite ferries"
                mCardVessel(1) = "Lite Ferries": mCardClass(1) = mAccommodation: mCardDepTime(1) = "12:00": mCardArrTime(1) = "16:00": mCardBaseFare(1) = 680#: mCardTaxFee(1) = 50#
            Case "starlite ferries"
                mCardVessel(1) = "Starlite Ferries": mCardClass(1) = mAccommodation: mCardDepTime(1) = "10:00": mCardArrTime(1) = "12:30": mCardBaseFare(1) = 710#: mCardTaxFee(1) = 55#
            Case "montenegro lines"
                mCardVessel(1) = "Montenegro Lines": mCardClass(1) = mAccommodation: mCardDepTime(1) = "11:00": mCardArrTime(1) = "13:30": mCardBaseFare(1) = 640#: mCardTaxFee(1) = 50#
        End Select
    End If

    depCity = modUtilities.ExtractCityName(mDepPort)
    arrCity = modUtilities.ExtractCityName(mArrPort)

    Set sl = modNavigation.GetSlideByTag(TAG_VESSEL_RESULTS)
    If Not sl Is Nothing Then
        modUtilities.SetShapeTextSafe sl, "TextBox 82", _
            modUtilities.FormatShortPlaceLabel(mDepPort) & " to " & modUtilities.FormatShortPlaceLabel(mArrPort) & "  |  " & mDepDate & "  |  " & CStr(mPaxCount) & IIf(mPaxCount = 1, " passenger", " passengers") & "  |  " & mAccommodation

        modUtilities.SetShapeTextSafe sl, "TextBox 96", mCardVessel(1)
        modUtilities.SetShapeTextSafe sl, "TextBox 97", mCardClass(1)
        modUtilities.SetShapeTextSafe sl, "TextBox 98", mCardDepTime(1)
        modUtilities.SetShapeTextSafe sl, "TextBox 99", depCity
        modUtilities.SetShapeTextSafe sl, "TextBox 102", mCardArrTime(1)
        modUtilities.SetShapeTextSafe sl, "TextBox 103", arrCity
        modUtilities.SetShapeTextSafe sl, "TextBox 104", modUtilities.FormatPhpWhole(mCardBaseFare(1))

        modUtilities.SetShapeTextSafe sl, "TextBox 108", mCardVessel(2)
        modUtilities.SetShapeTextSafe sl, "TextBox 109", mCardClass(2)
        modUtilities.SetShapeTextSafe sl, "TextBox 110", mCardDepTime(2)
        modUtilities.SetShapeTextSafe sl, "TextBox 111", depCity
        modUtilities.SetShapeTextSafe sl, "TextBox 114", mCardArrTime(2)
        modUtilities.SetShapeTextSafe sl, "TextBox 115", arrCity
        modUtilities.SetShapeTextSafe sl, "TextBox 116", modUtilities.FormatPhpWhole(mCardBaseFare(2))

        modUtilities.SetShapeTextSafe sl, "TextBox 120", mCardVessel(3)
        modUtilities.SetShapeTextSafe sl, "TextBox 121", mCardClass(3)
        modUtilities.SetShapeTextSafe sl, "TextBox 122", mCardDepTime(3)
        modUtilities.SetShapeTextSafe sl, "TextBox 123", depCity
        modUtilities.SetShapeTextSafe sl, "TextBox 126", mCardArrTime(3)
        modUtilities.SetShapeTextSafe sl, "TextBox 127", arrCity
        modUtilities.SetShapeTextSafe sl, "TextBox 128", modUtilities.FormatPhpWhole(mCardBaseFare(3))
    End If
    modAuditLogs.WriteAuditLog "VESSEL_INQUIRY", "MARITIME", mDepPort & "->" & mArrPort, "", mAccommodation, "Date: " & mDepDate
    modNavigation.GoToPage TAG_VESSEL_RESULTS
End Sub

Public Sub Maritime_SelectVessel1()
    EnsureDefaultVesselContext
    If Len(mCardVessel(1)) = 0 Then ResetDefaultVesselCards
    SelectVesselInternal mCardVessel(1), mCardClass(1), mCardDepTime(1), mCardArrTime(1), mCardBaseFare(1), mCardTaxFee(1)
End Sub

Public Sub Maritime_SelectVessel2()
    EnsureDefaultVesselContext
    If Len(mCardVessel(2)) = 0 Then ResetDefaultVesselCards
    SelectVesselInternal mCardVessel(2), mCardClass(2), mCardDepTime(2), mCardArrTime(2), mCardBaseFare(2), mCardTaxFee(2)
End Sub

Public Sub Maritime_SelectVessel3()
    EnsureDefaultVesselContext
    If Len(mCardVessel(3)) = 0 Then ResetDefaultVesselCards
    SelectVesselInternal mCardVessel(3), mCardClass(3), mCardDepTime(3), mCardArrTime(3), mCardBaseFare(3), mCardTaxFee(3)
End Sub

Private Sub SelectVesselInternal(ByVal vesselName As String, ByVal cabinCls As String, _
                                 ByVal depT As String, ByVal arrT As String, _
                                 ByVal unitBase As Double, ByVal unitTax As Double)
    If Not modRoles.RequireLoginForBooking("Maritime Vessel Booking") Then Exit Sub
    EnsureDefaultVesselContext
    mSelVessel = vesselName
    mSelClass = cabinCls
    mSelDepTime = depT
    mSelArrTime = arrT
    mSelBaseFare = Round(unitBase * mPaxCount, 2)
    mSelTaxFee = Round(unitTax * mPaxCount, 2)
    mSavedResRef = ""

    If Len(mFirstName) = 0 And modAuthentication.IsLoggedIn() Then
        Dim parts() As String
        parts = Split(Trim$(modAuthentication.GetCurrentUserFullName()), " ")
        If UBound(parts) >= 0 Then mFirstName = parts(0)
        If UBound(parts) >= 1 Then mLastName = Trim$(Mid$(modAuthentication.GetCurrentUserFullName(), Len(parts(0)) + 2))
        mEmail = modAuthentication.GetCurrentUserEmail()
        mMobile = modAuthentication.GetCurrentUserContact()
    End If

    RefreshVesselDetailsSlide
    modNavigation.GoToPage TAG_VESSEL_DETAILS
End Sub

Public Sub RefreshVesselDetailsSlide()
    Dim sl As Slide
    Set sl = modNavigation.GetSlideByTag(TAG_VESSEL_DETAILS)
    If sl Is Nothing Then Exit Sub

    modUtilities.SetShapeTextSafe sl, "TextBox 68", IIf(Len(mFirstName) > 0, mFirstName, "Click 'Edit Passenger Details'")
    modUtilities.SetShapeTextSafe sl, "TextBox 74", IIf(Len(mLastName) > 0, mLastName, "-")
    modUtilities.SetShapeTextSafe sl, "TextBox 80", IIf(Len(mDob) > 0, mDob, "1995-05-15")
    modUtilities.SetShapeTextSafe sl, "TextBox 86", IIf(Len(mGender) > 0, mGender, "Unspecified")
    modUtilities.SetShapeTextSafe sl, "TextBox 92", IIf(Len(mEmail) > 0, mEmail, "name@email.com")
    modUtilities.SetShapeTextSafe sl, "TextBox 98", IIf(Len(mMobile) > 0, mMobile, "+63 9XX XXX XXXX")

    modUtilities.SetShapeTextSafe sl, "TextBox 106", mSelVessel & " | " & mSelClass
    modUtilities.SetShapeTextSafe sl, "TextBox 110", modUtilities.FormatShortPlaceLabel(mDepPort, 28) & " -> " & modUtilities.FormatShortPlaceLabel(mArrPort, 28)
    modUtilities.SetShapeTextSafe sl, "TextBox 114", mDepDate
    modUtilities.SetShapeTextSafe sl, "TextBox 118", CStr(mPaxCount) & " Passenger(s)"
End Sub

Public Sub Maritime_EditPassengerDetails()
    If Not modRoles.RequireLoginForBooking("Maritime Vessel Booking") Then Exit Sub
    EnsureDefaultVesselContext
    frmTravelInput.ConfigurePassengerDetails "Maritime Passenger Details", mFirstName, mLastName, mDob, mGender, mEmail, mMobile
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    mFirstName = frmTravelInput.OutField1
    mLastName = frmTravelInput.OutField2
    mDob = frmTravelInput.OutField3
    mGender = frmTravelInput.OutField4
    mEmail = frmTravelInput.OutField5
    mMobile = frmTravelInput.OutField6
    RefreshVesselDetailsSlide
End Sub

Public Sub Maritime_ContinueToReview()
    Dim sl As Slide
    If Not modRoles.RequireLoginForBooking("Maritime Vessel Booking") Then Exit Sub
    EnsureDefaultVesselContext

    If Not modValidation.IsRequiredFilled(mFirstName) Or Not modValidation.IsRequiredFilled(mLastName) Or _
       Not modValidation.IsValidEmail(mEmail) Or Not modValidation.IsValidContactNumber(mMobile) Then
        Maritime_EditPassengerDetails
        If Not modValidation.IsRequiredFilled(mFirstName) Or Not modValidation.IsValidEmail(mEmail) Then Exit Sub
    End If

    Set sl = modNavigation.GetSlideByTag(TAG_VESSEL_REVIEW)
    If Not sl Is Nothing Then
        modUtilities.SetShapeTextSafe sl, "TextBox 47", mSelVessel & " | " & mSelClass
        modUtilities.SetShapeTextSafe sl, "TextBox 49", mSelDepTime & "  |  " & modUtilities.FormatShortPlaceLabel(mDepPort)
        modUtilities.SetShapeTextSafe sl, "TextBox 51", mSelArrTime & "  |  " & modUtilities.FormatShortPlaceLabel(mArrPort)
        modUtilities.SetShapeTextSafe sl, "TextBox 54", mDepDate
        modUtilities.SetShapeTextSafe sl, "TextBox 56", Trim$(mFirstName & " " & mLastName) & " | " & CStr(mPaxCount) & " Passenger(s)"
        modUtilities.SetShapeTextSafe sl, "TextBox 58", mEmail & " | " & mMobile
        modUtilities.SetShapeTextSafe sl, "TextBox 62", modUtilities.FormatPhp(mSelBaseFare)
        modUtilities.SetShapeTextSafe sl, "TextBox 64", modUtilities.FormatPhp(mSelTaxFee)
        modUtilities.SetShapeTextSafe sl, "TextBox 66", modUtilities.FormatPhp(0#)
        modUtilities.SetShapeTextSafe sl, "TextBox 68", modUtilities.FormatPhp(mSelBaseFare + mSelTaxFee)
    End If
    modNavigation.GoToPage TAG_VESSEL_REVIEW
End Sub

Public Sub Maritime_ProceedToPayment()
    Dim errMsg As String
    Dim slPay As Slide
    Dim fullName As String

    If Not modRoles.RequireLoginForBooking("Maritime Vessel Booking") Then Exit Sub
    EnsureDefaultVesselContext
    fullName = Trim$(mFirstName & " " & mLastName)

    If Len(mSavedResRef) = 0 Then
        If Not modReservations.CreateReservationRecord( _
            fullName, mEmail, mMobile, CAT_MARITIME, _
            mSelVessel & " (" & mSelClass & ")", _
            mDepPort & " -> " & mArrPort & " | " & mSelDepTime & "-" & mSelArrTime & " | " & mTripType, _
            mDepDate, mRetDate, mPaxCount, mSelBaseFare, mSelTaxFee, 0#, _
            "DOB: " & mDob & " | Gender: " & mGender, mSavedResRef, errMsg) Then
            MsgBox "Could not save maritime vessel booking:" & vbCrLf & errMsg, vbExclamation, APP_NAME
            Exit Sub
        End If
    End If

    Set slPay = modNavigation.GetSlideByTag(TAG_VESSEL_PAY)
    If Not slPay Is Nothing Then
        modUtilities.SetShapeTextSafe slPay, "TextBox 94", modUtilities.FormatPhp(mSelBaseFare + mSelTaxFee)
        modUtilities.SetShapeTextSafe slPay, "TextBox 98", "Booking Ref: " & mSavedResRef & " | Payment Status: " & PAY_UNPAID
    End If
    modNavigation.GoToPage TAG_VESSEL_PAY
End Sub

Public Sub Maritime_SubmitPayment()
    Dim res As Object
    Dim payRef As String
    Dim errMsg As String
    Dim slDone As Slide
    Dim slPay As Slide

    If Not modRoles.RequireLoginForBooking("Maritime Payment") Then Exit Sub

    If Len(mSavedResRef) = 0 Then
        Maritime_ProceedToPayment
        If Len(mSavedResRef) = 0 Then Exit Sub
    End If

    Set res = modReservations.FindReservationByRef(mSavedResRef, False)
    If res Is Nothing Then
        MsgBox "Maritime reservation could not be loaded.", vbExclamation, APP_NAME
        Exit Sub
    End If

    frmTravelInput.ConfigurePaymentMode res
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    If Not modPayments.SubmitDemoPayment(mSavedResRef, frmTravelInput.OutField1, frmTravelInput.OutField2, _
                                         frmTravelInput.OutField3, frmTravelInput.OutField4, payRef, errMsg) Then
        MsgBox "Ticket payment could not be recorded:" & vbCrLf & errMsg, vbExclamation, APP_NAME
        Exit Sub
    End If

    mLastPayMethod = frmTravelInput.OutField1
    mLastPayRef = payRef

    Set slPay = modNavigation.GetSlideByTag(TAG_VESSEL_PAY)
    If Not slPay Is Nothing Then
        modUtilities.SetShapeTextSafe slPay, "TextBox 68", frmTravelInput.OutField1
        modUtilities.SetShapeTextSafe slPay, "TextBox 74", frmTravelInput.OutField2
        modUtilities.SetShapeTextSafe slPay, "TextBox 80", frmTravelInput.OutField3
        modUtilities.SetShapeTextSafe slPay, "TextBox 86", frmTravelInput.OutField4
        modUtilities.SetShapeTextSafe slPay, "TextBox 98", "Payment Status: " & PAY_PENDING & " (" & payRef & ")"
    End If

    Set slDone = modNavigation.GetSlideByTag(TAG_VESSEL_DONE)
    If Not slDone Is Nothing Then
        modUtilities.SetShapeTextSafe slDone, "TextBox 34", "Your maritime vessel booking has been recorded and queued for staff review."
        modUtilities.SetShapeTextSafe slDone, "TextBox 74", mSavedResRef
        modUtilities.SetShapeTextSafe slDone, "TextBox 76", _
            mSelVessel & " | " & mDepPort & " -> " & mArrPort & " | " & mDepDate & " | " & modUtilities.FormatPhp(mSelBaseFare + mSelTaxFee)
        modUtilities.SetShapeTextSafe slDone, "TextBox 78", _
            "Passenger: " & Trim$(mFirstName & " " & mLastName) & "  |  Booking: " & RES_SUBMITTED & "  |  Payment: " & PAY_PENDING & " (" & payRef & ")"
    End If

    modNavigation.GoToPage TAG_VESSEL_DONE
End Sub

Public Sub Maritime_PrintTicket()
    Dim outPath As String
    Dim txt As String

    If Len(mSavedResRef) = 0 Then
        MsgBox "No completed maritime booking is loaded to export.", vbInformation, APP_NAME
        Exit Sub
    End If

    modUtilities.EnsureFolderExists modUtilities.GetReportsFolderPath()
    outPath = modUtilities.GetReportsFolderPath() & "\vessel_ticket_" & mSavedResRef & ".txt"
    txt = "LAKBAY VOYAGE - MARITIME VESSEL TICKET RECEIPT (DEMONSTRATION)" & vbCrLf & _
          String$(62, "=") & vbCrLf & _
          "Booking Reference : " & mSavedResRef & vbCrLf & _
          "Payment Reference : " & mLastPayRef & " (" & mLastPayMethod & ")" & vbCrLf & _
          "Passenger         : " & Trim$(mFirstName & " " & mLastName) & vbCrLf & _
          "Email / Mobile    : " & mEmail & " / " & mMobile & vbCrLf & _
          "Vessel            : " & mSelVessel & " (" & mSelClass & ")" & vbCrLf & _
          "Route             : " & mDepPort & " -> " & mArrPort & vbCrLf & _
          "Sailing Schedule  : " & mDepDate & " (" & mSelDepTime & " - " & mSelArrTime & ")" & vbCrLf & _
          "Passengers        : " & CStr(mPaxCount) & vbCrLf & _
          "Total Amount      : " & modUtilities.FormatPhp(mSelBaseFare + mSelTaxFee) & vbCrLf & _
          "Booking Status    : " & RES_SUBMITTED & vbCrLf & _
          "Payment Status    : " & PAY_PENDING & vbCrLf & _
          "Generated At      : " & modUtilities.NowIso() & vbCrLf

    If modDataStorage.ExportTextFileUtf8(outPath, txt) Then
        MsgBox "Maritime ticket receipt saved to:" & vbCrLf & outPath, vbInformation, APP_NAME
    End If
End Sub

Public Sub Maritime_BackToSearch(): modNavigation.GoToPage TAG_VESSEL_SEARCH: End Sub
Public Sub Maritime_BackToResults(): modNavigation.GoToPage TAG_VESSEL_RESULTS: End Sub
Public Sub Maritime_BackToDetails(): modNavigation.GoToPage TAG_VESSEL_DETAILS: End Sub
Public Sub Maritime_BackToReview(): modNavigation.GoToPage TAG_VESSEL_REVIEW: End Sub
