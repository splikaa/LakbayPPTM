Attribute VB_Name = "modHotels"
Option Explicit

' =============================================================================
' Module: modHotels
' Purpose: Complete Hotel Inquiry, Hotel Search, Room Selection, Reservation
'          Details, and Unified Review/Payment integration (Slides 53 to 57).
' =============================================================================

Private mLocation As String
Private mCheckIn As String
Private mCheckOut As String
Private mNights As Long
Private mRooms As Long
Private mGuests As Long
Private mRoomPref As String

Private mSelHotelName As String
Private mSelRoomType As String
Private mSelRatePerNight As Double
Private mSelAmenities As String

Private mGuestName As String
Private mGuestEmail As String
Private mGuestContact As String
Private mAddServices As String
Private mAddServiceCost As Double
Private mDiscountPct As Double
Private mSpecialRequests As String

Public Sub EnsureDefaultHotelContext()
    If Len(mLocation) > 0 Then Exit Sub
    mLocation = "Boracay, Aklan"
    mCheckIn = Format$(Date + 14, "yyyy-mm-dd")
    mCheckOut = Format$(Date + 17, "yyyy-mm-dd")
    mNights = 3
    mRooms = 1
    mGuests = 2
    mRoomPref = "Deluxe Ocean View"
    mSelHotelName = "Boracay Horizon Beach Resort"
    mSelRoomType = "Deluxe Ocean View"
    mSelRatePerNight = 4800#
    mSelAmenities = "Daily breakfast, beachfront pool, airport shuttle"
End Sub

Public Sub RefreshHotelSearchSlide()
    Dim sl As Slide
    EnsureDefaultHotelContext
    Set sl = modNavigation.GetSlideByTag(TAG_HOTEL_SEARCH)
    If sl Is Nothing Then Exit Sub

    modUtilities.SetShapeTextSafe sl, "valHtlLocation", mLocation
    modUtilities.SetShapeTextSafe sl, "valHtlCheckIn", mCheckIn
    modUtilities.SetShapeTextSafe sl, "valHtlCheckOut", mCheckOut
    modUtilities.SetShapeTextSafe sl, "valHtlNights", CStr(mNights) & " Night(s)"
    modUtilities.SetShapeTextSafe sl, "valHtlGuests", CStr(mGuests) & " Guest(s), " & CStr(mRooms) & " Room(s)"
    modUtilities.SetShapeTextSafe sl, "valHtlRoomPref", mRoomPref
End Sub

Public Sub Hotel_EditSearchCriteria()
    Dim dtIn As Date, dtOut As Date
    EnsureDefaultHotelContext
    frmTravelInput.ConfigureHotelSearch mLocation, mCheckIn, mCheckOut, CStr(mGuests), CStr(mRooms), mRoomPref
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    mLocation = frmTravelInput.OutField1
    mCheckIn = frmTravelInput.OutField2
    mCheckOut = frmTravelInput.OutField3
    mGuests = CLng(Val(frmTravelInput.OutField4))
    If mGuests < 1 Then mGuests = 1
    mRooms = CLng(Val(frmTravelInput.OutField5))
    If mRooms < 1 Then mRooms = 1
    mRoomPref = frmTravelInput.OutField6

    If modValidation.IsValidDateInput(mCheckIn, True, dtIn) And modValidation.IsValidDateInput(mCheckOut, True, dtOut) Then
        mNights = DateDiff("d", dtIn, dtOut)
        If mNights < 1 Then mNights = 1
    Else
        mNights = 2
    End If

    RefreshHotelSearchSlide
    Hotel_SearchHotels
End Sub

Public Sub Hotel_SearchHotels()
    Dim sl As Slide
    EnsureDefaultHotelContext
    Set sl = modNavigation.GetSlideByTag(TAG_HOTEL_RESULTS)
    If Not sl Is Nothing Then
        modUtilities.SetShapeTextSafe sl, "lblHtlResultsSub", _
            mLocation & "  |  " & mCheckIn & " to " & mCheckOut & " (" & CStr(mNights) & " nights)  |  " & CStr(mGuests) & " guest(s), " & CStr(mRooms) & " room(s)"
    End If
    modAuditLogs.WriteAuditLog "HOTEL_INQUIRY", "HOTEL", mLocation, "", mRoomPref, "Check-in: " & mCheckIn & " | Nights: " & CStr(mNights)
    modNavigation.GoToPage TAG_HOTEL_RESULTS
End Sub

Public Sub Hotel_SendHotelInquiry()
    modGuestInquiry.OpenInquiryWithCategory INQ_CAT_HOTEL
End Sub

Public Sub Hotel_SelectHotel1()
    SelectHotelInternal "Boracay Horizon Beach Resort", "Deluxe Ocean View", 4800#, "Daily breakfast, beachfront pool, airport shuttle"
End Sub

Public Sub Hotel_SelectHotel2()
    SelectHotelInternal "El Nido Lagoon Suites", "Lagoon Garden Villa", 6200#, "Daily breakfast, kayak access, island tour desk"
End Sub

Public Sub Hotel_SelectHotel3()
    SelectHotelInternal "Bohol Panglao Palm Retreat", "Superior Poolside Room", 3900#, "Daily breakfast, beach shuttle, high-speed Wi-Fi"
End Sub

Private Sub SelectHotelInternal(ByVal hName As String, ByVal rType As String, ByVal rate As Double, ByVal amenities As String)
    EnsureDefaultHotelContext
    mSelHotelName = hName
    mSelRoomType = rType
    mSelRatePerNight = rate
    mSelAmenities = amenities

    If Len(mGuestName) = 0 And modAuthentication.IsLoggedIn() Then
        mGuestName = modAuthentication.GetCurrentUserFullName()
        mGuestEmail = modAuthentication.GetCurrentUserEmail()
        mGuestContact = modAuthentication.GetCurrentUserContact()
    End If

    RefreshHotelDetailsSlide
    modNavigation.GoToPage TAG_HOTEL_DETAILS
End Sub

Public Sub RefreshHotelDetailsSlide()
    Dim sl As Slide
    Dim baseRoom As Double, taxes As Double, disc As Double, total As Double
    EnsureDefaultHotelContext
    Set sl = modNavigation.GetSlideByTag(TAG_HOTEL_DETAILS)
    If sl Is Nothing Then Exit Sub

    baseRoom = (mSelRatePerNight * mNights * mRooms) + mAddServiceCost
    taxes = Round(baseRoom * 0.05, 2)
    disc = Round(baseRoom * (mDiscountPct / 100#), 2)
    total = baseRoom + taxes - disc

    modUtilities.SetShapeTextSafe sl, "valHtlGuestName", IIf(Len(mGuestName) > 0, mGuestName, "Click 'Edit Guest Details'")
    modUtilities.SetShapeTextSafe sl, "valHtlGuestEmail", IIf(Len(mGuestEmail) > 0, mGuestEmail, "name@email.com")
    modUtilities.SetShapeTextSafe sl, "valHtlGuestPhone", IIf(Len(mGuestContact) > 0, mGuestContact, "09XX-XXX-XXXX")
    modUtilities.SetShapeTextSafe sl, "valHtlRequests", IIf(Len(mSpecialRequests) > 0, mSpecialRequests, "None")
    modUtilities.SetShapeTextSafe sl, "valHtlAddOns", IIf(Len(mAddServices) > 0, mAddServices & " (" & modUtilities.FormatPhpWhole(mAddServiceCost) & ")", "Standard Room Only")

    modUtilities.SetShapeTextSafe sl, "valHtlSelName", mSelHotelName
    modUtilities.SetShapeTextSafe sl, "valHtlSelRoom", mSelRoomType & " | " & modUtilities.FormatPhpWhole(mSelRatePerNight) & "/night"
    modUtilities.SetShapeTextSafe sl, "valHtlSelDates", mCheckIn & " to " & mCheckOut & " (" & CStr(mNights) & " nights, " & CStr(mRooms) & " room, " & CStr(mGuests) & " guests)"
    modUtilities.SetShapeTextSafe sl, "valHtlSelTotal", modUtilities.FormatPhp(total)
End Sub

Public Sub Hotel_EditReservationDetails()
    EnsureDefaultHotelContext
    frmTravelInput.ConfigureHotelGuestDetails mGuestName, mGuestEmail, mGuestContact, mAddServices, mSpecialRequests
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    mGuestName = frmTravelInput.OutField1
    mGuestEmail = frmTravelInput.OutField2
    mGuestContact = frmTravelInput.OutField3
    mAddServices = frmTravelInput.OutField4
    mSpecialRequests = frmTravelInput.OutField5
    mAddServiceCost = 0#
    If InStr(1, mAddServices, "Airport Transfer", vbTextCompare) > 0 Then mAddServiceCost = mAddServiceCost + 1200#
    If InStr(1, mAddServices, "Spa", vbTextCompare) > 0 Then mAddServiceCost = mAddServiceCost + 1500#
    If InStr(1, mAddServices, "Extra Bed", vbTextCompare) > 0 Then mAddServiceCost = mAddServiceCost + 900#

    RefreshHotelDetailsSlide
End Sub

Public Sub Hotel_ContinueToReview()
    Dim draft As Object
    Dim baseAmt As Double, taxAmt As Double, discAmt As Double
    EnsureDefaultHotelContext

    If Not modValidation.IsRequiredFilled(mGuestName) Or Not modValidation.IsValidEmail(mGuestEmail) Or _
       Not modValidation.IsValidContactNumber(mGuestContact) Then
        Hotel_EditReservationDetails
        If Not modValidation.IsRequiredFilled(mGuestName) Or Not modValidation.IsValidEmail(mGuestEmail) Then Exit Sub
    End If

    baseAmt = (mSelRatePerNight * mNights * mRooms) + mAddServiceCost
    taxAmt = Round(baseAmt * 0.05, 2)
    discAmt = Round(baseAmt * (mDiscountPct / 100#), 2)

    Set draft = modUtilities.NewDict()
    draft("customerName") = mGuestName
    draft("email") = mGuestEmail
    draft("contactNumber") = mGuestContact
    draft("category") = CAT_HOTEL
    draft("serviceTitle") = mSelHotelName & " - " & mSelRoomType
    draft("serviceDetails") = mLocation & " | " & CStr(mNights) & " night(s), " & CStr(mRooms) & " room(s) | " & _
                              modUtilities.FormatPhpWhole(mSelRatePerNight) & "/night" & _
                              IIf(Len(mAddServices) > 0, " | Add-ons: " & mAddServices, "")
    draft("travelDate") = mCheckIn
    draft("returnDate") = mCheckOut
    draft("guestCount") = mGuests
    draft("baseAmount") = baseAmt
    draft("taxesFees") = taxAmt
    draft("discountAmount") = discAmt
    draft("totalAmount") = baseAmt + taxAmt - discAmt
    draft("specialRequests") = mSpecialRequests
    draft("returnTag") = TAG_HOTEL_DETAILS
    draft("savedReservationRef") = ""

    modReservations.SetActiveDraft draft
    modNavigation.GoToPage TAG_UNIFIED_REVIEW
End Sub

Public Sub Hotel_BackToSearch(): modNavigation.GoToPage TAG_HOTEL_SEARCH: End Sub
Public Sub Hotel_BackToResults(): modNavigation.GoToPage TAG_HOTEL_RESULTS: End Sub
