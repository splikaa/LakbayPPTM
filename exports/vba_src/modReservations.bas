Attribute VB_Name = "modReservations"
Option Explicit

' =============================================================================
' Module: modReservations
' Purpose: Unified reservation draft context and persistence across all 5
'          supported categories (Tour Packages, General Guest Reservations,
'          Airline Bookings, Maritime Vessel Bookings, Hotel Reservations).
' =============================================================================

Private mDraft As Object
Private mGenResDate As String
Private mGenResGuests As Long
Private mGenResRequests As String

Public Function GetActiveDraft() As Object
    If mDraft Is Nothing Then Set mDraft = modUtilities.NewDict()
    Set GetActiveDraft = mDraft
End Function

Public Sub SetActiveDraft(ByVal draftObj As Object)
    Set mDraft = draftObj
End Sub

Public Sub ClearActiveDraft()
    Set mDraft = modUtilities.NewDict()
End Sub

Public Function CreateReservationRecord(ByVal customerName As String, ByVal email As String, _
                                        ByVal contactNo As String, ByVal category As String, _
                                        ByVal serviceTitle As String, ByVal serviceDetails As String, _
                                        ByVal travelDate As String, ByVal returnDate As String, _
                                        ByVal guestCount As Long, ByVal baseAmount As Double, _
                                        ByVal taxesFees As Double, ByVal discountAmount As Double, _
                                        ByVal specialRequests As String, _
                                        ByRef outResRef As String, ByRef outError As String) As Boolean
    Dim errs As String
    Dim totalAmt As Double
    Dim fp As String
    Dim items As Collection
    Dim rec As Object
    Dim notesCol As New Collection
    Dim parsedDt As Date

    On Error GoTo ErrHandler
    modDataStorage.EnsureDataStoreInitialized

    If Not modAuthentication.IsLoggedIn() Then
        outError = "Please log in to create a booking or reservation."
        modAuditLogs.WriteAuditLog "BOOKING_BLOCKED", "RESERVATION", category, "", "UNAUTHENTICATED", "Direct reservation creation blocked while logged out."
        Exit Function
    End If

    customerName = modUtilities.SingleLineText(customerName)
    email = Trim$(email)
    contactNo = Trim$(contactNo)
    category = Trim$(category)
    serviceTitle = modUtilities.SingleLineText(serviceTitle)
    serviceDetails = modUtilities.CleanText(serviceDetails)
    travelDate = Trim$(travelDate)
    returnDate = Trim$(returnDate)
    specialRequests = modUtilities.CleanText(specialRequests)

    If Not modValidation.IsRequiredFilled(customerName) Then errs = errs & "- Customer name is required." & vbCrLf
    If Not modValidation.IsValidEmail(email) Then errs = errs & "- Valid email address is required." & vbCrLf
    If Not modValidation.IsValidContactNumber(contactNo) Then errs = errs & "- Valid contact number is required." & vbCrLf
    If Not modValidation.IsRequiredFilled(category) Then errs = errs & "- Booking category is required." & vbCrLf
    If Not modValidation.IsRequiredFilled(serviceTitle) Then errs = errs & "- Selected package/service is required." & vbCrLf
    If Not modValidation.IsValidDateInput(travelDate, True, parsedDt) Then errs = errs & "- Valid travel or reservation date (today or future) is required." & vbCrLf
    If guestCount < 1 Or guestCount > 100 Then errs = errs & "- Number of guests/passengers must be between 1 and 100." & vbCrLf
    If baseAmount < 0# Or taxesFees < 0# Or discountAmount < 0# Then errs = errs & "- Amounts cannot be negative." & vbCrLf

    If Len(errs) > 0 Then
        outError = errs
        Exit Function
    End If

    totalAmt = baseAmount + taxesFees - discountAmount
    If totalAmt < 0# Then totalAmt = 0#

    fp = "RES|" & LCase$(email) & "|" & LCase$(category) & "|" & LCase$(serviceTitle) & "|" & Format$(parsedDt, "yyyy-mm-dd") & "|" & CStr(guestCount)
    If modValidation.IsDuplicateRecentSubmission(fp) Then
        outError = "Duplicate reservation prevented. This booking was just submitted."
        Exit Function
    End If

    outResRef = modReferenceNumbers.GenerateReservationRef()
    Set rec = modUtilities.NewDict()
    rec("reservationRef") = outResRef
    rec("guestUserId") = modAuthentication.GetCurrentUserId()
    rec("customerName") = customerName
    rec("email") = email
    rec("contactNumber") = contactNo
    rec("category") = category
    rec("serviceTitle") = serviceTitle
    rec("serviceDetails") = serviceDetails
    rec("travelDate") = Format$(parsedDt, "yyyy-mm-dd")
    rec("returnDate") = returnDate
    rec("guestCount") = guestCount
    rec("baseAmount") = Round(baseAmount, 2)
    rec("taxesFees") = Round(taxesFees, 2)
    rec("discountAmount") = Round(discountAmount, 2)
    rec("totalAmount") = Round(totalAmt, 2)
    rec("priceBreakdown") = "Base: " & modUtilities.FormatPhp(baseAmount) & " | Taxes/Fees: " & modUtilities.FormatPhp(taxesFees) & _
                            IIf(discountAmount > 0#, " | Discount: -" & modUtilities.FormatPhp(discountAmount), "") & _
                            " | Total: " & modUtilities.FormatPhp(totalAmt)
    rec("bookingStatus") = RES_SUBMITTED
    rec("paymentStatus") = PAY_UNPAID ' Strictly separate from bookingStatus
    rec("specialRequests") = specialRequests
    rec("submittedAt") = modUtilities.NowIso()
    rec("updatedAt") = modUtilities.NowIso()
    rec("reviewedBy") = ""
    rec("decisionReason") = ""
    rec("checkInStatus") = "NOT CHECKED IN"
    rec("checkedInAt") = ""
    rec("checkedOutAt") = ""
    Set rec("internalNotes") = notesCol

    Set items = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    items.Add rec
    If Not modDataStorage.SaveCollection(FILE_RESERVATIONS, items, True) Then
        outError = "Could not persist reservation record."
        Exit Function
    End If

    modValidation.RecordSubmissionFingerprint fp
    modAuditLogs.WriteAuditLog "RESERVATION_SUBMITTED", "RESERVATION", outResRef, "", RES_SUBMITTED, _
        category & " | " & serviceTitle & " | Total: " & modUtilities.FormatPhp(totalAmt)

    CreateReservationRecord = True
    Exit Function

ErrHandler:
    outError = "Reservation save error: " & Err.Description
    modUtilities.LogRuntimeError "modReservations.CreateReservationRecord", Err.Number, Err.Description
    CreateReservationRecord = False
End Function

Public Function FindReservationByRef(ByVal resRef As String, Optional ByVal allowInternalNotes As Boolean = False) As Object
    Dim items As Collection
    Dim rec As Object
    If allowInternalNotes And Not modRoles.IsCurrentUserStaff() Then allowInternalNotes = False
    Set items = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    For Each rec In items
        If StrComp(modUtilities.SafeDictStr(rec, "reservationRef"), Trim$(resRef), vbTextCompare) = 0 Then
            If allowInternalNotes Then
                Set FindReservationByRef = rec
            Else
                Set FindReservationByRef = modUtilities.CloneRecordForGuest(rec)
            End If
            Exit Function
        End If
    Next rec
End Function

Public Function GetCustomerReservations(ByVal guestUserId As String, ByVal guestEmail As String) As Collection
    Dim allItems As Collection
    Dim result As New Collection
    Dim rec As Object
    Dim i As Long
    Dim recUid As String, recEmail As String

    Set allItems = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    For i = allItems.Count To 1 Step -1
        Set rec = allItems(i)
        recUid = modUtilities.SafeDictStr(rec, "guestUserId")
        recEmail = modUtilities.SafeDictStr(rec, "email")
        If (Len(guestUserId) > 0 And StrComp(recUid, guestUserId, vbTextCompare) = 0) Or _
           (Len(guestEmail) > 0 And StrComp(recEmail, guestEmail, vbTextCompare) = 0) Then
            result.Add modUtilities.CloneRecordForGuest(rec)
        End If
    Next i

    Set GetCustomerReservations = result
End Function

' =============================================================================
' Slide 38 (General Booking Reservation) & Slide 56 (Unified Review)
' =============================================================================

Public Sub PrepareSlide38Controls()
    Dim sl As Slide
    Dim sb As Object, c1 As Object, c2 As Object, c3 As Object

    On Error Resume Next
    Set sl = modNavigation.GetSlideByTag(TAG_GENERAL_RES)
    If sl Is Nothing Then Exit Sub

    If Len(mGenResDate) = 0 Then mGenResDate = Format$(Date + 7, "yyyy-mm-dd")
    If mGenResGuests < 1 Then mGenResGuests = 1

    Set sb = modUtilities.GetActiveXControl(sl, "ScrollBar1")
    If Not sb Is Nothing Then
        sb.Min = 1: sb.Max = 20: sb.Value = mGenResGuests
    End If

    modUtilities.SetShapeTextSafe sl, "valResDate", mGenResDate
    modUtilities.SetShapeTextSafe sl, "valResGuests", CStr(mGenResGuests) & IIf(mGenResGuests = 1, " Guest", " Guests")
    modUtilities.SetShapeTextSafe sl, "valResRequests", IIf(Len(mGenResRequests) > 0, mGenResRequests, "Click to enter additional requests (optional)")

    If modAuthentication.IsLoggedIn() Then
        modUtilities.SetShapeTextSafe sl, "fldGenName", modAuthentication.GetCurrentUserFullName()
        modUtilities.SetShapeTextSafe sl, "fldGenPhone", modAuthentication.GetCurrentUserContact()
        modUtilities.SetShapeTextSafe sl, "fldGenEmail", modAuthentication.GetCurrentUserEmail()
        Set c1 = modUtilities.GetActiveXControl(sl, "TextBox1")
        Set c2 = modUtilities.GetActiveXControl(sl, "TextBox2")
        Set c3 = modUtilities.GetActiveXControl(sl, "TextBox3")
        If Not c1 Is Nothing Then If Len(Trim$(c1.Text)) = 0 Then c1.Text = modAuthentication.GetCurrentUserFullName()
        If Not c2 Is Nothing Then If Len(Trim$(c2.Text)) = 0 Then c2.Text = modAuthentication.GetCurrentUserContact()
        If Not c3 Is Nothing Then If Len(Trim$(c3.Text)) = 0 Then c3.Text = modAuthentication.GetCurrentUserEmail()
    End If
    On Error GoTo 0
End Sub

Public Sub SyncSlide38GuestScrollBar()
    Dim sl As Slide
    On Error Resume Next
    Set sl = modNavigation.GetSlideByTag(TAG_GENERAL_RES)
    If sl Is Nothing Then Exit Sub
    Dim sb As Object
    Set sb = modUtilities.GetActiveXControl(sl, "ScrollBar1")
    If sb Is Nothing Then Exit Sub
    mGenResGuests = sb.Value
    If mGenResGuests < 1 Then mGenResGuests = 1
    modUtilities.SetShapeTextSafe sl, "valResGuests", CStr(mGenResGuests) & IIf(mGenResGuests = 1, " Guest", " Guests")
    On Error GoTo 0
End Sub

Public Sub Res_EditDate()
    ContinueGeneralReservationFromSlide38
End Sub

Public Sub Res_IncGuests()
    If mGenResGuests < 50 Then mGenResGuests = mGenResGuests + 1
    PrepareSlide38Controls
End Sub

Public Sub Res_DecGuests()
    If mGenResGuests > 1 Then mGenResGuests = mGenResGuests - 1
    PrepareSlide38Controls
End Sub

Public Sub Res_EditRequests()
    ContinueGeneralReservationFromSlide38
End Sub

Public Sub ContinueGeneralReservationFromSlide38()
    Dim sl As Slide
    Dim fName As String, cNo As String, eMail As String
    Dim resDate As String, reqText As String, svcTitle As String
    Dim guestCnt As Long
    Dim parsedDt As Date
    Dim draft As Object
    Dim baseAmt As Double, feeAmt As Double

    On Error GoTo ErrHandler
    If Not modRoles.RequireLoginForBooking("Booking Reservation") Then Exit Sub
    Set sl = modNavigation.GetSlideByTag(TAG_GENERAL_RES)
    If sl Is Nothing Then Exit Sub

    If Len(mGenResDate) = 0 Then mGenResDate = Format$(Date + 7, "yyyy-mm-dd")
    svcTitle = "Custom Travel & Consultation"

    Dim c1 As Object
    Set c1 = modUtilities.GetActiveXControl(sl, "TextBox1")
    If c1 Is Nothing Then
        frmTravelInput.ConfigureGeneralReservationMode _
            modAuthentication.GetCurrentUserFullName(), modAuthentication.GetCurrentUserContact(), _
            modAuthentication.GetCurrentUserEmail(), CStr(IIf(mGenResGuests >= 1, mGenResGuests, 1)), _
            mGenResDate, svcTitle, mGenResRequests
        frmTravelInput.Show vbModal
        If Not frmTravelInput.WasSubmitted Then Exit Sub
        fName = frmTravelInput.OutField1
        cNo = frmTravelInput.OutField2
        eMail = frmTravelInput.OutField3
        mGenResGuests = CLng(Val(frmTravelInput.OutField4))
        mGenResDate = frmTravelInput.OutField5
        If Len(frmTravelInput.OutField6) > 0 Then svcTitle = frmTravelInput.OutField6
        mGenResRequests = frmTravelInput.OutField7
        modUtilities.SetShapeTextSafe sl, "fldGenName", fName
        modUtilities.SetShapeTextSafe sl, "fldGenPhone", cNo
        modUtilities.SetShapeTextSafe sl, "fldGenEmail", eMail
        PrepareSlide38Controls
    Else
        fName = c1.Text
        cNo = modUtilities.GetActiveXControl(sl, "TextBox2").Text
        eMail = modUtilities.GetActiveXControl(sl, "TextBox3").Text
    End If
    resDate = mGenResDate
    guestCnt = IIf(mGenResGuests >= 1, mGenResGuests, 1)
    reqText = mGenResRequests

    If Not modValidation.IsRequiredFilled(fName) Then MsgBox "Full name is required.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidEmail(eMail) Then MsgBox "Please enter a valid email address.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidContactNumber(cNo) Then MsgBox "Please enter a valid contact number.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidDateInput(resDate, True, parsedDt) Then MsgBox "Select a valid reservation date today or in the future.", vbExclamation, APP_NAME: Exit Sub
    If guestCnt < 1 Or guestCnt > 50 Then MsgBox "Number of guests must be between 1 and 50.", vbExclamation, APP_NAME: Exit Sub

    baseAmt = 2500# * guestCnt
    feeAmt = Round(baseAmt * 0.05, 2)

    Set draft = modUtilities.NewDict()
    draft("customerName") = modUtilities.SingleLineText(fName)
    draft("email") = Trim$(eMail)
    draft("contactNumber") = Trim$(cNo)
    draft("category") = CAT_GENERAL
    draft("serviceTitle") = svcTitle
    draft("serviceDetails") = svcTitle & " for " & CStr(guestCnt) & " guest(s)."
    draft("travelDate") = Format$(parsedDt, "yyyy-mm-dd")
    draft("returnDate") = ""
    draft("guestCount") = guestCnt
    draft("baseAmount") = baseAmt
    draft("taxesFees") = feeAmt
    draft("discountAmount") = 0#
    draft("totalAmount") = baseAmt + feeAmt
    draft("specialRequests") = modUtilities.CleanText(reqText)
    draft("returnTag") = TAG_GENERAL_RES
    draft("savedReservationRef") = ""

    SetActiveDraft draft
    modNavigation.GoToPage TAG_UNIFIED_REVIEW
    Exit Sub
ErrHandler:
    modUtilities.ShowErrorAlert "modReservations.ContinueGeneralReservationFromSlide38", Err.Number, Err.Description
End Sub

Public Sub RefreshUnifiedReviewSlide()
    Dim sl As Slide
    Dim d As Object
    Set sl = modNavigation.GetSlideByTag(TAG_UNIFIED_REVIEW)
    If sl Is Nothing Then Exit Sub
    Set d = GetActiveDraft()

    modUtilities.SetShapeTextSafe sl, "lblRevCategory", modUtilities.SafeDictStr(d, "category", "Booking Review")
    modUtilities.SetShapeTextSafe sl, "lblRevService", modUtilities.SafeDictStr(d, "serviceTitle", "No active booking selected")
    modUtilities.SetShapeTextSafe sl, "lblRevDetails", modUtilities.SafeDictStr(d, "serviceDetails", "")
    modUtilities.SetShapeTextSafe sl, "lblRevCustomer", modUtilities.SafeDictStr(d, "customerName") & "  |  " & modUtilities.SafeDictStr(d, "email") & "  |  " & modUtilities.SafeDictStr(d, "contactNumber")
    modUtilities.SetShapeTextSafe sl, "lblRevDateGuests", "Travel / Check-in Date: " & modUtilities.SafeDictStr(d, "travelDate") & _
        IIf(Len(modUtilities.SafeDictStr(d, "returnDate")) > 0, " to " & modUtilities.SafeDictStr(d, "returnDate"), "") & _
        "   |   Guests: " & CStr(modUtilities.SafeDictLng(d, "guestCount", 1))
    modUtilities.SetShapeTextSafe sl, "lblRevRequests", "Special Requests: " & IIf(Len(modUtilities.SafeDictStr(d, "specialRequests")) > 0, modUtilities.SafeDictStr(d, "specialRequests"), "None")
    modUtilities.SetShapeTextSafe sl, "lblRevBase", modUtilities.FormatPhp(modUtilities.SafeDictDbl(d, "baseAmount", 0#))
    modUtilities.SetShapeTextSafe sl, "lblRevTaxes", modUtilities.FormatPhp(modUtilities.SafeDictDbl(d, "taxesFees", 0#))
    modUtilities.SetShapeTextSafe sl, "lblRevDiscount", "-" & modUtilities.FormatPhp(modUtilities.SafeDictDbl(d, "discountAmount", 0#))
    modUtilities.SetShapeTextSafe sl, "lblRevTotal", modUtilities.FormatPhp(modUtilities.SafeDictDbl(d, "totalAmount", 0#))
End Sub

Public Sub ConfirmAndProceedFromUnifiedReview()
    Dim d As Object
    Dim resRef As String
    Dim errMsg As String

    On Error GoTo ErrHandler
    If Not modRoles.RequireLoginForBooking("Booking Confirmation") Then Exit Sub
    Set d = GetActiveDraft()
    If Len(modUtilities.SafeDictStr(d, "serviceTitle")) = 0 Then
        MsgBox "No booking draft is active. Please choose a package, hotel, flight, vessel, or reservation first.", vbExclamation, APP_NAME
        modNavigation.GoToPage TAG_HOME
        Exit Sub
    End If

    resRef = modUtilities.SafeDictStr(d, "savedReservationRef")
    If Len(resRef) = 0 Then
        If Not CreateReservationRecord( _
            modUtilities.SafeDictStr(d, "customerName"), _
            modUtilities.SafeDictStr(d, "email"), _
            modUtilities.SafeDictStr(d, "contactNumber"), _
            modUtilities.SafeDictStr(d, "category"), _
            modUtilities.SafeDictStr(d, "serviceTitle"), _
            modUtilities.SafeDictStr(d, "serviceDetails"), _
            modUtilities.SafeDictStr(d, "travelDate"), _
            modUtilities.SafeDictStr(d, "returnDate"), _
            modUtilities.SafeDictLng(d, "guestCount", 1), _
            modUtilities.SafeDictDbl(d, "baseAmount", 0#), _
            modUtilities.SafeDictDbl(d, "taxesFees", 0#), _
            modUtilities.SafeDictDbl(d, "discountAmount", 0#), _
            modUtilities.SafeDictStr(d, "specialRequests"), _
            resRef, errMsg) Then
            MsgBox "Could not submit reservation:" & vbCrLf & errMsg, vbExclamation, APP_NAME
            Exit Sub
        End If
        d("savedReservationRef") = resRef
    End If

    modPayments.SetActivePaymentReservation resRef
    MsgBox "Reservation " & resRef & " saved (" & RES_SUBMITTED & ", " & PAY_UNPAID & ")." & vbCrLf & _
           "Proceeding to the Online Payment Portal.", _
           vbInformation, APP_NAME
    modNavigation.GoToPage TAG_PAY_PORTAL
    Exit Sub
ErrHandler:
    modUtilities.ShowErrorAlert "modReservations.ConfirmAndProceedFromUnifiedReview", Err.Number, Err.Description
End Sub

Public Sub BackFromUnifiedReview()
    Dim d As Object
    Dim backTag As String
    Set d = GetActiveDraft()
    backTag = modUtilities.SafeDictStr(d, "returnTag", TAG_HOME)
    modNavigation.GoToPage backTag
End Sub
