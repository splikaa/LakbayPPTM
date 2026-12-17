Attribute VB_Name = "modPayments"
Option Explicit

' =============================================================================
' Module: modPayments
' Purpose: Demonstration payment submission and staff verification workflow
'          (GCash, Maya, Bank Transfer, Cash). Keeps payment status strictly
'          independent from booking approval status. Never collects real card
'          numbers, CVVs, PINs, or OTPs.
' =============================================================================

Private mActivePaymentResRef As String

Public Sub SetActivePaymentReservation(ByVal resRef As String)
    mActivePaymentResRef = Trim$(resRef)
End Sub

Public Function GetActivePaymentReservation() As String
    GetActivePaymentReservation = mActivePaymentResRef
End Function

Public Function SubmitDemoPayment(ByVal resRef As String, ByVal paymentMethod As String, _
                                  ByVal accountName As String, ByVal transactionRef As String, _
                                  ByVal paymentNotes As String, ByRef outPayRef As String, _
                                  ByRef outError As String) As Boolean
    Dim resItems As Collection
    Dim resRec As Object
    Dim targetRes As Object
    Dim payItems As Collection
    Dim payRec As Object
    Dim refErr As String
    Dim normMethod As String
    Dim fp As String

    On Error GoTo ErrHandler
    modDataStorage.EnsureDataStoreInitialized

    If Not modAuthentication.IsLoggedIn() Then
        outError = "Please log in to submit a payment."
        modAuditLogs.WriteAuditLog "PAYMENT_BLOCKED", "PAYMENT", resRef, "", "UNAUTHENTICATED", "Direct payment submission blocked while logged out."
        Exit Function
    End If

    resRef = Trim$(resRef)
    accountName = modUtilities.SingleLineText(accountName)
    transactionRef = Trim$(transactionRef)
    paymentNotes = modUtilities.CleanText(paymentNotes)

    If Not modValidation.IsRequiredFilled(resRef) Then outError = "Reservation reference is required.": Exit Function
    If Not modValidation.IsValidPaymentMethod(paymentMethod) Then outError = "Payment method must be GCash, Maya, Bank Transfer, or Cash.": Exit Function
    If Not modValidation.IsRequiredFilled(accountName) Then outError = "Account or payer name is required.": Exit Function
    If Not modValidation.IsValidPaymentReference(transactionRef, refErr) Then outError = refErr: Exit Function

    normMethod = modValidation.NormalizePaymentMethod(paymentMethod)

    Set resItems = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    For Each resRec In resItems
        If StrComp(modUtilities.SafeDictStr(resRec, "reservationRef"), resRef, vbTextCompare) = 0 Then
            Set targetRes = resRec
            Exit For
        End If
    Next resRec

    If targetRes Is Nothing Then
        outError = "Reservation '" & resRef & "' was not found."
        Exit Function
    End If

    If UCase$(modUtilities.SafeDictStr(targetRes, "paymentStatus")) = PAY_PAID Then
        outError = "Reservation '" & resRef & "' is already marked PAID."
        Exit Function
    End If

    fp = "PAY|" & LCase$(resRef) & "|" & LCase$(transactionRef)
    If modValidation.IsDuplicateRecentSubmission(fp) Then
        outError = "Duplicate payment submission prevented."
        Exit Function
    End If

    outPayRef = modReferenceNumbers.GeneratePaymentRef()
    Set payRec = modUtilities.NewDict()
    payRec("paymentRef") = outPayRef
    payRec("reservationRef") = resRef
    payRec("guestUserId") = modUtilities.SafeDictStr(targetRes, "guestUserId")
    payRec("customerName") = modUtilities.SafeDictStr(targetRes, "customerName")
    payRec("category") = modUtilities.SafeDictStr(targetRes, "category")
    payRec("serviceTitle") = modUtilities.SafeDictStr(targetRes, "serviceTitle")
    payRec("amountDue") = modUtilities.SafeDictDbl(targetRes, "totalAmount", 0#)
    payRec("paymentMethod") = normMethod
    payRec("accountName") = accountName
    payRec("transactionRef") = transactionRef
    payRec("paymentNotes") = paymentNotes
    payRec("paymentStatus") = PAY_PENDING ' Always requires staff verification (never auto-PAID)
    payRec("submittedAt") = modUtilities.NowIso()
    payRec("verifiedBy") = ""
    payRec("verifiedAt") = ""
    payRec("verificationNotes") = ""

    Set payItems = modDataStorage.LoadCollection(FILE_PAYMENTS)
    payItems.Add payRec
    If Not modDataStorage.SaveCollection(FILE_PAYMENTS, payItems, True) Then
        outError = "Failed to save payment record."
        Exit Function
    End If

    ' Update reservation paymentStatus ONLY (bookingStatus stays unchanged)
    targetRes("paymentStatus") = PAY_PENDING
    targetRes("updatedAt") = modUtilities.NowIso()
    modDataStorage.SaveCollection FILE_RESERVATIONS, resItems, True

    modValidation.RecordSubmissionFingerprint fp
    modAuditLogs.WriteAuditLog "PAYMENT_SUBMITTED", "PAYMENT", outPayRef, PAY_UNPAID, PAY_PENDING, _
        "Reservation " & resRef & " | " & normMethod & " | Ref: " & transactionRef & " | " & modUtilities.FormatPhp(payRec("amountDue"))

    SubmitDemoPayment = True
    Exit Function

ErrHandler:
    outError = "Payment submission error: " & Err.Description
    modUtilities.LogRuntimeError "modPayments.SubmitDemoPayment", Err.Number, Err.Description
    SubmitDemoPayment = False
End Function

Public Function ListPaymentsForStaff(Optional ByVal statusFilter As String = "ALL", _
                                     Optional ByVal methodFilter As String = "ALL", _
                                     Optional ByVal searchKeyword As String = "") As Collection
    Dim allItems As Collection
    Dim result As New Collection
    Dim rec As Object
    Dim i As Long
    Dim sf As String, mf As String, kw As String
    Dim hay As String

    If Not modRoles.RequirePermission(PERM_VERIFY_PAYMENT, "View Payment Records") Then
        Set ListPaymentsForStaff = result
        Exit Function
    End If

    Set allItems = modDataStorage.LoadCollection(FILE_PAYMENTS)
    sf = UCase$(Trim$(statusFilter))
    mf = LCase$(Trim$(methodFilter))
    kw = LCase$(Trim$(searchKeyword))

    For i = allItems.Count To 1 Step -1
        Set rec = allItems(i)
        If sf = "" Or sf = "ALL" Or UCase$(modUtilities.SafeDictStr(rec, "paymentStatus")) = sf Then
            If mf = "" Or mf = "all" Or LCase$(modUtilities.SafeDictStr(rec, "paymentMethod")) = mf Then
                If Len(kw) = 0 Then
                    result.Add rec
                Else
                    hay = LCase$(modUtilities.SafeDictStr(rec, "paymentRef") & " " & _
                                 modUtilities.SafeDictStr(rec, "reservationRef") & " " & _
                                 modUtilities.SafeDictStr(rec, "customerName") & " " & _
                                 modUtilities.SafeDictStr(rec, "transactionRef") & " " & _
                                 modUtilities.SafeDictStr(rec, "paymentMethod") & " " & _
                                 modUtilities.SafeDictStr(rec, "paymentStatus"))
                    If InStr(hay, kw) > 0 Then result.Add rec
                End If
            End If
        End If
    Next i

    Set ListPaymentsForStaff = result
End Function

Public Function VerifyPaymentRecord(ByVal payRef As String, ByVal newPayStatus As String, _
                                    ByVal verificationNotes As String, ByRef outError As String) As Boolean
    Dim payItems As Collection
    Dim resItems As Collection
    Dim rec As Object
    Dim targetPay As Object
    Dim targetRes As Object
    Dim oldStatus As String
    Dim targetStatus As String
    Dim transErr As String
    Dim reqPerm As String
    Dim linkedResRef As String

    targetStatus = UCase$(Trim$(newPayStatus))
    verificationNotes = modUtilities.CleanText(verificationNotes)

    If targetStatus = PAY_REFUNDED Then
        reqPerm = PERM_REFUND_PAYMENT
    Else
        reqPerm = PERM_VERIFY_PAYMENT
    End If

    If Not modRoles.RequirePermission(reqPerm, "Update Payment Status to " & targetStatus) Then
        outError = "Insufficient permission to set payment status to " & targetStatus & "."
        Exit Function
    End If

    Set payItems = modDataStorage.LoadCollection(FILE_PAYMENTS)
    For Each rec In payItems
        If StrComp(modUtilities.SafeDictStr(rec, "paymentRef"), Trim$(payRef), vbTextCompare) = 0 Then
            Set targetPay = rec
            Exit For
        End If
    Next rec

    If targetPay Is Nothing Then
        outError = "Payment record '" & payRef & "' was not found."
        Exit Function
    End If

    oldStatus = UCase$(modUtilities.SafeDictStr(targetPay, "paymentStatus", PAY_PENDING))
    If Not modValidation.IsValidPaymentTransition(oldStatus, targetStatus, transErr) Then
        outError = transErr
        Exit Function
    End If

    targetPay("paymentStatus") = targetStatus
    targetPay("verifiedBy") = modAuthentication.GetCurrentUsername() & " (" & modAuthentication.GetCurrentUserRole() & ")"
    targetPay("verifiedAt") = modUtilities.NowIso()
    targetPay("verificationNotes") = verificationNotes

    If Not modDataStorage.SaveCollection(FILE_PAYMENTS, payItems, True) Then
        outError = "Failed to save payment verification."
        Exit Function
    End If

    ' Sync linked reservation paymentStatus (bookingStatus remains completely independent)
    linkedResRef = modUtilities.SafeDictStr(targetPay, "reservationRef")
    If Len(linkedResRef) > 0 Then
        Set resItems = modDataStorage.LoadCollection(FILE_RESERVATIONS)
        For Each rec In resItems
            If StrComp(modUtilities.SafeDictStr(rec, "reservationRef"), linkedResRef, vbTextCompare) = 0 Then
                Set targetRes = rec
                Exit For
            End If
        Next rec
        If Not targetRes Is Nothing Then
            targetRes("paymentStatus") = targetStatus
            targetRes("updatedAt") = modUtilities.NowIso()
            modDataStorage.SaveCollection FILE_RESERVATIONS, resItems, True
        End If
    End If

    modAuditLogs.WriteAuditLog "PAYMENT_VERIFIED", "PAYMENT", payRef, oldStatus, targetStatus, _
        "Reservation " & linkedResRef & " | " & verificationNotes
    VerifyPaymentRecord = True
End Function

' =============================================================================
' Slide 57 (Online Payment Portal) UI Handlers
' =============================================================================
Public Sub RefreshPayPortalSlide()
    Dim sl As Slide
    Dim res As Object

    Set sl = modNavigation.GetSlideByTag(TAG_PAY_PORTAL)
    If sl Is Nothing Then Exit Sub

    If Len(mActivePaymentResRef) > 0 Then
        Set res = modReservations.FindReservationByRef(mActivePaymentResRef, False)
    End If

    If Not res Is Nothing Then
        modUtilities.SetShapeTextSafe sl, "lblPayRef", modUtilities.SafeDictStr(res, "reservationRef")
        modUtilities.SetShapeTextSafe sl, "lblPayService", modUtilities.SafeDictStr(res, "category") & "  |  " & modUtilities.SafeDictStr(res, "serviceTitle")
        modUtilities.SetShapeTextSafe sl, "lblPayCustomer", modUtilities.SafeDictStr(res, "customerName") & "  (" & modUtilities.SafeDictStr(res, "email") & ")"
        modUtilities.SetShapeTextSafe sl, "lblPayAmount", modUtilities.FormatPhp(modUtilities.SafeDictDbl(res, "totalAmount", 0#))
        modUtilities.SetShapeTextSafe sl, "lblPayStatus", "Booking: " & modUtilities.SafeDictStr(res, "bookingStatus") & "   |   Payment: " & modUtilities.SafeDictStr(res, "paymentStatus")
    Else
        modUtilities.SetShapeTextSafe sl, "lblPayRef", "Click 'Lookup Reservation' to load a booking"
        modUtilities.SetShapeTextSafe sl, "lblPayService", "Supports Tour Packages, Flights, Vessels, Hotels, and General Reservations"
        modUtilities.SetShapeTextSafe sl, "lblPayCustomer", "Methods: GCash, Maya, Bank Transfer, or Cash"
        modUtilities.SetShapeTextSafe sl, "lblPayAmount", "PHP 0.00"
        modUtilities.SetShapeTextSafe sl, "lblPayStatus", "No reservation loaded"
    End If
End Sub

Public Sub PayPortal_LookupReservation()
    Dim refInput As String
    Dim res As Object

    frmTravelInput.ConfigureSingleInputMode "Find Reservation", _
        "Enter your booking reference to review balance and submit payment.", _
        "Reservation Reference *", mActivePaymentResRef, _
        "Find Reservation", "Enter the reference from My Reservations."
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub
    refInput = Trim$(frmTravelInput.OutField1)
    If Len(refInput) = 0 Then Exit Sub

    Set res = modReservations.FindReservationByRef(refInput, False)
    If res Is Nothing Then
        MsgBox "Reservation reference '" & refInput & "' was not found.", vbExclamation, APP_NAME
        Exit Sub
    End If

    mActivePaymentResRef = modUtilities.SafeDictStr(res, "reservationRef")
    RefreshPayPortalSlide
End Sub

Public Sub PayPortal_SubmitPayment()
    Dim res As Object
    Dim payRef As String
    Dim errMsg As String

    If Not modRoles.RequireLoginForBooking("Payment Submission") Then Exit Sub

    If Len(mActivePaymentResRef) = 0 Then
        PayPortal_LookupReservation
        If Len(mActivePaymentResRef) = 0 Then Exit Sub
    End If

    Set res = modReservations.FindReservationByRef(mActivePaymentResRef, False)
    If res Is Nothing Then
        MsgBox "Please lookup a valid reservation first.", vbExclamation, APP_NAME
        Exit Sub
    End If

    frmTravelInput.ConfigurePaymentMode res
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    If SubmitDemoPayment(mActivePaymentResRef, frmTravelInput.OutField1, frmTravelInput.OutField2, _
                         frmTravelInput.OutField3, frmTravelInput.OutField4, payRef, errMsg) Then
        RefreshPayPortalSlide
        MsgBox "Payment Recorded" & vbCrLf & vbCrLf & _
               "Payment Reference     : " & payRef & vbCrLf & _
               "Reservation Reference : " & mActivePaymentResRef & vbCrLf & _
               "Method                : " & frmTravelInput.OutField1 & vbCrLf & _
               "Transaction Ref       : " & frmTravelInput.OutField3 & vbCrLf & _
               "Payment Status        : " & PAY_PENDING & vbCrLf & _
               "Booking Status        : " & modUtilities.SafeDictStr(res, "bookingStatus") & vbCrLf & vbCrLf & _
               "Our staff will verify your payment reference in the management dashboard.", _
               vbInformation, APP_NAME & " - Payment Recorded"
    Else
        MsgBox "Payment could not be recorded:" & vbCrLf & errMsg, vbExclamation, APP_NAME
    End If
End Sub
