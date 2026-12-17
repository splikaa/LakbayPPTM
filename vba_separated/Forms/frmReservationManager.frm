VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmReservationManager 
   Caption         =   "Lakbay Voyage - Reservations & Payments"
   ClientHeight    =   10290
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   16155
   OleObjectBlob   =   "frmReservationManager.frx":0000
End
Attribute VB_Name = "frmReservationManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' UserForm: frmReservationManager
' Purpose: Unified role-aware Reservation Management and Payment Verification
'          console for Front Desk Staff, Manager, and Administrator.
' =============================================================================

Private mMode As String
Private mReservations As Collection
Private mPayments As Collection
Private mSelectedResRef As String
Private mSelectedPayRef As String
Private mInitializing As Boolean
Private mFocusProxies As Collection

Public Sub SetInitialMode(ByVal modeName As String)
    mMode = UCase$(Trim$(modeName))
End Sub

Private Sub UserForm_Initialize()
    mInitializing = True
    Me.BackColor = modConstants.LVColorIvory()
    lblHeaderBg.BackColor = modConstants.LVColorDarkEspresso()
    lblTitle.ForeColor = modConstants.LVColorWhite()
    lblRoleBanner.ForeColor = modConstants.LVColorSand()

    cmdSearch.BackColor = modConstants.LVColorGold()
    cmdSearch.ForeColor = modConstants.LVColorWhite()
    cmdUnderReview.BackColor = modConstants.LVColorGold()
    cmdUnderReview.ForeColor = modConstants.LVColorWhite()
    cmdConfirm.BackColor = modConstants.LVColorSage()
    cmdConfirm.ForeColor = modConstants.LVColorWhite()
    cmdReject.BackColor = modConstants.LVColorDanger()
    cmdReject.ForeColor = modConstants.LVColorWhite()
    cmdCancelRes.BackColor = modConstants.LVColorBronze()
    cmdCancelRes.ForeColor = modConstants.LVColorWhite()
    cmdCheckIn.BackColor = modConstants.LVColorGold()
    cmdCheckIn.ForeColor = modConstants.LVColorWhite()
    cmdCheckOut.BackColor = modConstants.LVColorBronze()
    cmdCheckOut.ForeColor = modConstants.LVColorWhite()
    cmdAddResNote.BackColor = modConstants.LVColorBronze()
    cmdAddResNote.ForeColor = modConstants.LVColorWhite()

    cmdPayPaid.BackColor = modConstants.LVColorSage()
    cmdPayPaid.ForeColor = modConstants.LVColorWhite()
    cmdPayFailed.BackColor = modConstants.LVColorDanger()
    cmdPayFailed.ForeColor = modConstants.LVColorWhite()
    cmdPayRefund.BackColor = modConstants.LVColorAmber()
    cmdPayRefund.ForeColor = modConstants.LVColorWhite()
    cmdRefresh.BackColor = modConstants.LVColorSoftSand()
    cmdRefresh.ForeColor = modConstants.LVColorInk()
    cmdCloseForm.BackColor = modConstants.LVColorSoftSand()
    cmdCloseForm.ForeColor = modConstants.LVColorInk()

    modUtilities.AttachInputBoxFocusHandlers Me, mFocusProxies

    cboCatFilter.Clear
    cboCatFilter.AddItem "ALL"
    cboCatFilter.AddItem CAT_TOUR
    cboCatFilter.AddItem CAT_GENERAL
    cboCatFilter.AddItem CAT_AIRLINE
    cboCatFilter.AddItem CAT_MARITIME
    cboCatFilter.AddItem CAT_HOTEL
    cboCatFilter.ListIndex = 0

    cboStatusFilter.Clear
    cboStatusFilter.AddItem "ALL"
    cboStatusFilter.AddItem RES_SUBMITTED
    cboStatusFilter.AddItem RES_UNDER_REVIEW
    cboStatusFilter.AddItem RES_CONFIRMED
    cboStatusFilter.AddItem RES_REJECTED
    cboStatusFilter.AddItem RES_CANCELLED
    cboStatusFilter.ListIndex = 0

    cboPayFilter.Clear
    cboPayFilter.AddItem "ALL"
    cboPayFilter.AddItem PAY_UNPAID
    cboPayFilter.AddItem PAY_PENDING
    cboPayFilter.AddItem PAY_PAID
    cboPayFilter.AddItem PAY_FAILED
    cboPayFilter.AddItem PAY_REFUNDED
    cboPayFilter.ListIndex = 0
    mInitializing = False
End Sub

Private Sub UserForm_Activate()
    Dim canDecide As Boolean
    Dim canRefund As Boolean
    modUtilities.LockAndCenterUserForm Me

    If Not modRoles.RequirePermission(PERM_VIEW_RES_QUEUE, "Reservation Management Console") Then
        Me.Hide
        Exit Sub
    End If

    lblRoleBanner.Caption = modUtilities.FormatRoleBannerText()

    canDecide = modRoles.CurrentUserCan(PERM_DECIDE_RES)
    canRefund = modRoles.CurrentUserCan(PERM_REFUND_PAYMENT)
    cmdConfirm.Enabled = canDecide
    cmdReject.Enabled = canDecide
    cmdCancelRes.Enabled = canDecide
    cmdPayRefund.Enabled = canRefund

    If Len(mMode) = 0 Then mMode = "RESERVATIONS"
    SwitchMode mMode
End Sub

Private Sub SwitchMode(ByVal targetMode As String)
    Dim isRes As Boolean
    mMode = UCase$(Trim$(targetMode))
    isRes = (mMode = "RESERVATIONS")

    fraReservations.Visible = isRes
    fraPayments.Visible = Not isRes

    lblCat.Visible = isRes
    lblBg_cboCatFilter.Visible = isRes
    cboCatFilter.Visible = isRes
    lblBk.Visible = isRes
    lblBg_cboStatusFilter.Visible = isRes
    cboStatusFilter.Visible = isRes

    If isRes Then
        lblPy.Left = 596!: lblBg_cboPayFilter.Left = 646!: cboPayFilter.Left = 649!
        lblBg_cboPayFilter.width = 84!: cboPayFilter.width = 79!
        cmdSearch.Left = 738!
        cmdModeRes.BackColor = modConstants.LVColorGold(): cmdModeRes.ForeColor = modConstants.LVColorWhite()
        cmdModePay.BackColor = modConstants.LVColorSand(): cmdModePay.ForeColor = modConstants.LVColorInk()
        ReloadReservations
    Else
        lblPy.Left = 236!: lblBg_cboPayFilter.Left = 288!: cboPayFilter.Left = 291!
        lblBg_cboPayFilter.width = 148!: cboPayFilter.width = 143!
        cmdSearch.Left = 446!
        cmdModePay.BackColor = modConstants.LVColorGold(): cmdModePay.ForeColor = modConstants.LVColorWhite()
        cmdModeRes.BackColor = modConstants.LVColorSand(): cmdModeRes.ForeColor = modConstants.LVColorInk()
        ReloadPayments
    End If
End Sub

Private Sub cmdModeRes_Click(): SwitchMode "RESERVATIONS": End Sub
Private Sub cmdModePay_Click(): SwitchMode "PAYMENTS": End Sub
Private Sub cmdRefresh_Click()
    If mMode = "RESERVATIONS" Then
        ReloadReservations
    Else
        ReloadPayments
    End If
End Sub

Private Sub ReloadReservations()
    Dim rec As Object
    Dim rowIdx As Long
    Dim keepIdx As Long

    Set mReservations = modReservationManagement.ListReservationsForStaff(cboCatFilter.Text, cboStatusFilter.Text, cboPayFilter.Text, txtSearch.Text)
    lstReservations.Clear
    lstReservations.ColumnCount = 7
    lstReservations.ColumnWidths = "94;118;110;166;68;82;94"

    keepIdx = -1
    For Each rec In mReservations
        lstReservations.AddItem modUtilities.SafeDictStr(rec, "reservationRef")
        rowIdx = lstReservations.ListCount - 1
        lstReservations.List(rowIdx, 1) = modUtilities.SafeDictStr(rec, "customerName")
        lstReservations.List(rowIdx, 2) = modUtilities.SafeDictStr(rec, "category")
        lstReservations.List(rowIdx, 3) = modUtilities.SafeDictStr(rec, "serviceTitle")
        lstReservations.List(rowIdx, 4) = modUtilities.SafeDictStr(rec, "travelDate")
        lstReservations.List(rowIdx, 5) = modUtilities.SafeDictStr(rec, "bookingStatus")
        lstReservations.List(rowIdx, 6) = modUtilities.SafeDictStr(rec, "paymentStatus")
        If StrComp(modUtilities.SafeDictStr(rec, "reservationRef"), mSelectedResRef, vbTextCompare) = 0 Then keepIdx = rowIdx
    Next rec

    lblCount.Caption = CStr(mReservations.Count) & IIf(mReservations.Count = 1, " reservation", " reservations")
    If lstReservations.ListCount > 0 Then
        If keepIdx >= 0 Then lstReservations.ListIndex = keepIdx Else lstReservations.ListIndex = 0
        DisplaySelectedReservation lstReservations.ListIndex
    Else
        mSelectedResRef = ""
        txtResDetails.Text = "No reservations match the current filters."
        txtResNotes.Text = ""
    End If
End Sub

Private Sub lstReservations_Click()
    If lstReservations.ListIndex >= 0 Then DisplaySelectedReservation lstReservations.ListIndex
End Sub

Private Sub DisplaySelectedReservation(ByVal zeroIdx As Long)
    Dim rec As Object
    If mReservations Is Nothing Then Exit Sub
    If zeroIdx + 1 > mReservations.Count Then Exit Sub

    Set rec = mReservations(zeroIdx + 1)
    mSelectedResRef = modUtilities.SafeDictStr(rec, "reservationRef")

    txtResDetails.Text = "Reference : " & mSelectedResRef & "  |  Category: " & modUtilities.SafeDictStr(rec, "category") & vbCrLf & _
                         "Customer  : " & modUtilities.SafeDictStr(rec, "customerName") & "  |  " & modUtilities.SafeDictStr(rec, "email") & "  |  " & modUtilities.SafeDictStr(rec, "contactNumber") & vbCrLf & _
                         "Service   : " & modUtilities.SafeDictStr(rec, "serviceTitle") & "  (" & modUtilities.SafeDictStr(rec, "serviceDetails") & ")" & vbCrLf & _
                         "Date/Pax  : " & modUtilities.SafeDictStr(rec, "travelDate") & IIf(Len(modUtilities.SafeDictStr(rec, "returnDate")) > 0, " to " & modUtilities.SafeDictStr(rec, "returnDate"), "") & "  |  Guests: " & CStr(modUtilities.SafeDictLng(rec, "guestCount", 1)) & vbCrLf & _
                         "Pricing   : " & modUtilities.SafeDictStr(rec, "priceBreakdown") & vbCrLf & _
                         "Booking   : " & modUtilities.SafeDictStr(rec, "bookingStatus") & "   |   Payment: " & modUtilities.SafeDictStr(rec, "paymentStatus") & "   |   Desk: " & modUtilities.SafeDictStr(rec, "checkInStatus") & vbCrLf & _
                         "Reviewed  : " & IIf(Len(modUtilities.SafeDictStr(rec, "reviewedBy")) > 0, modUtilities.SafeDictStr(rec, "reviewedBy"), "Not yet reviewed") & "  |  Requests: " & modUtilities.SafeDictStr(rec, "specialRequests")

    txtResNotes.Text = modInquiryManagement.FormatInternalNotesText(rec)
End Sub

Private Sub ReloadPayments()
    Dim rec As Object
    Dim rowIdx As Long
    Dim keepIdx As Long

    Set mPayments = modPayments.ListPaymentsForStaff(cboPayFilter.Text, "ALL", txtSearch.Text)
    lstPayments.Clear
    lstPayments.ColumnCount = 7
    lstPayments.ColumnWidths = "94;94;118;82;128;82;134"

    keepIdx = -1
    For Each rec In mPayments
        lstPayments.AddItem modUtilities.SafeDictStr(rec, "paymentRef")
        rowIdx = lstPayments.ListCount - 1
        lstPayments.List(rowIdx, 1) = modUtilities.SafeDictStr(rec, "reservationRef")
        lstPayments.List(rowIdx, 2) = modUtilities.SafeDictStr(rec, "customerName")
        lstPayments.List(rowIdx, 3) = modUtilities.SafeDictStr(rec, "paymentMethod")
        lstPayments.List(rowIdx, 4) = modUtilities.SafeDictStr(rec, "transactionRef")
        lstPayments.List(rowIdx, 5) = modUtilities.FormatPhpWhole(modUtilities.SafeDictDbl(rec, "amountDue", 0#))
        lstPayments.List(rowIdx, 6) = modUtilities.SafeDictStr(rec, "paymentStatus")
        If StrComp(modUtilities.SafeDictStr(rec, "paymentRef"), mSelectedPayRef, vbTextCompare) = 0 Then keepIdx = rowIdx
    Next rec

    lblCount.Caption = CStr(mPayments.Count) & IIf(mPayments.Count = 1, " payment", " payments")
    If lstPayments.ListCount > 0 Then
        If keepIdx >= 0 Then lstPayments.ListIndex = keepIdx Else lstPayments.ListIndex = 0
        DisplaySelectedPayment lstPayments.ListIndex
    Else
        mSelectedPayRef = ""
        txtPayDetails.Text = "No payment records match the current filter."
    End If
End Sub

Private Sub lstPayments_Click()
    If lstPayments.ListIndex >= 0 Then DisplaySelectedPayment lstPayments.ListIndex
End Sub

Private Sub DisplaySelectedPayment(ByVal zeroIdx As Long)
    Dim rec As Object
    If mPayments Is Nothing Then Exit Sub
    If zeroIdx + 1 > mPayments.Count Then Exit Sub

    Set rec = mPayments(zeroIdx + 1)
    mSelectedPayRef = modUtilities.SafeDictStr(rec, "paymentRef")

    txtPayDetails.Text = "Payment Ref   : " & mSelectedPayRef & "  |  Linked Booking: " & modUtilities.SafeDictStr(rec, "reservationRef") & vbCrLf & _
                         "Customer      : " & modUtilities.SafeDictStr(rec, "customerName") & "  |  Account Name: " & modUtilities.SafeDictStr(rec, "accountName") & vbCrLf & _
                         "Method / Ref  : " & modUtilities.SafeDictStr(rec, "paymentMethod") & "  |  Tx Ref: " & modUtilities.SafeDictStr(rec, "transactionRef") & vbCrLf & _
                         "Amount Due    : " & modUtilities.FormatPhp(modUtilities.SafeDictDbl(rec, "amountDue", 0#)) & "  |  Status: " & modUtilities.SafeDictStr(rec, "paymentStatus") & vbCrLf & _
                         "Submitted At  : " & modUtilities.SafeDictStr(rec, "submittedAt") & "  |  Verified By: " & IIf(Len(modUtilities.SafeDictStr(rec, "verifiedBy")) > 0, modUtilities.SafeDictStr(rec, "verifiedBy") & " @ " & modUtilities.SafeDictStr(rec, "verifiedAt"), "Pending") & vbCrLf & _
                         "Customer Note : " & modUtilities.SafeDictStr(rec, "paymentNotes") & vbCrLf & _
                         "Verify Notes  : " & modUtilities.SafeDictStr(rec, "verificationNotes")
End Sub

Private Sub DoBookingStatusChange(ByVal newStatus As String, ByVal requireReason As Boolean)
    Dim reason As String
    Dim errMsg As String
    If Len(mSelectedResRef) = 0 Then MsgBox "Select a reservation first.", vbInformation, APP_NAME: Exit Sub

    If requireReason Then
        reason = Trim$(InputBox("Enter reason for setting reservation " & mSelectedResRef & " to " & newStatus & ":", APP_NAME))
        If Len(reason) = 0 Then Exit Sub
    Else
        reason = Trim$(InputBox("Optional staff note for " & newStatus & ":", APP_NAME))
    End If

    If MsgBox("Confirm updating booking status of " & mSelectedResRef & " to " & newStatus & "?", vbYesNo + vbQuestion, APP_NAME) <> vbYes Then Exit Sub

    If modReservationManagement.UpdateReservationStatus(mSelectedResRef, newStatus, reason, errMsg) Then
        MsgBox "Booking " & mSelectedResRef & " updated to " & newStatus & ".", vbInformation, APP_NAME
        ReloadReservations
    Else
        MsgBox errMsg, vbExclamation, APP_NAME
    End If
End Sub

Private Sub DoPaymentVerify(ByVal targetStatus As String)
    Dim errMsg As String
    Dim noteVal As String
    If Len(mSelectedPayRef) = 0 Then MsgBox "Select a payment record first.", vbInformation, APP_NAME: Exit Sub

    noteVal = Trim$(txtPayVerifyNote.Text)
    If targetStatus = PAY_FAILED And Len(noteVal) = 0 Then
        noteVal = Trim$(InputBox("Enter reason why payment verification failed:", APP_NAME))
        If Len(noteVal) = 0 Then Exit Sub
    End If

    If MsgBox("Confirm marking payment " & mSelectedPayRef & " as " & targetStatus & "?", vbYesNo + vbQuestion, APP_NAME) <> vbYes Then Exit Sub

    If modPayments.VerifyPaymentRecord(mSelectedPayRef, targetStatus, noteVal, errMsg) Then
        txtPayVerifyNote.Text = ""
        MsgBox "Payment " & mSelectedPayRef & " updated to " & targetStatus & ".", vbInformation, APP_NAME
        ReloadPayments
    Else
        MsgBox errMsg, vbExclamation, APP_NAME
    End If
End Sub

Private Sub cmdSearch_Click()
    If mMode = "RESERVATIONS" Then ReloadReservations Else ReloadPayments
End Sub

Private Sub cboCatFilter_Change()
    If mInitializing Then Exit Sub
    If mMode = "RESERVATIONS" Then ReloadReservations
End Sub

Private Sub cboStatusFilter_Change()
    If mInitializing Then Exit Sub
    If mMode = "RESERVATIONS" Then ReloadReservations
End Sub

Private Sub cboPayFilter_Change()
    If mInitializing Then Exit Sub
    If mMode = "RESERVATIONS" Then ReloadReservations Else ReloadPayments
End Sub

Private Sub cmdUnderReview_Click(): DoBookingStatusChange RES_UNDER_REVIEW, False: End Sub
Private Sub cmdConfirm_Click(): DoBookingStatusChange RES_CONFIRMED, False: End Sub
Private Sub cmdReject_Click(): DoBookingStatusChange RES_REJECTED, True: End Sub
Private Sub cmdCancelRes_Click(): DoBookingStatusChange RES_CANCELLED, False: End Sub

Private Sub cmdCheckIn_Click()
    Dim errMsg As String
    If Len(mSelectedResRef) = 0 Then MsgBox "Select a reservation first.", vbInformation, APP_NAME: Exit Sub
    If modReservationManagement.RecordCheckInOut(mSelectedResRef, "CHECK_IN", errMsg) Then
        MsgBox "Check-in recorded for " & mSelectedResRef & ".", vbInformation, APP_NAME
        ReloadReservations
    Else
        MsgBox errMsg, vbExclamation, APP_NAME
    End If
End Sub

Private Sub cmdCheckOut_Click()
    Dim errMsg As String
    If Len(mSelectedResRef) = 0 Then MsgBox "Select a reservation first.", vbInformation, APP_NAME: Exit Sub
    If modReservationManagement.RecordCheckInOut(mSelectedResRef, "CHECK_OUT", errMsg) Then
        MsgBox "Check-out recorded for " & mSelectedResRef & ".", vbInformation, APP_NAME
        ReloadReservations
    Else
        MsgBox errMsg, vbExclamation, APP_NAME
    End If
End Sub

Private Sub cmdAddResNote_Click()
    Dim errMsg As String
    If Len(mSelectedResRef) = 0 Then MsgBox "Select a reservation first.", vbInformation, APP_NAME: Exit Sub
    If modReservationManagement.AddReservationInternalNote(mSelectedResRef, txtNewResNote.Text, errMsg) Then
        txtNewResNote.Text = ""
        ReloadReservations
        MsgBox "Internal reservation note saved.", vbInformation, APP_NAME
    Else
        MsgBox errMsg, vbExclamation, APP_NAME
    End If
End Sub

Private Sub cmdPayPaid_Click(): DoPaymentVerify PAY_PAID: End Sub
Private Sub cmdPayFailed_Click(): DoPaymentVerify PAY_FAILED: End Sub
Private Sub cmdPayRefund_Click(): DoPaymentVerify PAY_REFUNDED: End Sub

Private Sub cmdCloseForm_Click()
    Me.Hide
End Sub


