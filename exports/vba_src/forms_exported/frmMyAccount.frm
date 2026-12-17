VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmMyAccount 
   Caption         =   "Lakbay Voyage - My Account"
   ClientHeight    =   9300.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14565
   OleObjectBlob   =   "frmMyAccount.frx":0000
End
Attribute VB_Name = "frmMyAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' UserForm: frmMyAccount
' Purpose: Customer Self-Service Portal (My Inquiries, My Reservations,
'          My Profile). Strictly enforces customer privacy: internal staff
'          notes are never loaded or displayed.
' =============================================================================

Private mActiveTab As Long
Private mInquiries As Collection
Private mReservations As Collection
Private mFocusProxies As Collection

Public Sub OpenInitialTab(ByVal tabIdx As Long)
    mActiveTab = tabIdx
End Sub

Private Sub UserForm_Initialize()
    Me.BackColor = modConstants.LVColorIvory()
    lblHeaderBg.BackColor = modConstants.LVColorDarkEspresso()
    lblTitle.ForeColor = modConstants.LVColorWhite()
    lblUserMeta.ForeColor = modConstants.LVColorSand()

    cmdNewInquiry.BackColor = modConstants.LVColorGold()
    cmdNewInquiry.ForeColor = modConstants.LVColorWhite()
    cmdPaySelected.BackColor = modConstants.LVColorGold()
    cmdPaySelected.ForeColor = modConstants.LVColorWhite()
    cmdSaveProfile.BackColor = modConstants.LVColorGold()
    cmdSaveProfile.ForeColor = modConstants.LVColorWhite()
    cmdRefresh.BackColor = modConstants.LVColorSoftSand()
    cmdRefresh.ForeColor = modConstants.LVColorInk()
    cmdClose.BackColor = modConstants.LVColorSoftSand()
    cmdClose.ForeColor = modConstants.LVColorInk()
    modUtilities.AttachInputBoxFocusHandlers Me, mFocusProxies
End Sub

Private Sub UserForm_Activate()
    modUtilities.LockAndCenterUserForm Me
    If Not modAuthentication.IsLoggedIn() Then
        MsgBox "Please log in to view your account.", vbInformation, APP_NAME
        Me.Hide
        Exit Sub
    End If

    lblUserMeta.Caption = modAuthentication.GetCurrentUserFullName() & "  |  " & _
                          modRoles.GetRoleDisplayName(modAuthentication.GetCurrentUserRole()) & "  |  " & modAuthentication.GetCurrentUserEmail()

    LoadAllCustomerData
    SwitchTab mActiveTab
End Sub

Private Sub LoadAllCustomerData()
    Dim uid As String, em As String
    Dim rec As Object
    Dim rowIdx As Long

    uid = modAuthentication.GetCurrentUserId()
    em = modAuthentication.GetCurrentUserEmail()

    ' Load customer inquiries (internal notes stripped by modGuestInquiry)
    Set mInquiries = modGuestInquiry.GetCustomerInquiries(uid, em)
    lstInquiries.Clear
    lstInquiries.ColumnCount = 5
    lstInquiries.ColumnWidths = "96;82;112;268;94"
    For Each rec In mInquiries
        lstInquiries.AddItem modUtilities.SafeDictStr(rec, "inquiryRef")
        rowIdx = lstInquiries.ListCount - 1
        lstInquiries.List(rowIdx, 1) = Left$(modUtilities.SafeDictStr(rec, "submittedAt"), 10)
        lstInquiries.List(rowIdx, 2) = modUtilities.SafeDictStr(rec, "category")
        lstInquiries.List(rowIdx, 3) = modUtilities.SafeDictStr(rec, "subject")
        lstInquiries.List(rowIdx, 4) = modUtilities.SafeDictStr(rec, "status")
    Next rec
    If lstInquiries.ListCount > 0 Then
        lstInquiries.ListIndex = 0
        ShowSelectedInquiryDetails 0
    Else
        txtInqDetails.Text = "You have not submitted any inquiries yet. Click 'Submit New Inquiry' to send us a question."
    End If

    ' Load customer reservations (internal notes stripped by modReservations)
    Set mReservations = modReservations.GetCustomerReservations(uid, em)
    lstReservations.Clear
    lstReservations.ColumnCount = 6
    lstReservations.ColumnWidths = "96;112;192;74;86;92"
    For Each rec In mReservations
        lstReservations.AddItem modUtilities.SafeDictStr(rec, "reservationRef")
        rowIdx = lstReservations.ListCount - 1
        lstReservations.List(rowIdx, 1) = modUtilities.SafeDictStr(rec, "category")
        lstReservations.List(rowIdx, 2) = modUtilities.SafeDictStr(rec, "serviceTitle")
        lstReservations.List(rowIdx, 3) = modUtilities.SafeDictStr(rec, "travelDate")
        lstReservations.List(rowIdx, 4) = modUtilities.SafeDictStr(rec, "bookingStatus")
        lstReservations.List(rowIdx, 5) = modUtilities.SafeDictStr(rec, "paymentStatus")
    Next rec
    If lstReservations.ListCount > 0 Then
        lstReservations.ListIndex = 0
        ShowSelectedReservationDetails 0
    Else
        txtResDetails.Text = "You have no reservations yet. Browse Tour Packages, Flights, Vessels, or Hotels to make a booking."
    End If

    ' Load Profile fields
    txtProfFullName.Text = modAuthentication.GetCurrentUserFullName()
    txtProfEmail.Text = modAuthentication.GetCurrentUserEmail()
    txtProfContact.Text = modAuthentication.GetCurrentUserContact()
    txtProfUsername.Text = modAuthentication.GetCurrentUsername() & " (" & modRoles.GetRoleDisplayName(modAuthentication.GetCurrentUserRole()) & ")"
    txtProfNewPwd.Text = ""
    txtProfConfirmPwd.Text = ""
End Sub

Private Sub SwitchTab(ByVal idx As Long)
    mActiveTab = idx
    fraInquiries.Visible = (idx = 0)
    fraReservations.Visible = (idx = 1)
    fraProfile.Visible = (idx = 2)

    StyleTabButton cmdTabInq, (idx = 0)
    StyleTabButton cmdTabRes, (idx = 1)
    StyleTabButton cmdTabProf, (idx = 2)
End Sub

Private Sub StyleTabButton(ByVal btn As MSForms.CommandButton, ByVal isActive As Boolean)
    If isActive Then
        btn.BackColor = modConstants.LVColorGold()
        btn.ForeColor = modConstants.LVColorWhite()
    Else
        btn.BackColor = modConstants.LVColorSand()
        btn.ForeColor = modConstants.LVColorInk()
    End If
End Sub

Private Sub cmdTabInq_Click(): SwitchTab 0: End Sub
Private Sub cmdTabRes_Click(): SwitchTab 1: End Sub
Private Sub cmdTabProf_Click(): SwitchTab 2: End Sub

Private Sub lstInquiries_Click()
    If lstInquiries.ListIndex >= 0 Then ShowSelectedInquiryDetails lstInquiries.ListIndex
End Sub

Private Sub ShowSelectedInquiryDetails(ByVal zeroIdx As Long)
    Dim rec As Object
    Dim details As String
    Dim reason As String
    If mInquiries Is Nothing Then Exit Sub
    If zeroIdx + 1 > mInquiries.Count Then Exit Sub

    Set rec = mInquiries(zeroIdx + 1)
    reason = modUtilities.SafeDictStr(rec, "decisionReason")
    details = "Reference No : " & modUtilities.SafeDictStr(rec, "inquiryRef") & vbCrLf & _
              "Status       : " & modUtilities.SafeDictStr(rec, "status") & vbCrLf & _
              "Category     : " & modUtilities.SafeDictStr(rec, "category") & vbCrLf & _
              "Subject      : " & modUtilities.SafeDictStr(rec, "subject") & vbCrLf & _
              "Submitted    : " & modUtilities.SafeDictStr(rec, "submittedAt") & "  |  Updated: " & modUtilities.SafeDictStr(rec, "updatedAt") & vbCrLf & _
              "Message      : " & modUtilities.SafeDictStr(rec, "message")
    If Len(reason) > 0 Then
        details = details & vbCrLf & "Staff Response / Reason: " & reason
    End If
    txtInqDetails.Text = details
End Sub

Private Sub lstReservations_Click()
    If lstReservations.ListIndex >= 0 Then ShowSelectedReservationDetails lstReservations.ListIndex
End Sub

Private Sub ShowSelectedReservationDetails(ByVal zeroIdx As Long)
    Dim rec As Object
    Dim details As String
    If mReservations Is Nothing Then Exit Sub
    If zeroIdx + 1 > mReservations.Count Then Exit Sub

    Set rec = mReservations(zeroIdx + 1)
    details = "Reservation Ref : " & modUtilities.SafeDictStr(rec, "reservationRef") & vbCrLf & _
              "Category        : " & modUtilities.SafeDictStr(rec, "category") & vbCrLf & _
              "Service         : " & modUtilities.SafeDictStr(rec, "serviceTitle") & vbCrLf & _
              "Details         : " & modUtilities.SafeDictStr(rec, "serviceDetails") & vbCrLf & _
              "Travel Date     : " & modUtilities.SafeDictStr(rec, "travelDate") & "  |  Guests: " & CStr(modUtilities.SafeDictLng(rec, "guestCount", 1)) & vbCrLf & _
              "Price Breakdown : " & modUtilities.SafeDictStr(rec, "priceBreakdown") & vbCrLf & _
              "Booking Status  : " & modUtilities.SafeDictStr(rec, "bookingStatus") & "  |  Payment Status: " & modUtilities.SafeDictStr(rec, "paymentStatus") & vbCrLf & _
              "Check-in Status : " & modUtilities.SafeDictStr(rec, "checkInStatus") & "  |  Reviewed By: " & IIf(Len(modUtilities.SafeDictStr(rec, "reviewedBy")) > 0, modUtilities.SafeDictStr(rec, "reviewedBy"), "Pending review")
    If Len(modUtilities.SafeDictStr(rec, "decisionReason")) > 0 Then
        details = details & vbCrLf & "Decision Note   : " & modUtilities.SafeDictStr(rec, "decisionReason")
    End If
    txtResDetails.Text = details
End Sub

Private Sub cmdNewInquiry_Click()
    Me.Hide
    modNavigation.GoToPage TAG_INQUIRY_FORM
End Sub

Private Sub cmdPaySelected_Click()
    Dim rec As Object
    Dim resRef As String
    Dim payStat As String

    If lstReservations.ListIndex < 0 Or mReservations Is Nothing Then
        MsgBox "Select a reservation first.", vbInformation, APP_NAME
        Exit Sub
    End If
    Set rec = mReservations(lstReservations.ListIndex + 1)
    resRef = modUtilities.SafeDictStr(rec, "reservationRef")
    payStat = UCase$(modUtilities.SafeDictStr(rec, "paymentStatus"))
    If payStat = PAY_PAID Then
        MsgBox "Reservation " & resRef & " is already marked PAID.", vbInformation, APP_NAME
        Exit Sub
    End If

    modPayments.SetActivePaymentReservation resRef
    Me.Hide
    modNavigation.GoToPage TAG_PAY_PORTAL
End Sub

Private Sub cmdSaveProfile_Click()
    Dim errMsg As String
    If Len(txtProfNewPwd.Text) > 0 And txtProfNewPwd.Text <> txtProfConfirmPwd.Text Then
        MsgBox "New password and confirmation do not match.", vbExclamation, APP_NAME
        Exit Sub
    End If
    If modUsers.UpdateOwnProfile(txtProfFullName.Text, txtProfEmail.Text, txtProfContact.Text, txtProfNewPwd.Text, errMsg) Then
        MsgBox "Your profile has been updated.", vbInformation, APP_NAME
        LoadAllCustomerData
    Else
        MsgBox "Could not update profile:" & vbCrLf & errMsg, vbExclamation, APP_NAME
    End If
End Sub

Private Sub cmdRefresh_Click()
    LoadAllCustomerData
End Sub

Private Sub cmdClose_Click()
    Me.Hide
End Sub


