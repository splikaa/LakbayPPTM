VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmInquiryManager 
   Caption         =   "Lakbay Voyage - Staff Inquiry Management"
   ClientHeight    =   9255.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13920
   OleObjectBlob   =   "frmInquiryManager.frx":0000
End
Attribute VB_Name = "frmInquiryManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' UserForm: frmInquiryManager
' Purpose: Shared role-aware Staff Inquiry Queue and Review Console for
'          Front Desk Staff, Manager, and Administrator.
' =============================================================================

Private mInquiries As Collection
Private mSelectedRef As String
Private mInitializing As Boolean

Private Sub UserForm_Initialize()
    mInitializing = True
    Me.BackColor = modConstants.LVColorIvory()
    lblHeaderBg.BackColor = modConstants.LVColorDarkEspresso()
    lblTitle.ForeColor = modConstants.LVColorWhite()
    lblRoleBanner.ForeColor = modConstants.LVColorSand()

    cmdSearch.BackColor = modConstants.LVColorGold()
    cmdSearch.ForeColor = modConstants.LVColorWhite()
    cmdAddNote.BackColor = modConstants.LVColorBronze()
    cmdAddNote.ForeColor = modConstants.LVColorWhite()

    cmdInReview.BackColor = modConstants.LVColorGold()
    cmdInReview.ForeColor = modConstants.LVColorWhite()
    cmdNeedInfo.BackColor = modConstants.LVColorAmber()
    cmdNeedInfo.ForeColor = modConstants.LVColorWhite()
    cmdApprove.BackColor = modConstants.LVColorSage()
    cmdApprove.ForeColor = modConstants.LVColorWhite()
    cmdReject.BackColor = modConstants.LVColorDanger()
    cmdReject.ForeColor = modConstants.LVColorWhite()
    cmdCloseInq.BackColor = modConstants.LVColorBronze()
    cmdCloseInq.ForeColor = modConstants.LVColorWhite()
    cmdCloseForm.BackColor = modConstants.LVColorSoftSand()
    cmdCloseForm.ForeColor = modConstants.LVColorInk()

    cboStatusFilter.Clear
    cboStatusFilter.AddItem "ALL"
    cboStatusFilter.AddItem INQ_NEW
    cboStatusFilter.AddItem INQ_IN_REVIEW
    cboStatusFilter.AddItem INQ_NEED_INFO
    cboStatusFilter.AddItem INQ_APPROVED
    cboStatusFilter.AddItem INQ_REJECTED
    cboStatusFilter.AddItem INQ_CLOSED
    cboStatusFilter.ListIndex = 0

    cboCatFilter.Clear
    cboCatFilter.AddItem "ALL"
    cboCatFilter.AddItem INQ_CAT_GENERAL
    cboCatFilter.AddItem INQ_CAT_TOUR
    cboCatFilter.AddItem INQ_CAT_AIRLINE
    cboCatFilter.AddItem INQ_CAT_MARITIME
    cboCatFilter.AddItem INQ_CAT_HOTEL
    cboCatFilter.ListIndex = 0
    mInitializing = False
End Sub

Private Sub UserForm_Activate()
    Dim canDecide As Boolean
    modUtilities.LockAndCenterUserForm Me
    If Not modRoles.RequirePermission(PERM_VIEW_INQ_QUEUE, "Inquiry Management Console") Then
        Me.Hide
        Exit Sub
    End If

    lblRoleBanner.Caption = "Signed in as: " & modAuthentication.GetCurrentUserFullName() & _
                            "  |  Role: " & modRoles.GetRoleDisplayName(modAuthentication.GetCurrentUserRole())

    canDecide = modRoles.CurrentUserCan(PERM_DECIDE_INQ)
    cmdApprove.Enabled = canDecide
    cmdReject.Enabled = canDecide
    cmdCloseInq.Enabled = canDecide

    ReloadQueue
End Sub

Private Sub ReloadQueue()
    Dim rec As Object
    Dim rowIdx As Long
    Dim keepIdx As Long

    Set mInquiries = modInquiryManagement.ListInquiriesForStaff(cboStatusFilter.Text, cboCatFilter.Text, txtSearch.Text)
    lstInquiries.Clear
    lstInquiries.ColumnCount = 6
    lstInquiries.ColumnWidths = "88;110;95;155;75;85"

    keepIdx = -1
    For Each rec In mInquiries
        lstInquiries.AddItem modUtilities.SafeDictStr(rec, "inquiryRef")
        rowIdx = lstInquiries.ListCount - 1
        lstInquiries.List(rowIdx, 1) = modUtilities.SafeDictStr(rec, "fullName")
        lstInquiries.List(rowIdx, 2) = modUtilities.SafeDictStr(rec, "category")
        lstInquiries.List(rowIdx, 3) = modUtilities.SafeDictStr(rec, "subject")
        lstInquiries.List(rowIdx, 4) = Left$(modUtilities.SafeDictStr(rec, "submittedAt"), 10)
        lstInquiries.List(rowIdx, 5) = modUtilities.SafeDictStr(rec, "status")
        If StrComp(modUtilities.SafeDictStr(rec, "inquiryRef"), mSelectedRef, vbTextCompare) = 0 Then
            keepIdx = rowIdx
        End If
    Next rec

    lblCount.Caption = "Showing " & CStr(mInquiries.Count) & " inquiry record(s)"
    If lstInquiries.ListCount > 0 Then
        If keepIdx >= 0 Then lstInquiries.ListIndex = keepIdx Else lstInquiries.ListIndex = 0
        DisplaySelectedInquiry lstInquiries.ListIndex
    Else
        mSelectedRef = ""
        txtDetails.Text = "No customer inquiries match the current filter."
        txtNotesHistory.Text = ""
    End If
End Sub

Private Sub lstInquiries_Click()
    If lstInquiries.ListIndex >= 0 Then DisplaySelectedInquiry lstInquiries.ListIndex
End Sub

Private Sub DisplaySelectedInquiry(ByVal zeroIdx As Long)
    Dim rec As Object
    If mInquiries Is Nothing Then Exit Sub
    If zeroIdx + 1 > mInquiries.Count Then Exit Sub

    Set rec = mInquiries(zeroIdx + 1)
    mSelectedRef = modUtilities.SafeDictStr(rec, "inquiryRef")

    txtDetails.Text = "Reference : " & mSelectedRef & "   |   Status: " & modUtilities.SafeDictStr(rec, "status") & vbCrLf & _
                      "Customer  : " & modUtilities.SafeDictStr(rec, "fullName") & vbCrLf & _
                      "Email     : " & modUtilities.SafeDictStr(rec, "email") & "   |   Contact: " & modUtilities.SafeDictStr(rec, "contactNumber") & vbCrLf & _
                      "Category  : " & modUtilities.SafeDictStr(rec, "category") & "   |   Submitted: " & modUtilities.SafeDictStr(rec, "submittedAt") & vbCrLf & _
                      "Subject   : " & modUtilities.SafeDictStr(rec, "subject") & vbCrLf & _
                      "Message   : " & modUtilities.SafeDictStr(rec, "message") & vbCrLf & _
                      "Decision  : " & IIf(Len(modUtilities.SafeDictStr(rec, "decisionBy")) > 0, modUtilities.SafeDictStr(rec, "decisionBy") & " @ " & modUtilities.SafeDictStr(rec, "decisionAt"), "Pending") & _
                      IIf(Len(modUtilities.SafeDictStr(rec, "decisionReason")) > 0, vbCrLf & "Reason    : " & modUtilities.SafeDictStr(rec, "decisionReason"), "")

    txtNotesHistory.Text = modInquiryManagement.FormatInternalNotesText(rec)
End Sub

Private Sub PerformStatusUpdate(ByVal newStatus As String, ByVal requireReason As Boolean, ByVal promptLabel As String)
    Dim reason As String
    Dim errMsg As String
    Dim resp As VbMsgBoxResult

    If Len(mSelectedRef) = 0 Then
        MsgBox "Please select an inquiry from the queue first.", vbInformation, APP_NAME
        Exit Sub
    End If

    If requireReason Then
        reason = Trim$(InputBox(promptLabel, APP_NAME & " - " & newStatus))
        If Len(reason) = 0 Then
            MsgBox "Action cancelled. A reason/note is required for " & newStatus & ".", vbInformation, APP_NAME
            Exit Sub
        End If
    ElseIf Len(promptLabel) > 0 Then
        reason = Trim$(InputBox(promptLabel & " (Optional):", APP_NAME & " - " & newStatus))
    End If

    resp = MsgBox("Confirm changing inquiry " & mSelectedRef & " to status: " & newStatus & "?", _
                  vbYesNo + vbQuestion, APP_NAME & " - Confirm Action")
    If resp <> vbYes Then Exit Sub

    If modInquiryManagement.UpdateInquiryStatus(mSelectedRef, newStatus, reason, errMsg) Then
        MsgBox "Inquiry " & mSelectedRef & " updated to " & newStatus & ".", vbInformation, APP_NAME
        ReloadQueue
    Else
        MsgBox "Status update failed:" & vbCrLf & errMsg, vbExclamation, APP_NAME
    End If
End Sub

Private Sub cmdSearch_Click(): ReloadQueue: End Sub
Private Sub cboStatusFilter_Change()
    If mInitializing Then Exit Sub
    ReloadQueue
End Sub
Private Sub cboCatFilter_Change()
    If mInitializing Then Exit Sub
    ReloadQueue
End Sub

Private Sub cmdInReview_Click()
    PerformStatusUpdate INQ_IN_REVIEW, False, ""
End Sub

Private Sub cmdNeedInfo_Click()
    PerformStatusUpdate INQ_NEED_INFO, True, "Specify what additional information is needed from the customer:"
End Sub

Private Sub cmdApprove_Click()
    PerformStatusUpdate INQ_APPROVED, False, "Approval note for customer"
End Sub

Private Sub cmdReject_Click()
    PerformStatusUpdate INQ_REJECTED, True, "Enter the rejection reason (required):"
End Sub

Private Sub cmdCloseInq_Click()
    PerformStatusUpdate INQ_CLOSED, False, "Closing summary note"
End Sub

Private Sub cmdAddNote_Click()
    Dim errMsg As String
    If Len(mSelectedRef) = 0 Then
        MsgBox "Select an inquiry first.", vbInformation, APP_NAME
        Exit Sub
    End If
    If modInquiryManagement.AddInquiryInternalNote(mSelectedRef, txtNewNote.Text, errMsg) Then
        txtNewNote.Text = ""
        ReloadQueue
        MsgBox "Internal staff note saved (hidden from customers).", vbInformation, APP_NAME
    Else
        MsgBox errMsg, vbExclamation, APP_NAME
    End If
End Sub

Private Sub cmdCloseForm_Click()
    Me.Hide
End Sub


