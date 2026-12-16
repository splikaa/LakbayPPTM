Attribute VB_Name = "modQATests"
Option Explicit

' =============================================================================
' Module: modQATests
' Purpose: Automated end-to-end acceptance test harness run inside Microsoft
'          PowerPoint Desktop covering all mandatory Customer, Front Desk,
'          Manager, Administrator, Status Privacy, Validation, Role Enforcement,
'          and Persistence workflows. Writes results to lakbay_data\reports\.
' =============================================================================

Public Function RunFullAcceptanceTestSuite() As String
    Dim report As String
    Dim passed As Long, failed As Long
    Dim testTag As String
    Dim custUser As Object
    Dim errMsg As String
    Dim inqRef As String, tourResRef As String, fltResRef As String, vslResRef As String, htlResRef As String
    Dim payRef As String, newStaffUid As String
    Dim custInqList As Collection, custResList As Collection
    Dim staffInqList As Collection, staffResList As Collection
    Dim rec As Object
    Dim found As Boolean
    Dim txtPath As String, csvPath As String

    On Error GoTo ErrHandler
    modRoles.SuppressPermissionDialogs = True
    modMain.InitializeApp
    testTag = Format$(Now, "hhnnss")
    report = "LAKBAY VOYAGE - DESKTOP POWERPOINT ACCEPTANCE TEST REPORT" & vbCrLf & _
             String$(64, "=") & vbCrLf & _
             "Executed At  : " & modUtilities.NowIso() & vbCrLf & _
             "PowerPoint   : " & Application.Version & " (" & ActivePresentation.Name & ")" & vbCrLf & _
             "Slide Count  : " & CStr(ActivePresentation.Slides.Count) & vbCrLf & vbCrLf

    ' 1. CUSTOMER TEST: Register -> Login -> Inquiry -> Tour Res -> Payment
    Dim testUname As String, testEmail As String
    testUname = "qa_guest_" & testTag
    testEmail = testUname & "@example.com"

    AssertStep report, passed, failed, "CUST-01 Register Customer Account", _
        modAuthentication.RegisterGuestAccount("QA Traveler " & testTag, testEmail, "09175551234", testUname, "Travel@123", "Travel@123", custUser, errMsg), errMsg

    AssertStep report, passed, failed, "CUST-02 Login as Guest", _
        modAuthentication.AuthenticateUser(testUname, "Travel@123", errMsg) And modAuthentication.GetCurrentUserRole() = ROLE_GUEST, errMsg

    modValidation.ClearSubmissionFingerprint
    AssertStep report, passed, failed, "CUST-03 Submit Guest Inquiry (Status=NEW)", _
        modGuestInquiry.CreateGuestInquiry("QA Traveler " & testTag, testEmail, "09175551234", INQ_CAT_TOUR, "Boracay Group Quote " & testTag, "Requesting a quote for 4 travelers.", inqRef, errMsg) And Len(inqRef) > 0, inqRef & " " & errMsg

    Set rec = modInquiryManagement.GetInquiryByRef(inqRef, False)
    AssertStep report, passed, failed, "CUST-04 Verify Inquiry Persisted on Disk", _
        (Not rec Is Nothing) And modUtilities.SafeDictStr(rec, "status") = INQ_NEW, "Ref=" & inqRef

    modValidation.ClearSubmissionFingerprint
    AssertStep report, passed, failed, "CUST-05 Submit Tour Package Reservation", _
        modReservations.CreateReservationRecord("QA Traveler " & testTag, testEmail, "09175551234", CAT_TOUR, "Boracay Sunset Escape", "4D3N Package", Format$(Date + 20, "yyyy-mm-dd"), "", 2, 37000#, 1850#, 0#, "Window seat", tourResRef, errMsg), tourResRef & " " & errMsg

    modValidation.ClearSubmissionFingerprint
    AssertStep report, passed, failed, "CUST-06 Submit Airline, Maritime & Hotel Reservations", _
        modReservations.CreateReservationRecord("QA Traveler " & testTag, testEmail, "09175551234", CAT_AIRLINE, "Sampaguita Air SA 101", "MNL -> CEB", Format$(Date + 21, "yyyy-mm-dd"), "", 1, 3450#, 350#, 0#, "", fltResRef, errMsg) And _
        modReservations.CreateReservationRecord("QA Traveler " & testTag, testEmail, "09175551234", CAT_MARITIME, "MV Sample Voyager", "Cebu -> Tagbilaran", Format$(Date + 22, "yyyy-mm-dd"), "", 1, 650#, 50#, 0#, "", vslResRef, errMsg) And _
        modReservations.CreateReservationRecord("QA Traveler " & testTag, testEmail, "09175551234", CAT_HOTEL, "Boracay Horizon Beach Resort", "Deluxe Ocean View 3N", Format$(Date + 23, "yyyy-mm-dd"), Format$(Date + 26, "yyyy-mm-dd"), 2, 14400#, 720#, 0#, "Late check-in", htlResRef, errMsg), _
        fltResRef & ", " & vslResRef & ", " & htlResRef

    modValidation.ClearSubmissionFingerprint
    AssertStep report, passed, failed, "CUST-07 Submit Demo Payment Reference (Pending Verification, Separate from Booking)", _
        modPayments.SubmitDemoPayment(tourResRef, PAY_METHOD_GCASH, "QA Traveler", "GCASH-DEMO-" & testTag, "QA demo ref", payRef, errMsg), payRef & " " & errMsg

    Set rec = modReservations.FindReservationByRef(tourResRef, False)
    AssertStep report, passed, failed, "CUST-08 Booking Status (SUBMITTED) Separate from Payment Status (PENDING VERIFICATION)", _
        modUtilities.SafeDictStr(rec, "bookingStatus") = RES_SUBMITTED And modUtilities.SafeDictStr(rec, "paymentStatus") = PAY_PENDING, _
        "Booking=" & modUtilities.SafeDictStr(rec, "bookingStatus") & ", Pay=" & modUtilities.SafeDictStr(rec, "paymentStatus")

    ' NEGATIVE ROLE CHECK: Guest must NOT access staff queues or approve
    AssertStep report, passed, failed, "SEC-01 Guest Blocked from Inquiry Approval in VBA", _
        Not modInquiryManagement.UpdateInquiryStatus(inqRef, INQ_APPROVED, "hack", errMsg), "Blocked: " & errMsg
    AssertStep report, passed, failed, "SEC-02 Guest Blocked from User Management in VBA", _
        Not modUsers.CreateUserByAdmin("Bad", "bad@x.com", "09170001111", "baduser_" & testTag, "Pass@123", ROLE_ADMIN, True, newStaffUid, errMsg), "Blocked: " & errMsg

    ' 2. FRONT DESK TEST
    modAuthentication.LogoutUser False
    errMsg = ""
    AssertStep report, passed, failed, "FD-01 Login as Front Desk Staff", _
        modAuthentication.AuthenticateUser("frontdesk", "Staff@123", errMsg) And modAuthentication.GetCurrentUserRole() = ROLE_FRONT_DESK, IIf(Len(errMsg) > 0, errMsg, "Role=FRONT_DESK")

    Set staffInqList = modInquiryManagement.ListInquiriesForStaff("ALL", "ALL", inqRef)
    AssertStep report, passed, failed, "FD-02 Customer Inquiry Appears in Front Desk Queue", _
        staffInqList.Count >= 1, "Matched=" & CStr(staffInqList.Count)

    errMsg = ""
    AssertStep report, passed, failed, "FD-03 Front Desk Adds Internal Staff Note", _
        modInquiryManagement.AddInquiryInternalNote(inqRef, "INTERNAL-SECRET-NOTE-" & testTag & ": verify group rate.", errMsg), IIf(Len(errMsg) > 0, errMsg, "Saved internal note")

    errMsg = ""
    AssertStep report, passed, failed, "FD-04 Front Desk Updates Inquiry Status to IN REVIEW", _
        modInquiryManagement.UpdateInquiryStatus(inqRef, INQ_IN_REVIEW, "Reviewing tour slots", errMsg), IIf(Len(errMsg) > 0, errMsg, "Status=IN REVIEW")

    errMsg = ""
    AssertStep report, passed, failed, "FD-05 Front Desk Blocked from Final Inquiry Approval & User Mgmt", _
        (Not modInquiryManagement.UpdateInquiryStatus(inqRef, INQ_APPROVED, "try", errMsg)) And _
        (Not modRoles.HasPermission(ROLE_FRONT_DESK, PERM_MANAGE_USERS)), "Blocked in modRoles"

    errMsg = ""
    Set staffResList = modReservationManagement.ListReservationsForStaff("ALL", "ALL", "ALL", tourResRef)
    AssertStep report, passed, failed, "FD-06 Front Desk Sees Booking, Marks UNDER REVIEW & Records Check-In", _
        staffResList.Count >= 1 And _
        modReservationManagement.UpdateReservationStatus(tourResRef, RES_UNDER_REVIEW, "Details verified", errMsg) And _
        modReservationManagement.RecordCheckInOut(tourResRef, "CHECK_IN", errMsg), IIf(Len(errMsg) > 0, errMsg, "Status=UNDER REVIEW, CHECKED IN")

    ' 3. MANAGER TEST
    modAuthentication.LogoutUser False
    errMsg = ""
    AssertStep report, passed, failed, "MGR-01 Login as Manager", _
        modAuthentication.AuthenticateUser("manager", "Manager@123", errMsg) And modAuthentication.GetCurrentUserRole() = ROLE_MANAGER, IIf(Len(errMsg) > 0, errMsg, "Role=MANAGER")

    errMsg = ""
    AssertStep report, passed, failed, "MGR-02 Manager Approves Customer Inquiry", _
        modInquiryManagement.UpdateInquiryStatus(inqRef, INQ_APPROVED, "Group quote approved for 4 guests.", errMsg), IIf(Len(errMsg) > 0, errMsg, "Status=APPROVED")

    errMsg = ""
    AssertStep report, passed, failed, "MGR-03 Manager Confirms Reservation (Separate from Payment)", _
        modReservationManagement.UpdateReservationStatus(tourResRef, RES_CONFIRMED, "Slots confirmed.", errMsg), IIf(Len(errMsg) > 0, errMsg, "Status=CONFIRMED")

    errMsg = ""
    AssertStep report, passed, failed, "MGR-04 Manager Verifies Payment as PAID", _
        modPayments.VerifyPaymentRecord(payRef, PAY_PAID, "Verified demo GCash ref.", errMsg), IIf(Len(errMsg) > 0, errMsg, "PaymentStatus=PAID")

    AssertStep report, passed, failed, "MGR-05 Manager Generates & Exports Operational Report", _
        modReports.ExportOperationalReportFiles(txtPath, csvPath), txtPath

    errMsg = ""
    AssertStep report, passed, failed, "MGR-06 Manager Blocked from User Administration", _
        Not modUsers.CreateUserByAdmin("Blocked", "blk@x.com", "09170002222", "blk_" & testTag, "Pass@123", ROLE_FRONT_DESK, True, newStaffUid, errMsg), errMsg

    ' 4. ADMINISTRATOR TEST
    modAuthentication.LogoutUser False
    errMsg = ""
    AssertStep report, passed, failed, "ADM-01 Login as Administrator", _
        modAuthentication.AuthenticateUser("admin", "Admin@123", errMsg) And modAuthentication.GetCurrentUserRole() = ROLE_ADMIN, IIf(Len(errMsg) > 0, errMsg, "Role=ADMIN")

    errMsg = ""
    AssertStep report, passed, failed, "ADM-02 Admin Creates New Front Desk Staff Account", _
        modUsers.CreateUserByAdmin("QA Desk Agent " & testTag, "qastaff_" & testTag & "@lakbay.example", "09179998888", "qastaff_" & testTag, "Desk@123", ROLE_FRONT_DESK, True, newStaffUid, errMsg), newStaffUid

    errMsg = ""
    AssertStep report, passed, failed, "ADM-03 Admin Assigns Role Change (FRONT_DESK -> MANAGER)", _
        modUsers.UpdateUserByAdmin(newStaffUid, "QA Desk Agent " & testTag, "qastaff_" & testTag & "@lakbay.example", "09179998888", ROLE_MANAGER, True, "", errMsg), "Assigned MANAGER to " & newStaffUid

    Dim audits As Collection
    Set audits = modAuditLogs.GetAuditLogsForStaff("ALL", "")
    AssertStep report, passed, failed, "ADM-04 Admin Views Audit Logs & All System Records", _
        audits.Count >= 5 And modInquiryManagement.ListInquiriesForStaff().Count >= 1 And modReservationManagement.ListReservationsForStaff().Count >= 4, _
        "AuditEvents=" & CStr(audits.Count)

    ' 5. CUSTOMER STATUS & PRIVACY TEST
    modAuthentication.LogoutUser False
    errMsg = ""
    AssertStep report, passed, failed, "STAT-01 Customer Logs Back In", _
        modAuthentication.AuthenticateUser(testUname, "Travel@123", errMsg), "User=" & testUname

    Set custInqList = modGuestInquiry.GetCustomerInquiries(modAuthentication.GetCurrentUserId(), testEmail)
    found = False
    Dim notesHidden As Boolean
    notesHidden = True
    For Each rec In custInqList
        If StrComp(modUtilities.SafeDictStr(rec, "inquiryRef"), inqRef, vbTextCompare) = 0 Then
            found = (modUtilities.SafeDictStr(rec, "status") = INQ_APPROVED)
            If rec.Exists("internalNotes") Then notesHidden = False
        End If
    Next rec
    AssertStep report, passed, failed, "STAT-02 Customer Sees Updated APPROVED Inquiry Status & Internal Notes Hidden", _
        found And notesHidden, "ApprovedFound=" & CStr(found) & ", InternalNotesStripped=" & CStr(notesHidden)

    Set custResList = modReservations.GetCustomerReservations(modAuthentication.GetCurrentUserId(), testEmail)
    found = False
    For Each rec In custResList
        If StrComp(modUtilities.SafeDictStr(rec, "reservationRef"), tourResRef, vbTextCompare) = 0 Then
            found = (modUtilities.SafeDictStr(rec, "bookingStatus") = RES_CONFIRMED And modUtilities.SafeDictStr(rec, "paymentStatus") = PAY_PAID)
        End If
    Next rec
    AssertStep report, passed, failed, "STAT-03 Customer Sees CONFIRMED Booking Status & PAID Payment Status", _
        found, "Ref=" & tourResRef

    ' 6. VALIDATION NEGATIVE TESTS
    Dim dummyRef As String
    AssertStep report, passed, failed, "VAL-01 Reject Invalid Email & Missing Required Fields", _
        Not modGuestInquiry.CreateGuestInquiry("", "not-an-email", "abc", "", "", "", dummyRef, errMsg), "Rejected cleanly"

    Dim refErr As String
    AssertStep report, passed, failed, "VAL-02 Payment Guard Blocks Raw 16-Digit Card Number", _
        Not modValidation.IsValidPaymentReference("4111222233334444", refErr), refErr

    AssertStep report, passed, failed, "VAL-03 Reject Past Travel Date & Zero Guests", _
        Not modReservations.CreateReservationRecord("Test", "t@e.com", "09171234567", CAT_TOUR, "Boracay", "", "2020-01-01", "", 0, 1000#, 50#, 0#, "", dummyRef, errMsg), "Rejected cleanly"

    ' 7. UI & USERFORM LOAD + DASHBOARD KPI REFRESH + ACTIVEX INTEGRITY TESTS
    AssertStep report, passed, failed, "UI-01 All 6 Lakbay-Styled UserForms Load & Unload Cleanly", _
        TestAllUserFormsLoad(), "frmTravelInput, frmMyAccount, frmInquiryManager, frmReservationManager, frmUserManager, frmAdminCenter"

    modAuthentication.AuthenticateUser "admin", "Admin@123", errMsg
    modDashboard.RefreshAdminDashboardSlide
    modDashboard.RefreshManagerDashboardSlide
    modDashboard.RefreshFrontDeskDashboardSlide
    modDashboard.RefreshGuestHubSlide
    Dim slAdm As Slide
    Set slAdm = modNavigation.GetSlideByTag(TAG_DASH_ADMIN)
    AssertStep report, passed, failed, "UI-02 Live Dashboard KPI Refresh Populates Admin Slide", _
        (Not slAdm Is Nothing) And InStr(modUtilities.FindShapeByName(slAdm, "kpiAdmUsers").TextFrame.TextRange.Text, "/") > 0, _
        "UsersKPI=" & modUtilities.FindShapeByName(slAdm, "kpiAdmUsers").TextFrame.TextRange.Text

    ' Verify all 28 original ActiveX OLE control shapes remain intact across S27, S28, S31, S34, S35, S38
    Dim axCount As Long
    Dim sIdx As Variant, sh As Shape
    For Each sIdx In Array(27, 28, 31, 34, 35, 38)
        For Each sh In ActivePresentation.Slides(CLng(sIdx)).Shapes
            If sh.Type = msoOLEControlObject Then axCount = axCount + 1
        Next sh
    Next sIdx
    Dim axLive As Boolean
    axLive = Not (modUtilities.GetActiveXControl(ActivePresentation.Slides(31), "login") Is Nothing)
    AssertStep report, passed, failed, "UI-03 All 28 Original ActiveX Shapes Preserved (Dual-Mode Fallback Active)", _
        (axCount = 28), "ActiveXShapes=" & CStr(axCount) & ", HostActiveXEnabled=" & CStr(axLive)

    ' UI-04 Verify dynamic session-aware navbar sync across Home (S5) and Destinations (S9)
    Dim slHome As Slide, slDest As Slide
    Dim navAdminOk As Boolean, navGuestOk As Boolean, navOutOk As Boolean
    Set slHome = modNavigation.GetSlideByTag(TAG_HOME)
    Set slDest = modNavigation.GetSlideByTag(TAG_DEST_DOM)

    ' Currently signed in as admin from UI-02 above
    navAdminOk = (modUtilities.FindShapeByName(slDest, "navBtnLogin").Visible = msoFalse) And _
                 (modUtilities.FindShapeByName(slDest, "navBtnPortal").Visible = msoTrue) And _
                 (modUtilities.FindShapeByName(slDest, "navBtnLogout").Visible = msoTrue) And _
                 (modUtilities.FindShapeByName(slDest, "navBtnPortal").TextFrame.TextRange.Text = "Admin")

    ' Switch to Guest and verify My Account + Log Out across both Home and Destinations
    modAuthentication.AuthenticateUser "juan.dela", "Guest@123", errMsg
    navGuestOk = (modUtilities.FindShapeByName(slHome, "navBtnLogin").Visible = msoFalse) And _
                 (modUtilities.FindShapeByName(slHome, "navBtnPortal").Visible = msoTrue) And _
                 (modUtilities.FindShapeByName(slHome, "navBtnPortal").TextFrame.TextRange.Text = "My Account") And _
                 (modUtilities.FindShapeByName(slDest, "navBtnLogin").Visible = msoFalse) And _
                 (modUtilities.FindShapeByName(slDest, "navBtnPortal").Visible = msoTrue) And _
                 (modUtilities.FindShapeByName(slDest, "navBtnLogout").Visible = msoTrue) And _
                 (modUtilities.FindShapeByName(slDest, "navBtnPortal").TextFrame.TextRange.Text = "My Account")

    ' Logout cleanly after test run and verify Login + Sign Up restored on Home and Destinations
    modAuthentication.LogoutUser False
    navOutOk = (modUtilities.FindShapeByName(slHome, "navBtnLogin").Visible = msoTrue) And _
               (modUtilities.FindShapeByName(slHome, "navBtnSignUp").Visible = msoTrue) And _
               (modUtilities.FindShapeByName(slHome, "navBtnPortal").Visible = msoFalse) And _
               (modUtilities.FindShapeByName(slDest, "navBtnLogin").Visible = msoTrue) And _
               (modUtilities.FindShapeByName(slDest, "navBtnSignUp").Visible = msoTrue) And _
               (modUtilities.FindShapeByName(slDest, "navBtnPortal").Visible = msoFalse) And _
               (modUtilities.FindShapeByName(slDest, "navBtnLogout").Visible = msoFalse)

    AssertStep report, passed, failed, "UI-04 Dynamic Session-Aware Navbar Sync (Admin, Guest, Logged-Out)", _
        (navAdminOk And navGuestOk And navOutOk), _
        "Admin=" & CStr(navAdminOk) & ", Guest=" & CStr(navGuestOk) & ", LoggedOut=" & CStr(navOutOk)

    ' UI-05 Verify non-movable and non-resizable window lock on live UserForm
    Dim lockOk As Boolean
    frmTravelInput.ConfigureTravelerInfoMode "Tour Package Traveler Info", "Juan Dela Cruz", "09171234567", "juan@example.com", "2", "Window seat preferred"
    frmTravelInput.Show vbModeless
    DoEvents
    lockOk = modUtilities.IsUserFormMoveAndResizeLocked(frmTravelInput)
    Unload frmTravelInput
    AssertStep report, passed, failed, "UI-05 UserForm Move & Resize Lock Active on Live HWND", _
        lockOk, "SC_MOVE & SC_SIZE stripped=" & CStr(lockOk)

    modRoles.SuppressPermissionDialogs = False

    report = report & vbCrLf & String$(64, "=") & vbCrLf & _
             "SUMMARY: PASSED = " & CStr(passed) & " | FAILED = " & CStr(failed) & vbCrLf

    modDataStorage.ExportTextFileUtf8 modUtilities.GetReportsFolderPath() & "\qa_acceptance_results.txt", report
    RunFullAcceptanceTestSuite = report
    Exit Function

ErrHandler:
    modRoles.SuppressPermissionDialogs = False
    report = report & vbCrLf & "[FATAL ERROR] " & Err.Number & ": " & Err.Description
    modDataStorage.ExportTextFileUtf8 modUtilities.GetReportsFolderPath() & "\qa_acceptance_results.txt", report
    RunFullAcceptanceTestSuite = report
End Function

Private Function TestAllUserFormsLoad() As Boolean
    On Error GoTo ErrF
    Load frmTravelInput: Unload frmTravelInput
    Load frmMyAccount: Unload frmMyAccount
    Load frmInquiryManager: Unload frmInquiryManager
    Load frmReservationManager: Unload frmReservationManager
    Load frmUserManager: Unload frmUserManager
    Load frmAdminCenter: Unload frmAdminCenter
    TestAllUserFormsLoad = True
    Exit Function
ErrF:
    modUtilities.LogRuntimeError "modQATests.TestAllUserFormsLoad", Err.Number, Err.Description
    TestAllUserFormsLoad = False
End Function

Public Sub RunFullAcceptanceTestSuiteSub()
    Call RunFullAcceptanceTestSuite
End Sub

Public Sub VerifyPersistenceAfterReopenSub()
    Dim txt As String
    txt = VerifyPersistenceAfterReopen()
    modDataStorage.ExportTextFileUtf8 modUtilities.GetReportsFolderPath() & "\qa_reopen_results.txt", txt
End Sub

Public Function VerifyPersistenceAfterReopen() As String
    Dim inqs As Collection, ress As Collection, pays As Collection, users As Collection, audits As Collection
    modMain.InitializeApp
    Set users = modDataStorage.LoadCollection(FILE_USERS)
    Set inqs = modDataStorage.LoadCollection(FILE_INQUIRIES)
    Set ress = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    Set pays = modDataStorage.LoadCollection(FILE_PAYMENTS)
    Set audits = modDataStorage.LoadCollection(FILE_AUDIT_LOGS)
    VerifyPersistenceAfterReopen = "REOPEN_PERSISTENCE|Users=" & CStr(users.Count) & _
        "|Inquiries=" & CStr(inqs.Count) & "|Reservations=" & CStr(ress.Count) & _
        "|Payments=" & CStr(pays.Count) & "|AuditLogs=" & CStr(audits.Count)
End Function

Private Sub AssertStep(ByRef report As String, ByRef passed As Long, ByRef failed As Long, _
                       ByVal testName As String, ByVal condition As Boolean, Optional ByVal detail As String = "")
    If condition Then
        passed = passed + 1
        report = report & "[PASS] " & testName & IIf(Len(detail) > 0, " (" & modUtilities.SingleLineText(detail) & ")", "") & vbCrLf
    Else
        failed = failed + 1
        report = report & "[FAIL] " & testName & IIf(Len(detail) > 0, " (" & modUtilities.SingleLineText(detail) & ")", "") & vbCrLf
    End If
End Sub
