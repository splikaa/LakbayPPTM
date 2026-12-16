Attribute VB_Name = "modDashboard"
Option Explicit

' =============================================================================
' Module: modDashboard
' Purpose: Live KPI aggregation for all four role dashboards (Guest Hub,
'          Front Desk Staff, Manager, Administrator) and role-enforced UI
'          launchers for all management UserForms.
' =============================================================================

Public Sub RefreshGuestHubSlide()
    Dim sl As Slide
    Dim myInq As Collection
    Dim myRes As Collection
    Dim rec As Object
    Dim inqPending As Long, inqApproved As Long
    Dim resConfirmed As Long, resPendingPay As Long

    On Error GoTo ErrHandler
    If Not modAuthentication.IsLoggedIn() Then Exit Sub

    Set sl = modNavigation.GetSlideByTag(TAG_GUEST_HUB)
    If sl Is Nothing Then Exit Sub

    Set myInq = modGuestInquiry.GetCustomerInquiries(modAuthentication.GetCurrentUserId(), modAuthentication.GetCurrentUserEmail())
    Set myRes = modReservations.GetCustomerReservations(modAuthentication.GetCurrentUserId(), modAuthentication.GetCurrentUserEmail())

    For Each rec In myInq
        Select Case UCase$(modUtilities.SafeDictStr(rec, "status"))
            Case INQ_NEW, INQ_IN_REVIEW, INQ_NEED_INFO: inqPending = inqPending + 1
            Case INQ_APPROVED: inqApproved = inqApproved + 1
        End Select
    Next rec

    For Each rec In myRes
        If UCase$(modUtilities.SafeDictStr(rec, "bookingStatus")) = RES_CONFIRMED Then resConfirmed = resConfirmed + 1
        If UCase$(modUtilities.SafeDictStr(rec, "paymentStatus")) = PAY_UNPAID Or UCase$(modUtilities.SafeDictStr(rec, "paymentStatus")) = PAY_PENDING Then
            resPendingPay = resPendingPay + 1
        End If
    Next rec

    modUtilities.SetShapeTextSafe sl, "lblGuestWelcome", "Welcome back, " & modAuthentication.GetCurrentUserFullName()
    modUtilities.SetShapeTextSafe sl, "lblGuestMeta", "Signed in as " & modAuthentication.GetCurrentUsername() & "  |  " & modRoles.GetRoleDisplayName(modAuthentication.GetCurrentUserRole()) & "  |  " & modAuthentication.GetCurrentUserEmail()
    modUtilities.SetShapeTextSafe sl, "kpiGuestInqTotal", CStr(myInq.Count)
    modUtilities.SetShapeTextSafe sl, "kpiGuestInqSub", CStr(inqPending) & " active, " & CStr(inqApproved) & " approved"
    modUtilities.SetShapeTextSafe sl, "kpiGuestResTotal", CStr(myRes.Count)
    modUtilities.SetShapeTextSafe sl, "kpiGuestResSub", CStr(resConfirmed) & " confirmed, " & CStr(resPendingPay) & " payment pending"
    Exit Sub
ErrHandler:
    modUtilities.LogRuntimeError "modDashboard.RefreshGuestHubSlide", Err.Number, Err.Description
End Sub

Public Sub RefreshFrontDeskDashboardSlide()
    Dim sl As Slide
    Dim inqs As Collection, ress As Collection, pays As Collection
    Dim rec As Object
    Dim newInq As Long, openRes As Long, pendPay As Long, checkedIn As Long

    On Error GoTo ErrHandler
    If Not modRoles.RequirePermission(PERM_VIEW_INQ_QUEUE, "Front Desk Dashboard", True) Then Exit Sub
    Set sl = modNavigation.GetSlideByTag(TAG_DASH_FRONTDESK)
    If sl Is Nothing Then Exit Sub

    Set inqs = modDataStorage.LoadCollection(FILE_INQUIRIES)
    Set ress = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    Set pays = modDataStorage.LoadCollection(FILE_PAYMENTS)

    For Each rec In inqs
        Select Case UCase$(modUtilities.SafeDictStr(rec, "status"))
            Case INQ_NEW, INQ_IN_REVIEW, INQ_NEED_INFO: newInq = newInq + 1
        End Select
    Next rec
    For Each rec In ress
        Select Case UCase$(modUtilities.SafeDictStr(rec, "bookingStatus"))
            Case RES_SUBMITTED, RES_UNDER_REVIEW: openRes = openRes + 1
        End Select
        If UCase$(modUtilities.SafeDictStr(rec, "checkInStatus")) = "CHECKED IN" Then checkedIn = checkedIn + 1
    Next rec
    For Each rec In pays
        If UCase$(modUtilities.SafeDictStr(rec, "paymentStatus")) = PAY_PENDING Then pendPay = pendPay + 1
    Next rec

    modUtilities.SetShapeTextSafe sl, "lblFdWelcome", "Front Desk Operations  |  " & modAuthentication.GetCurrentUserFullName()
    modUtilities.SetShapeTextSafe sl, "kpiFdInq", CStr(newInq)
    modUtilities.SetShapeTextSafe sl, "kpiFdRes", CStr(openRes)
    modUtilities.SetShapeTextSafe sl, "kpiFdPay", CStr(pendPay)
    modUtilities.SetShapeTextSafe sl, "kpiFdCheckin", CStr(checkedIn)
    Exit Sub
ErrHandler:
    modUtilities.LogRuntimeError "modDashboard.RefreshFrontDeskDashboardSlide", Err.Number, Err.Description
End Sub

Public Sub RefreshManagerDashboardSlide()
    Dim sl As Slide
    Dim inqs As Collection, ress As Collection, pays As Collection
    Dim rec As Object
    Dim pendInq As Long, pendRes As Long, pendPay As Long
    Dim paidRev As Double

    On Error GoTo ErrHandler
    If Not modRoles.RequirePermission(PERM_DECIDE_INQ, "Manager Dashboard", True) Then Exit Sub
    Set sl = modNavigation.GetSlideByTag(TAG_DASH_MANAGER)
    If sl Is Nothing Then Exit Sub

    Set inqs = modDataStorage.LoadCollection(FILE_INQUIRIES)
    Set ress = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    Set pays = modDataStorage.LoadCollection(FILE_PAYMENTS)

    For Each rec In inqs
        Select Case UCase$(modUtilities.SafeDictStr(rec, "status"))
            Case INQ_NEW, INQ_IN_REVIEW, INQ_NEED_INFO: pendInq = pendInq + 1
        End Select
    Next rec
    For Each rec In ress
        Select Case UCase$(modUtilities.SafeDictStr(rec, "bookingStatus"))
            Case RES_SUBMITTED, RES_UNDER_REVIEW: pendRes = pendRes + 1
        End Select
    Next rec
    For Each rec In pays
        If UCase$(modUtilities.SafeDictStr(rec, "paymentStatus")) = PAY_PENDING Then
            pendPay = pendPay + 1
        ElseIf UCase$(modUtilities.SafeDictStr(rec, "paymentStatus")) = PAY_PAID Then
            paidRev = paidRev + modUtilities.SafeDictDbl(rec, "amountDue", 0#)
        End If
    Next rec

    modUtilities.SetShapeTextSafe sl, "lblMgrWelcome", "Management Overview  |  " & modAuthentication.GetCurrentUserFullName()
    modUtilities.SetShapeTextSafe sl, "kpiMgrInq", CStr(pendInq)
    modUtilities.SetShapeTextSafe sl, "kpiMgrRes", CStr(pendRes)
    modUtilities.SetShapeTextSafe sl, "kpiMgrPay", CStr(pendPay)
    modUtilities.SetShapeTextSafe sl, "kpiMgrRev", modUtilities.FormatPhpWhole(paidRev)
    Exit Sub
ErrHandler:
    modUtilities.LogRuntimeError "modDashboard.RefreshManagerDashboardSlide", Err.Number, Err.Description
End Sub

Public Sub RefreshAdminDashboardSlide()
    Dim sl As Slide
    Dim users As Collection, inqs As Collection, ress As Collection, audits As Collection
    Dim u As Object
    Dim activeUsers As Long

    On Error GoTo ErrHandler
    If Not modRoles.RequirePermission(PERM_MANAGE_USERS, "Administrator Dashboard", True) Then Exit Sub
    Set sl = modNavigation.GetSlideByTag(TAG_DASH_ADMIN)
    If sl Is Nothing Then Exit Sub

    Set users = modDataStorage.LoadCollection(FILE_USERS)
    Set inqs = modDataStorage.LoadCollection(FILE_INQUIRIES)
    Set ress = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    Set audits = modDataStorage.LoadCollection(FILE_AUDIT_LOGS)

    For Each u In users
        If modUtilities.SafeDictBool(u, "isActive", True) Then activeUsers = activeUsers + 1
    Next u

    modUtilities.SetShapeTextSafe sl, "lblAdmWelcome", "System Administration  |  " & modAuthentication.GetCurrentUserFullName()
    modUtilities.SetShapeTextSafe sl, "kpiAdmUsers", CStr(activeUsers) & " / " & CStr(users.Count)
    modUtilities.SetShapeTextSafe sl, "kpiAdmInq", CStr(inqs.Count)
    modUtilities.SetShapeTextSafe sl, "kpiAdmRes", CStr(ress.Count)
    modUtilities.SetShapeTextSafe sl, "kpiAdmAudit", CStr(audits.Count)
    Exit Sub
ErrHandler:
    modUtilities.LogRuntimeError "modDashboard.RefreshAdminDashboardSlide", Err.Number, Err.Description
End Sub

Public Sub RefreshActiveDashboard()
    If Not modAuthentication.IsLoggedIn() Then Exit Sub
    Select Case modAuthentication.GetCurrentUserRole()
        Case ROLE_ADMIN: RefreshAdminDashboardSlide
        Case ROLE_MANAGER: RefreshManagerDashboardSlide
        Case ROLE_FRONT_DESK: RefreshFrontDeskDashboardSlide
        Case Else: RefreshGuestHubSlide
    End Select
End Sub

' =============================================================================
' Public Macro Launchers for Dashboard & Customer Hub Buttons
' =============================================================================
Public Sub UI_OpenMyAccount()
    If Not modRoles.RequireLoggedIn("My Account") Then Exit Sub
    frmMyAccount.OpenInitialTab 0
    frmMyAccount.Show vbModal
    RefreshGuestHubSlide
End Sub

Public Sub UI_OpenMyInquiries()
    If Not modRoles.RequireLoggedIn("My Inquiries") Then Exit Sub
    frmMyAccount.OpenInitialTab 0
    frmMyAccount.Show vbModal
    RefreshGuestHubSlide
End Sub

Public Sub UI_OpenMyReservations()
    If Not modRoles.RequireLoggedIn("My Reservations") Then Exit Sub
    frmMyAccount.OpenInitialTab 1
    frmMyAccount.Show vbModal
    RefreshGuestHubSlide
End Sub

Public Sub UI_OpenMyProfile()
    If Not modRoles.RequireLoggedIn("My Profile") Then Exit Sub
    frmMyAccount.OpenInitialTab 2
    frmMyAccount.Show vbModal
    RefreshGuestHubSlide
End Sub

Public Sub UI_OpenInquiryQueue()
    If Not modRoles.RequirePermission(PERM_VIEW_INQ_QUEUE, "Inquiry Management Queue") Then Exit Sub
    frmInquiryManager.Show vbModal
    RefreshActiveDashboard
End Sub

Public Sub UI_OpenReservationQueue()
    If Not modRoles.RequirePermission(PERM_VIEW_RES_QUEUE, "Reservation Management Queue") Then Exit Sub
    frmReservationManager.SetInitialMode "RESERVATIONS"
    frmReservationManager.Show vbModal
    RefreshActiveDashboard
End Sub

Public Sub UI_OpenPaymentVerification()
    If Not modRoles.RequirePermission(PERM_VERIFY_PAYMENT, "Payment Verification") Then Exit Sub
    frmReservationManager.SetInitialMode "PAYMENTS"
    frmReservationManager.Show vbModal
    RefreshActiveDashboard
End Sub

Public Sub UI_OpenUserManagement()
    If Not modRoles.RequirePermission(PERM_MANAGE_USERS, "User and Role Management") Then Exit Sub
    frmUserManager.Show vbModal
    RefreshAdminDashboardSlide
End Sub

Public Sub UI_OpenReports()
    If Not modRoles.RequirePermission(PERM_VIEW_REPORTS, "Reports and Statistics") Then Exit Sub
    frmAdminCenter.SetInitialSection "REPORTS"
    frmAdminCenter.Show vbModal
    RefreshActiveDashboard
End Sub

Public Sub UI_OpenAuditLogs()
    If Not modRoles.RequirePermission(PERM_VIEW_AUDIT, "Audit Logs") Then Exit Sub
    frmAdminCenter.SetInitialSection "AUDIT"
    frmAdminCenter.Show vbModal
    RefreshActiveDashboard
End Sub

Public Sub UI_OpenSystemSettings()
    If Not modRoles.RequirePermission(PERM_MANAGE_SETTINGS, "System Settings") Then Exit Sub
    frmAdminCenter.SetInitialSection "SETTINGS"
    frmAdminCenter.Show vbModal
    RefreshAdminDashboardSlide
End Sub

Public Sub UI_OpenReferenceCatalog()
    If Not modRoles.RequirePermission(PERM_MANAGE_CATALOG, "Reference Data Catalog") Then Exit Sub
    frmAdminCenter.SetInitialSection "CATALOG"
    frmAdminCenter.Show vbModal
    RefreshAdminDashboardSlide
End Sub

Public Sub UI_CreateBackupNow()
    Dim bakPath As String
    If Not modRoles.RequirePermission(PERM_MANAGE_SETTINGS, "Create Data Backup") Then Exit Sub
    bakPath = modDataStorage.CreateFullBackup("manual_admin")
    If Len(bakPath) > 0 Then
        modAuditLogs.WriteAuditLog "BACKUP_CREATED", "SYSTEM", "DATA_STORE", "", bakPath, "Administrator triggered manual snapshot backup."
        MsgBox "Data backup snapshot created successfully at:" & vbCrLf & bakPath, vbInformation, APP_NAME
        RefreshAdminDashboardSlide
    Else
        MsgBox "Backup creation failed. Check error.log in lakbay_data.", vbExclamation, APP_NAME
    End If
End Sub
