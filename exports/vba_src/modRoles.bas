Attribute VB_Name = "modRoles"
Option Explicit

' =============================================================================
' Module: modRoles
' Purpose: Centralized role-permission matrix and code-level authorization
'          enforcement across all privileged procedures.
' =============================================================================

Public SuppressPermissionDialogs As Boolean

Public Function HasPermission(ByVal roleCode As String, ByVal permCode As String) As Boolean
    Dim r As String
    Dim p As String
    r = UCase$(Trim$(roleCode))
    p = UCase$(Trim$(permCode))

    If p = PERM_BROWSE Or p = PERM_SUBMIT_INQUIRY Then
        HasPermission = True
        Exit Function
    End If

    Select Case r
        Case ROLE_GUEST
            Select Case p
                Case PERM_OWN_RECORDS
                    HasPermission = True
            End Select

        Case ROLE_FRONT_DESK
            Select Case p
                Case PERM_OWN_RECORDS, _
                     PERM_VIEW_INQ_QUEUE, PERM_REVIEW_INQ, _
                     PERM_VIEW_RES_QUEUE, PERM_OPERATE_RES, _
                     PERM_VERIFY_PAYMENT, PERM_VIEW_REPORTS
                    HasPermission = True
            End Select

        Case ROLE_MANAGER
            Select Case p
                Case PERM_OWN_RECORDS, _
                     PERM_VIEW_INQ_QUEUE, PERM_REVIEW_INQ, PERM_DECIDE_INQ, _
                     PERM_VIEW_RES_QUEUE, PERM_OPERATE_RES, PERM_DECIDE_RES, _
                     PERM_VERIFY_PAYMENT, PERM_REFUND_PAYMENT, _
                     PERM_VIEW_REPORTS, PERM_VIEW_AUDIT
                    HasPermission = True
            End Select

        Case ROLE_ADMIN
            HasPermission = True

        Case Else
            HasPermission = False
    End Select
End Function

Public Function CurrentUserCan(ByVal permCode As String) As Boolean
    If permCode = PERM_BROWSE Or permCode = PERM_SUBMIT_INQUIRY Then
        CurrentUserCan = True
        Exit Function
    End If
    If Not modAuthentication.IsLoggedIn() Then
        CurrentUserCan = False
        Exit Function
    End If
    CurrentUserCan = HasPermission(modAuthentication.GetCurrentUserRole(), permCode)
End Function

Public Function IsStaffRole(ByVal roleCode As String) As Boolean
    Select Case UCase$(Trim$(roleCode))
        Case ROLE_FRONT_DESK, ROLE_MANAGER, ROLE_ADMIN
            IsStaffRole = True
        Case Else
            IsStaffRole = False
    End Select
End Function

Public Function IsCurrentUserStaff() As Boolean
    If Not modAuthentication.IsLoggedIn() Then Exit Function
    IsCurrentUserStaff = IsStaffRole(modAuthentication.GetCurrentUserRole())
End Function

Public Function RequireLoggedIn(ByVal contextAction As String, Optional ByVal silent As Boolean = False) As Boolean
    If modAuthentication.IsLoggedIn() Then
        RequireLoggedIn = True
        Exit Function
    End If
    modAuditLogs.WriteAuditLog "ACCESS_DENIED", "AUTH", contextAction, "", "UNAUTHENTICATED", "Login required for: " & contextAction
    If Not silent And Not SuppressPermissionDialogs Then
        MsgBox "Please log in to access " & contextAction & ".", vbInformation, APP_NAME
    End If
    RequireLoggedIn = False
End Function

Public Function RequireLoginForBooking(ByVal bookingContext As String, Optional ByVal redirectToLogin As Boolean = True) As Boolean
    Dim resp As VbMsgBoxResult
    If modAuthentication.IsLoggedIn() Then
        RequireLoginForBooking = True
        Exit Function
    End If
    modAuditLogs.WriteAuditLog "BOOKING_BLOCKED", "AUTH", bookingContext, "", "UNAUTHENTICATED", "Login required for booking: " & bookingContext
    If Not SuppressPermissionDialogs Then
        resp = MsgBox("Please log in to your account to continue with " & bookingContext & "." & vbCrLf & vbCrLf & _
                      "Go to the Login screen now?", vbYesNo + vbInformation, APP_NAME & " - Login Required")
        If resp = vbYes And redirectToLogin Then
            modNavigation.GoToPage TAG_LOGIN
        End If
    End If
    RequireLoginForBooking = False
End Function

Public Function RequirePermission(ByVal permCode As String, ByVal contextAction As String, Optional ByVal silent As Boolean = False) As Boolean
    If Not RequireLoggedIn(contextAction, silent) Then Exit Function

    If HasPermission(modAuthentication.GetCurrentUserRole(), permCode) Then
        RequirePermission = True
        Exit Function
    End If

    modAuditLogs.WriteAuditLog "ACCESS_DENIED", "PERMISSION", permCode, _
        modAuthentication.GetCurrentUserRole(), "DENIED", _
        "Unauthorized attempt: " & contextAction

    If Not silent And Not SuppressPermissionDialogs Then
        MsgBox "Access Denied." & vbCrLf & vbCrLf & _
               "Your current role (" & GetRoleDisplayName(modAuthentication.GetCurrentUserRole()) & _
               ") does not have permission to perform: " & contextAction & ".", _
               vbExclamation, APP_NAME & " - Authorization"
    End If
    RequirePermission = False
End Function

Public Function GetRoleDisplayName(ByVal roleCode As String) As String
    Select Case UCase$(Trim$(roleCode))
        Case ROLE_GUEST: GetRoleDisplayName = "Guest / Customer"
        Case ROLE_FRONT_DESK: GetRoleDisplayName = "Front Desk Staff"
        Case ROLE_MANAGER: GetRoleDisplayName = "Manager"
        Case ROLE_ADMIN: GetRoleDisplayName = "Administrator"
        Case Else: GetRoleDisplayName = "Visitor"
    End Select
End Function
