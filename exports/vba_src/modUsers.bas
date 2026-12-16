Attribute VB_Name = "modUsers"
Option Explicit

' =============================================================================
' Module: modUsers
' Purpose: User account administration (Administrator-only CRUD, role
'          assignment, activation/deactivation) and self-profile updates.
' =============================================================================

Public Function FindUserByIdInternal(ByVal userId As String) As Object
    Dim users As Collection
    Dim u As Object
    Set users = modDataStorage.LoadCollection(FILE_USERS)
    For Each u In users
        If StrComp(modUtilities.SafeDictStr(u, "userId"), userId, vbTextCompare) = 0 Then
            Set FindUserByIdInternal = u
            Exit Function
        End If
    Next u
End Function

Public Function ListUsersForAdmin(Optional ByVal roleFilter As String = "ALL", _
                                  Optional ByVal searchKeyword As String = "") As Collection
    Dim allUsers As Collection
    Dim result As New Collection
    Dim u As Object
    Dim rf As String
    Dim kw As String
    Dim hay As String

    If Not modRoles.RequirePermission(PERM_MANAGE_USERS, "View User Accounts") Then
        Set ListUsersForAdmin = result
        Exit Function
    End If

    Set allUsers = modDataStorage.LoadCollection(FILE_USERS)
    rf = UCase$(Trim$(roleFilter))
    kw = LCase$(Trim$(searchKeyword))

    For Each u In allUsers
        If rf = "" Or rf = "ALL" Or UCase$(modUtilities.SafeDictStr(u, "role")) = rf Then
            If Len(kw) = 0 Then
                result.Add u
            Else
                hay = LCase$(modUtilities.SafeDictStr(u, "userId") & " " & _
                             modUtilities.SafeDictStr(u, "fullName") & " " & _
                             modUtilities.SafeDictStr(u, "username") & " " & _
                             modUtilities.SafeDictStr(u, "email") & " " & _
                             modUtilities.SafeDictStr(u, "role"))
                If InStr(hay, kw) > 0 Then result.Add u
            End If
        End If
    Next u

    Set ListUsersForAdmin = result
End Function

Public Function CreateUserByAdmin(ByVal fullName As String, ByVal email As String, _
                                  ByVal contactNo As String, ByVal username As String, _
                                  ByVal password As String, ByVal roleCode As String, _
                                  ByVal isActive As Boolean, ByRef outUserId As String, _
                                  ByRef outError As String) As Boolean
    Dim users As Collection
    Dim u As Object
    Dim rec As Object
    Dim salt As String

    If Not modRoles.RequirePermission(PERM_MANAGE_USERS, "Create User Account") Then
        outError = "Administrator permission is required."
        Exit Function
    End If

    fullName = modUtilities.SingleLineText(fullName)
    email = Trim$(email)
    contactNo = Trim$(contactNo)
    username = Trim$(username)
    roleCode = UCase$(Trim$(roleCode))

    If Not modValidation.IsRequiredFilled(fullName) Then outError = "Full name is required.": Exit Function
    If Not modValidation.IsValidEmail(email) Then outError = "Valid email address is required.": Exit Function
    If Not modValidation.IsValidContactNumber(contactNo) Then outError = "Valid contact number is required.": Exit Function
    If Not modValidation.IsValidUsername(username) Then outError = "Username must be 3 to 32 safe characters.": Exit Function
    If Not modValidation.IsValidPassword(password) Then outError = "Password must be at least 6 characters.": Exit Function
    If Not modValidation.IsValidRole(roleCode) Then outError = "Invalid role selected.": Exit Function

    Set users = modDataStorage.LoadCollection(FILE_USERS)
    For Each u In users
        If StrComp(modUtilities.SafeDictStr(u, "username"), username, vbTextCompare) = 0 Then
            outError = "Username already exists."
            Exit Function
        End If
        If StrComp(modUtilities.SafeDictStr(u, "email"), email, vbTextCompare) = 0 Then
            outError = "Email address already exists."
            Exit Function
        End If
    Next u

    salt = modUtilities.GenerateSalt()
    Set rec = modUtilities.NewDict()
    outUserId = modReferenceNumbers.GenerateUserId()
    rec("userId") = outUserId
    rec("fullName") = fullName
    rec("email") = email
    rec("contactNumber") = contactNo
    rec("username") = username
    rec("salt") = salt
    rec("passwordHash") = modUtilities.HashPasswordDemo(password, salt)
    rec("role") = roleCode
    rec("isActive") = isActive
    rec("isDemoAccount") = False
    rec("createdAt") = modUtilities.NowIso()
    rec("updatedAt") = modUtilities.NowIso()

    users.Add rec
    If Not modDataStorage.SaveCollection(FILE_USERS, users, True) Then
        outError = "Could not persist user account."
        Exit Function
    End If

    modAuditLogs.WriteAuditLog "USER_CREATED", "USER", outUserId, "", roleCode, "Created account '" & username & "' (" & roleCode & ")"
    CreateUserByAdmin = True
End Function

Public Function UpdateUserByAdmin(ByVal userId As String, ByVal fullName As String, _
                                  ByVal email As String, ByVal contactNo As String, _
                                  ByVal newRoleCode As String, ByVal isActive As Boolean, _
                                  ByVal newPasswordOptional As String, ByRef outError As String) As Boolean
    Dim users As Collection
    Dim u As Object
    Dim target As Object
    Dim oldRole As String
    Dim oldActive As Boolean
    Dim activeAdmins As Long
    Dim salt As String

    If Not modRoles.RequirePermission(PERM_MANAGE_USERS, "Edit User Account") Then
        outError = "Administrator permission is required."
        Exit Function
    End If

    fullName = modUtilities.SingleLineText(fullName)
    email = Trim$(email)
    contactNo = Trim$(contactNo)
    newRoleCode = UCase$(Trim$(newRoleCode))

    If Not modValidation.IsRequiredFilled(fullName) Then outError = "Full name is required.": Exit Function
    If Not modValidation.IsValidEmail(email) Then outError = "Valid email address is required.": Exit Function
    If Not modValidation.IsValidContactNumber(contactNo) Then outError = "Valid contact number is required.": Exit Function
    If Not modValidation.IsValidRole(newRoleCode) Then outError = "Invalid role.": Exit Function
    If Len(newPasswordOptional) > 0 And Not modValidation.IsValidPassword(newPasswordOptional) Then
        outError = "New password must be at least 6 characters."
        Exit Function
    End If

    Set users = modDataStorage.LoadCollection(FILE_USERS)
    activeAdmins = 0
    For Each u In users
        If UCase$(modUtilities.SafeDictStr(u, "role")) = ROLE_ADMIN And modUtilities.SafeDictBool(u, "isActive", True) Then
            activeAdmins = activeAdmins + 1
        End If
        If StrComp(modUtilities.SafeDictStr(u, "userId"), userId, vbTextCompare) = 0 Then
            Set target = u
        ElseIf StrComp(modUtilities.SafeDictStr(u, "email"), email, vbTextCompare) = 0 Then
            outError = "Email address is already used by another account."
            Exit Function
        End If
    Next u

    If target Is Nothing Then
        outError = "User account not found."
        Exit Function
    End If

    oldRole = UCase$(modUtilities.SafeDictStr(target, "role"))
    oldActive = modUtilities.SafeDictBool(target, "isActive", True)

    ' Prevent removing or deactivating the last active Administrator
    If oldRole = ROLE_ADMIN And oldActive And (newRoleCode <> ROLE_ADMIN Or Not isActive) Then
        If activeAdmins <= 1 Then
            outError = "Cannot demote or deactivate the last active Administrator account."
            Exit Function
        End If
    End If

    ' Prevent self-deactivation
    If StrComp(userId, modAuthentication.GetCurrentUserId(), vbTextCompare) = 0 And Not isActive Then
        outError = "You cannot deactivate your own currently signed-in account."
        Exit Function
    End If

    target("fullName") = fullName
    target("email") = email
    target("contactNumber") = contactNo
    target("role") = newRoleCode
    target("isActive") = isActive
    If Len(newPasswordOptional) > 0 Then
        salt = modUtilities.GenerateSalt()
        target("salt") = salt
        target("passwordHash") = modUtilities.HashPasswordDemo(newPasswordOptional, salt)
    End If
    target("updatedAt") = modUtilities.NowIso()

    If Not modDataStorage.SaveCollection(FILE_USERS, users, True) Then
        outError = "Could not save user changes."
        Exit Function
    End If

    modAuditLogs.WriteAuditLog "USER_UPDATED", "USER", userId, oldRole & "/" & CStr(oldActive), newRoleCode & "/" & CStr(isActive), _
        "Updated user '" & modUtilities.SafeDictStr(target, "username") & "'"
    modAuthentication.RefreshSessionUserFromStore
    UpdateUserByAdmin = True
End Function

Public Function UpdateOwnProfile(ByVal fullName As String, ByVal email As String, _
                                 ByVal contactNo As String, ByVal newPasswordOptional As String, _
                                 ByRef outError As String) As Boolean
    Dim users As Collection
    Dim u As Object
    Dim target As Object
    Dim myId As String
    Dim salt As String

    If Not modRoles.RequireLoggedIn("Update Profile") Then
        outError = "You must be logged in."
        Exit Function
    End If

    fullName = modUtilities.SingleLineText(fullName)
    email = Trim$(email)
    contactNo = Trim$(contactNo)
    myId = modAuthentication.GetCurrentUserId()

    If Not modValidation.IsRequiredFilled(fullName) Then outError = "Full name is required.": Exit Function
    If Not modValidation.IsValidEmail(email) Then outError = "Valid email address is required.": Exit Function
    If Not modValidation.IsValidContactNumber(contactNo) Then outError = "Valid contact number is required.": Exit Function
    If Len(newPasswordOptional) > 0 And Not modValidation.IsValidPassword(newPasswordOptional) Then
        outError = "New password must be at least 6 characters."
        Exit Function
    End If

    Set users = modDataStorage.LoadCollection(FILE_USERS)
    For Each u In users
        If StrComp(modUtilities.SafeDictStr(u, "userId"), myId, vbTextCompare) = 0 Then
            Set target = u
        ElseIf StrComp(modUtilities.SafeDictStr(u, "email"), email, vbTextCompare) = 0 Then
            outError = "That email address is already registered to another account."
            Exit Function
        End If
    Next u

    If target Is Nothing Then
        outError = "Current user account could not be located."
        Exit Function
    End If

    target("fullName") = fullName
    target("email") = email
    target("contactNumber") = contactNo
    If Len(newPasswordOptional) > 0 Then
        salt = modUtilities.GenerateSalt()
        target("salt") = salt
        target("passwordHash") = modUtilities.HashPasswordDemo(newPasswordOptional, salt)
    End If
    target("updatedAt") = modUtilities.NowIso()

    If Not modDataStorage.SaveCollection(FILE_USERS, users, True) Then
        outError = "Could not save profile changes."
        Exit Function
    End If

    modAuthentication.RefreshSessionUserFromStore
    modAuditLogs.WriteAuditLog "PROFILE_UPDATED", "USER", myId, "", "UPDATED", "User updated personal profile."
    UpdateOwnProfile = True
End Function
