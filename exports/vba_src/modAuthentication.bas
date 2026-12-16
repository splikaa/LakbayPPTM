Attribute VB_Name = "modAuthentication"
Option Explicit

' =============================================================================
' Module: modAuthentication
' Purpose: Session state management, credential authentication, guest
'          registration, logout, password reset simulation, and role routing.
' =============================================================================

Private mCurrentUser As Object
Private mIsLoggedIn As Boolean

Public Function IsLoggedIn() As Boolean
    IsLoggedIn = (mIsLoggedIn And Not (mCurrentUser Is Nothing))
End Function

Public Function GetCurrentUser() As Object
    If IsLoggedIn() Then Set GetCurrentUser = mCurrentUser
End Function

Public Function GetCurrentUserId() As String
    If IsLoggedIn() Then GetCurrentUserId = modUtilities.SafeDictStr(mCurrentUser, "userId")
End Function

Public Function GetCurrentUsername() As String
    If IsLoggedIn() Then GetCurrentUsername = modUtilities.SafeDictStr(mCurrentUser, "username")
End Function

Public Function GetCurrentUserFullName() As String
    If IsLoggedIn() Then GetCurrentUserFullName = modUtilities.SafeDictStr(mCurrentUser, "fullName")
End Function

Public Function GetCurrentUserEmail() As String
    If IsLoggedIn() Then GetCurrentUserEmail = modUtilities.SafeDictStr(mCurrentUser, "email")
End Function

Public Function GetCurrentUserContact() As String
    If IsLoggedIn() Then GetCurrentUserContact = modUtilities.SafeDictStr(mCurrentUser, "contactNumber")
End Function

Public Function GetCurrentUserRole() As String
    If IsLoggedIn() Then
        GetCurrentUserRole = UCase$(modUtilities.SafeDictStr(mCurrentUser, "role", ROLE_GUEST))
    Else
        GetCurrentUserRole = ""
    End If
End Function

Public Sub RefreshSessionUserFromStore()
    Dim uid As String
    Dim u As Object
    If Not IsLoggedIn() Then Exit Sub
    uid = GetCurrentUserId()
    Set u = modUsers.FindUserByIdInternal(uid)
    If Not u Is Nothing Then
        Set mCurrentUser = u
    End If
End Sub

Public Function AuthenticateUser(ByVal loginIdentifier As String, ByVal plainPassword As String, _
                                 ByRef outError As String) As Boolean
    Dim idClean As String
    Dim users As Collection
    Dim u As Object
    Dim matched As Object

    On Error GoTo ErrHandler
    modDataStorage.EnsureDataStoreInitialized

    idClean = Trim$(loginIdentifier)
    If Not modValidation.IsRequiredFilled(idClean) Then
        outError = "Username or email address is required."
        Exit Function
    End If
    If Not modValidation.IsRequiredFilled(plainPassword) Then
        outError = "Password is required."
        Exit Function
    End If

    Set users = modDataStorage.LoadCollection(FILE_USERS)
    For Each u In users
        If StrComp(modUtilities.SafeDictStr(u, "username"), idClean, vbTextCompare) = 0 Or _
           StrComp(modUtilities.SafeDictStr(u, "email"), idClean, vbTextCompare) = 0 Then
            Set matched = u
            Exit For
        End If
    Next u

    If matched Is Nothing Then
        outError = "Invalid username/email or password."
        modAuditLogs.WriteAuditLog "LOGIN_FAILED", "USER", idClean, "", "NOT_FOUND", "Unknown account login attempt."
        Exit Function
    End If

    If Not modUtilities.SafeDictBool(matched, "isActive", True) Then
        outError = "This account is deactivated. Please contact an Administrator."
        modAuditLogs.WriteAuditLog "LOGIN_BLOCKED", "USER", modUtilities.SafeDictStr(matched, "userId"), "", "INACTIVE", "Deactivated account login blocked."
        Exit Function
    End If

    If Not modUtilities.VerifyPasswordDemo(plainPassword, modUtilities.SafeDictStr(matched, "salt"), modUtilities.SafeDictStr(matched, "passwordHash")) Then
        outError = "Invalid username/email or password."
        modAuditLogs.WriteAuditLog "LOGIN_FAILED", "USER", modUtilities.SafeDictStr(matched, "userId"), "", "BAD_PASSWORD", "Incorrect password entered."
        Exit Function
    End If

    Set mCurrentUser = matched
    mIsLoggedIn = True
    modNavigation.SyncAuthNavbarAllSlides
    modAuditLogs.WriteAuditLog "LOGIN_SUCCESS", "USER", GetCurrentUserId(), "", GetCurrentUserRole(), "User signed in: " & GetCurrentUsername()
    AuthenticateUser = True
    Exit Function

ErrHandler:
    outError = "Login error: " & Err.Description
    modUtilities.LogRuntimeError "modAuthentication.AuthenticateUser", Err.Number, Err.Description
    AuthenticateUser = False
End Function

Public Function RegisterGuestAccount(ByVal fullName As String, ByVal email As String, _
                                     ByVal contactNo As String, ByVal username As String, _
                                     ByVal password As String, ByVal confirmPassword As String, _
                                     ByRef outUser As Object, ByRef outError As String) As Boolean
    Dim users As Collection
    Dim u As Object
    Dim errs As String
    Dim newUser As Object
    Dim salt As String

    On Error GoTo ErrHandler
    modDataStorage.EnsureDataStoreInitialized

    fullName = modUtilities.SingleLineText(fullName)
    email = Trim$(email)
    contactNo = Trim$(contactNo)
    username = Trim$(username)

    If Not modValidation.IsRequiredFilled(fullName) Then errs = errs & "- Full name is required." & vbCrLf
    If Not modValidation.IsValidEmail(email) Then errs = errs & "- Valid email address is required." & vbCrLf
    If Not modValidation.IsValidContactNumber(contactNo) Then errs = errs & "- Valid contact number (7 to 15 digits) is required." & vbCrLf
    If Not modValidation.IsValidUsername(username) Then errs = errs & "- Username must be 3 to 32 characters (letters, numbers, ., _, -)." & vbCrLf
    If Not modValidation.IsValidPassword(password) Then errs = errs & "- Password must be at least 6 characters." & vbCrLf
    If password <> confirmPassword Then errs = errs & "- Password and Confirm password do not match." & vbCrLf

    If Len(errs) > 0 Then
        outError = errs
        Exit Function
    End If

    Set users = modDataStorage.LoadCollection(FILE_USERS)
    For Each u In users
        If StrComp(modUtilities.SafeDictStr(u, "username"), username, vbTextCompare) = 0 Then
            outError = "- Username '" & username & "' is already registered."
            Exit Function
        End If
        If StrComp(modUtilities.SafeDictStr(u, "email"), email, vbTextCompare) = 0 Then
            outError = "- Email address '" & email & "' is already registered."
            Exit Function
        End If
    Next u

    salt = modUtilities.GenerateSalt()
    Set newUser = modUtilities.NewDict()
    newUser("userId") = modReferenceNumbers.GenerateUserId()
    newUser("fullName") = fullName
    newUser("email") = email
    newUser("contactNumber") = contactNo
    newUser("username") = username
    newUser("salt") = salt
    newUser("passwordHash") = modUtilities.HashPasswordDemo(password, salt)
    newUser("role") = ROLE_GUEST ' Self-registration always receives Guest role
    newUser("isActive") = True
    newUser("isDemoAccount") = False
    newUser("createdAt") = modUtilities.NowIso()
    newUser("updatedAt") = modUtilities.NowIso()

    users.Add newUser
    If Not modDataStorage.SaveCollection(FILE_USERS, users, True) Then
        outError = "Failed to save new user record."
        Exit Function
    End If

    Set outUser = newUser
    modAuditLogs.WriteAuditLog "USER_REGISTERED", "USER", newUser("userId"), "", ROLE_GUEST, "Guest registered: " & username
    RegisterGuestAccount = True
    Exit Function

ErrHandler:
    outError = "Registration error: " & Err.Description
    modUtilities.LogRuntimeError "modAuthentication.RegisterGuestAccount", Err.Number, Err.Description
    RegisterGuestAccount = False
End Function

Public Sub LogoutUser(Optional ByVal navigateHome As Boolean = True)
    If IsLoggedIn() Then
        modAuditLogs.WriteAuditLog "LOGOUT", "USER", GetCurrentUserId(), GetCurrentUserRole(), "LOGGED_OUT", "User signed out: " & GetCurrentUsername()
    End If
    Set mCurrentUser = Nothing
    mIsLoggedIn = False
    modNavigation.SyncAuthNavbarAllSlides
    If navigateHome Then
        modNavigation.GoToPage TAG_HOME
    End If
End Sub

Public Sub RouteCurrentUserToDashboard()
    If Not IsLoggedIn() Then
        modNavigation.GoToPage TAG_LOGIN
        Exit Sub
    End If
    Select Case GetCurrentUserRole()
        Case ROLE_ADMIN
            modNavigation.GoToPage TAG_DASH_ADMIN
        Case ROLE_MANAGER
            modNavigation.GoToPage TAG_DASH_MANAGER
        Case ROLE_FRONT_DESK
            modNavigation.GoToPage TAG_DASH_FRONTDESK
        Case Else
            modNavigation.GoToPage TAG_GUEST_HUB
    End Select
End Sub

' =============================================================================
' Slide UI Handlers (Slide 28 Sign Up, Slide 31 Login, Slide 34 Reset Password)
' =============================================================================
Public Sub Auth_OpenSignUpModal()
    Dim newUser As Object
    Dim errMsg As String
    Dim slOk As Slide, slErr As Slide

    frmTravelInput.ConfigureRegistrationMode
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    If RegisterGuestAccount(frmTravelInput.OutField1, frmTravelInput.OutField2, frmTravelInput.OutField3, _
                            frmTravelInput.OutField4, frmTravelInput.OutField5, frmTravelInput.OutField6, _
                            newUser, errMsg) Then
        Set slOk = modNavigation.GetSlideByTag(TAG_SIGNUP_OK)
        If Not slOk Is Nothing Then
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2528;p68", modUtilities.SafeDictStr(newUser, "fullName")
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2530;p68", modUtilities.SafeDictStr(newUser, "email")
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2532;p68", modUtilities.SafeDictStr(newUser, "username")
        End If
        modNavigation.GoToPage TAG_SIGNUP_OK
    Else
        Set slErr = modNavigation.GetSlideByTag(TAG_SIGNUP_ERR)
        If Not slErr Is Nothing Then modUtilities.SetShapeTextSafe slErr, "Google Shape;2568;p69", errMsg
        modNavigation.GoToPage TAG_SIGNUP_ERR
    End If
End Sub

Public Sub Auth_OpenLoginModal()
    Dim errMsg As String
    Dim slOk As Slide, slErr As Slide

    frmTravelInput.ConfigureLoginMode
    frmTravelInput.Show vbModal
    If Not frmTravelInput.WasSubmitted Then Exit Sub

    If AuthenticateUser(frmTravelInput.OutField1, frmTravelInput.OutField2, errMsg) Then
        Set slOk = modNavigation.GetSlideByTag(TAG_LOGIN_OK)
        If Not slOk Is Nothing Then
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2651;p71", GetCurrentUsername() & " (" & GetCurrentUserFullName() & ")"
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2653;p71", modRoles.GetRoleDisplayName(GetCurrentUserRole())
        End If
        RouteCurrentUserToDashboard
    Else
        Set slErr = modNavigation.GetSlideByTag(TAG_LOGIN_ERR)
        If Not slErr Is Nothing Then modUtilities.SetShapeTextSafe slErr, "Google Shape;2688;p72", errMsg
        modNavigation.GoToPage TAG_LOGIN_ERR
    End If
End Sub

Public Sub HandleSlide28Registration()
    Dim sl As Slide, slOk As Slide, slErr As Slide
    Dim ctrlFull As Object
    Dim fName As String, eMail As String, cNo As String
    Dim uName As String, pwd As String, cPwd As String
    Dim newUser As Object
    Dim errMsg As String

    On Error GoTo ErrHandler
    Set sl = modNavigation.GetSlideByTag(TAG_SIGNUP)
    If Not sl Is Nothing Then Set ctrlFull = modUtilities.GetActiveXControl(sl, "fullname")
    If ctrlFull Is Nothing Then
        Auth_OpenSignUpModal
        Exit Sub
    End If

    fName = ctrlFull.Text
    eMail = modUtilities.GetActiveXControl(sl, "emailadd").Text
    cNo = modUtilities.GetActiveXControl(sl, "contactno").Text
    uName = modUtilities.GetActiveXControl(sl, "username").Text
    pwd = modUtilities.GetActiveXControl(sl, "password").Text
    cPwd = modUtilities.GetActiveXControl(sl, "confirmpass").Text

    If RegisterGuestAccount(fName, eMail, cNo, uName, pwd, cPwd, newUser, errMsg) Then
        ctrlFull.Text = ""
        modUtilities.GetActiveXControl(sl, "emailadd").Text = ""
        modUtilities.GetActiveXControl(sl, "contactno").Text = ""
        modUtilities.GetActiveXControl(sl, "username").Text = ""
        modUtilities.GetActiveXControl(sl, "password").Text = ""
        modUtilities.GetActiveXControl(sl, "confirmpass").Text = ""

        Set slOk = modNavigation.GetSlideByTag(TAG_SIGNUP_OK)
        If Not slOk Is Nothing Then
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2528;p68", modUtilities.SafeDictStr(newUser, "fullName")
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2530;p68", modUtilities.SafeDictStr(newUser, "email")
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2532;p68", modUtilities.SafeDictStr(newUser, "username")
        End If
        modNavigation.GoToPage TAG_SIGNUP_OK
    Else
        Set slErr = modNavigation.GetSlideByTag(TAG_SIGNUP_ERR)
        If Not slErr Is Nothing Then
            modUtilities.SetShapeTextSafe slErr, "Google Shape;2568;p69", errMsg
        End If
        modNavigation.GoToPage TAG_SIGNUP_ERR
    End If
    Exit Sub
ErrHandler:
    modUtilities.ShowErrorAlert "modAuthentication.HandleSlide28Registration", Err.Number, Err.Description
End Sub

Public Sub HandleSlide31Login()
    Dim sl As Slide, slOk As Slide, slErr As Slide
    Dim ctrlLogin As Object, ctrlPwd As Object
    Dim loginId As String, pwd As String
    Dim errMsg As String

    On Error GoTo ErrHandler
    Set sl = modNavigation.GetSlideByTag(TAG_LOGIN)
    If Not sl Is Nothing Then
        Set ctrlLogin = modUtilities.GetActiveXControl(sl, "login")
        Set ctrlPwd = modUtilities.GetActiveXControl(sl, "password")
    End If
    If ctrlLogin Is Nothing Or ctrlPwd Is Nothing Then
        Auth_OpenLoginModal
        Exit Sub
    End If

    loginId = ctrlLogin.Text
    pwd = ctrlPwd.Text

    If AuthenticateUser(loginId, pwd, errMsg) Then
        ctrlPwd.Text = ""
        Set slOk = modNavigation.GetSlideByTag(TAG_LOGIN_OK)
        If Not slOk Is Nothing Then
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2651;p71", GetCurrentUsername() & " (" & GetCurrentUserFullName() & ")"
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2653;p71", modRoles.GetRoleDisplayName(GetCurrentUserRole())
        End If
        RouteCurrentUserToDashboard
    Else
        Set slErr = modNavigation.GetSlideByTag(TAG_LOGIN_ERR)
        If Not slErr Is Nothing Then
            modUtilities.SetShapeTextSafe slErr, "Google Shape;2688;p72", errMsg
        End If
        modNavigation.GoToPage TAG_LOGIN_ERR
    End If
    Exit Sub
ErrHandler:
    modUtilities.ShowErrorAlert "modAuthentication.HandleSlide31Login", Err.Number, Err.Description
End Sub

Public Sub HandleSlide31TogglePassword()
    Dim sl As Slide, ctrlPwd As Object, ctrlTgl As Object
    On Error Resume Next
    Set sl = modNavigation.GetSlideByTag(TAG_LOGIN)
    If sl Is Nothing Then Exit Sub
    Set ctrlPwd = modUtilities.GetActiveXControl(sl, "password")
    Set ctrlTgl = modUtilities.GetActiveXControl(sl, "ToggleButton1")
    If ctrlPwd Is Nothing Or ctrlTgl Is Nothing Then Exit Sub
    If CBool(ctrlTgl.Value) Then
        ctrlPwd.PasswordChar = ""
        ctrlTgl.Caption = "Hide Password"
    Else
        ctrlPwd.PasswordChar = "*"
        ctrlTgl.Caption = "Show Password"
    End If
    On Error GoTo 0
End Sub

Public Sub HandleSlide34ResetPassword()
    Dim sl As Slide, ctrlEmail As Object
    Dim emailVal As String
    Dim users As Collection
    Dim u As Object
    Dim found As Boolean

    On Error GoTo ErrHandler
    Set sl = modNavigation.GetSlideByTag(TAG_RESET_PWD)
    If Not sl Is Nothing Then Set ctrlEmail = modUtilities.GetActiveXControl(sl, "TextBox1")
    If Not ctrlEmail Is Nothing Then
        emailVal = Trim$(ctrlEmail.Text)
    End If
    If Len(emailVal) = 0 Then
        frmTravelInput.ConfigureSingleInputMode "Reset Password", _
            "Enter the email address associated with your Lakbay Voyage account.", _
            "Registered Email Address *", "", "Send Reset Link", _
            "Password reset instructions are logged for this demonstration."
        frmTravelInput.Show vbModal
        If Not frmTravelInput.WasSubmitted Then Exit Sub
        emailVal = Trim$(frmTravelInput.OutField1)
        If Len(emailVal) = 0 Then Exit Sub
    End If

    If Not modValidation.IsValidEmail(emailVal) Then
        MsgBox "Please enter a valid email address to request a password reset.", vbExclamation, APP_NAME
        Exit Sub
    End If

    Set users = modDataStorage.LoadCollection(FILE_USERS)
    For Each u In users
        If StrComp(modUtilities.SafeDictStr(u, "email"), emailVal, vbTextCompare) = 0 Then
            found = True
            Exit For
        End If
    Next u

    modAuditLogs.WriteAuditLog "PASSWORD_RESET_REQUEST", "USER", emailVal, "", IIf(found, "MATCHED", "NOT_FOUND"), "Demo password reset requested."
    If Not ctrlEmail Is Nothing Then ctrlEmail.Text = ""
    MsgBox "If an account matches '" & emailVal & "', password reset instructions have been logged for this demonstration." & vbCrLf & _
           "For staff or demo credential assistance, contact an Administrator.", vbInformation, APP_NAME & " - Password Reset"
    modNavigation.GoToPage TAG_LOGIN
    Exit Sub
ErrHandler:
    modUtilities.ShowErrorAlert "modAuthentication.HandleSlide34ResetPassword", Err.Number, Err.Description
End Sub
