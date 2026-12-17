VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmUserManager 
   Caption         =   "Lakbay Voyage - User & Role Management"
   ClientHeight    =   9735.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15360
   OleObjectBlob   =   "frmUserManager.frx":0000
End
Attribute VB_Name = "frmUserManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' UserForm: frmUserManager
' Purpose: Administrator-only User Account and Role Management console.
' =============================================================================

Private mUsers As Collection
Private mSelectedUserId As String
Private mIsCreateMode As Boolean
Private mInitializing As Boolean
Private mFocusProxies As Collection

Private Sub UserForm_Initialize()
    mInitializing = True
    Me.BackColor = modConstants.LVColorIvory()
    lblHeaderBg.BackColor = modConstants.LVColorDarkEspresso()
    lblTitle.ForeColor = modConstants.LVColorWhite()
    lblSubtitle.ForeColor = modConstants.LVColorSand()

    cmdSearch.BackColor = modConstants.LVColorGold(): cmdSearch.ForeColor = modConstants.LVColorWhite()
    cmdNewUser.BackColor = modConstants.LVColorSage(): cmdNewUser.ForeColor = modConstants.LVColorWhite()
    cmdSave.BackColor = modConstants.LVColorGold(): cmdSave.ForeColor = modConstants.LVColorWhite()
    cmdClose.BackColor = modConstants.LVColorSoftSand(): cmdClose.ForeColor = modConstants.LVColorInk()

    cboRoleFilter.Clear
    cboRoleFilter.AddItem "ALL"
    cboRoleFilter.AddItem ROLE_GUEST
    cboRoleFilter.AddItem ROLE_FRONT_DESK
    cboRoleFilter.AddItem ROLE_MANAGER
    cboRoleFilter.AddItem ROLE_ADMIN
    cboRoleFilter.ListIndex = 0

    cboRole.Clear
    cboRole.AddItem ROLE_GUEST
    cboRole.AddItem ROLE_FRONT_DESK
    cboRole.AddItem ROLE_MANAGER
    cboRole.AddItem ROLE_ADMIN
    cboRole.ListIndex = 0
    modUtilities.AttachInputBoxFocusHandlers Me, mFocusProxies
    mInitializing = False
End Sub

Private Sub UserForm_Activate()
    modUtilities.LockAndCenterUserForm Me
    If Not modRoles.RequirePermission(PERM_MANAGE_USERS, "User and Role Management") Then
        Me.Hide
        Exit Sub
    End If
    ReloadUsers
End Sub

Private Sub ReloadUsers()
    Dim u As Object
    Dim rowIdx As Long
    Dim keepIdx As Long

    Set mUsers = modUsers.ListUsersForAdmin(cboRoleFilter.Text, txtSearch.Text)
    lstUsers.Clear
    lstUsers.ColumnCount = 6
    lstUsers.ColumnWidths = "78;154;96;196;94;96"

    keepIdx = -1
    For Each u In mUsers
        lstUsers.AddItem modUtilities.SafeDictStr(u, "userId")
        rowIdx = lstUsers.ListCount - 1
        lstUsers.List(rowIdx, 1) = modUtilities.SafeDictStr(u, "fullName")
        lstUsers.List(rowIdx, 2) = modUtilities.SafeDictStr(u, "username")
        lstUsers.List(rowIdx, 3) = modUtilities.SafeDictStr(u, "email")
        lstUsers.List(rowIdx, 4) = modUtilities.SafeDictStr(u, "role")
        lstUsers.List(rowIdx, 5) = IIf(modUtilities.SafeDictBool(u, "isActive", True), "Active", "Inactive")
        If StrComp(modUtilities.SafeDictStr(u, "userId"), mSelectedUserId, vbTextCompare) = 0 Then keepIdx = rowIdx
    Next u

    lblCount.Caption = CStr(mUsers.Count) & IIf(mUsers.Count = 1, " account", " accounts")
    If lstUsers.ListCount > 0 Then
        If keepIdx >= 0 Then lstUsers.ListIndex = keepIdx Else lstUsers.ListIndex = 0
        LoadSelectedUser lstUsers.ListIndex
    Else
        PrepareNewUserMode
    End If
End Sub

Private Sub lstUsers_Click()
    If lstUsers.ListIndex >= 0 Then LoadSelectedUser lstUsers.ListIndex
End Sub

Private Sub LoadSelectedUser(ByVal zeroIdx As Long)
    Dim u As Object
    If mUsers Is Nothing Then Exit Sub
    If zeroIdx + 1 > mUsers.Count Then Exit Sub

    Set u = mUsers(zeroIdx + 1)
    mIsCreateMode = False
    mSelectedUserId = modUtilities.SafeDictStr(u, "userId")
    lblEditorMode.Caption = "Editing Account: " & mSelectedUserId

    txtFullName.Text = modUtilities.SafeDictStr(u, "fullName")
    txtEmail.Text = modUtilities.SafeDictStr(u, "email")
    txtContact.Text = modUtilities.SafeDictStr(u, "contactNumber")
    txtUsername.Text = modUtilities.SafeDictStr(u, "username")
    txtUsername.Enabled = False
    cboRole.Text = modUtilities.SafeDictStr(u, "role", ROLE_GUEST)
    chkActive.Value = modUtilities.SafeDictBool(u, "isActive", True)
    txtPassword.Text = ""
    lblPwdHint.Caption = "New Password (leave blank to keep current):"
    cmdSave.Caption = "Save User Changes"
End Sub

Private Sub PrepareNewUserMode()
    mIsCreateMode = True
    mSelectedUserId = ""
    lblEditorMode.Caption = "Create New User / Staff Account"
    txtFullName.Text = ""
    txtEmail.Text = ""
    txtContact.Text = ""
    txtUsername.Text = ""
    txtUsername.Enabled = True
    cboRole.Text = ROLE_FRONT_DESK
    chkActive.Value = True
    txtPassword.Text = ""
    lblPwdHint.Caption = "Initial Password (required, min 6 chars):"
    cmdSave.Caption = "Create Account"
End Sub

Private Sub cmdSearch_Click(): ReloadUsers: End Sub
Private Sub cboRoleFilter_Change()
    If mInitializing Then Exit Sub
    ReloadUsers
End Sub
Private Sub cmdNewUser_Click(): PrepareNewUserMode: End Sub

Private Sub cmdSave_Click()
    Dim newUid As String
    Dim errMsg As String

    If mIsCreateMode Then
        If modUsers.CreateUserByAdmin(txtFullName.Text, txtEmail.Text, txtContact.Text, _
                                      txtUsername.Text, txtPassword.Text, cboRole.Text, _
                                      CBool(chkActive.Value), newUid, errMsg) Then
            mSelectedUserId = newUid
            MsgBox "Account created successfully (" & newUid & ").", vbInformation, APP_NAME
            ReloadUsers
        Else
            MsgBox "Could not create user:" & vbCrLf & errMsg, vbExclamation, APP_NAME
        End If
    Else
        If Len(mSelectedUserId) = 0 Then Exit Sub
        If MsgBox("Save changes to user " & mSelectedUserId & " (Role: " & cboRole.Text & ", Active: " & CStr(CBool(chkActive.Value)) & ")?", _
                  vbYesNo + vbQuestion, APP_NAME) <> vbYes Then Exit Sub

        If modUsers.UpdateUserByAdmin(mSelectedUserId, txtFullName.Text, txtEmail.Text, txtContact.Text, _
                                      cboRole.Text, CBool(chkActive.Value), txtPassword.Text, errMsg) Then
            MsgBox "User account updated.", vbInformation, APP_NAME
            ReloadUsers
        Else
            MsgBox "Could not update user:" & vbCrLf & errMsg, vbExclamation, APP_NAME
        End If
    End If
End Sub

Private Sub cmdClose_Click()
    Me.Hide
End Sub


