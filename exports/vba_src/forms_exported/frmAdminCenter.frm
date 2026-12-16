VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAdminCenter 
   Caption         =   "Lakbay Voyage - Reports, Audit Logs & Administration"
   ClientHeight    =   9255.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13920
   OleObjectBlob   =   "frmAdminCenter.frx":0000
End
Attribute VB_Name = "frmAdminCenter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' UserForm: frmAdminCenter
' Purpose: Role-gated Reports and Statistics, Audit Log Viewer, Reference
'          Catalog Viewer/Editor, and System Settings Console for Managers
'          and Administrators.
' =============================================================================

Private mSection As String
Private mInitializing As Boolean

Public Sub SetInitialSection(ByVal sectionName As String)
    mSection = UCase$(Trim$(sectionName))
End Sub

Private Sub UserForm_Initialize()
    mInitializing = True
    Me.BackColor = modConstants.LVColorIvory()
    lblHeaderBg.BackColor = modConstants.LVColorDarkEspresso()
    lblTitle.ForeColor = modConstants.LVColorWhite()
    lblRoleBanner.ForeColor = modConstants.LVColorSand()

    cmdExportReport.BackColor = modConstants.LVColorGold(): cmdExportReport.ForeColor = modConstants.LVColorWhite()
    cmdRefreshReport.BackColor = modConstants.LVColorSoftSand(): cmdRefreshReport.ForeColor = modConstants.LVColorInk()
    cmdAuditSearch.BackColor = modConstants.LVColorGold(): cmdAuditSearch.ForeColor = modConstants.LVColorWhite()
    cmdSaveSettings.BackColor = modConstants.LVColorGold(): cmdSaveSettings.ForeColor = modConstants.LVColorWhite()
    cmdBackupNow.BackColor = modConstants.LVColorBronze(): cmdBackupNow.ForeColor = modConstants.LVColorWhite()
    cmdAddHotel.BackColor = modConstants.LVColorSage(): cmdAddHotel.ForeColor = modConstants.LVColorWhite()
    cmdClose.BackColor = modConstants.LVColorSoftSand(): cmdClose.ForeColor = modConstants.LVColorInk()

    cboAuditRole.Clear
    cboAuditRole.AddItem "ALL"
    cboAuditRole.AddItem ROLE_ADMIN
    cboAuditRole.AddItem ROLE_MANAGER
    cboAuditRole.AddItem ROLE_FRONT_DESK
    cboAuditRole.AddItem ROLE_GUEST
    cboAuditRole.AddItem "PUBLIC"
    cboAuditRole.ListIndex = 0
    mInitializing = False
End Sub

Private Sub UserForm_Activate()
    modUtilities.LockAndCenterUserForm Me
    If Not modRoles.RequirePermission(PERM_VIEW_REPORTS, "Management and Admin Center") Then
        Me.Hide
        Exit Sub
    End If

    lblRoleBanner.Caption = "Signed in as: " & modAuthentication.GetCurrentUserFullName() & _
                            "  |  Role: " & modRoles.GetRoleDisplayName(modAuthentication.GetCurrentUserRole())

    cmdTabAudit.Enabled = modRoles.CurrentUserCan(PERM_VIEW_AUDIT)
    cmdTabSettings.Enabled = modRoles.CurrentUserCan(PERM_MANAGE_SETTINGS)
    cmdTabCatalog.Enabled = modRoles.CurrentUserCan(PERM_MANAGE_CATALOG)

    If Len(mSection) = 0 Then mSection = "REPORTS"
    SwitchSection mSection
End Sub

Private Sub SwitchSection(ByVal sec As String)
    sec = UCase$(Trim$(sec))
    If sec = "AUDIT" And Not modRoles.CurrentUserCan(PERM_VIEW_AUDIT) Then sec = "REPORTS"
    If sec = "SETTINGS" And Not modRoles.CurrentUserCan(PERM_MANAGE_SETTINGS) Then sec = "REPORTS"
    If sec = "CATALOG" And Not modRoles.CurrentUserCan(PERM_MANAGE_CATALOG) Then sec = "REPORTS"

    mSection = sec
    fraReports.Visible = (sec = "REPORTS")
    fraAudit.Visible = (sec = "AUDIT")
    fraSettings.Visible = (sec = "SETTINGS")
    fraCatalog.Visible = (sec = "CATALOG")

    StyleTab cmdTabReports, (sec = "REPORTS")
    StyleTab cmdTabAudit, (sec = "AUDIT")
    StyleTab cmdTabSettings, (sec = "SETTINGS")
    StyleTab cmdTabCatalog, (sec = "CATALOG")

    Select Case sec
        Case "REPORTS": LoadReportText
        Case "AUDIT": LoadAuditLogs
        Case "SETTINGS": LoadSettingsForm
        Case "CATALOG": LoadCatalogView
    End Select
End Sub

Private Sub StyleTab(ByVal btn As MSForms.CommandButton, ByVal active As Boolean)
    If active Then
        btn.BackColor = modConstants.LVColorGold()
        btn.ForeColor = modConstants.LVColorWhite()
    Else
        btn.BackColor = modConstants.LVColorSand()
        btn.ForeColor = modConstants.LVColorInk()
    End If
End Sub

Private Sub cmdTabReports_Click(): SwitchSection "REPORTS": End Sub
Private Sub cmdTabAudit_Click(): SwitchSection "AUDIT": End Sub
Private Sub cmdTabSettings_Click(): SwitchSection "SETTINGS": End Sub
Private Sub cmdTabCatalog_Click(): SwitchSection "CATALOG": End Sub

Private Sub LoadReportText()
    txtReportBody.Text = modReports.GenerateOperationalSummaryReport()
End Sub

Private Sub cmdRefreshReport_Click()
    LoadReportText
End Sub

Private Sub cmdExportReport_Click()
    Dim txtPath As String, csvPath As String
    If modReports.ExportOperationalReportFiles(txtPath, csvPath) Then
        MsgBox "Operational reports exported successfully:" & vbCrLf & vbCrLf & _
               "Summary Report : " & txtPath & vbCrLf & _
               "Reservations CSV: " & csvPath, vbInformation, APP_NAME
    End If
End Sub

Private Sub LoadAuditLogs()
    Dim logs As Collection
    Dim item As Object
    Dim rowIdx As Long

    Set logs = modAuditLogs.GetAuditLogsForStaff(cboAuditRole.Text, txtAuditSearch.Text)
    lstAudit.Clear
    lstAudit.ColumnCount = 6
    lstAudit.ColumnWidths = "75;105;75;68;115;175"

    For Each item In logs
        lstAudit.AddItem modUtilities.SafeDictStr(item, "auditId")
        rowIdx = lstAudit.ListCount - 1
        lstAudit.List(rowIdx, 1) = modUtilities.SafeDictStr(item, "timestamp")
        lstAudit.List(rowIdx, 2) = modUtilities.SafeDictStr(item, "actorUsername")
        lstAudit.List(rowIdx, 3) = modUtilities.SafeDictStr(item, "actorRole")
        lstAudit.List(rowIdx, 4) = modUtilities.SafeDictStr(item, "action")
        lstAudit.List(rowIdx, 5) = modUtilities.SafeDictStr(item, "entityId") & " | " & modUtilities.SafeDictStr(item, "details")
    Next item
    lblAuditCount.Caption = "Audit events shown: " & CStr(logs.Count)
End Sub

Private Sub cmdAuditSearch_Click(): LoadAuditLogs: End Sub
Private Sub cboAuditRole_Change()
    If mInitializing Then Exit Sub
    LoadAuditLogs
End Sub

Private Sub LoadSettingsForm()
    Dim s As Object
    Set s = modDataStorage.LoadObject(FILE_SETTINGS)
    txtSetCompany.Text = modUtilities.SafeDictStr(s, "companyName")
    txtSetEmail.Text = modUtilities.SafeDictStr(s, "contactEmail")
    txtSetPhone.Text = modUtilities.SafeDictStr(s, "contactPhone")
    txtSetAddress.Text = modUtilities.SafeDictStr(s, "officeAddress")
    txtSetHours.Text = modUtilities.SafeDictStr(s, "officeHours")
    txtSetTax.Text = CStr(modUtilities.SafeDictDbl(s, "defaultTaxRatePercent", 5#))
End Sub

Private Sub cmdSaveSettings_Click()
    Dim s As Object
    Dim taxVal As Double
    If Not modRoles.RequirePermission(PERM_MANAGE_SETTINGS, "Save System Settings") Then Exit Sub
    If Not modValidation.IsRequiredFilled(txtSetCompany.Text) Then MsgBox "Company name is required.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidEmail(txtSetEmail.Text) Then MsgBox "Valid contact email is required.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidNonNegativeAmount(txtSetTax.Text, taxVal) Or taxVal > 50# Then
        MsgBox "Default tax rate must be a number between 0 and 50.", vbExclamation, APP_NAME: Exit Sub
    End If

    Set s = modDataStorage.LoadObject(FILE_SETTINGS)
    s("companyName") = Trim$(txtSetCompany.Text)
    s("contactEmail") = Trim$(txtSetEmail.Text)
    s("contactPhone") = Trim$(txtSetPhone.Text)
    s("officeAddress") = Trim$(txtSetAddress.Text)
    s("officeHours") = Trim$(txtSetHours.Text)
    s("defaultTaxRatePercent") = taxVal
    s("updatedAt") = modUtilities.NowIso()

    If modDataStorage.SaveObject(FILE_SETTINGS, s, True) Then
        modAuditLogs.WriteAuditLog "SETTINGS_UPDATED", "SYSTEM", FILE_SETTINGS, "", "SAVED", "System settings updated by Administrator."
        MsgBox "System settings saved.", vbInformation, APP_NAME
    End If
End Sub

Private Sub cmdBackupNow_Click()
    modDashboard.UI_CreateBackupNow
End Sub

Private Sub LoadCatalogView()
    Dim cat As Object
    Dim col As Collection
    Dim item As Object
    Dim sb As String

    Set cat = modDataStorage.LoadObject(FILE_CATALOG)
    sb = "=== PARTNER HOTELS ===" & vbCrLf
    Set col = modUtilities.SafeDictCol(cat, "hotels")
    For Each item In col
        sb = sb & "  - " & modUtilities.SafeDictStr(item, "id") & " | " & modUtilities.SafeDictStr(item, "name") & " (" & modUtilities.SafeDictStr(item, "location") & ") | " & _
             modUtilities.SafeDictStr(item, "roomType") & " | " & modUtilities.FormatPhpWhole(modUtilities.SafeDictDbl(item, "ratePerNight", 0#)) & "/night" & vbCrLf
    Next item

    sb = sb & vbCrLf & "=== SAMPLE AIRLINE FLIGHTS ===" & vbCrLf
    Set col = modUtilities.SafeDictCol(cat, "flights")
    For Each item In col
        sb = sb & "  - " & modUtilities.SafeDictStr(item, "airline") & " " & modUtilities.SafeDictStr(item, "flightNo") & " | " & _
             modUtilities.SafeDictStr(item, "origin") & " -> " & modUtilities.SafeDictStr(item, "destination") & " | " & modUtilities.FormatPhpWhole(modUtilities.SafeDictDbl(item, "baseFare", 0#)) & vbCrLf
    Next item

    sb = sb & vbCrLf & "=== SAMPLE MARITIME VESSELS ===" & vbCrLf
    Set col = modUtilities.SafeDictCol(cat, "vessels")
    For Each item In col
        sb = sb & "  - " & modUtilities.SafeDictStr(item, "vesselName") & " (" & modUtilities.SafeDictStr(item, "cabinClass") & ") | " & _
             modUtilities.SafeDictStr(item, "departurePort") & " -> " & modUtilities.SafeDictStr(item, "arrivalPort") & " | " & modUtilities.FormatPhpWhole(modUtilities.SafeDictDbl(item, "baseFare", 0#)) & vbCrLf
    Next item

    txtCatalogView.Text = sb
End Sub

Private Sub cmdAddHotel_Click()
    Dim hName As String, hLoc As String, hRoom As String, rateStr As String
    Dim rateAmt As Double
    Dim cat As Object, hotels As Collection, item As Object

    If Not modRoles.RequirePermission(PERM_MANAGE_CATALOG, "Add Reference Hotel") Then Exit Sub
    hName = Trim$(InputBox("Partner Hotel Name:", APP_NAME & " - Add Reference Hotel"))
    If Len(hName) = 0 Then Exit Sub
    hLoc = Trim$(InputBox("Location (City / Island):", APP_NAME & " - Add Reference Hotel"))
    If Len(hLoc) = 0 Then Exit Sub
    hRoom = Trim$(InputBox("Standard Room Type:", APP_NAME & " - Add Reference Hotel", "Deluxe Room"))
    rateStr = Trim$(InputBox("Nightly Rate in PHP:", APP_NAME & " - Add Reference Hotel", "4200"))
    If Not modValidation.IsValidNonNegativeAmount(rateStr, rateAmt) Or rateAmt <= 0# Then
        MsgBox "Enter a positive nightly rate.", vbExclamation, APP_NAME: Exit Sub
    End If

    Set cat = modDataStorage.LoadObject(FILE_CATALOG)
    Set hotels = modUtilities.SafeDictCol(cat, "hotels")
    Set item = modUtilities.NewDict()
    item("id") = "HTL-" & modUtilities.PadLeft(CStr(hotels.Count + 1), 3, "0")
    item("name") = hName
    item("location") = hLoc
    item("roomType") = hRoom
    item("ratePerNight") = rateAmt
    item("amenities") = "Daily breakfast, Wi-Fi"
    hotels.Add item
    Set cat("hotels") = hotels
    cat("updatedAt") = modUtilities.NowIso()

    If modDataStorage.SaveObject(FILE_CATALOG, cat, True) Then
        modAuditLogs.WriteAuditLog "CATALOG_UPDATED", "CATALOG", item("id"), "", hName, "Added partner hotel reference item."
        LoadCatalogView
        MsgBox "Reference hotel '" & hName & "' added.", vbInformation, APP_NAME
    End If
End Sub

Private Sub cmdClose_Click()
    Me.Hide
End Sub


