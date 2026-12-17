Attribute VB_Name = "modNavigation"
Option Explicit

' =============================================================================
' Module: modNavigation
' Purpose: Centralized tag-based slide navigation (zero scattered hardcoded
'          slide numbers), Slide Show and Normal View support, and role-gated
'          dashboard entrypoints.
' =============================================================================

Private mSlideTagCache As Object
Private mCachedSlideCount As Long
Private mNavbarSyncInitialized As Boolean
Private mLastSyncedLoggedIn As Boolean
Private mLastSyncedRole As String

Public Sub ClearNavigationCache()
    Set mSlideTagCache = Nothing
    mCachedSlideCount = 0
    mNavbarSyncInitialized = False
End Sub

Public Function GetPortalButtonCaptionForRole(ByVal roleName As String) As String
    Select Case UCase$(Trim$(roleName))
        Case ROLE_ADMIN
            GetPortalButtonCaptionForRole = "Admin"
        Case ROLE_MANAGER
            GetPortalButtonCaptionForRole = "Manager"
        Case ROLE_FRONT_DESK
            GetPortalButtonCaptionForRole = "Front Desk"
        Case ROLE_GUEST
            GetPortalButtonCaptionForRole = "My Account"
        Case Else
            GetPortalButtonCaptionForRole = "My Portal"
    End Select
End Function

Public Sub SyncAuthNavbarOnSlide(ByVal sl As Slide)
    Dim loggedIn As Boolean
    Dim portalLabel As String
    Dim shLogin As Shape, shSignUp As Shape
    Dim shPortal As Shape, shLogout As Shape

    If sl Is Nothing Then Exit Sub
    loggedIn = modAuthentication.IsLoggedIn()
    portalLabel = GetPortalButtonCaptionForRole(modAuthentication.GetCurrentUserRole())

    Set shLogin = modUtilities.FindShapeByName(sl, "navBtnLogin")
    Set shSignUp = modUtilities.FindShapeByName(sl, "navBtnSignUp")
    Set shPortal = modUtilities.FindShapeByName(sl, "navBtnPortal")
    Set shLogout = modUtilities.FindShapeByName(sl, "navBtnLogout")

    On Error Resume Next
    If Not shLogin Is Nothing Then shLogin.Visible = IIf(loggedIn, msoFalse, msoTrue)
    If Not shSignUp Is Nothing Then shSignUp.Visible = IIf(loggedIn, msoFalse, msoTrue)
    If Not shPortal Is Nothing Then
        shPortal.Visible = IIf(loggedIn, msoTrue, msoFalse)
        If loggedIn And shPortal.HasTextFrame Then
            shPortal.TextFrame.TextRange.Text = portalLabel
        End If
    End If
    If Not shLogout Is Nothing Then shLogout.Visible = IIf(loggedIn, msoTrue, msoFalse)
    On Error GoTo 0
End Sub

Public Sub SyncAuthNavbarAllSlides()
    Dim pres As Presentation
    Dim i As Long
    Dim loggedIn As Boolean
    Dim roleNow As String

    On Error Resume Next
    Set pres = ActivePresentation
    If pres Is Nothing Then Exit Sub

    loggedIn = modAuthentication.IsLoggedIn()
    roleNow = modAuthentication.GetCurrentUserRole()

    For i = 4 To pres.Slides.Count
        SyncAuthNavbarOnSlide pres.Slides(i)
    Next i

    mNavbarSyncInitialized = True
    mLastSyncedLoggedIn = loggedIn
    mLastSyncedRole = roleNow
    On Error GoTo 0
End Sub

Public Function GetSlideByTag(ByVal pageTag As String) As Slide
    Dim sl As Slide
    Dim pres As Presentation
    Dim idx As Long

    Set pres = ActivePresentation
    If mSlideTagCache Is Nothing Or mCachedSlideCount <> pres.Slides.Count Then
        RebuildSlideTagCache pres
    End If

    If mSlideTagCache.Exists(pageTag) Then
        idx = CLng(mSlideTagCache(pageTag))
        If idx >= 1 And idx <= pres.Slides.Count Then
            Set sl = pres.Slides(idx)
            If StrComp(sl.Tags(SLIDE_TAG_KEY), pageTag, vbTextCompare) = 0 Then
                Set GetSlideByTag = sl
                Exit Function
            End If
        End If
    End If

    ' Fallback linear scan if slide order changed
    RebuildSlideTagCache pres
    If mSlideTagCache.Exists(pageTag) Then
        Set GetSlideByTag = pres.Slides(CLng(mSlideTagCache(pageTag)))
    End If
End Function

Private Sub RebuildSlideTagCache(ByVal pres As Presentation)
    Dim sl As Slide
    Dim tagVal As String
    Set mSlideTagCache = modUtilities.NewDict()
    mCachedSlideCount = pres.Slides.Count
    For Each sl In pres.Slides
        tagVal = sl.Tags(SLIDE_TAG_KEY)
        If Len(tagVal) > 0 Then
            mSlideTagCache(tagVal) = sl.SlideIndex
        End If
    Next sl
End Sub

Public Sub GoToPage(ByVal pageTag As String)
    Dim sl As Slide
    On Error GoTo ErrHandler

    Set sl = GetSlideByTag(pageTag)
    If sl Is Nothing Then
        MsgBox "Target screen '" & pageTag & "' could not be found.", vbExclamation, APP_NAME
        Exit Sub
    End If

    PreparePageBeforeShow pageTag, sl

    If ActivePresentation.SlideShowWindow Is Nothing Then
        If Application.SlideShowWindows.Count > 0 Then
            Application.SlideShowWindows(1).View.GotoSlide sl.SlideIndex
        Else
            ActiveWindow.View.GotoSlide sl.SlideIndex
        End If
    Else
        ActivePresentation.SlideShowWindow.View.GotoSlide sl.SlideIndex
    End If
    Exit Sub

ErrHandler:
    ' Handle ActivePresentation.SlideShowWindow raising error when no show is running
    If Err.Number = -2147188160 Or Err.Number = 91 Then
        Err.Clear
        On Error Resume Next
        ActiveWindow.View.GotoSlide sl.SlideIndex
        On Error GoTo 0
    Else
        modUtilities.ShowErrorAlert "modNavigation.GoToPage(" & pageTag & ")", Err.Number, Err.Description
    End If
End Sub

Private Sub PreparePageBeforeShow(ByVal pageTag As String, ByVal sl As Slide)
    On Error Resume Next
    If (Not mNavbarSyncInitialized) Or _
       (mLastSyncedLoggedIn <> modAuthentication.IsLoggedIn()) Or _
       (StrComp(mLastSyncedRole, modAuthentication.GetCurrentUserRole(), vbTextCompare) <> 0) Then
        SyncAuthNavbarAllSlides
    Else
        SyncAuthNavbarOnSlide sl
    End If

    Select Case UCase$(pageTag)
        Case TAG_GUEST_HUB
            modDashboard.RefreshGuestHubSlide
        Case TAG_DASH_FRONTDESK
            modDashboard.RefreshFrontDeskDashboardSlide
        Case TAG_DASH_MANAGER
            modDashboard.RefreshManagerDashboardSlide
        Case TAG_DASH_ADMIN
            modDashboard.RefreshAdminDashboardSlide
        Case TAG_INQUIRY_FORM
            modGuestInquiry.PrefillInquiryFormForCurrentUser
        Case TAG_PKG_BOOKING
            modTourPackages.PrepareSlide27Controls
        Case TAG_GENERAL_RES
            modReservations.PrepareSlide38Controls
        Case TAG_FLIGHT_SEARCH
            modAirline.RefreshFlightSearchSlide
        Case TAG_VESSEL_SEARCH
            modMaritime.RefreshVesselSearchSlide
        Case TAG_HOTEL_SEARCH
            modHotels.RefreshHotelSearchSlide
        Case TAG_UNIFIED_REVIEW
            modReservations.RefreshUnifiedReviewSlide
        Case TAG_PAY_PORTAL
            modPayments.RefreshPayPortalSlide
    End Select
    On Error GoTo 0
End Sub

' =============================================================================
' Public Macro Entrypoints for Shape ActionSettings (ppActionRunMacro)
' =============================================================================
Public Sub Nav_Home()
    GoToPage TAG_HOME
End Sub

Public Sub Nav_SiteMap()
    GoToPage TAG_SITEMAP
End Sub

Public Sub Nav_Destinations()
    GoToPage TAG_DEST_DOM
End Sub

Public Sub Nav_Packages()
    GoToPage TAG_PKG_LIST_1
End Sub

Public Sub Nav_Flights()
    GoToPage TAG_FLIGHT_SEARCH
End Sub

Public Sub Nav_Vessels()
    GoToPage TAG_VESSEL_SEARCH
End Sub

Public Sub Nav_Hotels()
    GoToPage TAG_HOTEL_SEARCH
End Sub

Public Sub Nav_Reserve()
    If Not modRoles.RequireLoginForBooking("Booking Reservation") Then Exit Sub
    GoToPage TAG_GENERAL_RES
End Sub

Public Sub Nav_GuestInquiry()
    GoToPage TAG_INQUIRY_FORM
End Sub

Public Sub Nav_PayOnline()
    GoToPage TAG_PAY_PORTAL
End Sub

Public Sub Nav_About()
    GoToPage TAG_ABOUT
End Sub

Public Sub Nav_Contact()
    GoToPage TAG_CONTACT
End Sub

Public Sub Nav_Login()
    GoToPage TAG_LOGIN
End Sub

Public Sub Nav_SignUp()
    GoToPage TAG_SIGNUP
End Sub

Public Sub Nav_ResetPwd()
    GoToPage TAG_RESET_PWD
End Sub

Public Sub Nav_AccountOrDashboard()
    If modAuthentication.IsLoggedIn() Then
        modAuthentication.RouteCurrentUserToDashboard
    Else
        GoToPage TAG_LOGIN
    End If
End Sub

Public Sub Nav_Logout()
    modAuthentication.LogoutUser True
End Sub

Public Sub Nav_GuestHub()
    If Not modRoles.RequireLoggedIn("Guest Account Hub") Then Exit Sub
    GoToPage TAG_GUEST_HUB
End Sub

Public Sub Nav_FrontDeskDashboard()
    If Not modRoles.RequirePermission(PERM_VIEW_INQ_QUEUE, "Front Desk Staff Dashboard") Then Exit Sub
    GoToPage TAG_DASH_FRONTDESK
End Sub

Public Sub Nav_ManagerDashboard()
    If Not modRoles.RequirePermission(PERM_DECIDE_INQ, "Manager Dashboard") Then Exit Sub
    GoToPage TAG_DASH_MANAGER
End Sub

Public Sub Nav_AdminDashboard()
    If Not modRoles.RequirePermission(PERM_MANAGE_USERS, "Administrator Dashboard") Then Exit Sub
    GoToPage TAG_DASH_ADMIN
End Sub
