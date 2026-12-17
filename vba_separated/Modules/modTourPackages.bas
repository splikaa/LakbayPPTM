Attribute VB_Name = "modTourPackages"
Option Explicit

' =============================================================================
' Module: modTourPackages
' Purpose: 12-package catalog matching Slides 11-26, package selection context,
'          and Slide 27 Tour Package Booking Form processing.
' =============================================================================

Private mPkgTitles(1 To 12) As String
Private mPkgDurations(1 To 12) As String
Private mPkgPrices(1 To 12) As Double
Private mCatalogLoaded As Boolean
Private mSelectedPackageIndex As Long
Private mSelectedTravelDate As String

Public Sub EnsurePackageCatalogLoaded()
    If mCatalogLoaded Then Exit Sub
    mPkgTitles(1) = "Boracay Sunset Escape":       mPkgDurations(1) = "Boracay | 4 Days / 3 Nights":       mPkgPrices(1) = 18500#
    mPkgTitles(2) = "El Nido Island Hopper":       mPkgDurations(2) = "El Nido | 5 Days / 4 Nights":       mPkgPrices(2) = 24900#
    mPkgTitles(3) = "Bohol Heritage & Hills":      mPkgDurations(3) = "Bohol | 3 Days / 2 Nights":         mPkgPrices(3) = 12800#
    mPkgTitles(4) = "Siargao Surf & Chill":        mPkgDurations(4) = "Siargao | 4 Days / 3 Nights":       mPkgPrices(4) = 21300#
    mPkgTitles(5) = "Cebu Island Escape":          mPkgDurations(5) = "Cebu | 4 Days / 3 Nights":          mPkgPrices(5) = 18500#
    mPkgTitles(6) = "Camiguin Nature Escape":      mPkgDurations(6) = "Camiguin | 3 Days / 2 Nights":      mPkgPrices(6) = 21300#
    mPkgTitles(7) = "Seoul City Escape":           mPkgDurations(7) = "South Korea | 4 Days / 3 Nights":   mPkgPrices(7) = 28500#
    mPkgTitles(8) = "Japan Cultural Adventure":    mPkgDurations(8) = "Japan | 5 Days / 4 Nights":         mPkgPrices(8) = 45000#
    mPkgTitles(9) = "Singapore City Getaway":      mPkgDurations(9) = "Singapore | 4 Days / 3 Nights":     mPkgPrices(9) = 32500#
    mPkgTitles(10) = "Thailand Tropical Escape":   mPkgDurations(10) = "Thailand | 4 Days / 3 Nights":     mPkgPrices(10) = 25500#
    mPkgTitles(11) = "Bali Cultural Retreat":      mPkgDurations(11) = "Bali | 6 Days / 5 Nights":         mPkgPrices(11) = 46900#
    mPkgTitles(12) = "Santorini Golden Hour":      mPkgDurations(12) = "Santorini | 7 Days / 6 Nights":    mPkgPrices(12) = 98500#
    mCatalogLoaded = True
    If mSelectedPackageIndex < 1 Then mSelectedPackageIndex = 1
End Sub

Public Sub SelectPackageAndOpenBooking(ByVal pkgIndex As Long)
    If Not modRoles.RequireLoginForBooking("Tour Package Booking") Then Exit Sub
    EnsurePackageCatalogLoaded
    If pkgIndex < 1 Or pkgIndex > 12 Then pkgIndex = 1
    mSelectedPackageIndex = pkgIndex
    modNavigation.GoToPage TAG_PKG_BOOKING
End Sub

Public Sub PrepareSlide27Controls()
    Dim sl As Slide

    On Error Resume Next
    EnsurePackageCatalogLoaded
    Set sl = modNavigation.GetSlideByTag(TAG_PKG_BOOKING)
    If sl Is Nothing Then Exit Sub

    If Len(mSelectedTravelDate) = 0 Then mSelectedTravelDate = Format$(Date + 14, "yyyy-mm-dd")

    modUtilities.SetShapeTextSafe sl, "valPkgDate", mSelectedTravelDate
    modUtilities.SetShapeTextSafe sl, "valPkgSelected", mPkgTitles(mSelectedPackageIndex) & " (" & modUtilities.FormatPhpWhole(mPkgPrices(mSelectedPackageIndex)) & "/pax)"

    Dim c1 As Object, c2 As Object, c3 As Object, c4 As Object
    Set c1 = modUtilities.GetActiveXControl(sl, "TextBox1")
    Set c2 = modUtilities.GetActiveXControl(sl, "TextBox2")
    Set c3 = modUtilities.GetActiveXControl(sl, "TextBox3")
    Set c4 = modUtilities.GetActiveXControl(sl, "TextBox4")
    If Not c4 Is Nothing Then If Len(Trim$(c4.Text)) = 0 Then c4.Text = "1"
    If modAuthentication.IsLoggedIn() Then
        modUtilities.SetShapeTextSafe sl, "fldPkgName", modAuthentication.GetCurrentUserFullName()
        modUtilities.SetShapeTextSafe sl, "fldPkgPhone", modAuthentication.GetCurrentUserContact()
        modUtilities.SetShapeTextSafe sl, "fldPkgEmail", modAuthentication.GetCurrentUserEmail()
    End If
    If modAuthentication.IsLoggedIn() And Not c1 Is Nothing Then
        If Len(Trim$(c1.Text)) = 0 Then c1.Text = modAuthentication.GetCurrentUserFullName()
        If Len(Trim$(c2.Text)) = 0 Then c2.Text = modAuthentication.GetCurrentUserContact()
        If Len(Trim$(c3.Text)) = 0 Then c3.Text = modAuthentication.GetCurrentUserEmail()
    End If
    On Error GoTo 0
End Sub

Private Function FormatPackageChoice(ByVal idx As Long) As String
    FormatPackageChoice = mPkgTitles(idx) & " (" & modUtilities.FormatPhpWhole(mPkgPrices(idx)) & "/pax)"
End Function

Private Function BuildPackageChoiceArray() As Variant
    Dim arr(0 To 11) As String
    Dim i As Long
    For i = 1 To 12
        arr(i - 1) = FormatPackageChoice(i)
    Next i
    BuildPackageChoiceArray = arr
End Function

Private Function ResolvePackageIndexFromChoice(ByVal choiceLabel As String) As Long
    Dim i As Long
    For i = 1 To 12
        If StrComp(Trim$(choiceLabel), FormatPackageChoice(i), vbTextCompare) = 0 Or _
           InStr(1, choiceLabel, mPkgTitles(i), vbTextCompare) > 0 Then
            ResolvePackageIndexFromChoice = i
            Exit Function
        End If
    Next i
    ResolvePackageIndexFromChoice = mSelectedPackageIndex
    If ResolvePackageIndexFromChoice < 1 Or ResolvePackageIndexFromChoice > 12 Then ResolvePackageIndexFromChoice = 1
End Function

Public Sub Pkg_EditTravelDate()
    ContinueTourBookingFromSlide27
End Sub

Public Sub Pkg_PickPackage()
    ContinueTourBookingFromSlide27
End Sub

Public Sub ContinueTourBookingFromSlide27()
    Dim sl As Slide
    Dim cName As String, cPhone As String, cEmail As String
    Dim paxRaw As String, dtRaw As String, reqText As String
    Dim pkgIdx As Long
    Dim paxCnt As Long
    Dim parsedDt As Date
    Dim baseAmt As Double, taxAmt As Double
    Dim draft As Object

    On Error GoTo ErrHandler
    If Not modRoles.RequireLoginForBooking("Tour Package Booking") Then Exit Sub
    EnsurePackageCatalogLoaded
    Set sl = modNavigation.GetSlideByTag(TAG_PKG_BOOKING)
    If sl Is Nothing Then Exit Sub

    If Len(mSelectedTravelDate) = 0 Then mSelectedTravelDate = Format$(Date + 14, "yyyy-mm-dd")
    If mSelectedPackageIndex < 1 Or mSelectedPackageIndex > 12 Then mSelectedPackageIndex = 1

    Dim c1 As Object
    Set c1 = modUtilities.GetActiveXControl(sl, "TextBox1")
    If c1 Is Nothing Then
        ' Unified Lakbay booking form including Travel Date and Package dropdown
        frmTravelInput.ConfigureTourBookingMode _
            modAuthentication.GetCurrentUserFullName(), modAuthentication.GetCurrentUserContact(), _
            modAuthentication.GetCurrentUserEmail(), "1", mSelectedTravelDate, _
            BuildPackageChoiceArray(), FormatPackageChoice(mSelectedPackageIndex), ""
        frmTravelInput.Show vbModal
        If Not frmTravelInput.WasSubmitted Then Exit Sub
        cName = frmTravelInput.OutField1
        cPhone = frmTravelInput.OutField2
        cEmail = frmTravelInput.OutField3
        paxRaw = frmTravelInput.OutField4
        dtRaw = frmTravelInput.OutField5
        mSelectedTravelDate = dtRaw
        mSelectedPackageIndex = ResolvePackageIndexFromChoice(frmTravelInput.OutField6)
        reqText = frmTravelInput.OutField7
        modUtilities.SetShapeTextSafe sl, "fldPkgName", cName
        modUtilities.SetShapeTextSafe sl, "fldPkgPhone", cPhone
        modUtilities.SetShapeTextSafe sl, "fldPkgEmail", cEmail
        modUtilities.SetShapeTextSafe sl, "fldPkgPax", paxRaw & IIf(Val(paxRaw) = 1, " Traveler", " Travelers")
        modUtilities.SetShapeTextSafe sl, "fldPkgReq", IIf(Len(reqText) > 0, reqText, "Special requests")
        PrepareSlide27Controls
    Else
        cName = c1.Text
        cPhone = modUtilities.GetActiveXControl(sl, "TextBox2").Text
        cEmail = modUtilities.GetActiveXControl(sl, "TextBox3").Text
        paxRaw = modUtilities.GetActiveXControl(sl, "TextBox4").Text
        reqText = modUtilities.GetActiveXControl(sl, "TextBox5").Text
        dtRaw = mSelectedTravelDate
    End If
    pkgIdx = mSelectedPackageIndex
    If pkgIdx < 1 Or pkgIdx > 12 Then pkgIdx = 1

    If Not modValidation.IsRequiredFilled(cName) Then MsgBox "Customer name is required.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidContactNumber(cPhone) Then MsgBox "Valid contact number is required.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidEmail(cEmail) Then MsgBox "Valid email address is required.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidPositiveInt(paxRaw, 1, 50, paxCnt) Then MsgBox "Number of travelers must be between 1 and 50.", vbExclamation, APP_NAME: Exit Sub
    If Not modValidation.IsValidDateInput(dtRaw, True, parsedDt) Then MsgBox "Select a valid travel date today or in the future.", vbExclamation, APP_NAME: Exit Sub

    baseAmt = mPkgPrices(pkgIdx) * paxCnt
    taxAmt = Round(baseAmt * 0.05, 2)

    Set draft = modUtilities.NewDict()
    draft("customerName") = modUtilities.SingleLineText(cName)
    draft("email") = Trim$(cEmail)
    draft("contactNumber") = Trim$(cPhone)
    draft("category") = CAT_TOUR
    draft("serviceTitle") = mPkgTitles(pkgIdx)
    draft("serviceDetails") = mPkgDurations(pkgIdx) & " | " & modUtilities.FormatPhpWhole(mPkgPrices(pkgIdx)) & " per traveler"
    draft("travelDate") = Format$(parsedDt, "yyyy-mm-dd")
    draft("returnDate") = ""
    draft("guestCount") = paxCnt
    draft("baseAmount") = baseAmt
    draft("taxesFees") = taxAmt
    draft("discountAmount") = 0#
    draft("totalAmount") = baseAmt + taxAmt
    draft("specialRequests") = modUtilities.CleanText(reqText)
    draft("returnTag") = TAG_PKG_BOOKING
    draft("savedReservationRef") = ""

    modReservations.SetActiveDraft draft
    modNavigation.GoToPage TAG_UNIFIED_REVIEW
    Exit Sub

ErrHandler:
    modUtilities.ShowErrorAlert "modTourPackages.ContinueTourBookingFromSlide27", Err.Number, Err.Description
End Sub

' Public package-booking entrypoints for Slide 6 & Slides 11-26 buttons
Public Sub BookPkg_Boracay():    SelectPackageAndOpenBooking 1:  End Sub
Public Sub BookPkg_ElNido():     SelectPackageAndOpenBooking 2:  End Sub
Public Sub BookPkg_Bohol():      SelectPackageAndOpenBooking 3:  End Sub
Public Sub BookPkg_Siargao():    SelectPackageAndOpenBooking 4:  End Sub
Public Sub BookPkg_Cebu():       SelectPackageAndOpenBooking 5:  End Sub
Public Sub BookPkg_Camiguin():   SelectPackageAndOpenBooking 6:  End Sub
Public Sub BookPkg_Seoul():      SelectPackageAndOpenBooking 7:  End Sub
Public Sub BookPkg_Japan():      SelectPackageAndOpenBooking 8:  End Sub
Public Sub BookPkg_Singapore():  SelectPackageAndOpenBooking 9:  End Sub
Public Sub BookPkg_Thailand():   SelectPackageAndOpenBooking 10: End Sub
Public Sub BookPkg_Bali():       SelectPackageAndOpenBooking 11: End Sub
Public Sub BookPkg_Santorini():  SelectPackageAndOpenBooking 12: End Sub
