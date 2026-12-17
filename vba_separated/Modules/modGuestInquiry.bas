Attribute VB_Name = "modGuestInquiry"
Option Explicit

' =============================================================================
' Module: modGuestInquiry
' Purpose: Customer guest inquiry submission (Slide 35), validation,
'          persistence, dynamic confirmation/error rendering (Slides 36-37),
'          and customer-safe inquiry history (internal notes stripped).
' =============================================================================

Private mSelectedCategory As String

Public Sub PrefillInquiryFormForCurrentUser()
    Dim sl As Slide

    On Error Resume Next
    Set sl = modNavigation.GetSlideByTag(TAG_INQUIRY_FORM)
    If sl Is Nothing Then Exit Sub

    If Len(mSelectedCategory) = 0 Then mSelectedCategory = INQ_CAT_GENERAL
    HighlightInquiryCategoryPill sl, mSelectedCategory

    If modAuthentication.IsLoggedIn() Then
        modUtilities.SetShapeTextSafe sl, "fldInqName", modAuthentication.GetCurrentUserFullName()
        modUtilities.SetShapeTextSafe sl, "fldInqEmail", modAuthentication.GetCurrentUserEmail()
        modUtilities.SetShapeTextSafe sl, "fldInqPhone", modAuthentication.GetCurrentUserContact()
        Dim c1 As Object, c2 As Object, c3 As Object
        Set c1 = modUtilities.GetActiveXControl(sl, "TextBox1")
        Set c2 = modUtilities.GetActiveXControl(sl, "TextBox2")
        Set c3 = modUtilities.GetActiveXControl(sl, "TextBox3")
        If Not c1 Is Nothing Then If Len(Trim$(c1.Text)) = 0 Then c1.Text = modAuthentication.GetCurrentUserFullName()
        If Not c2 Is Nothing Then If Len(Trim$(c2.Text)) = 0 Then c2.Text = modAuthentication.GetCurrentUserEmail()
        If Not c3 Is Nothing Then If Len(Trim$(c3.Text)) = 0 Then c3.Text = modAuthentication.GetCurrentUserContact()
    Else
        modUtilities.SetShapeTextSafe sl, "fldInqName", "Click to enter full name"
        modUtilities.SetShapeTextSafe sl, "fldInqEmail", "Click to enter email address"
        modUtilities.SetShapeTextSafe sl, "fldInqPhone", "Click to enter contact number"
    End If
    On Error GoTo 0
End Sub

Public Sub SelectInquiryCategory(ByVal categoryName As String)
    Dim sl As Slide
    mSelectedCategory = Trim$(categoryName)
    Set sl = modNavigation.GetSlideByTag(TAG_INQUIRY_FORM)
    If Not sl Is Nothing Then HighlightInquiryCategoryPill sl, mSelectedCategory
End Sub

Private Sub HighlightInquiryCategoryPill(ByVal sl As Slide, ByVal activeCat As String)
    Dim pills As Variant, cats As Variant
    Dim i As Long
    Dim sh As Shape
    Dim isActive As Boolean

    pills = Array("pillCat_General", "pillCat_Tour", "pillCat_Airline", "pillCat_Maritime", "pillCat_Hotel")
    cats = Array(INQ_CAT_GENERAL, INQ_CAT_TOUR, INQ_CAT_AIRLINE, INQ_CAT_MARITIME, INQ_CAT_HOTEL)

    For i = LBound(pills) To UBound(pills)
        Set sh = modUtilities.FindShapeByName(sl, CStr(pills(i)))
        If Not sh Is Nothing Then
            isActive = (StrComp(CStr(cats(i)), activeCat, vbTextCompare) = 0)
            sh.Fill.Solid
            If isActive Then
                sh.Fill.ForeColor.RGB = modConstants.LVColorGold()
                sh.Line.Visible = msoFalse
                sh.TextFrame.TextRange.Font.Color.RGB = modConstants.LVColorWhite()
            Else
                sh.Fill.ForeColor.RGB = modConstants.LVColorIvory()
                sh.Line.Visible = msoTrue
                sh.Line.ForeColor.RGB = modConstants.LVColorGoldBorder()
                sh.TextFrame.TextRange.Font.Color.RGB = modConstants.LVColorBronze()
            End If
        End If
    Next i
End Sub

Public Sub Inq_SelectCategory_General():  SelectInquiryCategory INQ_CAT_GENERAL:  End Sub
Public Sub Inq_SelectCategory_Tour():     SelectInquiryCategory INQ_CAT_TOUR:     End Sub
Public Sub Inq_SelectCategory_Airline():  SelectInquiryCategory INQ_CAT_AIRLINE:  End Sub
Public Sub Inq_SelectCategory_Maritime(): SelectInquiryCategory INQ_CAT_MARITIME: End Sub
Public Sub Inq_SelectCategory_Hotel():    SelectInquiryCategory INQ_CAT_HOTEL:    End Sub

Public Sub OpenInquiryWithCategory(ByVal categoryName As String)
    mSelectedCategory = Trim$(categoryName)
    modNavigation.GoToPage TAG_INQUIRY_FORM
End Sub

Public Function CreateGuestInquiry(ByVal fullName As String, ByVal email As String, _
                                   ByVal contactNo As String, ByVal category As String, _
                                   ByVal subject As String, ByVal message As String, _
                                   ByRef outInquiryRef As String, ByRef outError As String) As Boolean
    Dim errs As String
    Dim fp As String
    Dim items As Collection
    Dim rec As Object
    Dim notesCol As New Collection

    On Error GoTo ErrHandler
    modDataStorage.EnsureDataStoreInitialized

    fullName = modUtilities.SingleLineText(fullName)
    email = Trim$(email)
    contactNo = Trim$(contactNo)
    category = Trim$(category)
    subject = modUtilities.SingleLineText(subject)
    message = modUtilities.CleanText(message)

    If Not modValidation.IsRequiredFilled(fullName) Then errs = errs & "- Full name (required)" & vbCrLf
    If Not modValidation.IsValidEmail(email) Then errs = errs & "- Valid email address (required)" & vbCrLf
    If Not modValidation.IsValidContactNumber(contactNo) Then errs = errs & "- Valid contact number, 7 to 15 digits (required)" & vbCrLf
    If Not modValidation.IsRequiredFilled(category) Then errs = errs & "- Inquiry category (required)" & vbCrLf
    If Not modValidation.IsRequiredFilled(subject) Then errs = errs & "- Subject (required)" & vbCrLf
    If Not modValidation.IsRequiredFilled(message) Then errs = errs & "- Message (required)" & vbCrLf

    If Len(errs) > 0 Then
        outError = errs
        Exit Function
    End If

    fp = "INQ|" & LCase$(email) & "|" & LCase$(subject) & "|" & LCase$(Left$(message, 60))
    If modValidation.IsDuplicateRecentSubmission(fp) Then
        outError = "- Duplicate submission prevented. Your inquiry was already submitted moments ago."
        Exit Function
    End If

    outInquiryRef = modReferenceNumbers.GenerateInquiryRef()
    Set rec = modUtilities.NewDict()
    rec("inquiryRef") = outInquiryRef
    rec("guestUserId") = modAuthentication.GetCurrentUserId()
    rec("fullName") = fullName
    rec("email") = email
    rec("contactNumber") = contactNo
    rec("category") = category
    rec("subject") = subject
    rec("message") = message
    rec("status") = INQ_NEW
    rec("submittedAt") = modUtilities.NowIso()
    rec("updatedAt") = modUtilities.NowIso()
    rec("assignedTo") = ""
    rec("decisionBy") = ""
    rec("decisionAt") = ""
    rec("decisionReason") = ""
    Set rec("internalNotes") = notesCol

    Set items = modDataStorage.LoadCollection(FILE_INQUIRIES)
    items.Add rec
    If Not modDataStorage.SaveCollection(FILE_INQUIRIES, items, True) Then
        outError = "- Failed to save inquiry to local data store."
        Exit Function
    End If

    modValidation.RecordSubmissionFingerprint fp
    modAuditLogs.WriteAuditLog "INQUIRY_SUBMITTED", "INQUIRY", outInquiryRef, "", INQ_NEW, _
        "Category: " & category & " | Subject: " & subject

    CreateGuestInquiry = True
    Exit Function

ErrHandler:
    outError = "- Unexpected error saving inquiry: " & Err.Description
    modUtilities.LogRuntimeError "modGuestInquiry.CreateGuestInquiry", Err.Number, Err.Description
    CreateGuestInquiry = False
End Function

Public Sub SubmitGuestInquiryFromSlide35()
    Dim sl As Slide, slOk As Slide, slErr As Slide
    Dim c1 As Object, c2 As Object, c3 As Object, c4 As Object, c5 As Object
    Dim fName As String, eMail As String, cNo As String
    Dim subj As String, msgText As String, catName As String
    Dim inqRef As String
    Dim errMsg As String

    On Error GoTo ErrHandler
    Set sl = modNavigation.GetSlideByTag(TAG_INQUIRY_FORM)
    catName = IIf(Len(Trim$(mSelectedCategory)) > 0, mSelectedCategory, INQ_CAT_GENERAL)

    If Not sl Is Nothing Then
        Set c1 = modUtilities.GetActiveXControl(sl, "TextBox1")
        Set c2 = modUtilities.GetActiveXControl(sl, "TextBox2")
        Set c3 = modUtilities.GetActiveXControl(sl, "TextBox3")
        Set c4 = modUtilities.GetActiveXControl(sl, "TextBox4")
        Set c5 = modUtilities.GetActiveXControl(sl, "TextBox5")
    End If

    If c1 Is Nothing Then
        ' Dual-mode fallback when slide ActiveX is disabled by Office Trust Center
        frmTravelInput.ConfigureGuestInquiryMode catName, modAuthentication.GetCurrentUserFullName(), _
            modAuthentication.GetCurrentUserEmail(), modAuthentication.GetCurrentUserContact()
        frmTravelInput.Show vbModal
        If Not frmTravelInput.WasSubmitted Then Exit Sub
        fName = frmTravelInput.OutField1
        eMail = frmTravelInput.OutField2
        cNo = frmTravelInput.OutField3
        catName = frmTravelInput.OutField4
        subj = frmTravelInput.OutField5
        msgText = frmTravelInput.OutField6
        mSelectedCategory = catName
        If Not sl Is Nothing Then
            HighlightInquiryCategoryPill sl, mSelectedCategory
        End If
    Else
        fName = c1.Text
        eMail = c2.Text
        cNo = c3.Text
        subj = c4.Text
        msgText = c5.Text
    End If

    If CreateGuestInquiry(fName, eMail, cNo, catName, subj, msgText, inqRef, errMsg) Then
        If Not c1 Is Nothing Then
            c4.Text = ""
            c5.Text = ""
            If Not modAuthentication.IsLoggedIn() Then
                c1.Text = "": c2.Text = "": c3.Text = ""
            End If
        End If

        Set slOk = modNavigation.GetSlideByTag(TAG_INQUIRY_OK)
        If Not slOk Is Nothing Then
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2862;p76", "Reference No.  " & inqRef & "   |   Status: " & INQ_NEW
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2864;p76", fName & "  |  " & eMail & "  |  " & cNo
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2866;p76", catName
            modUtilities.SetShapeTextSafe slOk, "Google Shape;2868;p76", subj
        End If
        modNavigation.GoToPage TAG_INQUIRY_OK
    Else
        Set slErr = modNavigation.GetSlideByTag(TAG_INQUIRY_ERR)
        If Not slErr Is Nothing Then
            modUtilities.SetShapeTextSafe slErr, "Google Shape;2904;p77", errMsg
        End If
        modNavigation.GoToPage TAG_INQUIRY_ERR
    End If
    Exit Sub

ErrHandler:
    modUtilities.ShowErrorAlert "modGuestInquiry.SubmitGuestInquiryFromSlide35", Err.Number, Err.Description
End Sub

Public Function GetCustomerInquiries(ByVal guestUserId As String, ByVal guestEmail As String) As Collection
    ' Returns ONLY inquiries belonging to the customer with internal staff notes stripped.
    Dim allItems As Collection
    Dim result As New Collection
    Dim rec As Object
    Dim i As Long
    Dim recUid As String
    Dim recEmail As String

    Set allItems = modDataStorage.LoadCollection(FILE_INQUIRIES)
    For i = allItems.Count To 1 Step -1
        Set rec = allItems(i)
        recUid = modUtilities.SafeDictStr(rec, "guestUserId")
        recEmail = modUtilities.SafeDictStr(rec, "email")
        If (Len(guestUserId) > 0 And StrComp(recUid, guestUserId, vbTextCompare) = 0) Or _
           (Len(guestEmail) > 0 And StrComp(recEmail, guestEmail, vbTextCompare) = 0) Then
            result.Add modUtilities.CloneRecordForGuest(rec)
        End If
    Next i

    Set GetCustomerInquiries = result
End Function
