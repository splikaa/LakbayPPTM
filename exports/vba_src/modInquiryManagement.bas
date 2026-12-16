Attribute VB_Name = "modInquiryManagement"
Option Explicit

' =============================================================================
' Module: modInquiryManagement
' Purpose: Staff inquiry queue listing, filtering, internal notes management,
'          and role-enforced status workflow (NEW -> IN REVIEW -> NEED
'          INFORMATION -> APPROVED / REJECTED / CLOSED).
' =============================================================================

Public Function ListInquiriesForStaff(Optional ByVal statusFilter As String = "ALL", _
                                      Optional ByVal categoryFilter As String = "ALL", _
                                      Optional ByVal searchKeyword As String = "") As Collection
    Dim allItems As Collection
    Dim result As New Collection
    Dim rec As Object
    Dim i As Long
    Dim sf As String, cf As String, kw As String
    Dim hay As String

    If Not modRoles.RequirePermission(PERM_VIEW_INQ_QUEUE, "View Staff Inquiry Queue") Then
        Set ListInquiriesForStaff = result
        Exit Function
    End If

    Set allItems = modDataStorage.LoadCollection(FILE_INQUIRIES)
    sf = UCase$(Trim$(statusFilter))
    cf = LCase$(Trim$(categoryFilter))
    kw = LCase$(Trim$(searchKeyword))

    For i = allItems.Count To 1 Step -1
        Set rec = allItems(i)
        If sf = "" Or sf = "ALL" Or UCase$(modUtilities.SafeDictStr(rec, "status")) = sf Then
            If cf = "" Or cf = "all" Or LCase$(modUtilities.SafeDictStr(rec, "category")) = cf Then
                If Len(kw) = 0 Then
                    result.Add rec
                Else
                    hay = LCase$(modUtilities.SafeDictStr(rec, "inquiryRef") & " " & _
                                 modUtilities.SafeDictStr(rec, "fullName") & " " & _
                                 modUtilities.SafeDictStr(rec, "email") & " " & _
                                 modUtilities.SafeDictStr(rec, "contactNumber") & " " & _
                                 modUtilities.SafeDictStr(rec, "category") & " " & _
                                 modUtilities.SafeDictStr(rec, "subject") & " " & _
                                 modUtilities.SafeDictStr(rec, "status"))
                    If InStr(hay, kw) > 0 Then result.Add rec
                End If
            End If
        End If
    Next i

    Set ListInquiriesForStaff = result
End Function

Public Function GetInquiryByRef(ByVal inquiryRef As String, ByVal allowInternalNotes As Boolean) As Object
    Dim allItems As Collection
    Dim rec As Object

    If allowInternalNotes And Not modRoles.IsCurrentUserStaff() Then
        allowInternalNotes = False
    End If

    Set allItems = modDataStorage.LoadCollection(FILE_INQUIRIES)
    For Each rec In allItems
        If StrComp(modUtilities.SafeDictStr(rec, "inquiryRef"), Trim$(inquiryRef), vbTextCompare) = 0 Then
            If allowInternalNotes Then
                Set GetInquiryByRef = rec
            Else
                Set GetInquiryByRef = modUtilities.CloneRecordForGuest(rec)
            End If
            Exit Function
        End If
    Next rec
End Function

Public Function AddInquiryInternalNote(ByVal inquiryRef As String, ByVal noteText As String, _
                                       ByRef outError As String) As Boolean
    Dim items As Collection
    Dim rec As Object
    Dim target As Object
    Dim notesCol As Collection
    Dim noteObj As Object

    If Not modRoles.RequirePermission(PERM_REVIEW_INQ, "Add Inquiry Internal Note") Then
        outError = "Staff permission is required."
        Exit Function
    End If

    noteText = modUtilities.CleanText(noteText)
    If Not modValidation.IsRequiredFilled(noteText) Then
        outError = "Internal note cannot be empty."
        Exit Function
    End If

    Set items = modDataStorage.LoadCollection(FILE_INQUIRIES)
    For Each rec In items
        If StrComp(modUtilities.SafeDictStr(rec, "inquiryRef"), Trim$(inquiryRef), vbTextCompare) = 0 Then
            Set target = rec
            Exit For
        End If
    Next rec

    If target Is Nothing Then
        outError = "Inquiry " & inquiryRef & " was not found."
        Exit Function
    End If

    Set notesCol = modUtilities.SafeDictCol(target, "internalNotes")
    Set noteObj = modUtilities.NewDict()
    noteObj("author") = modAuthentication.GetCurrentUsername()
    noteObj("role") = modAuthentication.GetCurrentUserRole()
    noteObj("timestamp") = modUtilities.NowIso()
    noteObj("note") = noteText
    notesCol.Add noteObj
    Set target("internalNotes") = notesCol
    target("updatedAt") = modUtilities.NowIso()

    If Not modDataStorage.SaveCollection(FILE_INQUIRIES, items, True) Then
        outError = "Failed to persist internal note."
        Exit Function
    End If

    modAuditLogs.WriteAuditLog "INQUIRY_NOTE_ADDED", "INQUIRY", inquiryRef, "", "NOTE", Left$(noteText, 120)
    AddInquiryInternalNote = True
End Function

Public Function UpdateInquiryStatus(ByVal inquiryRef As String, ByVal newStatus As String, _
                                    ByVal reasonOrComment As String, ByRef outError As String) As Boolean
    Dim items As Collection
    Dim rec As Object
    Dim target As Object
    Dim oldStatus As String
    Dim targetStatus As String
    Dim reqPerm As String
    Dim transReason As String

    targetStatus = UCase$(Trim$(newStatus))
    reasonOrComment = modUtilities.CleanText(reasonOrComment)

    ' Role enforcement: Approve, Reject, and Close require Manager or Administrator
    Select Case targetStatus
        Case INQ_IN_REVIEW, INQ_NEED_INFO
            reqPerm = PERM_REVIEW_INQ
        Case INQ_APPROVED, INQ_REJECTED, INQ_CLOSED
            reqPerm = PERM_DECIDE_INQ
        Case Else
            outError = "Unsupported inquiry status: " & targetStatus
            Exit Function
    End Select

    If Not modRoles.RequirePermission(reqPerm, "Set Inquiry Status to " & targetStatus) Then
        outError = "You do not have permission to set inquiry status to " & targetStatus & "."
        Exit Function
    End If

    If targetStatus = INQ_REJECTED And Not modValidation.IsRequiredFilled(reasonOrComment) Then
        outError = "A rejection reason is required when rejecting an inquiry."
        Exit Function
    End If

    Set items = modDataStorage.LoadCollection(FILE_INQUIRIES)
    For Each rec In items
        If StrComp(modUtilities.SafeDictStr(rec, "inquiryRef"), Trim$(inquiryRef), vbTextCompare) = 0 Then
            Set target = rec
            Exit For
        End If
    Next rec

    If target Is Nothing Then
        outError = "Inquiry " & inquiryRef & " was not found."
        Exit Function
    End If

    oldStatus = UCase$(modUtilities.SafeDictStr(target, "status", INQ_NEW))
    If Not modValidation.IsValidInquiryTransition(oldStatus, targetStatus, transReason) Then
        outError = transReason
        Exit Function
    End If

    target("status") = targetStatus
    target("updatedAt") = modUtilities.NowIso()
    target("assignedTo") = modAuthentication.GetCurrentUsername()

    If targetStatus = INQ_APPROVED Or targetStatus = INQ_REJECTED Or targetStatus = INQ_CLOSED Or targetStatus = INQ_NEED_INFO Then
        target("decisionBy") = modAuthentication.GetCurrentUsername() & " (" & modAuthentication.GetCurrentUserRole() & ")"
        target("decisionAt") = modUtilities.NowIso()
        If Len(reasonOrComment) > 0 Then
            target("decisionReason") = reasonOrComment
        End If
    End If

    If Not modDataStorage.SaveCollection(FILE_INQUIRIES, items, True) Then
        outError = "Failed to save updated inquiry status."
        Exit Function
    End If

    modAuditLogs.WriteAuditLog "INQUIRY_STATUS_CHANGED", "INQUIRY", inquiryRef, oldStatus, targetStatus, reasonOrComment
    UpdateInquiryStatus = True
End Function

Public Function FormatInternalNotesText(ByVal rec As Object) As String
    Dim notesCol As Collection
    Dim nObj As Object
    Dim lines As String

    If Not modRoles.IsCurrentUserStaff() Then
        FormatInternalNotesText = ""
        Exit Function
    End If

    Set notesCol = modUtilities.SafeDictCol(rec, "internalNotes")
    If notesCol.Count = 0 Then
        FormatInternalNotesText = "(No internal notes yet)"
        Exit Function
    End If

    For Each nObj In notesCol
        lines = lines & "[" & modUtilities.SafeDictStr(nObj, "timestamp") & "] " & _
                modUtilities.SafeDictStr(nObj, "author") & " (" & modUtilities.SafeDictStr(nObj, "role") & "): " & _
                modUtilities.SafeDictStr(nObj, "note") & vbCrLf
    Next nObj
    FormatInternalNotesText = lines
End Function
