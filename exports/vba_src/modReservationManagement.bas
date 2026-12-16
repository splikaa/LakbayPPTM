Attribute VB_Name = "modReservationManagement"
Option Explicit

' =============================================================================
' Module: modReservationManagement
' Purpose: Staff reservation queue search/filtering, verification, check-in/out,
'          internal notes, and role-enforced booking status transitions
'          (strictly decoupled from payment verification status).
' =============================================================================

Public Function ListReservationsForStaff(Optional ByVal categoryFilter As String = "ALL", _
                                         Optional ByVal bookingStatusFilter As String = "ALL", _
                                         Optional ByVal paymentStatusFilter As String = "ALL", _
                                         Optional ByVal searchKeyword As String = "") As Collection
    Dim allItems As Collection
    Dim result As New Collection
    Dim rec As Object
    Dim i As Long
    Dim cf As String, bf As String, pf As String, kw As String
    Dim hay As String

    If Not modRoles.RequirePermission(PERM_VIEW_RES_QUEUE, "View Reservation Queue") Then
        Set ListReservationsForStaff = result
        Exit Function
    End If

    Set allItems = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    cf = LCase$(Trim$(categoryFilter))
    bf = UCase$(Trim$(bookingStatusFilter))
    pf = UCase$(Trim$(paymentStatusFilter))
    kw = LCase$(Trim$(searchKeyword))

    For i = allItems.Count To 1 Step -1
        Set rec = allItems(i)
        If cf = "" Or cf = "all" Or LCase$(modUtilities.SafeDictStr(rec, "category")) = cf Then
            If bf = "" Or bf = "ALL" Or UCase$(modUtilities.SafeDictStr(rec, "bookingStatus")) = bf Then
                If pf = "" Or pf = "ALL" Or UCase$(modUtilities.SafeDictStr(rec, "paymentStatus")) = pf Then
                    If Len(kw) = 0 Then
                        result.Add rec
                    Else
                        hay = LCase$(modUtilities.SafeDictStr(rec, "reservationRef") & " " & _
                                     modUtilities.SafeDictStr(rec, "customerName") & " " & _
                                     modUtilities.SafeDictStr(rec, "email") & " " & _
                                     modUtilities.SafeDictStr(rec, "contactNumber") & " " & _
                                     modUtilities.SafeDictStr(rec, "category") & " " & _
                                     modUtilities.SafeDictStr(rec, "serviceTitle") & " " & _
                                     modUtilities.SafeDictStr(rec, "bookingStatus") & " " & _
                                     modUtilities.SafeDictStr(rec, "paymentStatus"))
                        If InStr(hay, kw) > 0 Then result.Add rec
                    End If
                End If
            End If
        End If
    Next i

    Set ListReservationsForStaff = result
End Function

Public Function UpdateReservationStatus(ByVal resRef As String, ByVal newBookingStatus As String, _
                                        ByVal reasonText As String, ByRef outError As String) As Boolean
    Dim items As Collection
    Dim rec As Object
    Dim target As Object
    Dim oldStatus As String
    Dim targetStatus As String
    Dim reqPerm As String
    Dim transReason As String

    targetStatus = UCase$(Trim$(newBookingStatus))
    reasonText = modUtilities.CleanText(reasonText)

    ' Role enforcement: Front Desk can mark UNDER REVIEW; Manager & Admin can Confirm / Reject / Cancel
    Select Case targetStatus
        Case RES_UNDER_REVIEW
            reqPerm = PERM_OPERATE_RES
        Case RES_CONFIRMED, RES_REJECTED, RES_CANCELLED
            reqPerm = PERM_DECIDE_RES
        Case Else
            outError = "Unsupported booking status: " & targetStatus
            Exit Function
    End Select

    If Not modRoles.RequirePermission(reqPerm, "Update Booking Status to " & targetStatus) Then
        outError = "Your role does not have permission to set booking status to " & targetStatus & "."
        Exit Function
    End If

    If targetStatus = RES_REJECTED And Not modValidation.IsRequiredFilled(reasonText) Then
        outError = "A reason is required when rejecting a reservation."
        Exit Function
    End If

    Set items = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    For Each rec In items
        If StrComp(modUtilities.SafeDictStr(rec, "reservationRef"), Trim$(resRef), vbTextCompare) = 0 Then
            Set target = rec
            Exit For
        End If
    Next rec

    If target Is Nothing Then
        outError = "Reservation " & resRef & " was not found."
        Exit Function
    End If

    oldStatus = UCase$(modUtilities.SafeDictStr(target, "bookingStatus", RES_SUBMITTED))
    If Not modValidation.IsValidBookingTransition(oldStatus, targetStatus, transReason) Then
        outError = transReason
        Exit Function
    End If

    target("bookingStatus") = targetStatus
    target("reviewedBy") = modAuthentication.GetCurrentUsername() & " (" & modAuthentication.GetCurrentUserRole() & ")"
    target("updatedAt") = modUtilities.NowIso()
    If Len(reasonText) > 0 Then target("decisionReason") = reasonText

    If Not modDataStorage.SaveCollection(FILE_RESERVATIONS, items, True) Then
        outError = "Failed to persist reservation update."
        Exit Function
    End If

    modAuditLogs.WriteAuditLog "RESERVATION_STATUS_CHANGED", "RESERVATION", resRef, oldStatus, targetStatus, reasonText
    UpdateReservationStatus = True
End Function

Public Function AddReservationInternalNote(ByVal resRef As String, ByVal noteText As String, _
                                           ByRef outError As String) As Boolean
    Dim items As Collection
    Dim rec As Object
    Dim target As Object
    Dim notesCol As Collection
    Dim noteObj As Object

    If Not modRoles.RequirePermission(PERM_OPERATE_RES, "Add Reservation Internal Note") Then
        outError = "Staff permission is required."
        Exit Function
    End If

    noteText = modUtilities.CleanText(noteText)
    If Not modValidation.IsRequiredFilled(noteText) Then
        outError = "Internal note cannot be empty."
        Exit Function
    End If

    Set items = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    For Each rec In items
        If StrComp(modUtilities.SafeDictStr(rec, "reservationRef"), Trim$(resRef), vbTextCompare) = 0 Then
            Set target = rec
            Exit For
        End If
    Next rec

    If target Is Nothing Then
        outError = "Reservation " & resRef & " was not found."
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

    If Not modDataStorage.SaveCollection(FILE_RESERVATIONS, items, True) Then
        outError = "Failed to save internal note."
        Exit Function
    End If

    modAuditLogs.WriteAuditLog "RESERVATION_NOTE_ADDED", "RESERVATION", resRef, "", "NOTE", Left$(noteText, 120)
    AddReservationInternalNote = True
End Function

Public Function RecordCheckInOut(ByVal resRef As String, ByVal checkAction As String, _
                                 ByRef outError As String) As Boolean
    Dim items As Collection
    Dim rec As Object
    Dim target As Object
    Dim act As String
    Dim oldVal As String

    If Not modRoles.RequirePermission(PERM_OPERATE_RES, "Record Guest Check-in / Check-out") Then
        outError = "Front Desk, Manager, or Administrator permission is required."
        Exit Function
    End If

    act = UCase$(Trim$(checkAction))
    Set items = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    For Each rec In items
        If StrComp(modUtilities.SafeDictStr(rec, "reservationRef"), Trim$(resRef), vbTextCompare) = 0 Then
            Set target = rec
            Exit For
        End If
    Next rec

    If target Is Nothing Then
        outError = "Reservation " & resRef & " was not found."
        Exit Function
    End If

    oldVal = modUtilities.SafeDictStr(target, "checkInStatus", "NOT CHECKED IN")
    If act = "CHECK_IN" Then
        target("checkInStatus") = "CHECKED IN"
        target("checkedInAt") = modUtilities.NowIso()
    ElseIf act = "CHECK_OUT" Then
        target("checkInStatus") = "CHECKED OUT"
        target("checkedOutAt") = modUtilities.NowIso()
    Else
        outError = "Invalid check-in action."
        Exit Function
    End If
    target("updatedAt") = modUtilities.NowIso()

    If Not modDataStorage.SaveCollection(FILE_RESERVATIONS, items, True) Then
        outError = "Could not persist check-in/check-out status."
        Exit Function
    End If

    modAuditLogs.WriteAuditLog "RESERVATION_" & act, "RESERVATION", resRef, oldVal, target("checkInStatus"), "Operational desk update"
    RecordCheckInOut = True
End Function
