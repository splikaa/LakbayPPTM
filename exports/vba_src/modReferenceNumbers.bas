Attribute VB_Name = "modReferenceNumbers"
Option Explicit

' =============================================================================
' Module: modReferenceNumbers
' Purpose: Collision-checked unique reference number generators for users,
'          inquiries, reservations, payments, and audit logs.
' =============================================================================

Public Function GenerateInquiryRef() As String
    Dim yr As String
    Dim items As Collection
    yr = Format$(Date, "yyyy")
    Set items = modDataStorage.LoadCollection(FILE_INQUIRIES)
    GenerateInquiryRef = NextUniquePrefixedId("LV-INQ-" & yr & "-", 4, items, "inquiryRef")
End Function

Public Function GenerateReservationRef() As String
    Dim yr As String
    Dim items As Collection
    yr = Format$(Date, "yyyy")
    Set items = modDataStorage.LoadCollection(FILE_RESERVATIONS)
    GenerateReservationRef = NextUniquePrefixedId("LV-RES-" & yr & "-", 4, items, "reservationRef")
End Function

Public Function GeneratePaymentRef() As String
    Dim yr As String
    Dim items As Collection
    yr = Format$(Date, "yyyy")
    Set items = modDataStorage.LoadCollection(FILE_PAYMENTS)
    GeneratePaymentRef = NextUniquePrefixedId("LV-PAY-" & yr & "-", 4, items, "paymentRef")
End Function

Public Function GenerateUserId() As String
    Dim items As Collection
    Set items = modDataStorage.LoadCollection(FILE_USERS)
    GenerateUserId = NextUniquePrefixedId("LV-USR-", 4, items, "userId")
End Function

Public Function GenerateAuditId() As String
    Dim items As Collection
    Set items = modDataStorage.LoadCollection(FILE_AUDIT_LOGS)
    GenerateAuditId = NextUniquePrefixedId("LV-AUD-", 6, items, "auditId")
End Function

Private Function NextUniquePrefixedId(ByVal prefix As String, ByVal padDigits As Long, ByVal items As Collection, ByVal idField As String) As String
    Dim maxSeq As Long
    Dim rec As Object
    Dim curId As String
    Dim suffix As String
    Dim seqNum As Long
    Dim candidate As String
    Dim used As Object

    Set used = modUtilities.NewDict()
    maxSeq = 0

    If Not items Is Nothing Then
        For Each rec In items
            curId = modUtilities.SafeDictStr(rec, idField, "")
            If Len(curId) > 0 Then
                used(curId) = True
                If StrComp(Left$(curId, Len(prefix)), prefix, vbTextCompare) = 0 Then
                    suffix = Mid$(curId, Len(prefix) + 1)
                    If IsNumeric(suffix) Then
                        seqNum = CLng(suffix)
                        If seqNum > maxSeq Then maxSeq = seqNum
                    End If
                End If
            End If
        Next rec
    End If

    Do
        maxSeq = maxSeq + 1
        candidate = prefix & modUtilities.PadLeft(CStr(maxSeq), padDigits, "0")
    Loop While used.Exists(candidate)

    NextUniquePrefixedId = candidate
End Function
