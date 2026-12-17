Attribute VB_Name = "modValidation"
Option Explicit

' =============================================================================
' Module: modValidation
' Purpose: Input validation, state-transition enforcement, payment safety
'          guards, and duplicate-submission prevention.
' =============================================================================

Private mLastSubmitKey As String
Private mLastSubmitTime As Date

Public Function IsRequiredFilled(ByVal valText As String) As Boolean
    IsRequiredFilled = (Len(Trim$(valText)) > 0)
End Function

Public Function IsValidEmail(ByVal emailText As String) As Boolean
    Dim s As String
    Dim atPos As Long
    Dim dotPos As Long
    Dim localPart As String
    Dim domainPart As String

    s = Trim$(emailText)
    If Len(s) < 5 Or Len(s) > 120 Then Exit Function
    If InStr(s, " ") > 0 Then Exit Function

    atPos = InStr(s, "@")
    If atPos < 2 Then Exit Function
    If InStr(atPos + 1, s, "@") > 0 Then Exit Function

    localPart = Left$(s, atPos - 1)
    domainPart = Mid$(s, atPos + 1)
    If Len(localPart) = 0 Or Len(domainPart) < 3 Then Exit Function

    dotPos = InStrRev(domainPart, ".")
    If dotPos < 2 Or dotPos >= Len(domainPart) - 1 Then Exit Function
    If Left$(domainPart, 1) = "." Or Right$(domainPart, 1) = "." Then Exit Function
    If InStr(s, "..") > 0 Then Exit Function

    IsValidEmail = True
End Function

Public Function IsValidContactNumber(ByVal contactText As String) As Boolean
    Dim s As String
    Dim i As Long
    Dim ch As String
    Dim digitCount As Long

    s = Trim$(contactText)
    If Len(s) = 0 Then Exit Function

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digitCount = digitCount + 1
        ElseIf ch = "+" Or ch = "-" Or ch = " " Or ch = "(" Or ch = ")" Then
            ' Allowed formatting character
        Else
            Exit Function
        End If
    Next i

    IsValidContactNumber = (digitCount >= 7 And digitCount <= 15)
End Function

Public Function IsValidUsername(ByVal uname As String) As Boolean
    Dim s As String
    Dim i As Long
    Dim ch As String

    s = Trim$(uname)
    If Len(s) < 3 Or Len(s) > 32 Then Exit Function

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not ((ch >= "a" And ch <= "z") Or (ch >= "A" And ch <= "Z") Or _
                (ch >= "0" And ch <= "9") Or ch = "." Or ch = "_" Or ch = "-") Then
            Exit Function
        End If
    Next i
    IsValidUsername = True
End Function

Public Function IsValidPassword(ByVal pwd As String) As Boolean
    IsValidPassword = (Len(pwd) >= 6 And Len(pwd) <= 64)
End Function

Public Function IsValidDateInput(ByVal dateText As String, ByVal requireTodayOrFuture As Boolean, Optional ByRef parsedDate As Date) As Boolean
    Dim s As String
    Dim dt As Date

    s = Trim$(dateText)
    If Len(s) < 6 Then Exit Function
    If Not IsDate(s) Then Exit Function

    dt = CDate(s)
    If Year(dt) < 2000 Or Year(dt) > 2100 Then Exit Function
    If requireTodayOrFuture And DateValue(dt) < Date Then Exit Function

    parsedDate = DateValue(dt)
    IsValidDateInput = True
End Function

Public Function IsValidPositiveInt(ByVal rawText As String, ByVal minVal As Long, ByVal maxVal As Long, Optional ByRef outVal As Long) As Boolean
    Dim s As String
    Dim d As Double

    s = Trim$(rawText)
    If Len(s) = 0 Or Not IsNumeric(s) Then Exit Function
    d = CDbl(s)
    If d <> Int(d) Then Exit Function
    If d < minVal Or d > maxVal Then Exit Function

    outVal = CLng(d)
    IsValidPositiveInt = True
End Function

Public Function IsValidNonNegativeAmount(ByVal rawText As String, Optional ByRef outAmt As Double) As Boolean
    Dim s As String
    s = Replace$(Replace$(Trim$(rawText), "PHP", ""), ",", "")
    s = Trim$(s)
    If Len(s) = 0 Or Not IsNumeric(s) Then Exit Function
    If CDbl(s) < 0# Then Exit Function
    outAmt = CDbl(s)
    IsValidNonNegativeAmount = True
End Function

Public Function IsValidPaymentMethod(ByVal methodName As String) As Boolean
    Select Case LCase$(Trim$(methodName))
        Case "gcash", "maya", "bank transfer", "cash"
            IsValidPaymentMethod = True
        Case Else
            IsValidPaymentMethod = False
    End Select
End Function

Public Function NormalizePaymentMethod(ByVal methodName As String) As String
    Select Case LCase$(Trim$(methodName))
        Case "gcash": NormalizePaymentMethod = PAY_METHOD_GCASH
        Case "maya": NormalizePaymentMethod = PAY_METHOD_MAYA
        Case "bank transfer": NormalizePaymentMethod = PAY_METHOD_BANK
        Case "cash": NormalizePaymentMethod = PAY_METHOD_CASH
        Case Else: NormalizePaymentMethod = Trim$(methodName)
    End Select
End Function

Public Function IsValidPaymentReference(ByVal refText As String, ByRef outReason As String) As Boolean
    Dim s As String
    Dim digitsOnly As String
    Dim i As Long
    Dim ch As String

    s = Trim$(refText)
    If Len(s) < 4 Or Len(s) > 40 Then
        outReason = "Transaction reference must be between 4 and 40 characters."
        Exit Function
    End If

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digitsOnly = digitsOnly & ch
        ElseIf Not ((ch >= "a" And ch <= "z") Or (ch >= "A" And ch <= "Z") Or ch = "-" Or ch = "_" Or ch = " ") Then
            outReason = "Transaction reference contains unsupported characters."
            Exit Function
        End If
    Next i

    ' Payment safety guard: block inputs that look like a raw 13-19 digit card PAN
    If Len(digitsOnly) >= 13 And Len(digitsOnly) <= 19 And Len(Replace$(Replace$(s, " ", ""), "-", "")) = Len(digitsOnly) Then
        outReason = "Do not enter real payment card numbers. Enter a demonstration transaction reference (for example, GCASH-2026-8841)."
        Exit Function
    End If

    IsValidPaymentReference = True
End Function

Public Function IsValidRole(ByVal roleCode As String) As Boolean
    Select Case UCase$(Trim$(roleCode))
        Case ROLE_GUEST, ROLE_FRONT_DESK, ROLE_MANAGER, ROLE_ADMIN
            IsValidRole = True
        Case Else
            IsValidRole = False
    End Select
End Function

Public Function IsValidInquiryTransition(ByVal currentStatus As String, ByVal targetStatus As String, ByRef outReason As String) As Boolean
    Dim curS As String
    Dim newS As String
    curS = UCase$(Trim$(currentStatus))
    newS = UCase$(Trim$(targetStatus))

    If curS = newS Then
        outReason = "Inquiry is already in status " & curS & "."
        Exit Function
    End If

    Select Case curS
        Case INQ_NEW
            If newS = INQ_IN_REVIEW Or newS = INQ_NEED_INFO Or newS = INQ_APPROVED Or newS = INQ_REJECTED Or newS = INQ_CLOSED Then
                IsValidInquiryTransition = True
            End If
        Case INQ_IN_REVIEW
            If newS = INQ_NEED_INFO Or newS = INQ_APPROVED Or newS = INQ_REJECTED Or newS = INQ_CLOSED Then
                IsValidInquiryTransition = True
            End If
        Case INQ_NEED_INFO
            If newS = INQ_IN_REVIEW Or newS = INQ_APPROVED Or newS = INQ_REJECTED Or newS = INQ_CLOSED Then
                IsValidInquiryTransition = True
            End If
        Case INQ_APPROVED
            If newS = INQ_CLOSED Then
                IsValidInquiryTransition = True
            Else
                outReason = "Approved inquiries can only be transitioned to CLOSED."
            End If
        Case INQ_REJECTED
            If newS = INQ_CLOSED Then
                IsValidInquiryTransition = True
            Else
                outReason = "Rejected inquiries cannot be approved or reopened; they can only be CLOSED."
            End If
        Case INQ_CLOSED
            outReason = "Closed inquiries cannot be modified."
        Case Else
            outReason = "Unrecognized inquiry status: " & curS
    End Select

    If Not IsValidInquiryTransition And Len(outReason) = 0 Then
        outReason = "Status transition from " & curS & " to " & newS & " is not allowed."
    End If
End Function

Public Function IsValidBookingTransition(ByVal currentStatus As String, ByVal targetStatus As String, ByRef outReason As String) As Boolean
    Dim curS As String
    Dim newS As String
    curS = UCase$(Trim$(currentStatus))
    newS = UCase$(Trim$(targetStatus))

    If curS = newS Then
        outReason = "Reservation is already in status " & curS & "."
        Exit Function
    End If

    Select Case curS
        Case RES_DRAFT
            If newS = RES_SUBMITTED Or newS = RES_CANCELLED Then IsValidBookingTransition = True
        Case RES_SUBMITTED
            If newS = RES_UNDER_REVIEW Or newS = RES_CONFIRMED Or newS = RES_REJECTED Or newS = RES_CANCELLED Then IsValidBookingTransition = True
        Case RES_UNDER_REVIEW
            If newS = RES_CONFIRMED Or newS = RES_REJECTED Or newS = RES_CANCELLED Then IsValidBookingTransition = True
        Case RES_CONFIRMED
            If newS = RES_CANCELLED Then
                IsValidBookingTransition = True
            Else
                outReason = "Confirmed reservations can only be CANCELLED."
            End If
        Case RES_REJECTED
            outReason = "Rejected reservations cannot be confirmed or modified."
        Case RES_CANCELLED
            outReason = "Cancelled reservations cannot be modified."
        Case Else
            outReason = "Unrecognized booking status: " & curS
    End Select

    If Not IsValidBookingTransition And Len(outReason) = 0 Then
        outReason = "Booking status transition from " & curS & " to " & newS & " is not allowed."
    End If
End Function

Public Function IsValidPaymentTransition(ByVal currentStatus As String, ByVal targetStatus As String, ByRef outReason As String) As Boolean
    Dim curS As String
    Dim newS As String
    curS = UCase$(Trim$(currentStatus))
    newS = UCase$(Trim$(targetStatus))

    If curS = newS Then
        outReason = "Payment is already in status " & curS & "."
        Exit Function
    End If

    Select Case curS
        Case PAY_UNPAID
            If newS = PAY_PENDING Or newS = PAY_FAILED Then IsValidPaymentTransition = True
        Case PAY_PENDING
            If newS = PAY_PAID Or newS = PAY_FAILED Then IsValidPaymentTransition = True
        Case PAY_PAID
            If newS = PAY_REFUNDED Then
                IsValidPaymentTransition = True
            Else
                outReason = "Paid transactions can only be transitioned to REFUNDED."
            End If
        Case PAY_FAILED
            If newS = PAY_PENDING Then
                IsValidPaymentTransition = True
            Else
                outReason = "Failed payment records require a new reference submission (PENDING VERIFICATION)."
            End If
        Case PAY_REFUNDED
            outReason = "Refunded payment records cannot be changed."
        Case Else
            outReason = "Unrecognized payment status: " & curS
    End Select

    If Not IsValidPaymentTransition And Len(outReason) = 0 Then
        outReason = "Payment transition from " & curS & " to " & newS & " is not allowed."
    End If
End Function

Public Function IsDuplicateRecentSubmission(ByVal fingerprint As String) As Boolean
    Dim elapsedSec As Long
    If Len(fingerprint) = 0 Then Exit Function
    If StrComp(mLastSubmitKey, fingerprint, vbTextCompare) = 0 Then
        elapsedSec = Abs(DateDiff("s", mLastSubmitTime, Now))
        If elapsedSec <= DUPLICATE_COOLDOWN_SECONDS Then
            IsDuplicateRecentSubmission = True
            Exit Function
        End If
    End If
    IsDuplicateRecentSubmission = False
End Function

Public Sub RecordSubmissionFingerprint(ByVal fingerprint As String)
    mLastSubmitKey = fingerprint
    mLastSubmitTime = Now
End Sub

Public Sub ClearSubmissionFingerprint()
    mLastSubmitKey = ""
    mLastSubmitTime = 0
End Sub
