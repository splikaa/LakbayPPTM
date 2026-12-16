Attribute VB_Name = "modAuditLogs"
Option Explicit

' =============================================================================
' Module: modAuditLogs
' Purpose: Persistent append-only audit trail for authentication, inquiries,
'          reservations, payments, user/role management, settings, and denied
'          permission attempts.
' =============================================================================

Public Sub WriteAuditLog(ByVal actionName As String, ByVal entityType As String, _
                         ByVal entityId As String, Optional ByVal oldValue As String = "", _
                         Optional ByVal newValue As String = "", Optional ByVal details As String = "")
    Dim logs As Collection
    Dim entry As Object

    On Error GoTo ErrHandler
    Set logs = modDataStorage.LoadCollection(FILE_AUDIT_LOGS)
    Set entry = modUtilities.NewDict()

    entry("auditId") = modReferenceNumbers.GenerateAuditId()
    entry("timestamp") = modUtilities.NowIso()

    If modAuthentication.IsLoggedIn() Then
        entry("actorUserId") = modAuthentication.GetCurrentUserId()
        entry("actorUsername") = modAuthentication.GetCurrentUsername()
        entry("actorRole") = modAuthentication.GetCurrentUserRole()
    Else
        entry("actorUserId") = "PUBLIC"
        entry("actorUsername") = "anonymous"
        entry("actorRole") = "PUBLIC"
    End If

    entry("action") = UCase$(Trim$(actionName))
    entry("entityType") = UCase$(Trim$(entityType))
    entry("entityId") = Trim$(entityId)
    entry("oldValue") = oldValue
    entry("newValue") = newValue
    entry("details") = modUtilities.SingleLineText(details)

    logs.Add entry
    modDataStorage.SaveCollection FILE_AUDIT_LOGS, logs, False
    Exit Sub

ErrHandler:
    modUtilities.LogRuntimeError "modAuditLogs.WriteAuditLog", Err.Number, Err.Description
End Sub

Public Function GetAuditLogsForStaff(Optional ByVal roleFilter As String = "ALL", _
                                     Optional ByVal searchKeyword As String = "") As Collection
    Dim allLogs As Collection
    Dim filtered As New Collection
    Dim item As Object
    Dim kw As String
    Dim rf As String
    Dim hay As String

    If Not modRoles.RequirePermission(PERM_VIEW_AUDIT, "View Audit Logs") Then
        Set GetAuditLogsForStaff = filtered
        Exit Function
    End If

    Set allLogs = modDataStorage.LoadCollection(FILE_AUDIT_LOGS)
    kw = LCase$(Trim$(searchKeyword))
    rf = UCase$(Trim$(roleFilter))

    Dim i As Long
    For i = allLogs.Count To 1 Step -1
        Set item = allLogs(i)
        If rf = "" Or rf = "ALL" Or UCase$(modUtilities.SafeDictStr(item, "actorRole")) = rf Then
            If Len(kw) = 0 Then
                filtered.Add item
            Else
                hay = LCase$(modUtilities.SafeDictStr(item, "auditId") & " " & _
                             modUtilities.SafeDictStr(item, "actorUsername") & " " & _
                             modUtilities.SafeDictStr(item, "action") & " " & _
                             modUtilities.SafeDictStr(item, "entityType") & " " & _
                             modUtilities.SafeDictStr(item, "entityId") & " " & _
                             modUtilities.SafeDictStr(item, "details"))
                If InStr(hay, kw) > 0 Then
                    filtered.Add item
                End If
            End If
        End If
    Next i

    Set GetAuditLogsForStaff = filtered
End Function
