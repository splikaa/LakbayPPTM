Attribute VB_Name = "modUtilities"
Option Explicit

' =============================================================================
' Module: modUtilities
' Purpose: Shared string, date, currency, dictionary, shape, demo password
'          hashing, and 32/64-bit safe UserForm window locking/centering helpers.
' =============================================================================

#If VBA7 Then
    Private Declare PtrSafe Function LV_FindWindowA Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Private Declare PtrSafe Function LV_GetSystemMenu Lib "user32" Alias "GetSystemMenu" (ByVal hWnd As LongPtr, ByVal bRevert As Long) As LongPtr
    Private Declare PtrSafe Function LV_DeleteMenu Lib "user32" Alias "DeleteMenu" (ByVal hMenu As LongPtr, ByVal nPosition As Long, ByVal wFlags As Long) As Long
    Private Declare PtrSafe Function LV_GetMenuState Lib "user32" Alias "GetMenuState" (ByVal hMenu As LongPtr, ByVal wID As Long, ByVal wFlags As Long) As Long
    Private Declare PtrSafe Function LV_DrawMenuBar Lib "user32" Alias "DrawMenuBar" (ByVal hWnd As LongPtr) As Long
#Else
    Private Declare Function LV_FindWindowA Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private Declare Function LV_GetSystemMenu Lib "user32" Alias "GetSystemMenu" (ByVal hWnd As Long, ByVal bRevert As Long) As Long
    Private Declare Function LV_DeleteMenu Lib "user32" Alias "DeleteMenu" (ByVal hMenu As Long, ByVal nPosition As Long, ByVal wFlags As Long) As Long
    Private Declare Function LV_GetMenuState Lib "user32" Alias "GetMenuState" (ByVal hMenu As Long, ByVal wID As Long, ByVal wFlags As Long) As Long
    Private Declare Function LV_DrawMenuBar Lib "user32" Alias "DrawMenuBar" (ByVal hWnd As Long) As Long
#End If

Private Const LV_SC_SIZE As Long = &HF000&
Private Const LV_SC_MOVE As Long = &HF010&
Private Const LV_SC_MINIMIZE As Long = &HF020&
Private Const LV_SC_MAXIMIZE As Long = &HF030&
Private Const LV_MF_BYCOMMAND As Long = &H0&

Public Function GetBasePath() As String
    Dim baseDir As String
    On Error Resume Next
    baseDir = ActivePresentation.Path
    On Error GoTo 0
    If Len(baseDir) = 0 Then
        baseDir = CurDir$
    End If
    If Right$(baseDir, 1) = "\" Then
        baseDir = Left$(baseDir, Len(baseDir) - 1)
    End If
    GetBasePath = baseDir
End Function

Public Function GetDataFolderPath() As String
    GetDataFolderPath = GetBasePath() & "\" & DATA_FOLDER_NAME
End Function

Public Function GetBackupFolderPath() As String
    GetBackupFolderPath = GetDataFolderPath() & "\" & BACKUP_FOLDER_NAME
End Function

Public Function GetReportsFolderPath() As String
    GetReportsFolderPath = GetDataFolderPath() & "\" & REPORTS_FOLDER_NAME
End Function

Public Sub EnsureFolderExists(ByVal folderPath As String)
    Dim fso As Object
    Dim parts() As String
    Dim curPath As String
    Dim i As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(folderPath) Then Exit Sub

    parts = Split(folderPath, "\")
    If UBound(parts) < 0 Then Exit Sub

    curPath = parts(0)
    For i = 1 To UBound(parts)
        curPath = curPath & "\" & parts(i)
        If Len(curPath) > 3 Then
            If Not fso.FolderExists(curPath) Then
                fso.CreateFolder curPath
            End If
        End If
    Next i
End Sub

Public Function NowIso() As String
    NowIso = Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Function

Public Function TodayIso() As String
    TodayIso = Format$(Date, "yyyy-mm-dd")
End Function

Public Function TimestampSlug() As String
    TimestampSlug = Format$(Now, "yyyymmdd_hhnnss")
End Function

Public Function FormatPhp(ByVal amount As Double) As String
    FormatPhp = "PHP " & Format$(amount, "#,##0.00")
End Function

Public Function FormatPhpWhole(ByVal amount As Double) As String
    If Abs(amount - Int(amount)) < 0.005 Then
        FormatPhpWhole = "PHP " & Format$(amount, "#,##0")
    Else
        FormatPhpWhole = FormatPhp(amount)
    End If
End Function

Public Function CleanText(ByVal rawText As String) As String
    Dim s As String
    s = Replace$(rawText, vbCrLf, vbLf)
    s = Replace$(s, vbCr, vbLf)
    CleanText = Trim$(s)
End Function

Public Function SingleLineText(ByVal rawText As String) As String
    Dim s As String
    s = CleanText(rawText)
    s = Replace$(s, vbLf, " ")
    Do While InStr(s, "  ") > 0
        s = Replace$(s, "  ", " ")
    Loop
    SingleLineText = s
End Function

Public Function PadLeft(ByVal valText As String, ByVal totalWidth As Long, Optional ByVal padChar As String = "0") As String
    If Len(valText) >= totalWidth Then
        PadLeft = valText
    Else
        PadLeft = String$(totalWidth - Len(valText), padChar) & valText
    End If
End Function

Public Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set NewDict = d
End Function

Public Function SafeDictStr(ByVal d As Object, ByVal key As String, Optional ByVal defaultVal As String = "") As String
    If d Is Nothing Then
        SafeDictStr = defaultVal
        Exit Function
    End If
    If d.Exists(key) Then
        If IsNull(d(key)) Or IsEmpty(d(key)) Then
            SafeDictStr = defaultVal
        ElseIf IsObject(d(key)) Then
            SafeDictStr = defaultVal
        Else
            SafeDictStr = CStr(d(key))
        End If
    Else
        SafeDictStr = defaultVal
    End If
End Function

Public Function SafeDictDbl(ByVal d As Object, ByVal key As String, Optional ByVal defaultVal As Double = 0#) As Double
    Dim v As String
    v = SafeDictStr(d, key, "")
    If IsNumeric(v) Then
        SafeDictDbl = CDbl(v)
    Else
        SafeDictDbl = defaultVal
    End If
End Function

Public Function SafeDictLng(ByVal d As Object, ByVal key As String, Optional ByVal defaultVal As Long = 0) As Long
    Dim v As String
    v = SafeDictStr(d, key, "")
    If IsNumeric(v) Then
        SafeDictLng = CLng(v)
    Else
        SafeDictLng = defaultVal
    End If
End Function

Public Function SafeDictBool(ByVal d As Object, ByVal key As String, Optional ByVal defaultVal As Boolean = False) As Boolean
    If d Is Nothing Then
        SafeDictBool = defaultVal
        Exit Function
    End If
    If d.Exists(key) Then
        If VarType(d(key)) = vbBoolean Then
            SafeDictBool = CBool(d(key))
        Else
            SafeDictBool = (LCase$(Trim$(CStr(d(key)))) = "true" Or Trim$(CStr(d(key))) = "1")
        End If
    Else
        SafeDictBool = defaultVal
    End If
End Function

Public Function SafeDictCol(ByVal d As Object, ByVal key As String) As Collection
    If Not d Is Nothing Then
        If d.Exists(key) Then
            If IsObject(d(key)) Then
                If TypeName(d(key)) = "Collection" Then
                    Set SafeDictCol = d(key)
                    Exit Function
                End If
            End If
        End If
    End If
    Set SafeDictCol = New Collection
End Function

Public Function CloneRecordForGuest(ByVal rec As Object) As Object
    ' Returns a safe copy of an inquiry or reservation record with internal
    ' staff notes completely omitted so customers never see staff-only notes.
    Dim copyRec As Object
    Dim k As Variant
    Set copyRec = NewDict()
    If rec Is Nothing Then
        Set CloneRecordForGuest = copyRec
        Exit Function
    End If
    For Each k In rec.Keys
        If LCase$(CStr(k)) <> "internalnotes" And LCase$(CStr(k)) <> "staffnote" Then
            If IsObject(rec(k)) Then
                Set copyRec(k) = rec(k)
            Else
                copyRec(k) = rec(k)
            End If
        End If
    Next k
    Set CloneRecordForGuest = copyRec
End Function

Public Function GenerateSalt() As String
    Const CHARS As String = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghjkmnpqrstuvwxyz23456789"
    Dim i As Long
    Dim res As String
    Randomize Timer
    For i = 1 To 12
        res = res & Mid$(CHARS, Int(Rnd() * Len(CHARS)) + 1, 1)
    Next i
    GenerateSalt = res
End Function

Public Function HashPasswordDemo(ByVal plainPassword As String, ByVal salt As String) As String
    ' Classroom-demonstration salted iterative hash (pure VBA, no plaintext storage).
    ' Note: Not a cryptographic production KDF such as bcrypt or Argon2.
    Dim payload As String
    Dim h1 As Double
    Dim h2 As Double
    Dim h3 As Double
    Dim h4 As Double
    Dim roundIdx As Long
    Dim i As Long
    Dim ch As Long
    Const MOD_P As Double = 2147483647#

    payload = salt & "|LV2026|" & plainPassword & "|" & StrReverse(salt)
    h1 = 5381#
    h2 = 216613626#
    h3 = 198491317#
    h4 = 6542989#

    For roundIdx = 1 To 32
        For i = 1 To Len(payload)
            ch = AscW(Mid$(payload, i, 1))
            h1 = (h1 * 33# + ch + roundIdx * 17#) - Int((h1 * 33# + ch + roundIdx * 17#) / MOD_P) * MOD_P
            h2 = (h2 * 131# + ch * (i + 3) + h1) - Int((h2 * 131# + ch * (i + 3) + h1) / MOD_P) * MOD_P
            h3 = (h3 * 65599# + ch + h2) - Int((h3 * 65599# + ch + h2) / MOD_P) * MOD_P
            h4 = (h4 * 37# + ch * 11# + h3) - Int((h4 * 37# + ch * 11# + h3) / MOD_P) * MOD_P
        Next i
    Next roundIdx

    HashPasswordDemo = "DEMO$" & _
        PadLeft(Hex$(CLng(h1)), 8, "0") & _
        PadLeft(Hex$(CLng(h2)), 8, "0") & _
        PadLeft(Hex$(CLng(h3)), 8, "0") & _
        PadLeft(Hex$(CLng(h4)), 8, "0")
End Function

Public Function VerifyPasswordDemo(ByVal plainPassword As String, ByVal salt As String, ByVal storedHash As String) As Boolean
    If Len(plainPassword) = 0 Or Len(storedHash) = 0 Then
        VerifyPasswordDemo = False
        Exit Function
    End If
    VerifyPasswordDemo = (StrComp(HashPasswordDemo(plainPassword, salt), storedHash, vbBinaryCompare) = 0)
End Function

Public Function FindShapeByName(ByVal sl As Slide, ByVal shapeName As String) As Shape
    Dim sh As Shape
    If sl Is Nothing Then Exit Function
    For Each sh In sl.Shapes
        If StrComp(sh.Name, shapeName, vbTextCompare) = 0 Then
            Set FindShapeByName = sh
            Exit Function
        End If
    Next sh
End Function

Public Sub SetShapeTextSafe(ByVal sl As Slide, ByVal shapeName As String, ByVal newText As String)
    Dim sh As Shape
    Set sh = FindShapeByName(sl, shapeName)
    If sh Is Nothing Then Exit Sub
    If sh.HasTextFrame Then
        sh.TextFrame.TextRange.Text = newText
    End If
End Sub

Public Function GetActiveXControl(ByVal sl As Slide, ByVal ctrlName As String) As Object
    Dim sh As Shape
    Set sh = FindShapeByName(sl, ctrlName)
    If sh Is Nothing Then Exit Function
    If sh.Type = msoOLEControlObject Then
        On Error Resume Next
        Set GetActiveXControl = sh.OLEFormat.Object
        On Error GoTo 0
    End If
End Function

Public Function EscapeCsvField(ByVal s As String) As String
    Dim cleaned As String
    cleaned = Replace$(s, """", """""")
    If InStr(cleaned, ",") > 0 Or InStr(cleaned, """") > 0 Or InStr(cleaned, vbCr) > 0 Or InStr(cleaned, vbLf) > 0 Then
        EscapeCsvField = """" & cleaned & """"
    Else
        EscapeCsvField = cleaned
    End If
End Function

Public Sub LogRuntimeError(ByVal procName As String, ByVal errNum As Long, ByVal errDesc As String)
    Dim logPath As String
    Dim ff As Integer
    On Error Resume Next
    EnsureFolderExists GetDataFolderPath()
    logPath = GetDataFolderPath() & "\error.log"
    ff = FreeFile
    Open logPath For Append As #ff
    Print #ff, NowIso() & " | " & procName & " | Err " & CStr(errNum) & ": " & errDesc
    Close #ff
    On Error GoTo 0
End Sub

Public Sub ShowErrorAlert(ByVal procName As String, ByVal errNum As Long, ByVal errDesc As String)
    LogRuntimeError procName, errNum, errDesc
    MsgBox "An error occurred in " & procName & "." & vbCrLf & vbCrLf & _
           "Details: " & errDesc & " (Code " & CStr(errNum) & ")", _
           vbExclamation, APP_NAME
End Sub

Public Function LockAndCenterUserForm(ByVal frm As Object) As Boolean
    Dim hostL As Single, hostT As Single, hostW As Single, hostH As Single
    Dim newL As Single, newT As Single
    #If VBA7 Then
        Dim hWnd As LongPtr
        Dim hMenu As LongPtr
    #Else
        Dim hWnd As Long
        Dim hMenu As Long
    #End If

    On Error Resume Next
    If frm Is Nothing Then Exit Function

    ' Center over active Slide Show window if running, otherwise over PowerPoint
    frm.StartUpPosition = 0
    If Application.SlideShowWindows.Count > 0 Then
        hostL = Application.SlideShowWindows(1).Left
        hostT = Application.SlideShowWindows(1).Top
        hostW = Application.SlideShowWindows(1).Width
        hostH = Application.SlideShowWindows(1).Height
    Else
        hostL = Application.Left
        hostT = Application.Top
        hostW = Application.Width
        hostH = Application.Height
    End If

    If hostW > 0 And hostH > 0 Then
        newL = hostL + (hostW - frm.Width) / 2!
        newT = hostT + (hostH - frm.Height) / 2!
        If newL < 8! Then newL = 8!
        If newT < 8! Then newT = 8!
        frm.Left = newL
        frm.Top = newT
    End If

    ' Remove Move, Size, Minimize, and Maximize from the UserForm system menu
    hWnd = LV_FindWindowA("ThunderDFrame", CStr(frm.Caption))
    If hWnd <> 0 Then
        hMenu = LV_GetSystemMenu(hWnd, 0)
        If hMenu <> 0 Then
            LV_DeleteMenu hMenu, LV_SC_MOVE, LV_MF_BYCOMMAND
            LV_DeleteMenu hMenu, LV_SC_SIZE, LV_MF_BYCOMMAND
            LV_DeleteMenu hMenu, LV_SC_MINIMIZE, LV_MF_BYCOMMAND
            LV_DeleteMenu hMenu, LV_SC_MAXIMIZE, LV_MF_BYCOMMAND
            LV_DrawMenuBar hWnd
            LockAndCenterUserForm = True
        End If
    End If
    On Error GoTo 0
End Function

Public Function IsUserFormMoveAndResizeLocked(ByVal frm As Object) As Boolean
    #If VBA7 Then
        Dim hWnd As LongPtr
        Dim hMenu As LongPtr
    #Else
        Dim hWnd As Long
        Dim hMenu As Long
    #End If
    On Error Resume Next
    If frm Is Nothing Then Exit Function
    hWnd = LV_FindWindowA("ThunderDFrame", CStr(frm.Caption))
    If hWnd = 0 Then Exit Function
    hMenu = LV_GetSystemMenu(hWnd, 0)
    If hMenu = 0 Then Exit Function
    ' GetMenuState returns -1 when the command has been removed from the system menu
    IsUserFormMoveAndResizeLocked = (LV_GetMenuState(hMenu, LV_SC_MOVE, LV_MF_BYCOMMAND) = -1) And _
                                    (LV_GetMenuState(hMenu, LV_SC_SIZE, LV_MF_BYCOMMAND) = -1)
    On Error GoTo 0
End Function
