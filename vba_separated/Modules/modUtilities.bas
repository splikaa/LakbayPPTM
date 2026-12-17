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
    If sh.Visible <> msoTrue Then Exit Function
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

Public Sub SortStringArray(ByRef arr() As String)
    Dim lo As Long, hi As Long
    Dim i As Long, j As Long
    Dim tmp As String

    On Error GoTo Done
    lo = LBound(arr)
    hi = UBound(arr)
    If hi <= lo Then Exit Sub

    For i = lo To hi - 1
        For j = i + 1 To hi
            If StrComp(arr(i), arr(j), vbTextCompare) > 0 Then
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i
Done:
End Sub

Public Function FilterAndSortChoices(ByVal masterList As Variant, ByVal queryText As String) As Variant
    Dim q As String
    Dim qLen As Long
    Dim itm As Variant
    Dim sVal As String
    Dim allCol As New Collection
    Dim startsCol As New Collection
    Dim containsCol As New Collection
    Dim outArr() As String
    Dim startsArr() As String
    Dim containsArr() As String
    Dim idx As Long, k As Long

    q = Trim$(queryText)
    qLen = Len(q)

    If qLen = 0 Then
        For Each itm In masterList
            sVal = Trim$(CStr(itm))
            If Len(sVal) > 0 Then allCol.Add sVal
        Next itm
        If allCol.Count = 0 Then
            FilterAndSortChoices = Array()
            Exit Function
        End If
        ReDim outArr(0 To allCol.Count - 1)
        For k = 1 To allCol.Count
            outArr(k - 1) = CStr(allCol(k))
        Next k
        SortStringArray outArr
        FilterAndSortChoices = outArr
        Exit Function
    End If

    For Each itm In masterList
        sVal = Trim$(CStr(itm))
        If Len(sVal) > 0 Then
            If StrComp(Left$(sVal, qLen), q, vbTextCompare) = 0 Then
                startsCol.Add sVal
            ElseIf InStr(1, sVal, q, vbTextCompare) > 0 Then
                containsCol.Add sVal
            End If
        End If
    Next itm

    If startsCol.Count + containsCol.Count = 0 Then
        FilterAndSortChoices = Array()
        Exit Function
    End If

    ReDim outArr(0 To (startsCol.Count + containsCol.Count) - 1)
    idx = 0

    If startsCol.Count > 0 Then
        ReDim startsArr(0 To startsCol.Count - 1)
        For k = 1 To startsCol.Count
            startsArr(k - 1) = CStr(startsCol(k))
        Next k
        SortStringArray startsArr
        For k = LBound(startsArr) To UBound(startsArr)
            outArr(idx) = startsArr(k)
            idx = idx + 1
        Next k
    End If

    If containsCol.Count > 0 Then
        ReDim containsArr(0 To containsCol.Count - 1)
        For k = 1 To containsCol.Count
            containsArr(k - 1) = CStr(containsCol(k))
        Next k
        SortStringArray containsArr
        For k = LBound(containsArr) To UBound(containsArr)
            outArr(idx) = containsArr(k)
            idx = idx + 1
        Next k
    End If

    FilterAndSortChoices = outArr
End Function

Public Function ExtractAirportCode(ByVal airportLabel As String) As String
    Dim s As String
    Dim p1 As Long, p2 As Long
    Dim inner As String

    s = Trim$(airportLabel)
    If Len(s) = 0 Then Exit Function

    p1 = InStrRev(s, "(")
    p2 = InStrRev(s, ")")
    If p1 > 0 And p2 > p1 + 1 Then
        inner = UCase$(Trim$(Mid$(s, p1 + 1, p2 - p1 - 1)))
        If Len(inner) >= 2 And Len(inner) <= 4 Then
            ExtractAirportCode = inner
            Exit Function
        End If
    End If

    ExtractAirportCode = UCase$(Left$(s, 3))
End Function

Public Function FormatDisplayDate(ByVal isoDate As String) As String
    Dim s As String
    s = Trim$(isoDate)
    If Len(s) = 0 Then Exit Function
    If IsDate(s) Then
        FormatDisplayDate = Format$(CDate(s), "mmm d, yyyy")
    End If
End Function

Public Function ExtractCityName(ByVal placeLabel As String) As String
    Dim s As String
    Dim dashPos As Long
    Dim parenPos As Long

    s = Trim$(placeLabel)
    If Len(s) = 0 Then Exit Function

    dashPos = InStr(s, " - ")
    If dashPos > 1 Then
        ExtractCityName = Trim$(Left$(s, dashPos - 1))
        Exit Function
    End If

    parenPos = InStr(s, " (")
    If parenPos > 1 Then
        ExtractCityName = Trim$(Left$(s, parenPos - 1))
        Exit Function
    End If

    ExtractCityName = s
End Function

Public Function FormatShortPlaceLabel(ByVal placeLabel As String, Optional ByVal maxLen As Long = 34) As String
    Dim s As String
    Dim cityPart As String
    Dim portPart As String
    Dim codePart As String
    Dim p1 As Long, p2 As Long, dashPos As Long

    s = Trim$(placeLabel)
    If Len(s) <= maxLen Then
        FormatShortPlaceLabel = s
        Exit Function
    End If

    p1 = InStrRev(s, "(")
    p2 = InStrRev(s, ")")
    If p1 > 0 And p2 > p1 + 1 Then
        codePart = UCase$(Trim$(Mid$(s, p1 + 1, p2 - p1 - 1)))
        If Len(codePart) >= 2 And Len(codePart) <= 4 Then
            cityPart = ExtractCityName(s)
            s = cityPart & " (" & codePart & ")"
        End If
    End If

    If Len(s) > maxLen Then
        dashPos = InStr(s, " - ")
        If dashPos > 1 Then
            cityPart = Trim$(Left$(s, dashPos - 1))
            portPart = Trim$(Mid$(s, dashPos + 3))
            If StrComp(Left$(portPart, 8), "Port of ", vbTextCompare) = 0 Then
                s = portPart
            ElseIf Len(portPart) > Len(cityPart) And StrComp(Left$(portPart, Len(cityPart) + 1), cityPart & " ", vbTextCompare) = 0 Then
                s = portPart
            ElseIf Len(portPart) > 0 Then
                s = portPart
            End If
        End If
    End If

    If Len(s) > maxLen Then
        p1 = InStrRev(s, " (")
        If p1 > 1 Then
            s = Trim$(Left$(s, p1 - 1))
        End If
    End If

    If Len(s) > maxLen Then
        s = Left$(s, maxLen - 3) & "..."
    End If
    FormatShortPlaceLabel = s
End Function

Public Function GetAirlineAirportList() As Variant
    Dim arr(0 To 33) As String
    arr(0) = "Bacolod - Bacolod-Silay Airport (BCD)"
    arr(1) = "Bali / Denpasar - Ngurah Rai International Airport (DPS)"
    arr(2) = "Bangkok - Suvarnabhumi Airport (BKK)"
    arr(3) = "Butuan - Bancasi Airport (BXU)"
    arr(4) = "Cagayan de Oro - Laguindingan Airport (CGY)"
    arr(5) = "Camiguin - Camiguin Airport (CGM)"
    arr(6) = "Caticlan - Godofredo P. Ramos Airport (MPH)"
    arr(7) = "Cebu - Mactan-Cebu International Airport (CEB)"
    arr(8) = "Clark - Clark International Airport (CRK)"
    arr(9) = "Coron / Busuanga - Francisco B. Reyes Airport (USU)"
    arr(10) = "Cotabato - Awang Airport (CBO)"
    arr(11) = "Davao - Francisco Bangoy International Airport (DVO)"
    arr(12) = "Dipolog - Dipolog Airport (DPL)"
    arr(13) = "Dumaguete - Sibulan Airport (DGT)"
    arr(14) = "El Nido - Lio Airport (ENI)"
    arr(15) = "General Santos - General Santos International Airport (GES)"
    arr(16) = "Iloilo - Iloilo International Airport (ILO)"
    arr(17) = "Kalibo - Kalibo International Airport (KLO)"
    arr(18) = "Laoag - Laoag International Airport (LAO)"
    arr(19) = "Legazpi / Daraga - Bicol International Airport (DRP)"
    arr(20) = "Manila - Ninoy Aquino International Airport (MNL)"
    arr(21) = "Osaka - Kansai International Airport (KIX)"
    arr(22) = "Ozamiz - Labo Airport (OZC)"
    arr(23) = "Pagadian - Pagadian Airport (PAG)"
    arr(24) = "Puerto Princesa - Puerto Princesa International Airport (PPS)"
    arr(25) = "Santorini - Santorini National Airport (JTR)"
    arr(26) = "Seoul / Incheon - Incheon International Airport (ICN)"
    arr(27) = "Siargao - Sayak Airport (IAO)"
    arr(28) = "Singapore - Changi Airport (SIN)"
    arr(29) = "Surigao - Surigao Airport (SUG)"
    arr(30) = "Tacloban - Daniel Z. Romualdez Airport (TAC)"
    arr(31) = "Tagbilaran / Panglao - Bohol-Panglao International Airport (TAG)"
    arr(32) = "Tokyo / Narita - Narita International Airport (NRT)"
    arr(33) = "Zamboanga - Zamboanga International Airport (ZAM)"
    SortStringArray arr
    GetAirlineAirportList = arr
End Function

Public Function GetMaritimePortList() As Variant
    Dim arr(0 To 27) As String
    arr(0) = "Bacolod - BREDCO Port"
    arr(1) = "Batangas - Batangas International Port"
    arr(2) = "Butuan / Nasipit - Port of Nasipit"
    arr(3) = "Cagayan de Oro - Port of Cagayan de Oro (Macabalan)"
    arr(4) = "Calapan - Port of Calapan"
    arr(5) = "Camiguin - Benoni Port"
    arr(6) = "Caticlan - Caticlan Jetty Port (Boracay)"
    arr(7) = "Cebu - Pier 1"
    arr(8) = "Coron - Coron Port"
    arr(9) = "Cotabato - Polloc Port"
    arr(10) = "Davao - Sasa Port"
    arr(11) = "Dipolog / Dapitan - Pulauan Port"
    arr(12) = "Dumaguete - Port of Dumaguete"
    arr(13) = "El Nido - El Nido Port"
    arr(14) = "General Santos - Makar Wharf"
    arr(15) = "Iloilo - Port of Iloilo"
    arr(16) = "Kalibo / Dumaguit - Dumaguit Port"
    arr(17) = "Manila - Manila North Harbor (Pier 4)"
    arr(18) = "Ormoc - Port of Ormoc"
    arr(19) = "Ozamiz - Port of Ozamiz"
    arr(20) = "Pagadian - Port of Pagadian"
    arr(21) = "Puerto Princesa - Port of Puerto Princesa"
    arr(22) = "Siargao - Dapa Port"
    arr(23) = "Siquijor - Port of Siquijor"
    arr(24) = "Surigao - Port of Surigao"
    arr(25) = "Tacloban - Port of Tacloban"
    arr(26) = "Tagbilaran / Panglao - Port of Tagbilaran"
    arr(27) = "Zamboanga - Port of Zamboanga"
    SortStringArray arr
    GetMaritimePortList = arr
End Function

Public Function GetHotelDestinationList() As Variant
    Dim d As Object
    Dim defaults As Variant
    Dim itm As Variant
    Dim cat As Object
    Dim hotels As Collection
    Dim h As Object
    Dim loc As String
    Dim keysArr() As String
    Dim k As Variant
    Dim idx As Long

    Set d = NewDict()
    defaults = Array("Baguio, Benguet", "Bali, Indonesia", "Bangkok, Thailand", "Boracay, Aklan", _
                     "Camiguin", "Cebu City, Cebu", "Coron, Palawan", "Davao City, Davao", _
                     "El Nido, Palawan", "General Luna, Siargao", "Iloilo City, Iloilo", _
                     "Manila, Metro Manila", "Panglao, Bohol", "Puerto Princesa, Palawan", _
                     "Santorini, Greece", "Seoul, South Korea", "Singapore", _
                     "Tagaytay, Cavite", "Tokyo, Japan")
    For Each itm In defaults
        d(CStr(itm)) = True
    Next itm

    On Error Resume Next
    Set cat = modDataStorage.LoadObject(FILE_CATALOG)
    Set hotels = SafeDictCol(cat, "hotels")
    For Each h In hotels
        loc = Trim$(SafeDictStr(h, "location"))
        If Len(loc) > 0 Then d(loc) = True
    Next h
    On Error GoTo 0

    ReDim keysArr(0 To d.Count - 1)
    idx = 0
    For Each k In d.Keys
        keysArr(idx) = CStr(k)
        idx = idx + 1
    Next k
    SortStringArray keysArr
    GetHotelDestinationList = keysArr
End Function

Public Sub AttachInputBoxFocusHandlers(ByVal frm As Object, ByRef proxyCol As Collection)
    Set proxyCol = New Collection
    If frm Is Nothing Then Exit Sub
    BindFocusHandlersInContainer frm, proxyCol
End Sub

Private Sub BindFocusHandlersInContainer(ByVal container As Object, ByVal proxyCol As Collection)
    Dim c As Object
    Dim targetName As String
    Dim t As Object
    Dim p As clsInputBoxFocus

    On Error Resume Next
    For Each c In container.Controls
        If TypeName(c) = "Label" And Left$(c.Name, 6) = "lblBg_" Then
            targetName = Mid$(c.Name, 7)
            Set t = Nothing
            Set t = container.Controls(targetName)
            If Not t Is Nothing Then
                Set p = New clsInputBoxFocus
                Set p.BoxBg = c
                If TypeName(t) = "TextBox" Then
                    Set p.TargetTextBox = t
                    proxyCol.Add p
                ElseIf TypeName(t) = "ComboBox" Then
                    Set p.TargetComboBox = t
                    proxyCol.Add p
                End If
            End If
        ElseIf TypeName(c) = "Frame" Then
            BindFocusHandlersInContainer c, proxyCol
        End If
    Next c
    On Error GoTo 0
End Sub

Public Function FormatRoleBannerText() As String
    FormatRoleBannerText = modAuthentication.GetCurrentUsername() & "  |  " & _
                           modRoles.GetRoleDisplayName(modAuthentication.GetCurrentUserRole())
End Function
