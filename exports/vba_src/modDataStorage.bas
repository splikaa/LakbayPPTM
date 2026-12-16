Attribute VB_Name = "modDataStorage"
Option Explicit

' =============================================================================
' Module: modDataStorage
' Purpose: Persistent local UTF-8 JSON storage with atomic temp-file writes,
'          automatic timestamped backups, demo seeding, and pure-VBA JSON
'          parser/serializer (zero WinAPI calls; 32-bit and 64-bit safe).
'
' Architectural Limitation:
'   Local JSON storage is designed for a single-computer demonstration.
'   Simultaneous multi-computer staff access requires a shared database or
'   web backend outside standalone PowerPoint.
' =============================================================================

Private mJsonText As String
Private mJsonPos As Long
Private mJsonLen As Long

Public Function EnsureDataStoreInitialized() As Boolean
    On Error GoTo ErrHandler
    modUtilities.EnsureFolderExists modUtilities.GetDataFolderPath()
    modUtilities.EnsureFolderExists modUtilities.GetBackupFolderPath()
    modUtilities.EnsureFolderExists modUtilities.GetReportsFolderPath()

    If Not FileExists(GetStoreFilePath(FILE_USERS)) Then SeedDefaultUsers
    If Not FileExists(GetStoreFilePath(FILE_INQUIRIES)) Then SaveCollection FILE_INQUIRIES, New Collection, False
    If Not FileExists(GetStoreFilePath(FILE_RESERVATIONS)) Then SaveCollection FILE_RESERVATIONS, New Collection, False
    If Not FileExists(GetStoreFilePath(FILE_PAYMENTS)) Then SaveCollection FILE_PAYMENTS, New Collection, False
    If Not FileExists(GetStoreFilePath(FILE_AUDIT_LOGS)) Then SaveCollection FILE_AUDIT_LOGS, New Collection, False
    If Not FileExists(GetStoreFilePath(FILE_SETTINGS)) Then SeedDefaultSettings
    If Not FileExists(GetStoreFilePath(FILE_CATALOG)) Then SeedDefaultCatalog

    EnsureDataStoreInitialized = True
    Exit Function
ErrHandler:
    modUtilities.ShowErrorAlert "modDataStorage.EnsureDataStoreInitialized", Err.Number, Err.Description
    EnsureDataStoreInitialized = False
End Function

Public Function GetStoreFilePath(ByVal fileName As String) As String
    GetStoreFilePath = modUtilities.GetDataFolderPath() & "\" & fileName
End Function

Public Function FileExists(ByVal filePath As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExists = fso.FileExists(filePath)
End Function

Public Function LoadCollection(ByVal fileName As String) As Collection
    Dim fullPath As String
    Dim rawText As String
    Dim parsed As Variant

    On Error GoTo ErrHandler
    EnsureDataStoreInitialized
    fullPath = GetStoreFilePath(fileName)
    If Not FileExists(fullPath) Then
        Set LoadCollection = New Collection
        Exit Function
    End If

    rawText = ReadTextFileUtf8(fullPath)
    If Len(Trim$(rawText)) = 0 Then
        Set LoadCollection = New Collection
        Exit Function
    End If

    ParseJsonValue rawText, parsed
    If IsObject(parsed) Then
        If TypeName(parsed) = "Collection" Then
            Set LoadCollection = parsed
            Exit Function
        End If
    End If

    Err.Raise vbObjectError + 510, "modDataStorage.LoadCollection", _
              "Data file " & fileName & " is malformed (expected JSON array)."

ErrHandler:
    modUtilities.ShowErrorAlert "modDataStorage.LoadCollection(" & fileName & ")", Err.Number, Err.Description
    Set LoadCollection = New Collection
End Function

Public Function SaveCollection(ByVal fileName As String, ByVal items As Collection, Optional ByVal createBackup As Boolean = True) As Boolean
    Dim fullPath As String
    Dim jsonOut As String

    On Error GoTo ErrHandler
    modUtilities.EnsureFolderExists modUtilities.GetDataFolderPath()
    fullPath = GetStoreFilePath(fileName)

    If createBackup And FileExists(fullPath) Then
        BackupSingleFile fullPath, fileName
    End If

    jsonOut = SerializeJson(items, 0)
    WriteTextFileUtf8Atomic fullPath, jsonOut
    SaveCollection = True
    Exit Function

ErrHandler:
    modUtilities.ShowErrorAlert "modDataStorage.SaveCollection(" & fileName & ")", Err.Number, Err.Description
    SaveCollection = False
End Function

Public Function LoadObject(ByVal fileName As String) As Object
    Dim fullPath As String
    Dim rawText As String
    Dim parsed As Variant

    On Error GoTo ErrHandler
    EnsureDataStoreInitialized
    fullPath = GetStoreFilePath(fileName)
    If Not FileExists(fullPath) Then
        Set LoadObject = modUtilities.NewDict()
        Exit Function
    End If

    rawText = ReadTextFileUtf8(fullPath)
    If Len(Trim$(rawText)) = 0 Then
        Set LoadObject = modUtilities.NewDict()
        Exit Function
    End If

    ParseJsonValue rawText, parsed
    If IsObject(parsed) Then
        If TypeName(parsed) = "Dictionary" Then
            Set LoadObject = parsed
            Exit Function
        End If
    End If

    Err.Raise vbObjectError + 511, "modDataStorage.LoadObject", _
              "Data file " & fileName & " is malformed (expected JSON object)."

ErrHandler:
    modUtilities.ShowErrorAlert "modDataStorage.LoadObject(" & fileName & ")", Err.Number, Err.Description
    Set LoadObject = modUtilities.NewDict()
End Function

Public Function SaveObject(ByVal fileName As String, ByVal dictObj As Object, Optional ByVal createBackup As Boolean = True) As Boolean
    Dim fullPath As String
    Dim jsonOut As String

    On Error GoTo ErrHandler
    modUtilities.EnsureFolderExists modUtilities.GetDataFolderPath()
    fullPath = GetStoreFilePath(fileName)

    If createBackup And FileExists(fullPath) Then
        BackupSingleFile fullPath, fileName
    End If

    jsonOut = SerializeJson(dictObj, 0)
    WriteTextFileUtf8Atomic fullPath, jsonOut
    SaveObject = True
    Exit Function

ErrHandler:
    modUtilities.ShowErrorAlert "modDataStorage.SaveObject(" & fileName & ")", Err.Number, Err.Description
    SaveObject = False
End Function

Public Function CreateFullBackup(ByVal reasonTag As String) As String
    Dim fso As Object
    Dim destDir As String
    Dim files As Variant
    Dim f As Variant
    Dim srcPath As String

    On Error GoTo ErrHandler
    Set fso = CreateObject("Scripting.FileSystemObject")
    destDir = modUtilities.GetBackupFolderPath() & "\snapshot_" & modUtilities.TimestampSlug()
    If Len(Trim$(reasonTag)) > 0 Then
        destDir = destDir & "_" & Replace$(Trim$(reasonTag), " ", "_")
    End If
    modUtilities.EnsureFolderExists destDir

    files = Array(FILE_USERS, FILE_INQUIRIES, FILE_RESERVATIONS, FILE_PAYMENTS, FILE_AUDIT_LOGS, FILE_SETTINGS, FILE_CATALOG)
    For Each f In files
        srcPath = GetStoreFilePath(CStr(f))
        If fso.FileExists(srcPath) Then
            fso.CopyFile srcPath, destDir & "\" & CStr(f), True
        End If
    Next f

    CreateFullBackup = destDir
    Exit Function
ErrHandler:
    modUtilities.LogRuntimeError "modDataStorage.CreateFullBackup", Err.Number, Err.Description
    CreateFullBackup = ""
End Function

Private Sub BackupSingleFile(ByVal fullPath As String, ByVal fileName As String)
    Dim fso As Object
    Dim baseName As String
    Dim bakPath As String
    Dim folder As Object
    Dim fl As Object
    Dim matching As Collection
    Dim oldestFile As Object
    Dim oldestDate As Date

    On Error Resume Next
    modUtilities.EnsureFolderExists modUtilities.GetBackupFolderPath()
    Set fso = CreateObject("Scripting.FileSystemObject")
    baseName = Replace$(fileName, ".json", "")
    bakPath = modUtilities.GetBackupFolderPath() & "\" & baseName & "_" & modUtilities.TimestampSlug() & ".json"
    fso.CopyFile fullPath, bakPath, True

    ' Keep at most 12 rolling backups per data file
    Set folder = fso.GetFolder(modUtilities.GetBackupFolderPath())
    Set matching = New Collection
    For Each fl In folder.Files
        If LCase$(Left$(fl.Name, Len(baseName) + 1)) = LCase$(baseName & "_") Then
            matching.Add fl
        End If
    Next fl
    Do While matching.Count > 12
        oldestDate = Now + 1
        Set oldestFile = Nothing
        For Each fl In matching
            If fl.DateLastModified < oldestDate Then
                oldestDate = fl.DateLastModified
                Set oldestFile = fl
            End If
        Next fl
        If oldestFile Is Nothing Then Exit Do
        oldestFile.Delete True
        Set matching = New Collection
        For Each fl In folder.Files
            If LCase$(Left$(fl.Name, Len(baseName) + 1)) = LCase$(baseName & "_") Then
                matching.Add fl
            End If
        Next fl
    Loop
    On Error GoTo 0
End Sub

Public Function ExportTextFileUtf8(ByVal filePath As String, ByVal textContent As String) As Boolean
    On Error GoTo ErrHandler
    WriteTextFileUtf8Atomic filePath, textContent
    ExportTextFileUtf8 = True
    Exit Function
ErrHandler:
    modUtilities.ShowErrorAlert "modDataStorage.ExportTextFileUtf8", Err.Number, Err.Description
    ExportTextFileUtf8 = False
End Function

' =============================================================================
' UTF-8 File I/O (ADODB.Stream, atomic temp-file swap)
' =============================================================================
Public Function ReadTextFileUtf8(ByVal filePath As String) As String
    Dim stm As Object
    Dim content As String

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2 ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile filePath
    content = stm.ReadText(-1)
    stm.Close

    ' Strip UTF-8 BOM if present
    If Len(content) > 0 Then
        If AscW(Left$(content, 1)) = &HFEFF Then
            content = Mid$(content, 2)
        End If
    End If
    ReadTextFileUtf8 = content
End Function

Private Sub WriteTextFileUtf8Atomic(ByVal filePath As String, ByVal content As String)
    Dim fso As Object
    Dim tmpPath As String
    Dim txtStream As Object
    Dim binStream As Object

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(filePath) Then
        If (GetAttr(filePath) And vbReadOnly) <> 0 Then
            Err.Raise vbObjectError + 520, "modDataStorage.WriteTextFileUtf8Atomic", _
                      "Target file is read-only: " & filePath
        End If
    End If

    tmpPath = filePath & ".tmp"

    Set txtStream = CreateObject("ADODB.Stream")
    txtStream.Type = 2 ' adTypeText
    txtStream.Charset = "utf-8"
    txtStream.Open
    txtStream.WriteText content
    txtStream.Position = 3 ' Skip 3-byte UTF-8 BOM

    Set binStream = CreateObject("ADODB.Stream")
    binStream.Type = 1 ' adTypeBinary
    binStream.Open
    txtStream.CopyTo binStream
    txtStream.Close

    binStream.SaveToFile tmpPath, 2 ' adSaveCreateOverWrite
    binStream.Close

    If fso.FileExists(filePath) Then
        fso.DeleteFile filePath, True
    End If
    fso.MoveFile tmpPath, filePath
End Sub

' =============================================================================
' Default Demonstration Data Seeding
' =============================================================================
Private Sub SeedDefaultUsers()
    Dim users As New Collection
    users.Add MakeSeedUser("LV-USR-0001", "System Administrator (Demo)", "admin@lakbayvoyage.example", "09920298190", "admin", "Admin@123", ROLE_ADMIN)
    users.Add MakeSeedUser("LV-USR-0002", "Operations Manager (Demo)", "manager@lakbayvoyage.example", "09920298191", "manager", "Manager@123", ROLE_MANAGER)
    users.Add MakeSeedUser("LV-USR-0003", "Front Desk Staff (Demo)", "frontdesk@lakbayvoyage.example", "09920298192", "frontdesk", "Staff@123", ROLE_FRONT_DESK)
    users.Add MakeSeedUser("LV-USR-0004", "Juan Dela Cruz (Sample Guest)", "juan.dela@example.com", "09171234567", "juan.dela", "Guest@123", ROLE_GUEST)
    SaveCollection FILE_USERS, users, False
End Sub

Private Function MakeSeedUser(ByVal uid As String, ByVal fullName As String, ByVal email As String, _
                              ByVal contact As String, ByVal uname As String, ByVal pwd As String, ByVal roleCode As String) As Object
    Dim u As Object
    Dim salt As String
    Set u = modUtilities.NewDict()
    salt = modUtilities.GenerateSalt()
    u("userId") = uid
    u("fullName") = fullName
    u("email") = email
    u("contactNumber") = contact
    u("username") = uname
    u("salt") = salt
    u("passwordHash") = modUtilities.HashPasswordDemo(pwd, salt)
    u("role") = roleCode
    u("isActive") = True
    u("isDemoAccount") = True
    u("createdAt") = modUtilities.NowIso()
    u("updatedAt") = modUtilities.NowIso()
    Set MakeSeedUser = u
End Function

Private Sub SeedDefaultSettings()
    Dim s As Object
    Set s = modUtilities.NewDict()
    s("companyName") = "Lakbay Voyage Travel and Tours"
    s("contactEmail") = "lakbayvoyage@gmail.com"
    s("contactPhone") = "09920298194"
    s("officeAddress") = "Hayes Street, Cagayan de Oro"
    s("officeHours") = "Mon to Sat, 8:00 AM to 6:00 PM"
    s("currency") = "PHP"
    s("defaultTaxRatePercent") = 5
    s("autoBackupEnabled") = True
    s("paymentModeNotice") = "Demonstration Simulation Only - Never enter real card numbers, CVVs, PINs, or OTPs."
    s("updatedAt") = modUtilities.NowIso()
    SaveObject FILE_SETTINGS, s, False
End Sub

Private Sub SeedDefaultCatalog()
    Dim cat As Object
    Dim hotels As New Collection
    Dim flights As New Collection
    Dim vessels As New Collection

    Set cat = modUtilities.NewDict()

    ' Sample Partner Hotels
    hotels.Add MakeHotelItem("HTL-001", "Boracay Horizon Beach Resort", "Boracay, Aklan", "Deluxe Ocean View", 4800, "Breakfast included, beachfront pool, airport shuttle")
    hotels.Add MakeHotelItem("HTL-002", "El Nido Lagoon Suites", "El Nido, Palawan", "Lagoon Garden Villa", 6200, "Daily breakfast, kayak access, tour desk")
    hotels.Add MakeHotelItem("HTL-003", "Bohol Panglao Palm Retreat", "Panglao, Bohol", "Superior Poolside Room", 3900, "Daily breakfast, Panglao beach shuttle, Wi-Fi")
    hotels.Add MakeHotelItem("HTL-004", "Cebu Bayfront Grand Hotel", "Cebu City, Cebu", "Executive City Suite", 3400, "City center access, breakfast buffet, fitness lounge")
    hotels.Add MakeHotelItem("HTL-005", "Siargao Cloud Horizon Villas", "General Luna, Siargao", "Surfside Loft", 4500, "Board storage, daily breakfast, motorbike rental desk")

    ' Sample Partner Flights (aligned with Slides 39-40)
    flights.Add MakeFlightItem("FLT-SA101", "Sampaguita Air", "SA 101", "Manila (MNL)", "Cebu (CEB)", "06:30", "08:00", "1h 30m Direct", 3450, 350)
    flights.Add MakeFlightItem("FLT-IW205", "Island Wings", "IW 205", "Manila (MNL)", "Cebu (CEB)", "10:15", "11:50", "1h 35m Direct", 2980, 320)
    flights.Add MakeFlightItem("FLT-PP330", "Pearl Pacific", "PP 330", "Manila (MNL)", "Cebu (CEB)", "15:40", "17:10", "1h 30m Direct", 3890, 380)

    ' Sample Partner Vessels (aligned with Slides 45-46)
    vessels.Add MakeVesselItem("VSL-001", "MV Sample Voyager", "Tourist Class", "Cebu Port", "Tagbilaran Port", "06:00", "08:00", "2h 00m", 650, 50)
    vessels.Add MakeVesselItem("VSL-002", "MV Dagat Demo", "Tourist Class", "Cebu Port", "Tagbilaran Port", "09:30", "11:40", "2h 10m", 720, 50)
    vessels.Add MakeVesselItem("VSL-003", "MV Pearl Sample", "Business Class", "Cebu Port", "Tagbilaran Port", "14:00", "16:00", "2h 00m", 890, 60)

    Set cat("hotels") = hotels
    Set cat("flights") = flights
    Set cat("vessels") = vessels
    cat("updatedAt") = modUtilities.NowIso()

    SaveObject FILE_CATALOG, cat, False
End Sub

Private Function MakeHotelItem(ByVal id As String, ByVal hotelName As String, ByVal location As String, _
                               ByVal roomType As String, ByVal ratePerNight As Double, ByVal amenities As String) As Object
    Dim d As Object
    Set d = modUtilities.NewDict()
    d("id") = id
    d("name") = hotelName
    d("location") = location
    d("roomType") = roomType
    d("ratePerNight") = ratePerNight
    d("amenities") = amenities
    Set MakeHotelItem = d
End Function

Private Function MakeFlightItem(ByVal id As String, ByVal airline As String, ByVal flightNo As String, _
                                ByVal origin As String, ByVal dest As String, ByVal depTime As String, _
                                ByVal arrTime As String, ByVal duration As String, ByVal baseFare As Double, ByVal taxFee As Double) As Object
    Dim d As Object
    Set d = modUtilities.NewDict()
    d("id") = id
    d("airline") = airline
    d("flightNo") = flightNo
    d("origin") = origin
    d("destination") = dest
    d("departureTime") = depTime
    d("arrivalTime") = arrTime
    d("duration") = duration
    d("baseFare") = baseFare
    d("taxesFees") = taxFee
    Set MakeFlightItem = d
End Function

Private Function MakeVesselItem(ByVal id As String, ByVal vesselName As String, ByVal cabinClass As String, _
                                ByVal depPort As String, ByVal arrPort As String, ByVal depTime As String, _
                                ByVal arrTime As String, ByVal duration As String, ByVal baseFare As Double, ByVal taxFee As Double) As Object
    Dim d As Object
    Set d = modUtilities.NewDict()
    d("id") = id
    d("vesselName") = vesselName
    d("cabinClass") = cabinClass
    d("departurePort") = depPort
    d("arrivalPort") = arrPort
    d("departureTime") = depTime
    d("arrivalTime") = arrTime
    d("duration") = duration
    d("baseFare") = baseFare
    d("taxesFees") = taxFee
    Set MakeVesselItem = d
End Function

' =============================================================================
' Pure-VBA JSON Serializer (Pretty Printed)
' =============================================================================
Public Function SerializeJson(ByVal val As Variant, ByVal indentLevel As Long) As String
    Dim pad As String
    Dim padInner As String
    Dim parts() As String
    Dim idx As Long
    Dim k As Variant
    Dim item As Variant

    pad = String$(indentLevel * 2, " ")
    padInner = String$((indentLevel + 1) * 2, " ")

    If IsNull(val) Or IsEmpty(val) Then
        SerializeJson = "null"
    ElseIf VarType(val) = vbBoolean Then
        SerializeJson = IIf(CBool(val), "true", "false")
    ElseIf IsObject(val) Then
        If val Is Nothing Then
            SerializeJson = "null"
        ElseIf TypeName(val) = "Dictionary" Then
            If val.Count = 0 Then
                SerializeJson = "{}"
            Else
                ReDim parts(0 To val.Count - 1)
                idx = 0
                For Each k In val.Keys
                    parts(idx) = padInner & """" & EscapeJsonString(CStr(k)) & """: " & SerializeJson(val(k), indentLevel + 1)
                    idx = idx + 1
                Next k
                SerializeJson = "{" & vbCrLf & Join(parts, "," & vbCrLf) & vbCrLf & pad & "}"
            End If
        ElseIf TypeName(val) = "Collection" Then
            If val.Count = 0 Then
                SerializeJson = "[]"
            Else
                ReDim parts(0 To val.Count - 1)
                idx = 0
                For Each item In val
                    parts(idx) = padInner & SerializeJson(item, indentLevel + 1)
                    idx = idx + 1
                Next item
                SerializeJson = "[" & vbCrLf & Join(parts, "," & vbCrLf) & vbCrLf & pad & "]"
            End If
        Else
            SerializeJson = """" & EscapeJsonString(TypeName(val)) & """"
        End If
    ElseIf VarType(val) = vbString Then
        SerializeJson = """" & EscapeJsonString(CStr(val)) & """"
    ElseIf IsNumeric(val) Then
        SerializeJson = Replace$(Trim$(Str$(val)), ",", ".")
        If Left$(SerializeJson, 1) = "." Then SerializeJson = "0" & SerializeJson
        If Left$(SerializeJson, 2) = "-." Then SerializeJson = "-0" & Mid$(SerializeJson, 2)
    Else
        SerializeJson = """" & EscapeJsonString(CStr(val)) & """"
    End If
End Function

Private Function EscapeJsonString(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim outParts() As String
    Dim n As Long

    n = Len(s)
    If n = 0 Then
        EscapeJsonString = ""
        Exit Function
    End If
    ReDim outParts(1 To n)

    For i = 1 To n
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        Select Case ch
            Case """": outParts(i) = "\"""
            Case "\": outParts(i) = "\\"
            Case vbCr: outParts(i) = "\r"
            Case vbLf: outParts(i) = "\n"
            Case vbTab: outParts(i) = "\t"
            Case Chr$(8): outParts(i) = "\b"
            Case Chr$(12): outParts(i) = "\f"
            Case Else
                If code < 32 Then
                    outParts(i) = "\u" & modUtilities.PadLeft(Hex$(code), 4, "0")
                Else
                    outParts(i) = ch
                End If
        End Select
    Next i
    EscapeJsonString = Join(outParts, "")
End Function

' =============================================================================
' Pure-VBA Recursive Descent JSON Parser
' =============================================================================
Public Sub ParseJsonValue(ByVal jsonText As String, ByRef outVal As Variant)
    mJsonText = jsonText
    mJsonPos = 1
    mJsonLen = Len(jsonText)
    SkipWhitespace
    ReadAnyValue outVal
End Sub

Private Sub SkipWhitespace()
    Dim ch As String
    Do While mJsonPos <= mJsonLen
        ch = Mid$(mJsonText, mJsonPos, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
            mJsonPos = mJsonPos + 1
        Else
            Exit Do
        End If
    Loop
End Sub

Private Sub ReadAnyValue(ByRef outVal As Variant)
    Dim ch As String
    SkipWhitespace
    If mJsonPos > mJsonLen Then
        outVal = Null
        Exit Sub
    End If

    ch = Mid$(mJsonText, mJsonPos, 1)
    Select Case ch
        Case "{"
            Set outVal = ReadJsonObject()
        Case "["
            Set outVal = ReadJsonArray()
        Case """"
            outVal = ReadJsonString()
        Case "t", "T"
            If LCase$(Mid$(mJsonText, mJsonPos, 4)) = "true" Then
                mJsonPos = mJsonPos + 4
                outVal = True
            Else
                Err.Raise vbObjectError + 530, "ParseJson", "Invalid literal near pos " & CStr(mJsonPos)
            End If
        Case "f", "F"
            If LCase$(Mid$(mJsonText, mJsonPos, 5)) = "false" Then
                mJsonPos = mJsonPos + 5
                outVal = False
            Else
                Err.Raise vbObjectError + 531, "ParseJson", "Invalid literal near pos " & CStr(mJsonPos)
            End If
        Case "n", "N"
            If LCase$(Mid$(mJsonText, mJsonPos, 4)) = "null" Then
                mJsonPos = mJsonPos + 4
                outVal = Null
            Else
                Err.Raise vbObjectError + 532, "ParseJson", "Invalid literal near pos " & CStr(mJsonPos)
            End If
        Case "-", "0" To "9"
            outVal = ReadJsonNumber()
        Case Else
            Err.Raise vbObjectError + 533, "ParseJson", "Unexpected character '" & ch & "' at pos " & CStr(mJsonPos)
    End Select
End Sub

Private Function ReadJsonObject() As Object
    Dim dict As Object
    Dim key As String
    Dim val As Variant
    Dim ch As String

    Set dict = modUtilities.NewDict()
    mJsonPos = mJsonPos + 1 ' skip {
    SkipWhitespace

    If mJsonPos <= mJsonLen And Mid$(mJsonText, mJsonPos, 1) = "}" Then
        mJsonPos = mJsonPos + 1
        Set ReadJsonObject = dict
        Exit Function
    End If

    Do While mJsonPos <= mJsonLen
        SkipWhitespace
        key = ReadJsonString()
        SkipWhitespace
        If Mid$(mJsonText, mJsonPos, 1) <> ":" Then
            Err.Raise vbObjectError + 534, "ParseJson", "Expected ':' at pos " & CStr(mJsonPos)
        End If
        mJsonPos = mJsonPos + 1
        ReadAnyValue val
        If IsObject(val) Then
            Set dict(key) = val
        Else
            dict(key) = val
        End If
        SkipWhitespace
        If mJsonPos > mJsonLen Then Exit Do
        ch = Mid$(mJsonText, mJsonPos, 1)
        If ch = "," Then
            mJsonPos = mJsonPos + 1
        ElseIf ch = "}" Then
            mJsonPos = mJsonPos + 1
            Exit Do
        Else
            Err.Raise vbObjectError + 535, "ParseJson", "Expected ',' or '}' at pos " & CStr(mJsonPos)
        End If
    Loop

    Set ReadJsonObject = dict
End Function

Private Function ReadJsonArray() As Collection
    Dim col As New Collection
    Dim val As Variant
    Dim ch As String

    mJsonPos = mJsonPos + 1 ' skip [
    SkipWhitespace

    If mJsonPos <= mJsonLen And Mid$(mJsonText, mJsonPos, 1) = "]" Then
        mJsonPos = mJsonPos + 1
        Set ReadJsonArray = col
        Exit Function
    End If

    Do While mJsonPos <= mJsonLen
        ReadAnyValue val
        col.Add val
        SkipWhitespace
        If mJsonPos > mJsonLen Then Exit Do
        ch = Mid$(mJsonText, mJsonPos, 1)
        If ch = "," Then
            mJsonPos = mJsonPos + 1
        ElseIf ch = "]" Then
            mJsonPos = mJsonPos + 1
            Exit Do
        Else
            Err.Raise vbObjectError + 536, "ParseJson", "Expected ',' or ']' at pos " & CStr(mJsonPos)
        End If
    Loop

    Set ReadJsonArray = col
End Function

Private Function ReadJsonString() As String
    Dim startPos As Long
    Dim ch As String
    Dim esc As String
    Dim hex4 As String
    Dim sb As String

    If Mid$(mJsonText, mJsonPos, 1) <> """" Then
        Err.Raise vbObjectError + 537, "ParseJson", "Expected quote at pos " & CStr(mJsonPos)
    End If
    mJsonPos = mJsonPos + 1
    startPos = mJsonPos

    Do While mJsonPos <= mJsonLen
        ch = Mid$(mJsonText, mJsonPos, 1)
        If ch = """" Then
            sb = sb & Mid$(mJsonText, startPos, mJsonPos - startPos)
            mJsonPos = mJsonPos + 1
            ReadJsonString = sb
            Exit Function
        ElseIf ch = "\" Then
            sb = sb & Mid$(mJsonText, startPos, mJsonPos - startPos)
            mJsonPos = mJsonPos + 1
            If mJsonPos > mJsonLen Then Exit Do
            esc = Mid$(mJsonText, mJsonPos, 1)
            Select Case esc
                Case """": sb = sb & """"
                Case "\": sb = sb & "\"
                Case "/": sb = sb & "/"
                Case "b": sb = sb & Chr$(8)
                Case "f": sb = sb & Chr$(12)
                Case "n": sb = sb & vbLf
                Case "r": sb = sb & vbCr
                Case "t": sb = sb & vbTab
                Case "u"
                    hex4 = Mid$(mJsonText, mJsonPos + 1, 4)
                    sb = sb & ChrW$(CLng("&H" & hex4))
                    mJsonPos = mJsonPos + 4
                Case Else
                    sb = sb & esc
            End Select
            mJsonPos = mJsonPos + 1
            startPos = mJsonPos
        Else
            mJsonPos = mJsonPos + 1
        End If
    Loop

    Err.Raise vbObjectError + 538, "ParseJson", "Unterminated JSON string."
End Function

Private Function ReadJsonNumber() As Double
    Dim startPos As Long
    Dim ch As String
    Dim numStr As String

    startPos = mJsonPos
    Do While mJsonPos <= mJsonLen
        ch = Mid$(mJsonText, mJsonPos, 1)
        If (ch >= "0" And ch <= "9") Or ch = "-" Or ch = "+" Or ch = "." Or ch = "e" Or ch = "E" Then
            mJsonPos = mJsonPos + 1
        Else
            Exit Do
        End If
    Loop

    numStr = Mid$(mJsonText, startPos, mJsonPos - startPos)
    ReadJsonNumber = Val(numStr)
End Function
