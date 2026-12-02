Attribute VB_Name = "modRideData"
Option Explicit

Private Const PARSED_FILE As String = "dev_parsed_rides.csv"
Private Const RIDE_COLS As Long = 17

'--- cache (lives as long as the VBA project is running) ---
Private mRides As Variant 'cached array, or Empty when the CSV has no rides
Private mLoaded As Boolean 'True once a load has succeeded
Private mStampDate As Date 'CSV last-modified time when it was loaded
Private mStampLen As Long 'CSV size in bytes when it was loaded

'Column numbers in the array (same order as the CSV)
Public Enum RideCol
    rcRideDatetime = 1
    rcScrapedAt
    rcRideType
    rcUpfront
    rcEarnings
    rcTip
    rcRiderPay
    rcUberFee
    rcInsFees
    rcFareBeforePromo
    rcDuration
    rcDistance
    rcPickup
    rcDropoff
    rcPoints
    rcCanceled
    rcNotes
End Enum

'==============================================================
' PUBLIC API - use these from other macros
'==============================================================

'Returns the rides array: rides(row, column), 1-based, header excluded.
' First call loads the CSV; later calls reuse the cached array.
' Reloads automatically if the CSV changed on disk, or when forceReload = True.
' Returns Empty when the CSV has a header but no rides.
Public Function GetParsedRides(Optional ByVal forceReload As Boolean = False) As Variant
    Dim p As String

    p = ParsedPath()
    If forceReload Or Not mLoaded Or CacheIsStale(p) Then
        mLoaded = False
        mRides = Empty
        mRides = LoadParsedRidesToArray() 'raises an error on failure
        mStampDate = FileDateTime(p)
        mStampLen = FileLen(p)
        mLoaded = True
    End If

    GetParsedRides = mRides
End Function

'Number of rides in the cache (loads the file if needed)
Public Function RideCount() As Long
    GetParsedRides
    If IsEmpty(mRides) Then RideCount = 0 Else RideCount = UBound(mRides, 1)
End Function

'One value from the cache without copying the whole array
Public Function RideValue(ByVal row As Long, ByVal col As Long) As Variant
    GetParsedRides
    If IsEmpty(mRides) Then
        Err.Raise vbObjectError + 5, "RideValue", "There are no rides loaded."
    End If
    RideValue = mRides(row, col)
End Function

'Throws the cached data away; the next GetParsedRides call reloads from disk
Public Sub ClearRideCache()
    mRides = Empty
    mLoaded = False
End Sub

'Column names in array order (handy when writing the array to a sheet)
Public Function ParsedRidesHeader() As Variant
    ParsedRidesHeader = Split(ExpectedHeader(), ",")
End Function

'==============================================================
' CACHE HELPERS
'==============================================================
Private Function ParsedPath() As String
    If Len(ThisWorkbook.path) = 0 Then
        Err.Raise vbObjectError + 1, "GetParsedRides", "Save the workbook first so it has a folder."
    End If
    ParsedPath = ThisWorkbook.path & Application.PathSeparator & PARSED_FILE
End Function

Private Function CacheIsStale(ByVal p As String) As Boolean
    If Dir(p) = "" Then CacheIsStale = True: Exit Function 'loader will report the missing file
    CacheIsStale = (FileDateTime(p) <> mStampDate) Or (FileLen(p) <> mStampLen)
End Function

'==============================================================
' LOADER - reads the CSV from disk (GetParsedRides calls this; it ignores the cache)
' Date columns -> Date
' Amount/duration/distance columns -> Double (blank stays Empty, never 0)
' Points -> Long Canceled -> Boolean everything else -> String
' Raises an error if the file is missing, the header is wrong, or a line is malformed.
'==============================================================
Public Function LoadParsedRidesToArray() As Variant
    Dim fullPath As String, txt As String, t As String
    Dim ln() As String, fields() As String
    Dim arr() As Variant
    Dim i As Long, r As Long, c As Long, nData As Long

    fullPath = ParsedPath()
    If Dir(fullPath) = "" Then
        Err.Raise vbObjectError + 2, "LoadParsedRidesToArray", "File not found: " & fullPath
    End If

    txt = ReadUtf8File(fullPath) & ""
    txt = Replace(txt, ChrW(&HFEFF), "")
    txt = Replace(Replace(txt, vbCrLf, vbLf), vbCr, vbLf)
    ln = Split(txt, vbLf)

    If Trim$(ln(0)) <> ExpectedHeader() Then
        Err.Raise vbObjectError + 3, "LoadParsedRidesToArray", _
            PARSED_FILE & " has an unexpected header row."
    End If

    'count data lines (skip blanks)
    For i = 1 To UBound(ln)
        If Len(Trim$(ln(i))) > 0 Then nData = nData + 1
    Next i
    If nData = 0 Then Exit Function

    ReDim arr(1 To nData, 1 To RIDE_COLS)
    r = 0
    For i = 1 To UBound(ln)
        t = ln(i)
        If Len(Trim$(t)) > 0 Then
            r = r + 1
            fields = ParseCsvLine(t)
            If UBound(fields) + 1 <> RIDE_COLS Then
                Err.Raise vbObjectError + 4, "LoadParsedRidesToArray", _
                    "Line " & (i + 1) & " of " & PARSED_FILE & " has " & (UBound(fields) + 1) & _
                    " fields; expected " & RIDE_COLS & "."
            End If
            For c = 1 To RIDE_COLS
                arr(r, c) = ConvertField(c, fields(c - 1))
            Next c
        End If
    Next i

    LoadParsedRidesToArray = arr
End Function

Private Function ExpectedHeader() As String
    ExpectedHeader = "RideDatetime,ScrapedAt,RideType,UpfrontFare,Earnings,Tip,RiderPayment," & _
        "UberServiceFee,InsuranceFees,RiderFareBeforePromo,DurationMinutes,DistanceMiles," & _
        "PickupAddress,DropoffAddress,PointsEarned,Canceled,Notes"
End Function

'==============================================================
' FIELD CONVERSION BY COLUMN
'==============================================================
Private Function ConvertField(ByVal c As Long, ByVal s As String) As Variant
    Select Case c
        Case rcRideDatetime, rcScrapedAt
            If Len(s) = 0 Then
                ConvertField = Empty
            ElseIf s Like "####-##-## ##:##:##" Then
                ConvertField = DtFromText(s)
            Else
                ConvertField = s 'unexpected format: keep the text
            End If
        Case rcUpfront To rcDistance 'amounts, duration, distance
            If Len(s) = 0 Then ConvertField = Empty Else ConvertField = Val(s)
        Case rcPoints
            If Len(s) = 0 Then ConvertField = Empty Else ConvertField = CLng(Val(s))
        Case rcCanceled
            ConvertField = (UCase$(s) = "TRUE")
        Case Else
            ConvertField = s
    End Select
End Function

Private Function DtFromText(ByVal s As String) As Date
    'converts "yyyy-mm-dd hh:nn:ss" (locale-independent)
    DtFromText = DateSerial(Val(Mid$(s, 1, 4)), Val(Mid$(s, 6, 2)), Val(Mid$(s, 9, 2))) + _
                 TimeSerial(Val(Mid$(s, 12, 2)), Val(Mid$(s, 15, 2)), Val(Mid$(s, 18, 2)))
End Function

'==============================================================
' CSV LINE PARSER: handles quoted fields, commas inside quotes, and "" escapes
'==============================================================
Private Function ParseCsvLine(ByVal s As String) As String()
    Dim out() As String, n As Long, i As Long, ch As String
    Dim buf As String, inQ As Boolean

    ReDim out(0 To Len(s)) 'safe upper bound
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(s, i + 1, 1) = """" Then
                    buf = buf & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                buf = buf & ch
            End If
        Else
            If ch = """" Then
                inQ = True
            ElseIf ch = "," Then
                out(n) = buf: n = n + 1: buf = ""
            Else
                buf = buf & ch
            End If
        End If
        i = i + 1
    Loop
    out(n) = buf: n = n + 1

    ReDim Preserve out(0 To n - 1)
    ParseCsvLine = out
End Function

Private Function ReadUtf8File(ByVal path As String) As String
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 2
        .Charset = "utf-8"
        .Open
        .LoadFromFile path
        ReadUtf8File = .ReadText
        .Close
    End With
End Function

'==============================================================
' TESTS
'==============================================================

'Summarizes the cached rides (nothing is written to any sheet)
Public Sub TestLoadParsedRides()
    Dim rides As Variant
    Dim r As Long, n As Long, canceled As Long
    Dim totEarn As Double, totTip As Double, totMiles As Double
    Dim minDt As Date, maxDt As Date, d As Date

    On Error GoTo ErrHandler
    rides = GetParsedRides()

    If IsEmpty(rides) Then
        MsgBox PARSED_FILE & " has a header but no rides yet.", vbInformation
        Exit Sub
    End If

    n = UBound(rides, 1)
    minDt = rides(1, rcRideDatetime): maxDt = minDt
    For r = 1 To n
        d = rides(r, rcRideDatetime)
        If d < minDt Then minDt = d
        If d > maxDt Then maxDt = d
        If Not IsEmpty(rides(r, rcEarnings)) Then totEarn = totEarn + rides(r, rcEarnings)
        If Not IsEmpty(rides(r, rcTip)) Then totTip = totTip + rides(r, rcTip)
        If Not IsEmpty(rides(r, rcDistance)) Then totMiles = totMiles + rides(r, rcDistance)
        If rides(r, rcCanceled) Then canceled = canceled + 1
    Next r

    MsgBox "Loaded " & n & " rides x " & UBound(rides, 2) & " columns." & vbCrLf & _
           "Earliest ride: " & Format$(minDt, "yyyy-mm-dd hh:nn") & vbCrLf & _
           "Latest ride: " & Format$(maxDt, "yyyy-mm-dd hh:nn") & vbCrLf & _
           "Total earnings: " & Format$(totEarn, "$#,##0.00") & " (tips " & Format$(totTip, "$#,##0.00") & ")" & vbCrLf & _
           "Total miles: " & Format$(totMiles, "#,##0.00") & vbCrLf & _
           "Canceled rides: " & canceled, vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Could not load rides: " & Err.Description, vbExclamation
End Sub

'Shows that the second call is served from memory
Public Sub TestRideCache()
    Dim t0 As Double, t1 As Double, t2 As Double, t3 As Double
    Dim a As Variant

    On Error GoTo ErrHandler
    t0 = Timer
    a = GetParsedRides(True) 'forced reload from disk
    t1 = Timer
    a = GetParsedRides() 'served from the cache
    t2 = Timer
    t3 = RideCount()

    MsgBox "Rides: " & t3 & vbCrLf & _
           "Load from disk: " & Format$((t1 - t0) * 1000, "0.0") & " ms" & vbCrLf & _
           "Second call (cache): " & Format$((t2 - t1) * 1000, "0.0") & " ms", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Cache test failed: " & Err.Description, vbExclamation
End Sub

