Attribute VB_Name = "modDevRideParser"
Option Explicit

Private Const INPUT_FILE As String = "dev_rides.txt"
Private Const OUTPUT_FILE As String = "dev_parsed_rides.csv"
Private Const REJECT_FILE As String = "dev_rejected_rides.csv"
Private Const SEP_PREFIX As String = "=========="

'--- validation limits ---
Private Const MIN_YEAR As Long = 2015 'rides dated before Jan 1 of this year are rejected
Private Const TOLERANCE As Double = 0.01 'allowed rounding difference in $ checks
Private Const MAX_DURATION_MIN As Double = 240 'warning above this (4 hours)
Private Const MAX_DISTANCE_MI As Double = 150 'warning above this
Private Const MAX_SPEED_MPH As Double = 100 'warning above this (distance / duration)

Private Enum col
    cRideDatetime = 0
    cScrapedAt
    cRideType
    cUpfront
    cEarnings
    cTip
    cRiderPay
    cUberFee
    cInsFees
    cFareBeforePromo
    cDuration
    cDistance
    cPickup
    cDropoff
    cPoints
    cCanceled
    cNotes
    cCount 'keep last = number of columns
End Enum

Private mSeen As Object 'ride datetimes already in the CSV (or added this run)
Private mNewRows() As String
Private mNewCount As Long
Private mRejRows() As String
Private mRejCount As Long
Private mFound As Long, mAdded As Long, mWarned As Long, mDup As Long

'==============================================================
' MAIN
'==============================================================
Public Sub ParseDevRidesToCsv()
    Dim base As String, inPath As String, outPath As String, rejPath As String
    Dim txt As String, ln() As String, cur() As String
    Dim existing As String, exLines() As String, outText As String
    Dim i As Long, n As Long, p As Long, t As String
    Dim inRide As Boolean, scraped As String, rideScraped As String
    Dim csvExists As Boolean

    On Error GoTo ErrHandler

    base = ThisWorkbook.path
    If Len(base) = 0 Then
        MsgBox "Save the workbook first so it has a folder.", vbExclamation
        Exit Sub
    End If
    inPath = base & Application.PathSeparator & INPUT_FILE
    outPath = base & Application.PathSeparator & OUTPUT_FILE
    rejPath = base & Application.PathSeparator & REJECT_FILE

    If Dir(inPath) = "" Then
        MsgBox "File not found: " & inPath, vbExclamation
        Exit Sub
    End If

    Set mSeen = CreateObject("Scripting.Dictionary")
    mNewCount = 0: mRejCount = 0
    mFound = 0: mAdded = 0: mWarned = 0: mDup = 0

    '--- existing CSV: collect ride datetimes already stored
    If Dir(outPath) <> "" Then
        existing = ReadUtf8File(outPath) & ""
        existing = Replace(existing, ChrW(&HFEFF), "")
        If Len(Trim$(existing)) > 0 Then
            csvExists = True
            exLines = Split(Replace(Replace(existing, vbCrLf, vbLf), vbCr, vbLf), vbLf)
            If Trim$(exLines(0)) <> HeaderRow() Then
                MsgBox "The existing " & OUTPUT_FILE & " has a different header than this parser" & _
                       " expects, so nothing was changed.", vbExclamation
                Exit Sub
            End If
            For i = 1 To UBound(exLines)
                t = Trim$(exLines(i))
                If Len(t) > 0 Then
                    p = InStr(t, ",")
                    If p > 0 Then t = Left$(t, p - 1)
                    If Not mSeen.Exists(t) Then mSeen.Add t, True
                End If
            Next i
        End If
    End If

    '--- read the source text
    txt = ReadUtf8File(inPath)
    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    txt = Replace(txt, vbTab, " ")
    txt = Replace(txt, ChrW(160), " ") 'non-breaking space
    txt = Replace(txt, ChrW(8239), " ") 'narrow nbsp (before AM/PM)
    ln = Split(txt, vbLf)

    ReDim cur(0 To UBound(ln))
    ReDim mNewRows(0 To UBound(ln))
    ReDim mRejRows(0 To UBound(ln))

    '--- walk the lines: a ride starts at its header line, ends at the next separator/header
    For i = 0 To UBound(ln)
        t = Trim$(ln(i))
        If Left$(t, Len(SEP_PREFIX)) = SEP_PREFIX Then
            If inRide Then HandleRide cur, n, rideScraped
            inRide = False: n = 0
        ElseIf StartsWith(t, "scraped at:") Then
            scraped = Trim$(Mid$(t, InStr(t, ":") + 1))
        ElseIf Len(t) = 0 Then
            'skip blank lines
        ElseIf IsRideHeader(t) Then
            If inRide Then HandleRide cur, n, rideScraped
            inRide = True
            n = 0
            rideScraped = scraped
            cur(n) = t: n = n + 1
        ElseIf inRide Then
            cur(n) = t: n = n + 1
        End If
    Next i
    If inRide Then HandleRide cur, n, rideScraped

    '--- rejected-rides log (rewritten every run so it always reflects the current file)
    WriteRejectedLog rejPath

    '--- parsed CSV
    If mNewCount = 0 And csvExists Then
        MsgBox SummaryText("No new rides to add. " & OUTPUT_FILE & " was not changed."), vbInformation
        Exit Sub
    End If

    If mNewCount > 0 Then ReDim Preserve mNewRows(0 To mNewCount - 1)

    If csvExists Then
        Do While Right$(existing, 1) = vbLf Or Right$(existing, 1) = vbCr
            existing = Left$(existing, Len(existing) - 1)
        Loop
        outText = existing & vbCrLf & Join(mNewRows, vbCrLf) & vbCrLf
    Else
        outText = HeaderRow() & vbCrLf
        If mNewCount > 0 Then outText = outText & Join(mNewRows, vbCrLf) & vbCrLf
    End If

    WriteUtf8File outPath, outText

    MsgBox SummaryText(IIf(csvExists, "Updated ", "Created ") & OUTPUT_FILE & "."), vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Import stopped: " & Err.Description & vbCrLf & vbCrLf & _
           "If " & OUTPUT_FILE & " or " & REJECT_FILE & " is open in Excel, close it and run again.", _
           vbExclamation
End Sub

Private Function SummaryText(ByVal headline As String) As String
    SummaryText = headline & vbCrLf & vbCrLf & _
        "Rides found in " & INPUT_FILE & ": " & mFound & vbCrLf & _
        "Added: " & mAdded & " (" & mWarned & " with warnings in the Notes column)" & vbCrLf & _
        "Already in CSV / repeated in text file: " & mDup & vbCrLf & _
        "Rejected: " & mRejCount & IIf(mRejCount > 0, " (reasons in " & REJECT_FILE & ")", "")
End Function

Private Sub HandleRide(ln() As String, ByVal n As Long, ByVal scraped As String)
    Dim f(0 To cCount - 1) As String
    Dim key As String, errs As String, warns As String

    mFound = mFound + 1
    ParseRide ln, n, scraped, f
    key = f(cRideDatetime)

    'already stored (or repeated earlier in the text file)
    If Len(key) > 0 Then
        If mSeen.Exists(key) Then mDup = mDup + 1: Exit Sub
    End If

    'validate before anything is written
    ValidateRide f, errs, warns
    If Len(errs) > 0 Then
        mRejRows(mRejCount) = CsvField(scraped) & "," & CsvField(ln(0)) & "," & CsvField(errs)
        mRejCount = mRejCount + 1
        Exit Sub 'not added to mSeen, so a later run can pick it up again
    End If

    f(cNotes) = warns
    If Len(warns) > 0 Then mWarned = mWarned + 1

    mSeen.Add key, True
    mNewRows(mNewCount) = CsvRow(f)
    mNewCount = mNewCount + 1
    mAdded = mAdded + 1
End Sub

Private Function IsRideHeader(ByVal s As String) As Boolean
    'e.g. "UberX • Nov 3, 2026 • 5:35 PM"
    IsRideHeader = (LCase$(Left$(s, 4)) = "uber") And (InStr(s, ChrW(8226)) > 0)
End Function

'==============================================================
' PARSE ONE RIDE (ln(0) is the header line; first occurrence of each label wins)
'==============================================================
Private Sub ParseRide(ln() As String, ByVal n As Long, ByVal scraped As String, f() As String)
    Dim i As Long, t As String, parts() As String, dt As Date
    Dim rest As String, off As Long, pk As String, dp As String

    f(cScrapedAt) = scraped
    f(cCanceled) = "FALSE"

    'header: type • date • time
    parts = Split(ln(0), ChrW(8226))
    f(cRideType) = Trim$(parts(0))
    If UBound(parts) >= 2 Then
        If TryMakeDateTime(Trim$(parts(1)), Trim$(parts(2)), dt) Then f(cRideDatetime) = FmtDt(dt)
    End If

    For i = 1 To n - 1
        t = ln(i)
        If StartsWith(t, "upfront fare") Then
            SetOnce f, cUpfront, MoneyAt(ln, n, i, False)
        ElseIf StartsWith(t, "your earnings") Then
            SetOnce f, cEarnings, MoneyAt(ln, n, i, False)
        ElseIf StartsWith(t, "added tip") Then
            SetOnce f, cTip, MoneyAt(ln, n, i, False)
        ElseIf StartsWith(t, "rider payment") Then
            SetOnce f, cRiderPay, MoneyAt(ln, n, i, False)
        ElseIf StartsWith(t, "uber service fee") Then
            SetOnce f, cUberFee, MoneyAt(ln, n, i, False)
        ElseIf StartsWith(t, "insurance and other fees") Then
            SetOnce f, cInsFees, MoneyAt(ln, n, i, False)
        ElseIf StartsWith(t, "rider fare before") Then
            SetOnce f, cFareBeforePromo, MoneyAt(ln, n, i, True) 'last $ on the line
        ElseIf StartsWith(t, "duration") Then
            SetOnce f, cDuration, ParseDuration(TextAfter(ln, n, i, "duration"))
        ElseIf StartsWith(t, "distance") Then
            SetOnce f, cDistance, ParseDistance(TextAfter(ln, n, i, "distance"))
        ElseIf StartsWith(t, "this trip was canceled") Then
            f(cCanceled) = "TRUE"
        ElseIf InStr(1, t, "points earned", vbTextCompare) > 0 Then
            SetOnce f, cPoints, ParsePoints(t)
        End If
    Next i

    'pickup / dropoff = the two lines right after the Distance value
    For i = 1 To n - 1
        If StartsWith(ln(i), "distance") Then
            rest = Trim$(Mid$(ln(i), Len("distance") + 1))
            If Left$(rest, 1) = ":" Then rest = Trim$(Mid$(rest, 2))
            If Len(rest) > 0 Then off = 1 Else off = 2 'value on same line, or on next line
            If i + off + 1 <= n - 1 Then
                pk = ln(i + off)
                dp = ln(i + off + 1)
                If LooksLikeAddress(pk) And LooksLikeAddress(dp) Then
                    f(cPickup) = pk
                    f(cDropoff) = dp
                End If
            End If
            Exit For
        End If
    Next i
End Sub

Private Function LooksLikeAddress(ByVal s As String) As Boolean
    LooksLikeAddress = (Len(s) > 0) And (InStr(s, "$") = 0) And _
                       (InStr(1, s, "points earned", vbTextCompare) = 0)
End Function

'==============================================================
' VALIDATION
' errs = problems that REJECT the ride (it is not written to the CSV)
' warns = oddities that are written to the Notes column; the ride is still written
' Canceled rides only get the date/time and ride-type checks.
'==============================================================
Private Sub ValidateRide(f() As String, ByRef errs As String, ByRef warns As String)
    Dim dt As Date
    Dim up As Double, er As Double, tp As Double, rp As Double
    Dim uf As Double, ins As Double, fb As Double
    Dim dur As Double, dist As Double, mph As Double, pts As Double
    Dim refTotal As Double, refName As String, haveRef As Boolean

    errs = "": warns = ""

    '--- date / time and type (all rides)
    If Len(f(cRideDatetime)) = 0 Then
        AddProblem errs, "date/time missing or unreadable"
    Else
        dt = DtFromKey(f(cRideDatetime))
        If dt > Now Then AddProblem errs, "date/time is in the future"
        If dt < DateSerial(MIN_YEAR, 1, 1) Then AddProblem errs, "date/time is before " & MIN_YEAR
    End If
    If Len(f(cRideType)) = 0 Then AddProblem errs, "ride type missing"

    If f(cCanceled) = "TRUE" Then Exit Sub

    '--- required amounts present and not negative (tip is optional)
    AmountProblem f, cUpfront, "upfront fare", True, errs
    AmountProblem f, cEarnings, "earnings", True, errs
    AmountProblem f, cRiderPay, "rider payment", True, errs
    AmountProblem f, cUberFee, "Uber service fee", True, errs
    AmountProblem f, cInsFees, "insurance and other fees", True, errs
    AmountProblem f, cTip, "tip", False, errs

    '--- consistency 1: earnings = upfront fare + tip
    If Len(f(cUpfront)) > 0 And Len(f(cEarnings)) > 0 Then
        up = Val(f(cUpfront)): er = Val(f(cEarnings)): tp = Val(f(cTip)) 'Val("") = 0
        If Round(Abs(er - (up + tp)), 2) > TOLERANCE Then
            AddProblem errs, "earnings " & f(cEarnings) & " does not equal upfront fare + tip " & FmtMoney(up + tp)
        End If
    End If

    '--- consistency 2: rider total = upfront fare + Uber fee + insurance/other fees
    ' (uses "rider fare before promo" when present, so promos don't cause false rejects)
    If Len(f(cFareBeforePromo)) > 0 Then
        refTotal = Val(f(cFareBeforePromo)): refName = "rider fare before promo": haveRef = True
    ElseIf Len(f(cRiderPay)) > 0 Then
        refTotal = Val(f(cRiderPay)): refName = "rider payment": haveRef = True
    End If
    If haveRef And Len(f(cUpfront)) > 0 And Len(f(cUberFee)) > 0 And Len(f(cInsFees)) > 0 Then
        up = Val(f(cUpfront)): uf = Val(f(cUberFee)): ins = Val(f(cInsFees))
        If Round(Abs(refTotal - (up + uf + ins)), 2) > TOLERANCE Then
            AddProblem errs, refName & " " & FmtMoney(refTotal) & _
                " does not equal upfront fare + Uber fee + insurance/fees " & FmtMoney(up + uf + ins)
        End If
    End If

    '--- plausibility (warnings only)
    If Len(f(cDuration)) = 0 Then
        AddProblem warns, "duration missing"
    Else
        dur = Val(f(cDuration))
        If dur <= 0 Or dur > MAX_DURATION_MIN Then AddProblem warns, "duration " & f(cDuration) & " min out of range"
    End If

    If Len(f(cDistance)) = 0 Then
        AddProblem warns, "distance missing"
    Else
        dist = Val(f(cDistance))
        If dist <= 0 Or dist > MAX_DISTANCE_MI Then AddProblem warns, "distance " & f(cDistance) & " mi out of range"
    End If

    If Len(f(cDuration)) > 0 And Len(f(cDistance)) > 0 Then
        If dur > 0 Then
            mph = dist / (dur / 60)
            If mph > MAX_SPEED_MPH Then AddProblem warns, "implied speed " & Format$(mph, "0") & " mph"
        End If
    End If

    If Len(f(cPickup)) = 0 Or Len(f(cDropoff)) = 0 Then AddProblem warns, "pickup/dropoff not found"

    If Len(f(cPoints)) > 0 Then
        pts = Val(f(cPoints))
        If pts < 0 Or pts <> Int(pts) Then AddProblem warns, "points value " & f(cPoints) & " unusual"
    End If
End Sub

Private Sub AmountProblem(f() As String, ByVal c As Long, ByVal label As String, _
                          ByVal required As Boolean, ByRef errs As String)
    If Len(f(c)) = 0 Then
        If required Then AddProblem errs, label & " missing"
    ElseIf Val(f(c)) < 0 Then
        AddProblem errs, label & " is negative"
    End If
End Sub

Private Sub AddProblem(ByRef s As String, ByVal text As String)
    If Len(s) > 0 Then s = s & "; "
    s = s & text
End Sub

Private Function DtFromKey(ByVal s As String) As Date
    'converts "yyyy-mm-dd hh:nn:ss" back to a Date (locale-independent)
    DtFromKey = DateSerial(Val(Mid$(s, 1, 4)), Val(Mid$(s, 6, 2)), Val(Mid$(s, 9, 2))) + _
                TimeSerial(Val(Mid$(s, 12, 2)), Val(Mid$(s, 15, 2)), Val(Mid$(s, 18, 2)))
End Function

Private Sub WriteRejectedLog(ByVal path As String)
    Dim s As String
    s = "ScrapedAt,RideHeaderLine,RejectReasons" & vbCrLf
    If mRejCount > 0 Then
        ReDim Preserve mRejRows(0 To mRejCount - 1)
        s = s & Join(mRejRows, vbCrLf) & vbCrLf
    End If
    WriteUtf8File path, s
End Sub

'==============================================================
' FIELD PARSERS (return "" when the value is not found)
'==============================================================
Private Function ParseMoney(ByVal s As String, ByVal useLast As Boolean) As String
    Dim p As Long, i As Long, ch As String, buf As String
    Dim before As String, neg As Boolean, v As Double

    If useLast Then p = InStrRev(s, "$") Else p = InStr(s, "$")
    If p = 0 Then Exit Function

    before = RTrim$(Left$(s, p - 1))
    If Len(before) > 0 Then
        If Right$(before, 1) = "-" Or Right$(before, 1) = ChrW(8722) Then neg = True
    End If

    i = p + 1
    If Mid$(s, i, 1) = "-" Or Mid$(s, i, 1) = ChrW(8722) Then neg = True: i = i + 1

    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[0-9.]" Then
            buf = buf & ch
        ElseIf ch <> "," Then
            Exit Do
        End If
        i = i + 1
    Loop
    If Len(buf) = 0 Then Exit Function

    v = Val(buf)
    If neg Then v = -v
    ParseMoney = FmtMoney(v)
End Function

Private Function MoneyAt(ln() As String, ByVal n As Long, ByVal idx As Long, ByVal useLast As Boolean) As String
    'amount on the label line, or else on the next line
    Dim r As String
    r = ParseMoney(ln(idx), useLast)
    If Len(r) = 0 And idx + 1 <= n - 1 Then r = ParseMoney(ln(idx + 1), useLast)
    MoneyAt = r
End Function

Private Function TextAfter(ln() As String, ByVal n As Long, ByVal idx As Long, ByVal label As String) As String
    Dim r As String
    r = Trim$(Mid$(ln(idx), Len(label) + 1))
    If Left$(r, 1) = ":" Then r = Trim$(Mid$(r, 2))
    If Len(r) = 0 And idx + 1 <= n - 1 Then r = ln(idx + 1)
    TextAfter = r
End Function

Private Function ParseDuration(ByVal s As String) As String
    'handles "23 min 8 sec", "1 hr 5 min", "45 sec" -> decimal minutes
    Dim i As Long, ch As String, num As String, word As String
    Dim h As Double, m As Double, sc As Double, found As Boolean

    s = LCase$(s) & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[0-9.]" Then
            If Len(word) > 0 Then AddUnit num, word, h, m, sc, found: num = "": word = ""
            num = num & ch
        ElseIf ch Like "[a-z]" Then
            word = word & ch
        Else
            If Len(word) > 0 Then AddUnit num, word, h, m, sc, found: num = "": word = ""
        End If
    Next i

    If found Then ParseDuration = FmtNum(Round(h * 60 + m + sc / 60, 2))
End Function

Private Sub AddUnit(ByVal num As String, ByVal word As String, _
                    ByRef h As Double, ByRef m As Double, ByRef sc As Double, ByRef found As Boolean)
    If Len(num) = 0 Then Exit Sub
    Select Case Left$(word, 1)
        Case "h": h = h + Val(num): found = True
        Case "m": m = m + Val(num): found = True
        Case "s": sc = sc + Val(num): found = True
    End Select
End Sub

Private Function ParseDistance(ByVal s As String) As String
    'handles "8.33 mi"; "---" or anything non-numeric gives ""
    Dim v As Double
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    If Not (Left$(s, 1) Like "[0-9.]") Then Exit Function
    v = Val(s)
    If InStr(1, s, "km", vbTextCompare) > 0 Then v = v * 0.621371
    ParseDistance = FmtNum(Round(v, 2))
End Function

Private Function ParsePoints(ByVal t As String) As String
    'e.g. "3 points earned"
    Dim tok As String
    tok = Replace(Split(Trim$(t), " ")(0), "+", "")
    If IsNumeric(tok) Then ParsePoints = FmtNum(Val(tok))
End Function

'==============================================================
' DATE / TIME
'==============================================================
Private Function TryMakeDateTime(ByVal datePart As String, ByVal timePart As String, ByRef dt As Date) As Boolean
    'datePart like "Nov 3, 2026" (year optional); timePart like "5:35 PM"
    Dim tok() As String, m As Long, d As Long, y As Long
    Dim tm As Double, yearGiven As Boolean

    tok = Tokens(Replace(Replace(datePart, ",", " "), ".", " "))
    If UBound(tok) < 1 Then Exit Function
    m = MonthNum(tok(0))
    If m = 0 Then Exit Function
    If Not IsNumeric(tok(1)) Then Exit Function
    d = CLng(tok(1))
    If d < 1 Or d > 31 Then Exit Function

    If UBound(tok) >= 2 Then
        If IsNumeric(tok(2)) Then y = CLng(tok(2)): yearGiven = True
    End If
    If Not yearGiven Then y = Year(Date)

    If Not TryParseTime(timePart, tm) Then Exit Function

    dt = DateSerial(y, m, d) + tm
    TryMakeDateTime = True
End Function

Private Function TryParseTime(ByVal s As String, ByRef tm As Double) As Boolean
    Dim u As String, isPM As Boolean, isAM As Boolean
    Dim p() As String, hh As Long, mm As Long

    u = UCase$(Trim$(s))
    isPM = (InStr(u, "PM") > 0)
    isAM = (InStr(u, "AM") > 0)
    u = Trim$(Replace(Replace(u, "AM", ""), "PM", ""))

    p = Split(u, ":")
    If UBound(p) < 1 Then Exit Function
    If Not IsNumeric(p(0)) Then Exit Function
    If Not IsNumeric(Left$(Trim$(p(1)), 2)) Then Exit Function

    hh = CLng(p(0))
    mm = CLng(Left$(Trim$(p(1)), 2))
    If isPM And hh < 12 Then hh = hh + 12
    If isAM And hh = 12 Then hh = 0
    If hh > 23 Or mm > 59 Then Exit Function

    tm = TimeSerial(hh, mm, 0)
    TryParseTime = True
End Function

Private Function MonthNum(ByVal s As String) As Long
    Dim k As String, pos As Long
    Const MONTHS As String = "janfebmaraprmayjunjulaugsepoctnovdec"
    If Len(s) < 3 Then Exit Function
    k = LCase$(Left$(s, 3))
    pos = InStr(1, MONTHS, k)
    Do While pos > 0
        If (pos - 1) Mod 3 = 0 Then MonthNum = (pos - 1) \ 3 + 1: Exit Function
        pos = InStr(pos + 1, MONTHS, k)
    Loop
End Function

'==============================================================
' SMALL HELPERS
'==============================================================
Private Function StartsWith(ByVal s As String, ByVal prefix As String) As Boolean
    StartsWith = (LCase$(Left$(s, Len(prefix))) = LCase$(prefix))
End Function

Private Sub SetOnce(f() As String, ByVal c As Long, ByVal v As String)
    If Len(f(c)) = 0 Then f(c) = v
End Sub

Private Function Tokens(ByVal s As String) As String()
    Dim p() As String, out() As String, i As Long, n As Long
    p = Split(Trim$(s), " ")
    ReDim out(0 To UBound(p) + 1)
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then out(n) = p(i): n = n + 1
    Next i
    If n = 0 Then
        ReDim out(0 To 0)
    Else
        ReDim Preserve out(0 To n - 1)
    End If
    Tokens = out
End Function

Private Function FmtNum(ByVal v As Double) As String
    FmtNum = Trim$(Str$(v)) 'Str always uses "." as decimal separator
End Function

Private Function FmtMoney(ByVal v As Double) As String
    FmtMoney = Replace(Format$(v, "0.00"), ",", ".")
End Function

Private Function FmtDt(ByVal d As Date) As String
    FmtDt = Format$(d, "yyyy-mm-dd hh:nn:ss")
End Function

'==============================================================
' CSV + FILE I/O
'==============================================================
Private Function HeaderRow() As String
    HeaderRow = Join(Array("RideDatetime", "ScrapedAt", "RideType", "UpfrontFare", "Earnings", _
        "Tip", "RiderPayment", "UberServiceFee", "InsuranceFees", "RiderFareBeforePromo", _
        "DurationMinutes", "DistanceMiles", "PickupAddress", "DropoffAddress", _
        "PointsEarned", "Canceled", "Notes"), ",")
End Function

Private Function CsvRow(f() As String) As String
    Dim i As Long, s As String
    For i = 0 To cCount - 1
        If i > 0 Then s = s & ","
        s = s & CsvField(f(i))
    Next i
    CsvRow = s
End Function

Private Function CsvField(ByVal s As String) As String
    If InStr(s, ",") > 0 Or InStr(s, """") > 0 Or InStr(s, vbLf) > 0 Then
        CsvField = """" & Replace(s, """", """""") & """"
    Else
        CsvField = s
    End If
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

Private Sub WriteUtf8File(ByVal path As String, ByVal text As String)
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 2
        .Charset = "utf-8" 'writes a BOM so Excel opens accents correctly
        .Open
        .WriteText text
        .SaveToFile path, 2 'overwrite
        .Close
    End With
End Sub

