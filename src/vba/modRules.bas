Attribute VB_Name = "modRules"
Option Explicit

' Eligibility rules and fairness order. Port of python/roster/rules.py and
' python/roster/fairness.py. Rule lists are comma-separated ascending, e.g. "3,5".

' Largest value of the pseudo-random generator (Python RAND_M).
Private Const RAND_M As Long = 2147483647

' Seeded rank of every staff member for the date being ordered (Python date_ranks).
Private mRanks() As Long

Private Sub AddRule(ByRef ruleList As String, ByVal r As Long)
    If Len(ruleList) = 0 Then
        ruleList = CStr(r)
    Else
        ruleList = ruleList & "," & CStr(r)
    End If
End Sub

' Rules among 2 to 10 (not 1) that stop staff s taking slot k on date index d, ascending.
' The cell (d, k) itself is ignored. Backward only: later dates are never looked at.
Public Function BlockingRules(ByVal s As Long, ByVal d As Long, ByVal k As Long) As String
    Dim out As String
    Dim j As Long
    Dim lv As Long
    Dim mask As Long

    out = ""
    mask = gSlotMask(k)
    ' Rule 2: a second special coag person in an active slot on this date.
    If gRuleOn(2) Then
        If gSlotActive(k) Then
            If gCoag(s) Then
                For j = 0 To gSlotCount - 1
                    If j <> k Then
                        If gSlotActive(j) Then
                            If gGrid(d, j) >= 0 Then
                                If gGrid(d, j) <> s Then
                                    If gCoag(gGrid(d, j)) Then
                                        AddRule out, 2
                                        Exit For
                                    End If
                                End If
                            End If
                        End If
                    End If
                Next j
            End If
        End If
    End If
    ' Rule 3: already in another cell of this date.
    For j = 0 To gSlotCount - 1
        If j <> k Then
            If gGrid(d, j) = s Then
                AddRule out, 3
                Exit For
            End If
        End If
    Next j
    ' Rule 4: exempt, for active slots only.
    If gSlotActive(k) Then
        If gExempt(s, d) Then
            AddRule out, 4
        End If
    End If
    ' Rule 5: leave.
    lv = gLeave(s, d)
    If (lv And M_ALL) <> 0 Or (lv And mask) <> 0 Then
        AddRule out, 5
    End If
    ' Rule 6: cannot-do flags.
    If (gCannot(s) And mask) <> 0 Then
        AddRule out, 6
    End If
    ' Rule 7: rest after night.
    If gRuleOn(7) Then
        If RestBlocked(s, d, k) Then
            AddRule out, 7
        End If
    End If
    ' Rule 8: yearly cap on active dates, for active slots only.
    If gRuleOn(8) Then
        If gSlotActive(k) Then
            If ActiveDatesBefore(s, d) >= gMaxActive Then
                AddRule out, 8
            End If
        End If
    End If
    ' Rule 9: weekday opt-out, for active slots only.
    If gSlotActive(k) Then
        If (gNoWeekday(s) And PowerOfTwo(WeekdayIndex(d))) <> 0 Then
            AddRule out, 9
        End If
    End If
    ' Rule 10: holiday opt-out, for active slots only.
    If gSlotActive(k) Then
        If gNoHoliday(s, d) Then
            AddRule out, 10
        End If
    End If
    BlockingRules = out
End Function

' 2 raised to n for n = 0 to 6 (the weekday bit masks).
Private Function PowerOfTwo(ByVal n As Long) As Long
    Select Case n
        Case 0
            PowerOfTwo = 1
        Case 1
            PowerOfTwo = 2
        Case 2
            PowerOfTwo = 4
        Case 3
            PowerOfTwo = 8
        Case 4
            PowerOfTwo = 16
        Case 5
            PowerOfTwo = 32
        Case 6
            PowerOfTwo = 64
        Case Else
            PowerOfTwo = 0
    End Select
End Function

' True when date index d exists and follows date index d - 1 by exactly one calendar day.
Public Function Consecutive(ByVal d As Long) As Boolean
    Consecutive = False
    If d <= 0 Then Exit Function
    If d >= gDateCount Then Exit Function
    If gDates(d) - gDates(d - 1) = 1 Then Consecutive = True
End Function

' True when staff s holds a Night cell on date index x.
Private Function NightOn(ByVal s As Long, ByVal x As Long) As Boolean
    Dim j As Long

    NightOn = False
    For j = 0 To gSlotCount - 1
        If gSlotKind(j) = K_NIGHT Then
            If gGrid(x, j) = s Then
                NightOn = True
                Exit Function
            End If
        End If
    Next j
End Function

' Rule 7 for staff s in slot k on date index d: True when the rest after night forbids it.
' Standby slots are never blocked. Backward only; the cell (d, k) itself is ignored.
Public Function RestBlocked(ByVal s As Long, ByVal d As Long, ByVal k As Long) As Boolean
    Dim n1 As Boolean
    Dim n2 As Boolean
    Dim n3 As Boolean
    Dim isNight As Boolean
    Dim x As Long

    RestBlocked = False
    If Not gSlotActive(k) Then Exit Function
    n1 = False
    n2 = False
    n3 = False
    If Consecutive(d) Then
        n1 = NightOn(s, d - 1)
        If Consecutive(d - 1) Then
            n2 = NightOn(s, d - 2)
            If Consecutive(d - 2) Then
                n3 = NightOn(s, d - 3)
            End If
        End If
    End If
    isNight = (gSlotKind(k) = K_NIGHT)
    If n1 And n2 Then
        RestBlocked = True
        Exit Function
    End If
    If n1 Then
        If isNight And gTwoNights(s) Then
            RestBlocked = False
        Else
            RestBlocked = True
        End If
        Exit Function
    End If
    If n2 And n3 Then
        RestBlocked = True
        Exit Function
    End If
    If isNight Then
        If Not gAltNights(s) Then
            ' one night block per run: any earlier night in the same run blocks a new one
            x = d
            Do While Consecutive(x)
                x = x - 1
                If NightOn(s, x) Then
                    RestBlocked = True
                    Exit Function
                End If
            Loop
        End If
    End If
End Function

' Number of date indexes d2 < d on which s holds an active slot in gGrid.
Public Function ActiveDatesBefore(ByVal s As Long, ByVal d As Long) As Long
    Dim n As Long
    Dim d2 As Long
    Dim j As Long

    n = 0
    For d2 = 0 To d - 1
        For j = 0 To gSlotCount - 1
            If gSlotActive(j) Then
                If gGrid(d2, j) = s Then
                    n = n + 1
                    Exit For
                End If
            End If
        Next j
    Next d2
    ActiveDatesBefore = n
End Function

' True when rule 8 is on, slot k is active, and the active dates of s before d plus the
' later dates on which s holds an approved active cell reach gMaxActive.
Public Function ForwardCapBlock(ByVal s As Long, ByVal d As Long, ByVal k As Long) As Boolean
    Dim n As Long
    Dim d2 As Long
    Dim j As Long

    ForwardCapBlock = False
    If Not gRuleOn(8) Then Exit Function
    If Not gSlotActive(k) Then Exit Function
    n = ActiveDatesBefore(s, d)
    For d2 = d + 1 To gDateCount - 1
        For j = 0 To gSlotCount - 1
            If gSlotActive(j) Then
                If gApproved(d2, j) Then
                    If gGrid(d2, j) = s Then
                        n = n + 1
                        Exit For
                    End If
                End If
            End If
        Next j
    Next d2
    If n >= gMaxActive Then ForwardCapBlock = True
End Function

Public Function HasRule(ByVal ruleList As String, ByVal r As Long) As Boolean
    HasRule = (InStr(1, "," & ruleList & ",", "," & CStr(r) & ",", vbBinaryCompare) > 0)
End Function

' The list without rule r, order kept.
Public Function WithoutRule(ByVal ruleList As String, ByVal r As Long) As String
    Dim parts() As String
    Dim i As Long
    Dim out As String

    out = ""
    If Len(ruleList) > 0 Then
        parts = Split(ruleList, ",")
        For i = 0 To UBound(parts)
            If StrComp(parts(i), CStr(r), vbBinaryCompare) <> 0 Then
                If Len(out) = 0 Then
                    out = parts(i)
                Else
                    out = out & "," & parts(i)
                End If
            End If
        Next i
    End If
    WithoutRule = out
End Function

' True when rule 7 is on, slot k is a Night slot, and putting s there would make an already
' approved later cell of s in the same run break rule 7. Cell (d, k) may be empty or a GAP
' code; it is never overwritten when it holds a person. The cell is written temporarily and
' restored: there is no exit between the write and the restore.
Public Function ForwardNightBlock(ByVal s As Long, ByVal d As Long, ByVal k As Long) As Boolean
    Dim saved As Long
    Dim x As Long
    Dim j As Long
    Dim runLen As Long
    Dim before() As Boolean
    Dim result As Boolean

    ForwardNightBlock = False
    If Not gRuleOn(7) Then Exit Function
    If gSlotKind(k) <> K_NIGHT Then Exit Function
    If gGrid(d, k) >= 0 Then Exit Function
    ' length of the run of consecutive dates after d
    runLen = 0
    x = d + 1
    Do While Consecutive(x)
        runLen = runLen + 1
        x = x + 1
    Loop
    If runLen = 0 Then Exit Function
    ' rest_blocked of every approved later cell of s, before the night is written
    ReDim before(1 To runLen, 0 To gSlotCount - 1)
    For x = d + 1 To d + runLen
        For j = 0 To gSlotCount - 1
            before(x - d, j) = False
            If gApproved(x, j) Then
                If gGrid(x, j) = s Then
                    before(x - d, j) = RestBlocked(s, x, j)
                End If
            End If
        Next j
    Next x
    saved = gGrid(d, k)
    gGrid(d, k) = s
    result = False
    For x = d + 1 To d + runLen
        For j = 0 To gSlotCount - 1
            If gApproved(x, j) Then
                If gGrid(x, j) = s Then
                    If Not before(x - d, j) Then
                        If RestBlocked(s, x, j) Then result = True
                    End If
                End If
            End If
        Next j
    Next x
    gGrid(d, k) = saved
    ForwardNightBlock = result
End Function

' Fills gEligible: per staff, the number of dates that are not exempt, not full-day leave
' and not opted out (weekday or holiday). gEligible must already be sized (staff count above 0).
Public Sub ComputeEligible()
    Dim s As Long
    Dim d As Long
    Dim n As Long
    Dim ok As Boolean

    If gStaffCount < 1 Then Exit Sub
    For s = 0 To gStaffCount - 1
        n = 0
        For d = 0 To gDateCount - 1
            ok = False
            If Not gExempt(s, d) Then
                If (gLeave(s, d) And M_ALL) = 0 Then
                    ok = True
                End If
            End If
            If (gNoWeekday(s) And PowerOfTwo(WeekdayIndex(d))) <> 0 Then ok = False
            If gNoHoliday(s, d) Then ok = False
            If ok Then n = n + 1
        Next d
        gEligible(s) = n
    Next s
End Sub

' Is a1/e1 strictly lower than a2/e2; requires e1, e2 > 0.
Public Function RatioLess(ByVal a1 As Long, ByVal e1 As Long, ByVal a2 As Long, ByVal e2 As Long) As Boolean
    RatioLess = (a1 * e2 < a2 * e1)
End Function

' One step of the Park-Miller generator with Schrage's method (Python next_rand). Integer only:
' every intermediate value stays inside the signed 32-bit range. Requires 1 <= x <= RAND_M - 1.
Public Function NextRand(ByVal x As Long) As Long
    Dim hi As Long
    Dim lo As Long
    Dim y As Long

    hi = x \ 127773
    lo = x Mod 127773
    y = 16807& * lo - 2836& * hi
    If y <= 0 Then
        y = y + RAND_M
    End If
    NextRand = y
End Function

' Rank per staff index (sheet order) for the date with this Excel serial (Python date_ranks).
' Seed 0 gives no shuffle: every rank is 0, so the order falls through to the name.
' The array is resized here (unallocated when nStaff is 0). seedValue is 0 or 1 to 999999999.
Public Sub DateRanks(ByVal seedValue As Long, ByVal serial As Long, ByVal nStaff As Long, ByRef ranks() As Long)
    Dim s As Long
    Dim x As Long
    Dim k As Long

    If nStaff < 1 Then
        Erase ranks
        Exit Sub
    End If
    ReDim ranks(0 To nStaff - 1)
    If seedValue = 0 Then
        For s = 0 To nStaff - 1
            ranks(s) = 0
        Next s
        Exit Sub
    End If
    x = (seedValue Mod (RAND_M - 1)) + 1
    x = NextRand(x)
    k = serial Mod (RAND_M - 1)
    If x <= (RAND_M - 1) - k Then
        x = x + k
    Else
        x = x - ((RAND_M - 1) - k)
    End If
    x = NextRand(x)
    x = NextRand(x)
    For s = 0 To nStaff - 1
        x = NextRand(x)
        ranks(s) = x
    Next s
End Sub

' True when staff x must be tried strictly before staff y (Python _before).
' mRanks must hold the ranks of the date being ordered.
Private Function CandBefore(ByVal x As Long, ByVal y As Long) As Boolean
    Dim zx As Boolean
    Dim zy As Boolean
    Dim nx As String
    Dim ny As String

    zx = (gEligible(x) = 0)
    zy = (gEligible(y) = 0)
    If zx <> zy Then
        CandBefore = zy
        Exit Function
    End If
    If Not zx Then
        If RatioLess(gActiveCount(x), gEligible(x), gActiveCount(y), gEligible(y)) Then
            CandBefore = True
            Exit Function
        End If
        If RatioLess(gActiveCount(y), gEligible(y), gActiveCount(x), gEligible(x)) Then
            CandBefore = False
            Exit Function
        End If
    End If
    If gStandbyCount(x) <> gStandbyCount(y) Then
        CandBefore = (gStandbyCount(x) < gStandbyCount(y))
        Exit Function
    End If
    If mRanks(x) <> mRanks(y) Then
        CandBefore = (mRanks(x) < mRanks(y))
        Exit Function
    End If
    nx = Norm(gStaff(x))
    ny = Norm(gStaff(y))
    If StrComp(nx, ny, vbBinaryCompare) <> 0 Then
        CandBefore = (StrComp(nx, ny, vbBinaryCompare) < 0)
        Exit Function
    End If
    CandBefore = False
End Function

' Staff indexes in the order they are tried for date index d: staff with no eligible dates
' last, then lowest active/eligible ratio, then fewest standby, then the seeded rank of
' that date, then name. Stable insertion sort. The array is resized here (unallocated
' when there is no staff).
Public Sub CandidateOrder(ByVal d As Long, ByRef order() As Long)
    Dim s As Long
    Dim i As Long
    Dim j As Long
    Dim cur As Long

    If gStaffCount < 1 Then
        Erase order
        Exit Sub
    End If
    DateRanks gSeed, gDates(d), gStaffCount, mRanks
    ReDim order(0 To gStaffCount - 1)
    For s = 0 To gStaffCount - 1
        order(s) = s
    Next s
    For i = 1 To gStaffCount - 1
        cur = order(i)
        j = i - 1
        Do
            If j < 0 Then Exit Do
            If Not CandBefore(cur, order(j)) Then Exit Do
            order(j + 1) = order(j)
            j = j - 1
        Loop
        order(j + 1) = cur
    Next i
End Sub
