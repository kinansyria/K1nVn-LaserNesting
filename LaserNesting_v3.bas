Attribute VB_Name = "LaserNestingV3"
Option Explicit
'=====================================================================
' LaserNesting v3 - CorelDRAW (VBA)  -  nesting for laser cutting
' Original author: TG:@K1nVn  |  License: GPL-3.0
'
' Install : Alt+F11 -> File -> Import File... -> select this .bas
' Run     : Tools -> Scripts -> Run Script... -> LaserNestingV3.LaserNesting
'           (older versions: Tools -> Macros -> Macro Manager)
' Update  : first remove the old module (VBA editor: right-click it ->
'           Remove, answer No to export), then import the new file.
'
' Sections: ShapeEngine (real-shape nesting, raster + genetic search),
'           RectEngine (bounding-box MaxRects), helpers, CorelDRAW glue.
' Set UI_ARABIC = False below if dialog text shows as ???? on your PC.
'=====================================================================
Private Const UI_ARABIC As Boolean = True

'=====================================================================
'
'=====================================================================

Private Const NE_INF As Long = 2147483647
Private Const NE_XW As Double = 0.25

Private neCell As Double
Private neGap As Double
Private neRf As Double
Private neH As Long
Private neNAng As Long
Private neAngles() As Double
Private neNewSheets As Boolean
Private neMaxSheets As Long
Private neOverflow As Boolean
Private neTimeLimit As Double
Private neMaxGen As Long
Private neSeed As Long
Private neOvCells As Long
Private nePi As Double

Private neNP As Long
Private nePts() As Variant
Private neRingS() As Variant
Private neRingC() As Variant
Private neRingK() As Variant
Private nePCx() As Double
Private nePCy() As Double
Private nePClass() As Long
Private nePArea() As Long
Private nePBw() As Double
Private nePDiag() As Double
Private neSigStr() As String
Private neSigH() As Double
Private neNClass As Long
Private neClassRep() As Long

Private neFrPts As Variant
Private neFrS As Variant
Private neFrC As Variant
Private neFrK As Variant

Private neNDef As Long
Private neDefUW() As Long
Private neDefUH() As Long
Private neDefOX() As Double
Private neDefOY() As Double
Private neDefHasBlk() As Boolean
Private neDefBlkOff() As Variant
Private neDefBlkRuns() As Variant
Private neTplDef As Long

Private rsValid() As Boolean
Private rsPW() As Long
Private rsPH() As Long
Private rsCW() As Long
Private rsCH() As Long
Private rsArea() As Long
Private rsCgx() As Double
Private rsCgy() As Double
Private rsRunBase() As Long
Private rsOffBase() As Long
Private rsLonBase() As Long
Private rsNKey() As Long
Private rsKeyRows() As Long
Private poolRuns() As Long
Private poolRunsTop As Long
Private poolOff() As Long
Private poolOffTop As Long
Private poolLon() As Long
Private poolLonTop As Long

Private tcOff() As Long
Private tcRuns() As Long
Private toOff() As Long
Private toRuns() As Long
Private toCount As Long

Private slHead() As Long
Private slG() As Long
Private slHint() As Long
Private slGW() As Long
Private slGH() As Long
Private slMaxY() As Long
Private slCap As Long
Private slRows As Long
Private slKeys As Long
Private slUsedOv As Boolean
Private slN As Long
Private ndA() As Long
Private ndB() As Long
Private ndN() As Long
Private ndTop As Long
Private ndFree As Long
Private ivBuf() As Long
Private fpX As Long
Private fpY As Long
Private efFail() As Boolean

Private evPlPart() As Long
Private evPlSheet() As Long
Private evPlX() As Long
Private evPlY() As Long
Private evPlAng() As Long
Private evNPl As Long
Private evUn() As Long
Private evNUn As Long
Private evScore(0 To 4) As Double
Private evSheetCount As Long
Private evAngOf() As Long

Private bsPlPart() As Long
Private bsPlSheet() As Long
Private bsPlX() As Long
Private bsPlY() As Long
Private bsPlAng() As Long
Private bsNPl As Long
Private bsUn() As Long
Private bsNUn As Long
Private bsSheetCount As Long
Private neGens As Long
Private bsScore(0 To 4) As Double
Private bsHave As Boolean

Private popOrd() As Long
Private popGen() As Long
Private popSc() As Double
Private neRndS As Double

Private neDayOff As Double
Private neLastT As Double

'=====================================================================
'=====================================================================
Private Const RE_EPS As Double = 0.0001
Private Const RE_BIG As Double = 1000000#

Private reNI As Long
Private reIW() As Double
Private reIH() As Double
Private reNS As Long
Private reSW() As Double
Private reSH() As Double
Private reTplW As Double
Private reTplH As Double
Private reGap As Double
Private reMargin As Double
Private reRotate As Boolean
Private reNew As Boolean
Private reMaxS As Long
Private reOvf As Boolean
Private reSortMode As Long
Private reOvW As Double

Private bnW() As Double
Private bnH() As Double
Private bnOX() As Double
Private bnOY() As Double
Private bnMaxY() As Double
Private bnCnt() As Long
Private frX() As Double
Private frY() As Double
Private frW() As Double
Private frH() As Double
Private frCap As Long
Private tmX() As Double
Private tmY() As Double
Private tmW() As Double
Private tmH() As Double
Private tmN As Long
Private reRX As Double
Private reRY As Double
Private reRW As Double
Private reRH As Double
Private reRRot As Boolean

Private rcId() As Long
Private rcSheet() As Long
Private rcX() As Double
Private rcY() As Double
Private rcRot() As Long
Private rcN As Long
Private rcUn() As Long
Private rcNUn As Long
Private rcSheets As Long
Private rcScore(0 To 4) As Double
Private rbId() As Long
Private rbSheet() As Long
Private rbX() As Double
Private rbY() As Double
Private rbRW() As Double
Private rbRH() As Double
Private rbRot() As Long
Private rbN As Long
Private rbUn() As Long
Private rbNUn As Long
Private rbSheets As Long
Private rbScore(0 To 4) As Double
Private rbHave As Boolean
Private rcRW() As Double
Private rcRH() As Double
Private rbSortName As Long
Private rbMethName As Long

'=====================================================================
'=====================================================================
Private glX() As Double
Private glY() As Double
Private glN As Long
Private glRS() As Long
Private glRC() As Long
Private glRK() As Long
Private glNR As Long
Private glComp As Long

'=====================================================================
'=====================================================================
Private Const CD_NONE As Long = -1

Private cdMode As Long
Private cdCellMM As Double
Private cdRot As Long
Private cdTime As Double
Private cdGapMM As Double
Private cdMarginMM As Double
Private cdSort As Long
Private cdSource As Long
Private cdOvf As Boolean
Private cdNew As Boolean
Private cdMaxS As Long
Private cdNewPages As Boolean
Private cdSheetGapMM As Double

Private itN As Long
Private itObj() As Long
Private itPts() As Variant
Private itRS() As Variant
Private itRC() As Variant
Private itRK() As Variant
Private itMinX() As Double
Private itMaxX() As Double
Private itMinY() As Double
Private itMaxY() As Double
Private itSig() As String
Private itRect() As Boolean
Private itSkipped As Long

'=====================================================================
'=====================================================================
'#LO_SKIP_BEGIN
#If VBA7 Then
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#Else
    Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#End If
Private cdReg() As Object
Private cdRegN As Long
'#LO_SKIP_END

'=====================================================================
'=====================================================================
Private Sub NE_Reset()
    neNP = 0
    neNDef = 0
    neTplDef = 0
    neNClass = 0
    neGens = 0
    bsNPl = 0
    bsNUn = 0
    bsSheetCount = 0
    ReDim nePts(0 To 15)
    ReDim neRingS(0 To 15)
    ReDim neRingC(0 To 15)
    ReDim neRingK(0 To 15)
    ReDim nePCx(0 To 15)
    ReDim nePCy(0 To 15)
    ReDim nePClass(0 To 15)
    ReDim nePArea(0 To 15)
    ReDim nePBw(0 To 15)
    ReDim nePDiag(0 To 15)
    ReDim neClassRep(0 To 15)
    ReDim neDefUW(0 To 7)
    ReDim neDefUH(0 To 7)
    ReDim neDefOX(0 To 7)
    ReDim neDefOY(0 To 7)
    ReDim neDefHasBlk(0 To 7)
    ReDim neDefBlkOff(0 To 7)
    ReDim neDefBlkRuns(0 To 7)
    ReDim neSigStr(0 To 15)
    ReDim neSigH(0 To 15)
    nePi = 4# * Atn(1#)
End Sub

Private Sub NE_SetParams(ByVal cellSize As Double, ByVal gap As Double, ByVal nAng As Long, ByVal angles As Variant, _
                        ByVal newSheets As Boolean, ByVal maxSheets As Long, ByVal overflow As Boolean, _
                        ByVal timeLimit As Double, ByVal maxGen As Long, ByVal seed As Long)
    Dim i As Long
    neCell = cellSize
    neGap = gap
    neRf = gap / (2# * cellSize) + 0.75
    neH = -Int(-neRf)
    neNAng = nAng
    ReDim neAngles(0 To nAng - 1)
    For i = 0 To nAng - 1
        neAngles(i) = CDbl(angles(i))
    Next i
    neNewSheets = newSheets
    neMaxSheets = maxSheets
    neOverflow = overflow
    neTimeLimit = timeLimit
    neMaxGen = maxGen
    neSeed = seed
End Sub

Private Function NE_AddPart(ByVal pts As Variant, ByVal ringStart As Variant, ByVal ringClosed As Variant, _
                           ByVal ringComp As Variant, ByVal sig As String) As Long
    Dim p As Long, i As Long, n As Long, cls As Long, found As Boolean
    p = neNP
    If p > UBound(nePts) Then
        n = (UBound(nePts) + 1) * 2 - 1
        ReDim Preserve nePts(0 To n)
        ReDim Preserve neRingS(0 To n)
        ReDim Preserve neRingC(0 To n)
        ReDim Preserve neRingK(0 To n)
        ReDim Preserve nePCx(0 To n)
        ReDim Preserve nePCy(0 To n)
        ReDim Preserve nePClass(0 To n)
        ReDim Preserve nePArea(0 To n)
        ReDim Preserve nePBw(0 To n)
        ReDim Preserve nePDiag(0 To n)
    End If
    nePts(p) = NE_ToDoubles(pts)
    neRingS(p) = NE_ToLongs(ringStart)
    neRingC(p) = NE_ToLongs(ringClosed)
    neRingK(p) = NE_ToLongs(ringComp)
    Dim v As Variant
    v = nePts(p)
    Dim minX As Double, maxX As Double, minY As Double, maxY As Double
    minX = 1E+30: maxX = -1E+30: minY = 1E+30: maxY = -1E+30
    For i = 0 To UBound(v) Step 2
        If v(i) < minX Then
            minX = v(i)
        End If
        If v(i) > maxX Then
            maxX = v(i)
        End If
        If v(i + 1) < minY Then
            minY = v(i + 1)
        End If
        If v(i + 1) > maxY Then
            maxY = v(i + 1)
        End If
    Next i
    nePCx(p) = (minX + maxX) / 2#
    nePCy(p) = (minY + maxY) / 2#
    nePBw(p) = maxX - minX
    nePDiag(p) = Sqr((maxX - minX) * (maxX - minX) + (maxY - minY) * (maxY - minY))
    Dim h As Double, c As Long
    cls = -1
    h = -1#
    If Len(sig) > 0 Then
        h = NE_Hash(sig)
        For c = 0 To neNClass - 1
            If neSigH(c) = h Then
                If neSigStr(c) = sig Then
                    cls = c
                    Exit For
                End If
            End If
        Next c
    End If
    If cls = -1 Then
        cls = neNClass
        neNClass = neNClass + 1
        If cls > UBound(neClassRep) Then
            ReDim Preserve neClassRep(0 To (UBound(neClassRep) + 1) * 2 - 1)
            ReDim Preserve neSigStr(0 To UBound(neClassRep))
            ReDim Preserve neSigH(0 To UBound(neClassRep))
        End If
        neClassRep(cls) = p
        neSigStr(cls) = sig
        neSigH(cls) = h
    End If
    nePClass(p) = cls
    neNP = neNP + 1
    NE_AddPart = p
End Function

Private Sub NE_SetFrame(ByVal pts As Variant, ByVal ringStart As Variant, ByVal ringClosed As Variant, ByVal ringComp As Variant)
    neFrPts = NE_ToDoubles(pts)
    neFrS = NE_ToLongs(ringStart)
    neFrC = NE_ToLongs(ringClosed)
    neFrK = NE_ToLongs(ringComp)
End Sub

Private Function NE_NewDef() As Long
    Dim n As Long
    If neNDef > UBound(neDefUW) Then
        n = (UBound(neDefUW) + 1) * 2 - 1
        ReDim Preserve neDefUW(0 To n)
        ReDim Preserve neDefUH(0 To n)
        ReDim Preserve neDefOX(0 To n)
        ReDim Preserve neDefOY(0 To n)
        ReDim Preserve neDefHasBlk(0 To n)
        ReDim Preserve neDefBlkOff(0 To n)
        ReDim Preserve neDefBlkRuns(0 To n)
    End If
    neDefHasBlk(neNDef) = False
    NE_NewDef = neNDef
    neNDef = neNDef + 1
End Function

Private Function NE_AddRectSheet(ByVal w As Double, ByVal h As Double, ByVal margin As Double) As Long
    Dim d As Long, uw As Long, uh As Long
    d = NE_NewDef()
    uw = Int((w - 2# * margin) / neCell)
    uh = Int((h - 2# * margin) / neCell)
    If uw < 0 Then
        uw = 0
    End If
    If uh < 0 Then
        uh = 0
    End If
    neDefUW(d) = uw
    neDefUH(d) = uh
    neDefOX(d) = margin
    neDefOY(d) = margin
    NE_AddRectSheet = d
End Function

Private Function NE_AddFrameSheet(ByVal w As Double, ByVal h As Double, ByVal margin As Double, _
                                 ByVal l As Double, ByVal t As Double) As Long
    Dim d As Long, uw As Long, uh As Long, nPts As Long, i As Long, r As Long, k As Long
    Dim rx() As Double, ry() As Double, core() As Byte, v As Variant
    d = NE_NewDef()
    uw = -Int(-(w / neCell - 0.000001))
    uh = -Int(-(h / neCell - 0.000001))
    If uw < 1 Then
        uw = 1
    End If
    If uh < 1 Then
        uh = 1
    End If
    v = neFrPts
    nPts = (UBound(v) + 1) \ 2
    ReDim rx(0 To nPts - 1)
    ReDim ry(0 To nPts - 1)
    For i = 0 To nPts - 1
        rx(i) = v(2 * i)
        ry(i) = v(2 * i + 1)
    Next i
    ReDim core(0 To uh - 1, 0 To uw - 1)
    NE_RasterCore rx, ry, nPts, neFrS, neFrC, neFrK, neCell, l, t, uw, uh, core
    ReDim tcOff(0 To uh)
    ReDim tcRuns(0 To 63)
    Dim tn As Long, inRun As Boolean, s0 As Long, c As Long, started As Boolean
    tn = 0
    For r = 0 To uh - 1
        tcOff(r) = tn
        c = 0
        Do While c < uw
            If core(r, c) = 0 Then
                s0 = c
                Do While c < uw
                    If core(r, c) <> 0 Then
                        Exit Do
                    End If
                    c = c + 1
                Loop
                NE_TcPush tn, s0, c - 1
            Else
                c = c + 1
            End If
        Loop
    Next r
    tcOff(uh) = tn
    Dim rad As Double, gw As Long, gh As Long
    rad = margin / neCell - neRf + 0.75
    If rad < 0.75 Then
        rad = 0.75
    End If
    gw = uw + 2 * neH
    gh = uh + 2 * neH
    NE_DilateToRuns uh, rad, neH, neH, gw, gh
    neDefUW(d) = uw
    neDefUH(d) = uh
    neDefOX(d) = 0#
    neDefOY(d) = 0#
    neDefHasBlk(d) = True
    Dim bo() As Long, br() As Long
    ReDim bo(0 To gh)
    If toCount > 0 Then
        ReDim br(0 To toCount - 1)
    Else
        ReDim br(0 To 0)
    End If
    For i = 0 To gh
        bo(i) = toOff(i)
    Next i
    For i = 0 To toCount - 1
        br(i) = toRuns(i)
    Next i
    neDefBlkOff(d) = bo
    neDefBlkRuns(d) = br
    NE_AddFrameSheet = d
End Function

Private Sub NE_SetTemplate(ByVal d As Long)
    neTplDef = d
End Sub

Private Function NE_ResCount() As Long
    NE_ResCount = bsNPl
End Function
Private Function NE_ResPart(ByVal i As Long) As Long
    NE_ResPart = bsPlPart(i)
End Function
Private Function NE_ResSheet(ByVal i As Long) As Long
    NE_ResSheet = bsPlSheet(i)
End Function
Private Function NE_ResX(ByVal i As Long) As Long
    NE_ResX = bsPlX(i)
End Function
Private Function NE_ResY(ByVal i As Long) As Long
    NE_ResY = bsPlY(i)
End Function
Private Function NE_ResAngle(ByVal i As Long) As Double
    NE_ResAngle = neAngles(bsPlAng(i))
End Function
Private Function NE_ResUnCount() As Long
    NE_ResUnCount = bsNUn
End Function
Private Function NE_ResUnplaced(ByVal i As Long) As Long
    NE_ResUnplaced = bsUn(i)
End Function
Private Function NE_ResSheetCount() As Long
    NE_ResSheetCount = bsSheetCount
End Function
Private Function NE_ResGenerations() As Long
    NE_ResGenerations = neGens
End Function
Private Function NE_ResCell() As Double
    NE_ResCell = neCell
End Function

Private Function NE_Dump() As Variant
    Dim a() As Double, i As Long, n As Long
    n = 3 + bsNPl * 5 + bsNUn
    ReDim a(0 To n - 1)
    a(0) = bsNPl
    a(1) = bsNUn
    a(2) = bsSheetCount
    For i = 0 To bsNPl - 1
        a(3 + i * 5) = bsPlPart(i)
        a(4 + i * 5) = bsPlSheet(i)
        a(5 + i * 5) = bsPlX(i)
        a(6 + i * 5) = bsPlY(i)
        a(7 + i * 5) = neAngles(bsPlAng(i))
    Next i
    For i = 0 To bsNUn - 1
        a(3 + bsNPl * 5 + i) = bsUn(i)
    Next i
    NE_Dump = a
End Function

'=====================================================================
'=====================================================================
Private Function NE_Hash(ByVal sg As String) As Double
    Dim h As Double, i As Long
    h = 7#
    For i = 1 To Len(sg)
        h = h * 31# + AscW(Mid$(sg, i, 1))
        h = h - Int(h / 2147483629#) * 2147483629#
    Next i
    NE_Hash = h
End Function

Private Function NE_ToDoubles(ByVal v As Variant) As Variant
    Dim a() As Double, i As Long
    ReDim a(0 To UBound(v))
    For i = 0 To UBound(v)
        a(i) = CDbl(v(i))
    Next i
    NE_ToDoubles = a
End Function

Private Function NE_ToLongs(ByVal v As Variant) As Variant
    Dim a() As Long, i As Long
    ReDim a(0 To UBound(v))
    For i = 0 To UBound(v)
        a(i) = CLng(v(i))
    Next i
    NE_ToLongs = a
End Function

Private Function NE_Now() As Double
    Dim t As Double
    t = Timer
    If t < neLastT Then
        neDayOff = neDayOff + 86400#
    End If
    neLastT = t
    NE_Now = t + neDayOff
End Function

Private Sub NE_TcPush(ByRef tn As Long, ByVal a As Long, ByVal b As Long)
    If tn + 1 > UBound(tcRuns) Then
        ReDim Preserve tcRuns(0 To (UBound(tcRuns) + 1) * 2 - 1)
    End If
    tcRuns(tn) = a
    tcRuns(tn + 1) = b
    tn = tn + 2
End Sub

Private Sub NE_ToPush(ByVal a As Long, ByVal b As Long)
    If toCount + 1 > UBound(toRuns) Then
        ReDim Preserve toRuns(0 To (UBound(toRuns) + 1) * 2 - 1)
    End If
    toRuns(toCount) = a
    toRuns(toCount + 1) = b
    toCount = toCount + 2
End Sub

Private Function NE_Rnd() As Double
    neRndS = neRndS * 16807#
    neRndS = neRndS - Int(neRndS / 2147483647#) * 2147483647#
    NE_Rnd = (neRndS - 1#) / 2147483646#
End Function

'=====================================================================
'=====================================================================
Private Sub NE_RasterCore(rx() As Double, ry() As Double, ByVal nPts As Long, ByVal rS As Variant, ByVal rC As Variant, _
                          ByVal rK As Variant, ByVal c As Double, ByVal minX As Double, ByVal maxY As Double, _
                          ByVal cw As Long, ByVal ch As Long, core() As Byte)
    Dim nR As Long, k As Long, k2 As Long, compId As Long
    nR = UBound(rS) + 1
    k = 0
    Do While k < nR
        compId = rK(k)
        k2 = k
        Do While k2 + 1 < nR
            If rK(k2 + 1) <> compId Then
                Exit Do
            End If
            k2 = k2 + 1
        Loop
        NE_RasterComp rx, ry, nPts, rS, rC, k, k2, c, minX, maxY, cw, ch, core
        k = k2 + 1
    Loop
End Sub

Private Sub NE_RasterComp(rx() As Double, ry() As Double, ByVal nPts As Long, ByVal rS As Variant, ByVal rC As Variant, _
                          ByVal kFrom As Long, ByVal kTo As Long, ByVal c As Double, ByVal minX As Double, _
                          ByVal maxY As Double, ByVal cw As Long, ByVal ch As Long, core() As Byte)
    Dim nR As Long, k As Long, i As Long, j As Long, p0 As Long, p1 As Long, n As Long, segCount As Long
    Dim cMin As Long, cMax As Long, rMin As Long, rMax As Long, cx As Long, cy As Long
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, L As Double, steps As Long, t As Long
    Dim px As Double, py As Double, ymin As Double, ymax As Double, rowLo As Long, rowHi As Long
    Dim rr As Long, s As Long, yy As Double, xx As Double, cnt() As Integer, sub0 As Long
    Dim SUBV(0 To 2) As Double
    SUBV(0) = 0.05: SUBV(1) = 0.5: SUBV(2) = 0.95
    nR = UBound(rS) + 1
    cMin = cw: cMax = -1: rMin = ch: rMax = -1
    For k = kFrom To kTo
        p0 = rS(k)
        If k + 1 < nR Then
            p1 = rS(k + 1) - 1
        Else
            p1 = nPts - 1
        End If
        For i = p0 To p1
            cx = Int((rx(i) - minX) / c)
            cy = Int((maxY - ry(i)) / c)
            If cx < 0 Then
                cx = 0
            End If
            If cx > cw - 1 Then
                cx = cw - 1
            End If
            If cy < 0 Then
                cy = 0
            End If
            If cy > ch - 1 Then
                cy = ch - 1
            End If
            If cx < cMin Then
                cMin = cx
            End If
            If cx > cMax Then
                cMax = cx
            End If
            If cy < rMin Then
                rMin = cy
            End If
            If cy > rMax Then
                rMax = cy
            End If
        Next i
    Next k
    If cMax < 0 Then
        Exit Sub
    End If
    ReDim cnt(0 To (rMax - rMin + 1) * 3 - 1, 0 To cMax - cMin + 1)
    For k = kFrom To kTo
        p0 = rS(k)
        If k + 1 < nR Then
            p1 = rS(k + 1) - 1
        Else
            p1 = nPts - 1
        End If
        n = p1 - p0 + 1
        If n < 1 Then
            GoTo NextRing
        End If
        If rC(k) <> 0 Then
            segCount = n
        Else
            segCount = n - 1
        End If
        If n = 1 Then
            segCount = 1
        End If
        For i = 0 To segCount - 1
            j = (i + 1) Mod n
            x1 = rx(p0 + i): y1 = ry(p0 + i)
            x2 = rx(p0 + j): y2 = ry(p0 + j)
            L = Sqr((x2 - x1) * (x2 - x1) + (y2 - y1) * (y2 - y1))
            steps = -Int(-(L / (c * 0.5)))
            If steps < 1 Then
                steps = 1
            End If
            For t = 0 To steps
                px = x1 + (x2 - x1) * t / steps
                py = y1 + (y2 - y1) * t / steps
                cx = Int((px - minX) / c)
                cy = Int((maxY - py) / c)
                If cx < 0 Then
                    cx = 0
                End If
                If cx > cw - 1 Then
                    cx = cw - 1
                End If
                If cy < 0 Then
                    cy = 0
                End If
                If cy > ch - 1 Then
                    cy = ch - 1
                End If
                core(cy, cx) = 1
            Next t
            If rC(k) <> 0 And y1 <> y2 Then
                If y1 < y2 Then
                    ymin = y1: ymax = y2
                Else
                    ymin = y2: ymax = y1
                End If
                rowLo = Int((maxY - ymax) / c) - 1
                rowHi = Int((maxY - ymin) / c) + 1
                If rowLo < rMin Then
                    rowLo = rMin
                End If
                If rowHi > rMax Then
                    rowHi = rMax
                End If
                For rr = rowLo To rowHi
                    For s = 0 To 2
                        yy = maxY - (rr + SUBV(s)) * c
                        If yy >= ymin And yy < ymax Then
                            xx = x1 + (yy - y1) * (x2 - x1) / (y2 - y1)
                            cx = Int((xx - minX) / c)
                            If cx < cMin Then
                                cx = cMin
                            End If
                            If cx > cMax Then
                                cx = cMax
                            End If
                            sub0 = (rr - rMin) * 3 + s
                            cnt(sub0, cx - cMin) = cnt(sub0, cx - cMin) + 1
                        End If
                    Next s
                Next rr
            End If
        Next i
NextRing:
    Next k
    Dim par As Long, q As Long, cc As Long
    For rr = rMin To rMax
        For s = 0 To 2
            par = 0
            sub0 = (rr - rMin) * 3 + s
            For cc = cMin To cMax
                q = cnt(sub0, cc - cMin)
                If par <> 0 Or q <> 0 Then
                    core(rr, cc) = 1
                End If
                par = par Xor (q And 1)
            Next cc
        Next s
    Next rr
End Sub

Private Sub NE_DilateToRuns(ByVal nRows As Long, ByVal rad As Double, ByVal offX As Long, ByVal offY As Long, _
                            ByVal outW As Long, ByVal outH As Long)
    Dim dg() As Long, hw() As Long, dyMax As Long, dy As Long, r As Long, k As Long, tgt As Long
    Dim w As Long, lo As Long, hi As Long, x As Long, acc As Long, inRun As Boolean, st As Long, v As Double
    dyMax = Int(rad)
    ReDim hw(0 To dyMax)
    For dy = 0 To dyMax
        v = rad * rad - dy * dy
        If v < 0 Then
            v = 0
        End If
        hw(dy) = Int(Sqr(v))
    Next dy
    If outH < 1 Then
        outH = 1
    End If
    ReDim dg(0 To outH - 1, 0 To outW)
    For r = 0 To nRows - 1
        For k = tcOff(r) To tcOff(r + 1) - 2 Step 2
            For dy = -dyMax To dyMax
                tgt = r + offY + dy
                If tgt >= 0 And tgt < outH Then
                    w = hw(Abs(dy))
                    lo = tcRuns(k) + offX - w
                    hi = tcRuns(k + 1) + offX + w
                    If lo < 0 Then
                        lo = 0
                    End If
                    If hi > outW - 1 Then
                        hi = outW - 1
                    End If
                    If lo <= hi Then
                        dg(tgt, lo) = dg(tgt, lo) + 1
                        dg(tgt, hi + 1) = dg(tgt, hi + 1) - 1
                    End If
                End If
            Next dy
        Next k
    Next r
    ReDim toOff(0 To outH)
    ReDim toRuns(0 To 63)
    toCount = 0
    For r = 0 To outH - 1
        toOff(r) = toCount
        acc = 0
        inRun = False
        For x = 0 To outW - 1
            acc = acc + dg(r, x)
            If acc > 0 Then
                If Not inRun Then
                    inRun = True
                    st = x
                End If
            Else
                If inRun Then
                    NE_ToPush st, x - 1
                    inRun = False
                End If
            End If
        Next x
        If inRun Then
            NE_ToPush st, outW - 1
        End If
    Next r
    toOff(outH) = toCount
End Sub

'=====================================================================
'=====================================================================
Private Sub NE_BuildRaster(ByVal key As Long, ByVal p As Long, ByVal aIdx As Long)
    Dim pts As Variant, nPts As Long, i As Long, r As Long
    Dim rx() As Double, ry() As Double, ang As Double, cs As Double, sn As Double, dx As Double, dy As Double
    Dim minX As Double, maxX As Double, minY As Double, maxY As Double, cw As Long, ch As Long
    pts = nePts(p)
    nPts = (UBound(pts) + 1) \ 2
    ReDim rx(0 To nPts - 1)
    ReDim ry(0 To nPts - 1)
    ang = neAngles(aIdx)
    If ang <> 0 Then
        cs = Cos(ang * nePi / 180#)
        sn = Sin(ang * nePi / 180#)
    End If
    minX = 1E+30: maxX = -1E+30: minY = 1E+30: maxY = -1E+30
    For i = 0 To nPts - 1
        If ang = 0 Then
            rx(i) = pts(2 * i)
            ry(i) = pts(2 * i + 1)
        Else
            dx = pts(2 * i) - nePCx(p)
            dy = pts(2 * i + 1) - nePCy(p)
            rx(i) = nePCx(p) + dx * cs - dy * sn
            ry(i) = nePCy(p) + dx * sn + dy * cs
        End If
        If rx(i) < minX Then
            minX = rx(i)
        End If
        If rx(i) > maxX Then
            maxX = rx(i)
        End If
        If ry(i) < minY Then
            minY = ry(i)
        End If
        If ry(i) > maxY Then
            maxY = ry(i)
        End If
    Next i
    cw = -Int(-((maxX - minX) / neCell - 0.000001))
    ch = -Int(-((maxY - minY) / neCell - 0.000001))
    If cw < 1 Then
        cw = 1
    End If
    If ch < 1 Then
        ch = 1
    End If
    Dim core() As Byte
    ReDim core(0 To ch - 1, 0 To cw - 1)
    NE_RasterComp2 rx, ry, nPts, neRingS(p), neRingC(p), neRingK(p), minX, maxY, cw, ch, core
    Dim tn As Long, c As Long, s0 As Long, area As Long
    ReDim tcOff(0 To ch)
    ReDim tcRuns(0 To 63)
    tn = 0
    area = 0
    For r = 0 To ch - 1
        tcOff(r) = tn
        c = 0
        Do While c < cw
            If core(r, c) <> 0 Then
                s0 = c
                Do While c < cw
                    If core(r, c) = 0 Then
                        Exit Do
                    End If
                    c = c + 1
                Loop
                NE_TcPush tn, s0, c - 1
                area = area + (c - s0)
            Else
                c = c + 1
            End If
        Loop
    Next r
    tcOff(ch) = tn
    Dim pw As Long, ph As Long
    pw = cw + 2 * neH
    ph = ch + 2 * neH
    NE_DilateToRuns ch, neRf, neH, neH, pw, ph
    rsPW(key) = pw: rsPH(key) = ph: rsCW(key) = cw: rsCH(key) = ch: rsArea(key) = area
    rsRunBase(key) = poolRunsTop
    rsOffBase(key) = poolOffTop
    rsLonBase(key) = poolLonTop
    NE_PoolEnsure toCount, ph + 1, ph
    For i = 0 To toCount - 1
        poolRuns(poolRunsTop + i) = toRuns(i)
    Next i
    poolRunsTop = poolRunsTop + toCount
    For i = 0 To ph
        poolOff(poolOffTop + i) = toOff(i)
    Next i
    poolOffTop = poolOffTop + ph + 1
    Dim lon() As Long, lenR As Long, m As Long, k As Long, sumX As Double, sumY As Double, cntC As Double, ln As Long
    ReDim lon(0 To ph - 1)
    sumX = 0: sumY = 0: cntC = 0
    For r = 0 To ph - 1
        m = 0
        For i = toOff(r) To toOff(r + 1) - 2 Step 2
            ln = toRuns(i + 1) - toRuns(i) + 1
            If ln > m Then
                m = ln
            End If
            cntC = cntC + ln
            sumX = sumX + (toRuns(i) + toRuns(i + 1)) / 2# * ln
            sumY = sumY + r * ln
        Next i
        lon(r) = m
        poolLon(poolLonTop + r) = m
    Next r
    poolLonTop = poolLonTop + ph
    Dim best As Long, bestV As Long, nk As Long
    nk = 0
    For k = 0 To 3
        best = -1: bestV = 0
        For r = 0 To ph - 1
            If lon(r) > bestV Then
                bestV = lon(r)
                best = r
            End If
        Next r
        If best >= 0 Then
            rsKeyRows(key * 4 + nk) = best
            nk = nk + 1
            lon(best) = -1
        End If
    Next k
    rsNKey(key) = nk
    If cntC > 0 Then
        rsCgx(key) = sumX / cntC
        rsCgy(key) = sumY / cntC
    Else
        rsCgx(key) = 0#
        rsCgy(key) = 0#
    End If
    rsValid(key) = True
End Sub

Private Sub NE_RasterComp2(rx() As Double, ry() As Double, ByVal nPts As Long, ByVal rS As Variant, ByVal rC As Variant, _
                           ByVal rK As Variant, ByVal minX As Double, ByVal maxY As Double, _
                           ByVal cw As Long, ByVal ch As Long, core() As Byte)
    NE_RasterCore rx, ry, nPts, rS, rC, rK, neCell, minX, maxY, cw, ch, core
End Sub

Private Sub NE_PoolEnsure(ByVal nRuns As Long, ByVal nOff As Long, ByVal nLon As Long)
    Dim n As Long
    If poolRunsTop + nRuns > UBound(poolRuns) Then
        n = (UBound(poolRuns) + 1) * 2
        Do While n <= poolRunsTop + nRuns
            n = n * 2
        Loop
        ReDim Preserve poolRuns(0 To n - 1)
    End If
    If poolOffTop + nOff > UBound(poolOff) Then
        n = (UBound(poolOff) + 1) * 2
        Do While n <= poolOffTop + nOff
            n = n * 2
        Loop
        ReDim Preserve poolOff(0 To n - 1)
    End If
    If poolLonTop + nLon > UBound(poolLon) Then
        n = (UBound(poolLon) + 1) * 2
        Do While n <= poolLonTop + nLon
            n = n * 2
        Loop
        ReDim Preserve poolLon(0 To n - 1)
    End If
End Sub

'=====================================================================
'=====================================================================
Private Function NE_NewNode(ByVal a As Long, ByVal b As Long) As Long
    Dim n As Long
    If ndFree <> 0 Then
        n = ndFree
        ndFree = ndN(n)
    Else
        ndTop = ndTop + 1
        If ndTop > UBound(ndA) Then
            ReDim Preserve ndA(0 To (UBound(ndA) + 1) * 2 - 1)
            ReDim Preserve ndB(0 To UBound(ndA))
            ReDim Preserve ndN(0 To UBound(ndA))
        End If
        n = ndTop
    End If
    ndA(n) = a
    ndB(n) = b
    ndN(n) = 0
    NE_NewNode = n
End Function

Private Sub NE_InsertRun(ByVal y As Long, ByVal s As Long, ByVal a As Long, ByVal b As Long)
    Dim prev As Long, cur As Long, nx As Long, nn As Long
    prev = 0
    cur = slHead(y, s)
    Do While cur <> 0
        If ndB(cur) < a - 1 Then
            prev = cur
            cur = ndN(cur)
        Else
            Exit Do
        End If
    Loop
    Do While cur <> 0
        If ndA(cur) > b + 1 Then
            Exit Do
        End If
        If ndA(cur) < a Then
            a = ndA(cur)
        End If
        If ndB(cur) > b Then
            b = ndB(cur)
        End If
        nx = ndN(cur)
        ndN(cur) = ndFree
        ndFree = cur
        cur = nx
    Loop
    nn = NE_NewNode(a, b)
    ndN(nn) = cur
    If prev = 0 Then
        slHead(y, s) = nn
    Else
        ndN(prev) = nn
    End If
End Sub

Private Sub NE_UpdateG(ByVal y As Long, ByVal s As Long)
    Dim cur As Long, prevEnd As Long, best As Long, g As Long
    prevEnd = 0
    best = 0
    cur = slHead(y, s)
    Do While cur <> 0
        g = ndA(cur) - prevEnd
        If g > best Then
            best = g
        End If
        prevEnd = ndB(cur) + 1
        cur = ndN(cur)
    Loop
    g = slGW(s) - prevEnd
    If g > best Then
        best = g
    End If
    slG(y, s) = best + 1
End Sub

Private Sub NE_InitSlot(ByVal s As Long, ByVal d As Long)
    Dim y As Long, k As Long, gh As Long, nn As Long, head As Long, ob As Variant, br As Variant
    If d < 0 Then
        slGW(s) = neOvCells + 2 * neH
        slGH(s) = slRows
    Else
        slGW(s) = neDefUW(d) + 2 * neH
        slGH(s) = neDefUH(d) + 2 * neH
        If neDefHasBlk(d) Then
            ob = neDefBlkOff(d)
            br = neDefBlkRuns(d)
            gh = slGH(s)
            For y = 0 To gh - 1
                If ob(y + 1) > ob(y) Then
                    head = 0
                    For k = ob(y + 1) - 2 To ob(y) Step -2
                        nn = NE_NewNode(br(k), br(k + 1))
                        ndN(nn) = head
                        head = nn
                    Next k
                    slHead(y, s) = head
                    NE_UpdateG y, s
                End If
            Next y
        End If
    End If
    slMaxY(s) = 0
End Sub

Private Sub NE_EnsureSlots(ByVal need As Long)
    If need > slCap Then
        Do While slCap < need
            slCap = slCap * 2
        Loop
        ReDim Preserve slHead(0 To slRows - 1, 0 To slCap)
        ReDim Preserve slG(0 To slRows - 1, 0 To slCap)
        ReDim Preserve slHint(0 To slKeys - 1, 0 To slCap)
        ReDim Preserve slGW(0 To slCap)
        ReDim Preserve slGH(0 To slCap)
        ReDim Preserve slMaxY(0 To slCap)
    End If
End Sub

Private Function NE_FindPos(ByVal s As Long, ByVal key As Long, ByVal startY As Long) As Boolean
    Dim maxX As Long, maxY As Long, y As Long, k As Long, r As Long, g As Long, ok As Boolean
    Dim pw As Long, ph As Long, rb As Long, ob As Long, lb As Long, nk As Long
    Dim cur As Long, c2 As Long, i As Long, pa As Long, pb As Long, lo As Long, hi As Long
    Dim nIv As Long, x As Long, moved As Boolean
    NE_FindPos = False
    pw = rsPW(key): ph = rsPH(key)
    maxX = slGW(s) - pw
    maxY = slGH(s) - ph
    If maxX < 0 Or maxY < 0 Then
        Exit Function
    End If
    rb = rsRunBase(key): ob = rsOffBase(key): lb = rsLonBase(key): nk = rsNKey(key)
    For y = startY To maxY
        ok = True
        For k = 0 To nk - 1
            r = rsKeyRows(key * 4 + k)
            g = slG(y + r, s)
            If g > 0 Then
                If g - 1 < poolLon(lb + r) Then
                    ok = False
                    Exit For
                End If
            End If
        Next k
        If ok Then
            nIv = 0
            For r = 0 To ph - 1
                cur = slHead(y + r, s)
                If cur <> 0 Then
                    For i = poolOff(ob + r) To poolOff(ob + r + 1) - 2 Step 2
                        pa = poolRuns(rb + i)
                        pb = poolRuns(rb + i + 1)
                        c2 = cur
                        Do While c2 <> 0
                            lo = ndA(c2) - pb
                            hi = ndB(c2) - pa
                            If hi >= 0 And lo <= maxX Then
                                If nIv + 1 > UBound(ivBuf) Then
                                    ReDim Preserve ivBuf(0 To (UBound(ivBuf) + 1) * 2 - 1)
                                End If
                                ivBuf(nIv) = lo
                                ivBuf(nIv + 1) = hi
                                nIv = nIv + 2
                            End If
                            c2 = ndN(c2)
                        Loop
                    Next i
                End If
            Next r
            x = 0
            Do
                moved = False
                For k = 0 To nIv - 2 Step 2
                    If ivBuf(k) <= x And x <= ivBuf(k + 1) Then
                        x = ivBuf(k + 1) + 1
                        moved = True
                    End If
                Next k
            Loop While moved And x <= maxX
            If x <= maxX Then
                fpX = x
                fpY = y
                NE_FindPos = True
                Exit Function
            End If
        End If
    Next y
End Function

Private Sub NE_AddRuns(ByVal s As Long, ByVal key As Long, ByVal x As Long, ByVal y As Long)
    Dim r As Long, i As Long, rb As Long, ob As Long
    rb = rsRunBase(key): ob = rsOffBase(key)
    For r = 0 To rsPH(key) - 1
        If poolOff(ob + r + 1) > poolOff(ob + r) Then
            For i = poolOff(ob + r) To poolOff(ob + r + 1) - 2 Step 2
                NE_InsertRun y + r, s, poolRuns(rb + i) + x, poolRuns(rb + i + 1) + x
            Next i
            NE_UpdateG y + r, s
        End If
    Next r
    If y + rsCH(key) > slMaxY(s) Then
        slMaxY(s) = y + rsCH(key)
    End If
End Sub

Private Function NE_TryPlace(ByVal s As Long, ByVal cls As Long, ByVal aLo As Long, ByVal aHi As Long, _
                             ByRef outA As Long, ByRef outX As Long, ByRef outY As Long) As Boolean
    Dim a As Long, key As Long, start As Long, score As Double, bestScore As Double, haveBest As Boolean
    Dim bKey As Long
    haveBest = False
    For a = aLo To aHi
        key = cls * neNAng + a
        If Not rsValid(key) Then
            NE_BuildRaster key, neClassRep(cls), a
        End If
        start = slHint(key, s)
        If start <> NE_INF Then
            If NE_FindPos(s, key, start) Then
                slHint(key, s) = fpY
                score = (fpY + rsCgy(key)) + NE_XW * (fpX + rsCgx(key))
                If (Not haveBest) Or score < bestScore - 0.000000001 Then
                    haveBest = True
                    bestScore = score
                    outA = a
                    outX = fpX
                    outY = fpY
                    bKey = key
                End If
            Else
                slHint(key, s) = NE_INF
            End If
        End If
    Next a
    If haveBest Then
        NE_AddRuns s, bKey, outX, outY
        NE_TryPlace = True
    Else
        NE_TryPlace = False
    End If
End Function

'=====================================================================
'=====================================================================
Private Sub NE_Evaluate(order() As Long, genes() As Long, ByVal multi As Boolean)
    Dim i As Long, s As Long, p As Long, cls As Long, aLo As Long, aHi As Long, ok As Boolean, si As Long
    Dim a As Long, x As Long, y As Long, nSheets As Long, ek As Long, unArea As Double, ovArea As Double
    Dim ovMax As Long
    ReDim slHead(0 To slRows - 1, 0 To slCap)
    ReDim slG(0 To slRows - 1, 0 To slCap)
    ReDim slHint(0 To slKeys - 1, 0 To slCap)
    ndTop = 0
    ndFree = 0
    slUsedOv = False
    nSheets = neNDef
    For s = 1 To nSheets
        NE_InitSlot s, s - 1
    Next s
    evNPl = 0
    evNUn = 0
    unArea = 0
    ovArea = 0
    For i = 0 To neNP - 1
        evAngOf(i) = -1
    Next i
    For i = 0 To neNP - 1
        p = order(i)
        cls = nePClass(p)
        If multi Then
            aLo = 0: aHi = neNAng - 1
        Else
            aLo = genes(p): aHi = genes(p)
        End If
        ok = False
        si = -1
        For s = 1 To nSheets
            If NE_TryPlace(s, cls, aLo, aHi, a, x, y) Then
                ok = True
                si = s
                Exit For
            End If
        Next s
        If (Not ok) And neNewSheets Then
            If neMaxSheets <= 0 Or nSheets < neMaxSheets Then
                If multi Then
                    ek = cls * (neNAng + 1) + neNAng
                Else
                    ek = cls * (neNAng + 1) + aLo
                End If
                If Not efFail(ek) Then
                    NE_EnsureSlots nSheets + 2
                    NE_InitSlot nSheets + 1, neTplDef
                    If NE_TryPlace(nSheets + 1, cls, aLo, aHi, a, x, y) Then
                        nSheets = nSheets + 1
                        ok = True
                        si = nSheets
                    Else
                        efFail(ek) = True
                    End If
                End If
            End If
        End If
        If (Not ok) And neOverflow Then
            If Not slUsedOv Then
                NE_InitSlot 0, -1
                slUsedOv = True
            End If
            If NE_TryPlace(0, cls, aLo, aHi, a, x, y) Then
                ok = True
                si = 0
                ovArea = ovArea + nePArea(p)
            End If
        End If
        If ok Then
            evPlPart(evNPl) = p
            evPlSheet(evNPl) = si - 1
            evPlX(evNPl) = x
            evPlY(evNPl) = y
            evPlAng(evNPl) = a
            evNPl = evNPl + 1
            evAngOf(p) = a
        Else
            evUn(evNUn) = p
            evNUn = evNUn + 1
            unArea = unArea + nePArea(p)
        End If
    Next i
    evSheetCount = nSheets
    evScore(0) = unArea
    evScore(1) = ovArea
    evScore(2) = nSheets
    If slUsedOv Then
        evScore(3) = slMaxY(0)
    Else
        evScore(3) = 0
    End If
    If nSheets > 0 Then
        evScore(4) = slMaxY(nSheets)
    Else
        evScore(4) = 0
    End If
End Sub

Private Function NE_Better(ByVal ia As Long, ByVal ib As Long) As Boolean
    Dim i As Long, d As Double
    For i = 0 To 4
        d = popSc(ia, i) - popSc(ib, i)
        If Abs(d) > 0.5 Then
            NE_Better = (d < 0)
            Exit Function
        End If
    Next i
    NE_Better = False
End Function

Private Sub NE_CopyBest()
    Dim i As Long
    For i = 0 To evNPl - 1
        bsPlPart(i) = evPlPart(i)
        bsPlSheet(i) = evPlSheet(i)
        bsPlX(i) = evPlX(i)
        bsPlY(i) = evPlY(i)
        bsPlAng(i) = evPlAng(i)
    Next i
    bsNPl = evNPl
    For i = 0 To evNUn - 1
        bsUn(i) = evUn(i)
    Next i
    bsNUn = evNUn
    bsSheetCount = evSheetCount
End Sub

'=====================================================================
'=====================================================================
Private Function NE_Solve() As Long
    Dim n As Long, i As Long, j As Long, t0 As Double, deadline As Double
    Dim cls As Long, a As Long, key As Long, maxUsable As Long, maxBw As Long, ovBound As Double
    n = neNP
    neGens = 0
    neRndS = neSeed
    If neRndS <= 0 Then
        neRndS = neRndS + 2147483646#
    End If
    neRndS = neRndS - Int(neRndS / 2147483647#) * 2147483647#
    If neRndS <= 0 Then
        neRndS = neRndS + 2147483646#
    End If
    t0 = NE_Now()
    ReDim bsPlPart(0 To n)
    ReDim bsPlSheet(0 To n)
    ReDim bsPlX(0 To n)
    ReDim bsPlY(0 To n)
    ReDim bsPlAng(0 To n)
    ReDim bsUn(0 To n)
    ReDim evPlPart(0 To n)
    ReDim evPlSheet(0 To n)
    ReDim evPlX(0 To n)
    ReDim evPlY(0 To n)
    ReDim evPlAng(0 To n)
    ReDim evUn(0 To n)
    ReDim evAngOf(0 To n)
    bsNPl = 0
    bsNUn = 0
    bsSheetCount = neNDef
    If n = 0 Then
        NE_Solve = 0
        Exit Function
    End If
    maxUsable = 0
    For i = 0 To neNDef - 1
        If neDefUW(i) > maxUsable Then
            maxUsable = neDefUW(i)
        End If
    Next i
    If neNDef > 0 Then
        If neDefUW(neTplDef) > maxUsable Then
            maxUsable = neDefUW(neTplDef)
        End If
    End If
    maxBw = 0
    ovBound = 0
    For i = 0 To n - 1
        j = -Int(-(nePBw(i) / neCell)) + 1
        If j > maxBw Then
            maxBw = j
        End If
        ovBound = ovBound + (-Int(-(nePDiag(i) / neCell)) + 2 * neH + 4)
    Next i
    If maxBw > maxUsable Then
        neOvCells = maxBw
    Else
        neOvCells = maxUsable
    End If
    If neOvCells < 1 Then
        neOvCells = 1
    End If
    slRows = 1
    For i = 0 To neNDef - 1
        If neDefUH(i) + 2 * neH > slRows Then
            slRows = neDefUH(i) + 2 * neH
        End If
    Next i
    If neNDef > 0 Then
        If neDefUH(neTplDef) + 2 * neH > slRows Then
            slRows = neDefUH(neTplDef) + 2 * neH
        End If
    End If
    If neOverflow Then
        If ovBound > slRows Then
            slRows = CLng(ovBound)
        End If
    End If
    slRows = slRows + 2
    slKeys = neNClass * neNAng
    slCap = neNDef + 2
    If slCap < 4 Then
        slCap = 4
    End If
    ReDim slGW(0 To slCap)
    ReDim slGH(0 To slCap)
    ReDim slMaxY(0 To slCap)
    bsHave = False
    ReDim ndA(0 To 4095)
    ReDim ndB(0 To 4095)
    ReDim ndN(0 To 4095)
    ReDim ivBuf(0 To 1023)
    ReDim efFail(0 To neNClass * (neNAng + 1))
    ReDim rsValid(0 To slKeys)
    ReDim rsPW(0 To slKeys)
    ReDim rsPH(0 To slKeys)
    ReDim rsCW(0 To slKeys)
    ReDim rsCH(0 To slKeys)
    ReDim rsArea(0 To slKeys)
    ReDim rsCgx(0 To slKeys)
    ReDim rsCgy(0 To slKeys)
    ReDim rsRunBase(0 To slKeys)
    ReDim rsOffBase(0 To slKeys)
    ReDim rsLonBase(0 To slKeys)
    ReDim rsNKey(0 To slKeys)
    ReDim rsKeyRows(0 To slKeys * 4 + 3)
    ReDim poolRuns(0 To 65535)
    ReDim poolOff(0 To 16383)
    ReDim poolLon(0 To 16383)
    poolRunsTop = 0
    poolOffTop = 0
    poolLonTop = 0
    For i = 0 To n - 1
        cls = nePClass(i)
        key = cls * neNAng
        If Not rsValid(key) Then
            NE_BuildRaster key, neClassRep(cls), 0
        End If
        nePArea(i) = rsArea(key)
    Next i
    Dim order() As Long, genes() As Long, tmp As Long
    ReDim order(0 To n - 1)
    ReDim genes(0 To n - 1)
    For i = 0 To n - 1
        order(i) = i
        genes(i) = 0
    Next i
    For i = 1 To n - 1
        tmp = order(i)
        j = i - 1
        Do While j >= 0
            If nePArea(order(j)) < nePArea(tmp) Then
                order(j + 1) = order(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        order(j + 1) = tmp
    Next i
    NE_Evaluate order, genes, (neNAng > 1)
    For i = 0 To n - 1
        If evAngOf(i) >= 0 Then
            genes(i) = evAngOf(i)
        End If
    Next i
    NE_CopyBest
    NE_BetterThanBest
    Dim pcap As Long, popN As Long, stopFlag As Boolean
    pcap = 6
    ReDim popOrd(0 To pcap, 0 To n - 1)
    ReDim popGen(0 To pcap, 0 To n - 1)
    ReDim popSc(0 To pcap + 1, 0 To 4)
    For i = 0 To n - 1
        popOrd(0, i) = order(i)
        popGen(0, i) = genes(i)
    Next i
    For i = 0 To 4
        popSc(0, i) = evScore(i)
    Next i
    popN = 1
    If NE_Progress(NE_Now() - t0, bsNPl, n, 0) Then
        stopFlag = True
    End If
    deadline = t0
    If neTimeLimit > 0 Then
        deadline = t0 + neTimeLimit
    End If
    If neTimeLimit > 0 And n > 1 And (Not stopFlag) Then
        Dim co() As Long, cg() As Long, ia As Long, ib As Long
        ReDim co(0 To n - 1)
        ReDim cg(0 To n - 1)
        Do While NE_Now() < deadline And (Not stopFlag)
            If neMaxGen > 0 And neGens >= neMaxGen Then
                Exit Do
            End If
            If popN < pcap Then
                For i = 0 To n - 1
                    co(i) = popOrd(0, i)
                    cg(i) = popGen(0, i)
                Next i
                NE_Mutate co, cg
            Else
                ia = Int(NE_Rnd() * NE_Rnd() * popN)
                ib = Int(NE_Rnd() * popN)
                NE_Crossover ia, ib, co, cg
                NE_Mutate co, cg
            End If
            NE_Evaluate co, cg, False
            neGens = neGens + 1
            For i = 0 To 4
                popSc(pcap + 1, i) = evScore(i)
            Next i
            If popN < pcap Then
                For i = 0 To n - 1
                    popOrd(popN, i) = co(i)
                    popGen(popN, i) = cg(i)
                Next i
                For i = 0 To 4
                    popSc(popN, i) = evScore(i)
                Next i
                popN = popN + 1
                NE_SortPop popN
            ElseIf NE_Better(pcap + 1, popN - 1) Then
                For i = 0 To n - 1
                    popOrd(popN - 1, i) = co(i)
                    popGen(popN - 1, i) = cg(i)
                Next i
                For i = 0 To 4
                    popSc(popN - 1, i) = evScore(i)
                Next i
                NE_SortPop popN
            End If
            If NE_BetterThanBest() Then
                NE_CopyBest
            End If
            If NE_Progress(NE_Now() - t0, bsNPl, n, neGens) Then
                stopFlag = True
            End If
        Loop
    End If
    NE_Solve = bsNPl
End Function

Private Function NE_BetterThanBest() As Boolean
    Dim i As Long, k As Long, d As Double
    If Not bsHave Then
        bsHave = True
        For i = 0 To 4
            bsScore(i) = evScore(i)
        Next i
        NE_BetterThanBest = True
        Exit Function
    End If
    For i = 0 To 4
        d = evScore(i) - bsScore(i)
        If Abs(d) > 0.5 Then
            If d < 0 Then
                For k = 0 To 4
                    bsScore(k) = evScore(k)
                Next k
                NE_BetterThanBest = True
            Else
                NE_BetterThanBest = False
            End If
            Exit Function
        End If
    Next i
    NE_BetterThanBest = False
End Function

Private Sub NE_SortPop(ByVal cnt As Long)
    Dim i As Long, j As Long, k As Long, tmp As Long, td As Double, n As Long
    n = neNP
    For i = 1 To cnt - 1
        j = i
        Do While j > 0
            If NE_Better(j, j - 1) Then
                For k = 0 To n - 1
                    tmp = popOrd(j, k): popOrd(j, k) = popOrd(j - 1, k): popOrd(j - 1, k) = tmp
                    tmp = popGen(j, k): popGen(j, k) = popGen(j - 1, k): popGen(j - 1, k) = tmp
                Next k
                For k = 0 To 4
                    td = popSc(j, k): popSc(j, k) = popSc(j - 1, k): popSc(j - 1, k) = td
                Next k
                j = j - 1
            Else
                Exit Do
            End If
        Loop
    Next i
End Sub

Private Sub NE_Crossover(ByVal ia As Long, ByVal ib As Long, co() As Long, cg() As Long)
    Dim n As Long, i As Long, lo As Long, hi As Long, t As Long, p As Long
    Dim taken() As Boolean
    n = neNP
    lo = Int(NE_Rnd() * n)
    hi = Int(NE_Rnd() * n)
    If lo > hi Then
        t = lo: lo = hi: hi = t
    End If
    ReDim taken(0 To n - 1)
    For i = 0 To n - 1
        co(i) = -1
    Next i
    For i = lo To hi
        co(i) = popOrd(ia, i)
        taken(popOrd(ia, i)) = True
    Next i
    p = 0
    For i = 0 To n - 1
        If Not taken(popOrd(ib, i)) Then
            Do While co(p) <> -1
                p = p + 1
            Loop
            co(p) = popOrd(ib, i)
        End If
    Next i
    For i = 0 To n - 1
        If NE_Rnd() < 0.5 Then
            cg(i) = popGen(ia, i)
        Else
            cg(i) = popGen(ib, i)
        End If
    Next i
End Sub

Private Sub NE_Mutate(co() As Long, cg() As Long)
    Dim n As Long, i As Long, j As Long, t As Long, swaps As Long, tmp As Long
    n = neNP
    swaps = 1 + Int(NE_Rnd() * 3)
    For i = 0 To swaps - 1
        If n <= 1 Then
            Exit For
        End If
        j = Int(NE_Rnd() * n)
        t = Int(NE_Rnd() * n)
        If NE_Rnd() < 0.5 Then
            t = (j + 1) Mod n
        End If
        tmp = co(j): co(j) = co(t): co(t) = tmp
    Next i
    If neNAng > 1 Then
        For i = 0 To n - 1
            If NE_Rnd() < 0.1 Then
                cg(i) = Int(NE_Rnd() * neNAng)
            End If
        Next i
    End If
End Sub

Private Sub RE_Init(ByVal gap As Double, ByVal margin As Double, ByVal rotate As Boolean, ByVal newSheets As Boolean, _
                   ByVal maxSheets As Long, ByVal overflow As Boolean, ByVal sortMode As Long)
    reGap = gap
    reMargin = margin
    reRotate = rotate
    reNew = newSheets
    reMaxS = maxSheets
    reOvf = overflow
    reSortMode = sortMode
    reNI = 0
    reNS = 0
    ReDim reIW(0 To 15)
    ReDim reIH(0 To 15)
    ReDim reSW(0 To 7)
    ReDim reSH(0 To 7)
End Sub

Private Sub RE_AddItem(ByVal w As Double, ByVal h As Double)
    If reNI > UBound(reIW) Then
        ReDim Preserve reIW(0 To (UBound(reIW) + 1) * 2 - 1)
        ReDim Preserve reIH(0 To UBound(reIW))
    End If
    reIW(reNI) = w
    reIH(reNI) = h
    reNI = reNI + 1
End Sub

Private Sub RE_AddSheet(ByVal w As Double, ByVal h As Double)
    If reNS > UBound(reSW) Then
        ReDim Preserve reSW(0 To (UBound(reSW) + 1) * 2 - 1)
        ReDim Preserve reSH(0 To UBound(reSW))
    End If
    reSW(reNS) = w
    reSH(reNS) = h
    reNS = reNS + 1
End Sub

Private Sub RE_SetTemplate(ByVal w As Double, ByVal h As Double)
    reTplW = w
    reTplH = h
End Sub

Private Function RE_ResCount() As Long
    RE_ResCount = rbN
End Function
Private Function RE_ResId(ByVal i As Long) As Long
    RE_ResId = rbId(i)
End Function
Private Function RE_ResSheet(ByVal i As Long) As Long
    RE_ResSheet = rbSheet(i)
End Function
Private Function RE_ResX(ByVal i As Long) As Double
    RE_ResX = rbX(i)
End Function
Private Function RE_ResY(ByVal i As Long) As Double
    RE_ResY = rbY(i)
End Function
Private Function RE_ResRotated(ByVal i As Long) As Boolean
    RE_ResRotated = (rbRot(i) <> 0)
End Function
Private Function RE_ResUnCount() As Long
    RE_ResUnCount = rbNUn
End Function
Private Function RE_ResUnplaced(ByVal i As Long) As Long
    RE_ResUnplaced = rbUn(i)
End Function
Private Function RE_ResSheetCount() As Long
    RE_ResSheetCount = rbSheets
End Function

Private Function RE_Dump() As Variant
    Dim a() As Double, i As Long, n As Long
    n = 3 + rbN * 5 + rbNUn
    ReDim a(0 To n - 1)
    a(0) = rbN
    a(1) = rbNUn
    a(2) = rbSheets
    For i = 0 To rbN - 1
        a(3 + i * 5) = rbId(i)
        a(4 + i * 5) = rbSheet(i)
        a(5 + i * 5) = rbX(i)
        a(6 + i * 5) = rbY(i)
        a(7 + i * 5) = rbRot(i)
    Next i
    For i = 0 To rbNUn - 1
        a(3 + rbN * 5 + i) = rbUn(i)
    Next i
    RE_Dump = a
End Function

'---------------------------------------------------------------------
'---------------------------------------------------------------------
Private Sub RE_BinInit(ByVal b As Long, ByVal w As Double, ByVal h As Double, ByVal ox As Double, ByVal oy As Double)
    bnW(b) = w
    bnH(b) = h
    bnOX(b) = ox
    bnOY(b) = oy
    bnMaxY(b) = 0#
    bnCnt(b) = 0
    If w > 0 And h > 0 Then
        frX(b, 0) = 0#
        frY(b, 0) = 0#
        frW(b, 0) = w
        frH(b, 0) = h
        bnCnt(b) = 1
    End If
End Sub

Private Sub RE_GrowFree()
    frCap = (frCap + 1) * 2 - 1
    ReDim Preserve frX(0 To UBound(bnW), 0 To frCap)
    ReDim Preserve frY(0 To UBound(bnW), 0 To frCap)
    ReDim Preserve frW(0 To UBound(bnW), 0 To frCap)
    ReDim Preserve frH(0 To UBound(bnW), 0 To frCap)
End Sub

Private Sub RE_TmPush(ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double)
    If tmN > UBound(tmX) Then
        ReDim Preserve tmX(0 To (UBound(tmX) + 1) * 2 - 1)
        ReDim Preserve tmY(0 To UBound(tmX))
        ReDim Preserve tmW(0 To UBound(tmX))
        ReDim Preserve tmH(0 To UBound(tmX))
    End If
    tmX(tmN) = x
    tmY(tmN) = y
    tmW(tmN) = w
    tmH(tmN) = h
    tmN = tmN + 1
End Sub

Private Function RE_Contains(ByVal ax As Double, ByVal ay As Double, ByVal aw As Double, ByVal ah As Double, _
                             ByVal bx As Double, ByVal by As Double, ByVal bw As Double, ByVal bh As Double) As Boolean
    RE_Contains = (bx >= ax - RE_EPS) And (by >= ay - RE_EPS) And (bx + bw <= ax + aw + RE_EPS) And (by + bh <= ay + ah + RE_EPS)
End Function

Private Function RE_Split(ByVal fx As Double, ByVal fy As Double, ByVal fw As Double, ByVal fh As Double, _
                          ByVal ux As Double, ByVal uy As Double, ByVal uw As Double, ByVal uh As Double) As Boolean
    If ux >= fx + fw - RE_EPS Or ux + uw <= fx + RE_EPS Or uy >= fy + fh - RE_EPS Or uy + uh <= fy + RE_EPS Then
        RE_Split = False
        Exit Function
    End If
    If ux > fx + RE_EPS Then
        RE_TmPush fx, fy, ux - fx, fh
    End If
    If ux + uw < fx + fw - RE_EPS Then
        RE_TmPush ux + uw, fy, fx + fw - (ux + uw), fh
    End If
    If uy > fy + RE_EPS Then
        RE_TmPush fx, fy, fw, uy - fy
    End If
    If uy + uh < fy + fh - RE_EPS Then
        RE_TmPush fx, uy + uh, fw, fy + fh - (uy + uh)
    End If
    RE_Split = True
End Function

Private Sub RE_Place(ByVal b As Long, ByVal nx As Double, ByVal ny As Double, ByVal nw As Double, ByVal nh As Double)
    Dim i As Long, j As Long, dead As Boolean, cnt As Long
    tmN = 0
    For i = 0 To bnCnt(b) - 1
        If Not RE_Split(frX(b, i), frY(b, i), frW(b, i), frH(b, i), nx, ny, nw, nh) Then
            RE_TmPush frX(b, i), frY(b, i), frW(b, i), frH(b, i)
        End If
    Next i
    cnt = 0
    Do While tmN > frCap + 1
        RE_GrowFree
    Loop
    For i = 0 To tmN - 1
        If tmW(i) > RE_EPS And tmH(i) > RE_EPS Then
            dead = False
            For j = 0 To tmN - 1
                If i <> j Then
                    If RE_Contains(tmX(j), tmY(j), tmW(j), tmH(j), tmX(i), tmY(i), tmW(i), tmH(i)) Then
                        If Not (RE_Contains(tmX(i), tmY(i), tmW(i), tmH(i), tmX(j), tmY(j), tmW(j), tmH(j)) And j > i) Then
                            dead = True
                            Exit For
                        End If
                    End If
                End If
            Next j
            If Not dead Then
                frX(b, cnt) = tmX(i)
                frY(b, cnt) = tmY(i)
                frW(b, cnt) = tmW(i)
                frH(b, cnt) = tmH(i)
                cnt = cnt + 1
            End If
        End If
    Next i
    bnCnt(b) = cnt
    If ny + nh > bnMaxY(b) Then
        bnMaxY(b) = ny + nh
    End If
End Sub

Private Function RE_Insert(ByVal b As Long, ByVal w As Double, ByVal h As Double, ByVal method As Long) As Boolean
    Dim i As Long, r As Long, maxR As Long, iw As Double, ih As Double, lw As Double, lh As Double
    Dim s1 As Double, s2 As Double, have As Boolean, bx As Double, by As Double, bw As Double, bh As Double
    Dim bs1 As Double, bs2 As Double, brot As Boolean, fw As Double, fh As Double
    If reRotate Then
        maxR = 2
    Else
        maxR = 1
    End If
    have = False
    For i = 0 To bnCnt(b) - 1
        fw = frW(b, i)
        fh = frH(b, i)
        For r = 0 To maxR - 1
            If r = 1 And Abs(w - h) < RE_EPS Then
                GoTo NextR
            End If
            If r = 0 Then
                iw = w: ih = h
            Else
                iw = h: ih = w
            End If
            If iw > fw + RE_EPS Or ih > fh + RE_EPS Then
                GoTo NextR
            End If
            lw = fw - iw
            lh = fh - ih
            If method = 2 Then
                s1 = frY(b, i) + ih
                s2 = frX(b, i)
            ElseIf method = 1 Then
                s1 = fw * fh - iw * ih
                If lw < lh Then
                    s2 = lw
                Else
                    s2 = lh
                End If
            Else
                If lw < lh Then
                    s1 = lw: s2 = lh
                Else
                    s1 = lh: s2 = lw
                End If
            End If
            If (Not have) Or s1 < bs1 - RE_EPS Or (Abs(s1 - bs1) <= RE_EPS And s2 < bs2 - RE_EPS) Then
                have = True
                bx = frX(b, i): by = frY(b, i): bw = iw: bh = ih
                bs1 = s1: bs2 = s2
                brot = (r = 1)
            End If
NextR:
        Next r
    Next i
    If Not have Then
        RE_Insert = False
        Exit Function
    End If
    RE_Place b, bx, by, bw, bh
    reRX = bx: reRY = by: reRW = bw: reRH = bh: reRRot = brot
    RE_Insert = True
End Function

Private Function RE_FitsEmpty(ByVal w As Double, ByVal h As Double, ByVal bw As Double, ByVal bh As Double) As Boolean
    If w <= bw + RE_EPS And h <= bh + RE_EPS Then
        RE_FitsEmpty = True
    ElseIf reRotate And h <= bw + RE_EPS And w <= bh + RE_EPS Then
        RE_FitsEmpty = True
    Else
        RE_FitsEmpty = False
    End If
End Function

'---------------------------------------------------------------------
'---------------------------------------------------------------------
Private Sub RE_PackOnce(order() As Long, ByVal method As Long)
    Dim nBins As Long, maxBins As Long, k As Long, i As Long, it As Long, iw As Double, ih As Double
    Dim placed As Boolean, binIdx As Long, ovUsed As Boolean, ovBin As Long
    Dim unArea As Double, ovArea As Double, tplW As Double, tplH As Double, cnt As Long
    maxBins = reNS + reNI + 2
    ReDim bnW(0 To maxBins)
    ReDim bnH(0 To maxBins)
    ReDim bnOX(0 To maxBins)
    ReDim bnOY(0 To maxBins)
    ReDim bnMaxY(0 To maxBins)
    ReDim bnCnt(0 To maxBins)
    frCap = 63
    ReDim frX(0 To maxBins, 0 To frCap)
    ReDim frY(0 To maxBins, 0 To frCap)
    ReDim frW(0 To maxBins, 0 To frCap)
    ReDim frH(0 To maxBins, 0 To frCap)
    ReDim tmX(0 To 255)
    ReDim tmY(0 To 255)
    ReDim tmW(0 To 255)
    ReDim tmH(0 To 255)
    ReDim rcId(0 To reNI)
    ReDim rcSheet(0 To reNI)
    ReDim rcX(0 To reNI)
    ReDim rcY(0 To reNI)
    ReDim rcRW(0 To reNI)
    ReDim rcRH(0 To reNI)
    ReDim rcRot(0 To reNI)
    ReDim rcUn(0 To reNI)
    rcN = 0
    rcNUn = 0
    nBins = reNS
    For k = 0 To reNS - 1
        RE_BinInit k, reSW(k) - 2# * reMargin + reGap, reSH(k) - 2# * reMargin + reGap, reMargin, reMargin
    Next k
    tplW = reTplW - 2# * reMargin + reGap
    tplH = reTplH - 2# * reMargin + reGap
    ovUsed = False
    ovBin = maxBins
    unArea = 0#
    ovArea = 0#
    For i = 0 To reNI - 1
        it = order(i)
        iw = reIW(it) + reGap
        ih = reIH(it) + reGap
        placed = False
        binIdx = -1
        For k = 0 To nBins - 1
            If RE_Insert(k, iw, ih, method) Then
                placed = True
                binIdx = k
                Exit For
            End If
        Next k
        If (Not placed) And reNew Then
            If reMaxS <= 0 Or nBins < reMaxS Then
                If RE_FitsEmpty(iw, ih, tplW, tplH) Then
                    RE_BinInit nBins, tplW, tplH, reMargin, reMargin
                    nBins = nBins + 1
                    If RE_Insert(nBins - 1, iw, ih, method) Then
                        placed = True
                        binIdx = nBins - 1
                    End If
                End If
            End If
        End If
        If placed Then
            rcId(rcN) = it
            rcSheet(rcN) = binIdx
            rcX(rcN) = bnOX(binIdx) + reRX
            rcY(rcN) = bnOY(binIdx) + reRY
            If reRRot Then
                rcRW(rcN) = reIH(it): rcRH(rcN) = reIW(it): rcRot(rcN) = 1
            Else
                rcRW(rcN) = reIW(it): rcRH(rcN) = reIH(it): rcRot(rcN) = 0
            End If
            rcN = rcN + 1
        Else
            If reOvf Then
                If Not ovUsed Then
                    RE_BinInit ovBin, reOvW, RE_BIG, 0#, 0#
                    ovUsed = True
                End If
                If RE_Insert(ovBin, iw, ih, method) Then
                    ovArea = ovArea + reIW(it) * reIH(it)
                    rcId(rcN) = it
                    rcSheet(rcN) = -1
                    rcX(rcN) = reRX
                    rcY(rcN) = reRY
                    If reRRot Then
                        rcRW(rcN) = reIH(it): rcRH(rcN) = reIW(it): rcRot(rcN) = 1
                    Else
                        rcRW(rcN) = reIW(it): rcRH(rcN) = reIH(it): rcRot(rcN) = 0
                    End If
                    rcN = rcN + 1
                    placed = True
                End If
            End If
            If Not placed Then
                unArea = unArea + reIW(it) * reIH(it)
                rcUn(rcNUn) = it
                rcNUn = rcNUn + 1
            End If
        End If
    Next i
    rcSheets = nBins
    rcScore(0) = unArea
    rcScore(1) = ovArea
    rcScore(2) = nBins
    If ovUsed Then
        rcScore(3) = bnMaxY(ovBin)
    Else
        rcScore(3) = 0
    End If
    If nBins > 0 Then
        rcScore(4) = bnMaxY(nBins - 1)
    Else
        rcScore(4) = 0
    End If
End Sub

Private Function RE_IsBetter() As Boolean
    Dim i As Long, d As Double
    RE_IsBetter = False
    If Not rbHave Then
        RE_IsBetter = True
        Exit Function
    End If
    For i = 0 To 4
        d = rcScore(i) - rbScore(i)
        If Abs(d) > 0.01 Then
            RE_IsBetter = (d < 0)
            Exit Function
        End If
    Next i
End Function

Private Sub RE_KeepBest()
    Dim i As Long
    ReDim rbId(0 To reNI)
    ReDim rbSheet(0 To reNI)
    ReDim rbX(0 To reNI)
    ReDim rbY(0 To reNI)
    ReDim rbRW(0 To reNI)
    ReDim rbRH(0 To reNI)
    ReDim rbRot(0 To reNI)
    ReDim rbUn(0 To reNI)
    For i = 0 To rcN - 1
        rbId(i) = rcId(i)
        rbSheet(i) = rcSheet(i)
        rbX(i) = rcX(i)
        rbY(i) = rcY(i)
        rbRW(i) = rcRW(i)
        rbRH(i) = rcRH(i)
        rbRot(i) = rcRot(i)
    Next i
    rbN = rcN
    For i = 0 To rcNUn - 1
        rbUn(i) = rcUn(i)
    Next i
    rbNUn = rcNUn
    rbSheets = rcSheets
    For i = 0 To 4
        rbScore(i) = rcScore(i)
    Next i
    rbHave = True
End Sub

Private Function RE_KeyOf(ByVal it As Long, ByVal sk As Long) As Double
    Dim w As Double, h As Double
    w = reIW(it): h = reIH(it)
    Select Case sk
        Case 1: RE_KeyOf = w * h
        Case 2
            If w > h Then
                RE_KeyOf = w
            Else
                RE_KeyOf = h
            End If
        Case 3: RE_KeyOf = h
        Case 4: RE_KeyOf = w
        Case 5: RE_KeyOf = w + h
        Case Else: RE_KeyOf = 0#
    End Select
End Function

Private Sub RE_Solve()
    Dim order() As Long, i As Long, j As Long, tmp As Long, sorts(0 To 4) As Long, nSorts As Long
    Dim methods(0 To 2) As Long, nMeth As Long, s As Long, m As Long, maxUsable As Double, widest As Double, w As Double
    Dim kt As Double, kj As Double, d As Double
    rbHave = False
    rbN = 0
    rbNUn = 0
    rbSheets = reNS
    If reNI = 0 Then
        ReDim rbId(0 To 0)
        ReDim rbSheet(0 To 0)
        ReDim rbX(0 To 0)
        ReDim rbY(0 To 0)
        ReDim rbRot(0 To 0)
        ReDim rbUn(0 To 0)
        Exit Sub
    End If
    maxUsable = 0#
    For i = 0 To reNS - 1
        If reSW(i) - 2# * reMargin > maxUsable Then
            maxUsable = reSW(i) - 2# * reMargin
        End If
    Next i
    If reTplW - 2# * reMargin > maxUsable Then
        maxUsable = reTplW - 2# * reMargin
    End If
    widest = 0#
    For i = 0 To reNI - 1
        If reRotate Then
            If reIW(i) < reIH(i) Then
                w = reIW(i)
            Else
                w = reIH(i)
            End If
        Else
            w = reIW(i)
        End If
        If w > widest Then
            widest = w
        End If
    Next i
    If widest > maxUsable Then
        reOvW = widest + reGap
    Else
        reOvW = maxUsable + reGap
    End If
    If reOvW < 1# Then
        reOvW = 1#
    End If
    If reSortMode = 3 Then
        sorts(0) = 0: nSorts = 1
    ElseIf reSortMode = 1 Or reSortMode = 2 Then
        sorts(0) = reSortMode: nSorts = 1
    Else
        sorts(0) = 1: sorts(1) = 2: sorts(2) = 3: sorts(3) = 4: sorts(4) = 5: nSorts = 5
    End If
    methods(0) = 0: methods(1) = 1: methods(2) = 2: nMeth = 3
    If reNI > 300 And nSorts > 2 Then
        sorts(0) = 1: sorts(1) = 2: nSorts = 2
        nMeth = 2
    End If
    ReDim order(0 To reNI - 1)
    For s = 0 To nSorts - 1
        For i = 0 To reNI - 1
            order(i) = i
        Next i
        For i = 1 To reNI - 1
            tmp = order(i)
            kt = RE_KeyOf(tmp, sorts(s))
            j = i - 1
            Do While j >= 0
                kj = RE_KeyOf(order(j), sorts(s))
                d = kt - kj
                If Abs(d) > RE_EPS Then
                    If d > 0 Then
                        order(j + 1) = order(j)
                        j = j - 1
                    Else
                        Exit Do
                    End If
                Else
                    Exit Do
                End If
            Loop
            order(j + 1) = tmp
        Next i
        For m = 0 To nMeth - 1
            RE_PackOnce order, methods(m)
            If RE_IsBetter() Then
                RE_KeepBest
            End If
        Next m
    Next s
End Sub

Private Sub GL_Begin()
    glN = 0
    glNR = 0
    glComp = 0
    ReDim glX(0 To 255)
    ReDim glY(0 To 255)
    ReDim glRS(0 To 15)
    ReDim glRC(0 To 15)
    ReDim glRK(0 To 15)
End Sub

Private Sub GL_NextComp()
    glComp = glComp + 1
End Sub

Private Sub GL_StartRing(ByVal closed As Boolean)
    If glNR > UBound(glRS) Then
        ReDim Preserve glRS(0 To (UBound(glRS) + 1) * 2 - 1)
        ReDim Preserve glRC(0 To UBound(glRS))
        ReDim Preserve glRK(0 To UBound(glRS))
    End If
    glRS(glNR) = glN
    If closed Then
        glRC(glNR) = 1
    Else
        glRC(glNR) = 0
    End If
    glRK(glNR) = glComp
    glNR = glNR + 1
End Sub

Private Sub GL_Pt(ByVal x As Double, ByVal y As Double)
    If glN > UBound(glX) Then
        ReDim Preserve glX(0 To (UBound(glX) + 1) * 2 - 1)
        ReDim Preserve glY(0 To UBound(glX))
    End If
    glX(glN) = x
    glY(glN) = y
    glN = glN + 1
End Sub

Private Function GL_RingCount() As Long
    GL_RingCount = glNR
End Function

Private Function GL_PtCount() As Long
    GL_PtCount = glN
End Function

Private Sub GL_Segment(ByVal isCurve As Boolean, ByVal x0 As Double, ByVal y0 As Double, _
                      ByVal c1x As Double, ByVal c1y As Double, ByVal c2x As Double, ByVal c2y As Double, _
                      ByVal x1 As Double, ByVal y1 As Double, ByVal cell As Double)
    Dim L As Double, steps As Long, k As Long, t As Double, mt As Double
    If Not isCurve Then
        GL_Pt x0, y0
        Exit Sub
    End If
    L = Sqr((c1x - x0) ^ 2 + (c1y - y0) ^ 2) + Sqr((c2x - c1x) ^ 2 + (c2y - c1y) ^ 2) + Sqr((x1 - c2x) ^ 2 + (y1 - c2y) ^ 2)
    steps = -Int(-(L / (cell * 1.5)))
    If steps < 4 Then
        steps = 4
    End If
    If steps > 60 Then
        steps = 60
    End If
    For k = 0 To steps - 1
        t = k / steps
        mt = 1# - t
        GL_Pt mt * mt * mt * x0 + 3# * mt * mt * t * c1x + 3# * mt * t * t * c2x + t * t * t * x1, _
              mt * mt * mt * y0 + 3# * mt * mt * t * c1y + 3# * mt * t * t * c2y + t * t * t * y1
    Next k
End Sub

Private Function GL_BBox(ByRef minX As Double, ByRef maxX As Double, ByRef minY As Double, ByRef maxY As Double) As Boolean
    Dim i As Long
    minX = 1E+30: maxX = -1E+30: minY = 1E+30: maxY = -1E+30
    For i = 0 To glN - 1
        If glX(i) < minX Then
            minX = glX(i)
        End If
        If glX(i) > maxX Then
            maxX = glX(i)
        End If
        If glY(i) < minY Then
            minY = glY(i)
        End If
        If glY(i) > maxY Then
            maxY = glY(i)
        End If
    Next i
    GL_BBox = (glN > 0)
End Function

Private Sub GL_AddBox(ByVal l As Double, ByVal t As Double, ByVal r As Double, ByVal b As Double)
    GL_NextComp
    GL_StartRing True
    GL_Pt l, t
    GL_Pt r, t
    GL_Pt r, b
    GL_Pt l, b
End Sub

Private Function GL_IsAxisRect(ByVal minX As Double, ByVal maxX As Double, ByVal minY As Double, ByVal maxY As Double) As Boolean
    Dim i As Long, n As Long, okx As Boolean, oky As Boolean
    GL_IsAxisRect = False
    If glNR <> 1 Then
        Exit Function
    End If
    If glRC(0) = 0 Then
        Exit Function
    End If
    n = glN
    If n < 4 Or n > 5 Then
        Exit Function
    End If
    For i = 0 To n - 1
        okx = (Abs(glX(i) - minX) < 0.01) Or (Abs(glX(i) - maxX) < 0.01)
        oky = (Abs(glY(i) - minY) < 0.01) Or (Abs(glY(i) - maxY) < 0.01)
        If Not (okx And oky) Then
            Exit Function
        End If
    Next i
    GL_IsAxisRect = True
End Function

Private Sub GL_Export(ByRef pts As Variant, ByRef rs As Variant, ByRef rc As Variant, ByRef rk As Variant)
    Dim a() As Double, b() As Long, c() As Long, d() As Long, i As Long
    ReDim a(0 To glN * 2 - 1)
    For i = 0 To glN - 1
        a(2 * i) = glX(i)
        a(2 * i + 1) = glY(i)
    Next i
    ReDim b(0 To glNR - 1)
    ReDim c(0 To glNR - 1)
    ReDim d(0 To glNR - 1)
    For i = 0 To glNR - 1
        b(i) = glRS(i)
        c(i) = glRC(i)
        d(i) = glRK(i)
    Next i
    pts = a
    rs = b
    rc = c
    rk = d
End Sub

Private Function GL_Sig(ByVal minX As Double, ByVal minY As Double) As String
    Dim parts() As String, i As Long, r As Long, n As Long, k As Long, p1 As Long
    If glN > 2000 Or glNR < 1 Then
        GL_Sig = ""
        Exit Function
    End If
    ReDim parts(0 To glN + glNR * 2 + 1)
    n = 0
    For r = 0 To glNR - 1
        parts(n) = "R" & glRK(r) & IIf(glRC(r) <> 0, "c", "o")
        n = n + 1
        If r + 1 < glNR Then
            p1 = glRS(r + 1) - 1
        Else
            p1 = glN - 1
        End If
        For i = glRS(r) To p1
            parts(n) = CStr(CLng((glX(i) - minX) * 20#)) & "," & CStr(CLng((glY(i) - minY) * 20#))
            n = n + 1
        Next i
    Next r
    ReDim Preserve parts(0 To n - 1)
    GL_Sig = Join(parts, " ")
End Function

Private Sub GL_RotBBox(ByVal pts As Variant, ByVal cx As Double, ByVal cy As Double, ByVal ang As Double, _
                      ByRef minX As Double, ByRef maxY As Double)
    Dim i As Long, th As Double, cs As Double, sn As Double, dx As Double, dy As Double, x As Double, y As Double
    minX = 1E+30
    maxY = -1E+30
    th = ang * 4# * Atn(1#) / 180#
    cs = Cos(th)
    sn = Sin(th)
    For i = 0 To UBound(pts) Step 2
        If ang = 0 Then
            x = pts(i)
            y = pts(i + 1)
        Else
            dx = pts(i) - cx
            dy = pts(i + 1) - cy
            x = cx + dx * cs - dy * sn
            y = cy + dx * sn + dy * cs
        End If
        If x < minX Then
            minX = x
        End If
        If y > maxY Then
            maxY = y
        End If
    Next i
End Sub

Private Function GL_Normalize(ByVal s As String) As String
    Dim i As Long, ch As Long, out As String
    out = ""
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch < 0 Then
            ch = ch + 65536
        End If
        If ch >= 1632 And ch <= 1641 Then
            out = out & Chr$(48 + ch - 1632)
        ElseIf ch >= 1776 And ch <= 1785 Then
            out = out & Chr$(48 + ch - 1776)
        ElseIf ch = 1548 Or ch = 1563 Or ch = 65292 Then
            out = out & ","
        ElseIf ch = 1643 Then
            out = out & "."
        Else
            out = out & Mid$(s, i, 1)
        End If
    Next i
    GL_Normalize = out
End Function

Private Function GL_ParseNums(ByVal s As String, ByRef v() As Double) As Long
    Dim t As String, i As Long, n As Long, tok As String, ch As String
    t = GL_Normalize(s)
    ReDim v(0 To 31)
    n = 0
    tok = ""
    For i = 1 To Len(t) + 1
        If i <= Len(t) Then
            ch = Mid$(t, i, 1)
        Else
            ch = ","
        End If
        If ch = "," Or ch = " " Or ch = ";" Or ch = vbTab Then
            If Len(tok) > 0 Then
                If n <= UBound(v) Then
                    v(n) = Val(tok)
                    n = n + 1
                End If
                tok = ""
            End If
        Else
            tok = tok & ch
        End If
    Next i
    GL_ParseNums = n
End Function

Private Function U(ByVal s As String) As String
    Dim i As Long, out As String
    out = ""
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) = "~" And i + 4 <= Len(s) Then
            out = out & ChrW(CLng("&H" & Mid$(s, i + 1, 4)))
            i = i + 5
        ElseIf Mid$(s, i, 2) = "|n" Then
            out = out & vbCrLf
            i = i + 2
        Else
            out = out & Mid$(s, i, 1)
            i = i + 1
        End If
    Loop
    U = out
End Function

Private Function NE_Progress(ByVal elapsed As Double, ByVal placed As Long, ByVal total As Long, ByVal evals As Long) As Boolean
    DoEvents
    NE_Progress = CDA_Esc()
End Function

'---------------------------------------------------------------------
'---------------------------------------------------------------------
Private Sub CD_ReadCurve(ByVal h As Long, ByVal cell As Double)
    Dim i As Long, j As Long, nsp As Long, nseg As Long, cl As Boolean, isC As Boolean
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double
    Dim c1x As Double, c1y As Double, c2x As Double, c2y As Double
    GL_NextComp
    nsp = CDA_SubCount(h)
    For i = 1 To nsp
        cl = CDA_SubClosed(h, i)
        GL_StartRing cl
        nseg = CDA_SegCount(h, i)
        If nseg = 0 Then
            CDA_FirstNode h, i, x0, y0
            GL_Pt x0, y0
        End If
        For j = 1 To nseg
            CDA_Seg h, i, j, x0, y0, c1x, c1y, c2x, c2y, x1, y1, isC
            GL_Segment isC, x0, y0, c1x, c1y, c2x, c2y, x1, y1, cell
        Next j
        If (Not cl) And nseg > 0 Then
            GL_Pt x1, y1
        End If
    Next i
End Sub

Private Sub CD_Box(ByVal h As Long)
    Dim l As Double, t As Double, r As Double, b As Double
    CDA_BBox h, l, t, r, b
    GL_AddBox l, t, r, b
End Sub

Private Sub CD_CollectConverted(ByVal h As Long, ByVal cell As Double)
    Dim d As Long, ok As Boolean
    ok = False
    d = CDA_Dup(h, 0, 0)
    If d <> CD_NONE Then
        ok = CDA_ToCurves(d)
        If ok Then
            CD_Collect d, cell
        End If
        CDA_Delete d
    End If
    If Not ok Then
        CD_Box h
    End If
End Sub

Private Sub CD_Collect(ByVal h As Long, ByVal cell As Double)
    Dim k As Long, i As Long
    k = CDA_Kind(h)
    If k = 2 Then
        For i = 1 To CDA_GroupCount(h)
            CD_Collect CDA_GroupChild(h, i), cell
        Next i
    ElseIf k = 1 Then
        CD_ReadCurve h, cell
    Else
        CD_CollectConverted h, cell
    End If
End Sub

Private Function CD_ExtractAll(ByVal cell As Double) As Long
    Dim i As Long, n As Long, ok As Boolean, selH() As Long, h As Long
    Dim mnx As Double, mxx As Double, mny As Double, mxy As Double
    Dim p As Variant, rs As Variant, rc As Variant, rk As Variant
    n = CDA_SelCount()
    ReDim selH(0 To n)
    For i = 1 To n
        selH(i - 1) = CDA_SelShape(i)
    Next i
    ReDim itObj(0 To n)
    ReDim itPts(0 To n)
    ReDim itRS(0 To n)
    ReDim itRC(0 To n)
    ReDim itRK(0 To n)
    ReDim itMinX(0 To n)
    ReDim itMaxX(0 To n)
    ReDim itMinY(0 To n)
    ReDim itMaxY(0 To n)
    ReDim itSig(0 To n)
    ReDim itRect(0 To n)
    itN = 0
    itSkipped = 0
    For i = 0 To n - 1
        h = selH(i)
        GL_Begin
        On Error Resume Next
        CD_Collect h, cell
        If Err.Number <> 0 Then
            Err.Clear
            GL_Begin
        End If
        If GL_PtCount() = 0 Then
            CD_Box h
            If Err.Number <> 0 Then
                Err.Clear
                GL_Begin
            End If
        End If
        On Error GoTo 0
        ok = GL_BBox(mnx, mxx, mny, mxy)
        If ok Then
            If (mxx - mnx) <= 0 And (mxy - mny) <= 0 Then
                ok = False
            End If
        End If
        If ok Then
            itObj(itN) = h
            GL_Export p, rs, rc, rk
            itPts(itN) = p
            itRS(itN) = rs
            itRC(itN) = rc
            itRK(itN) = rk
            itMinX(itN) = mnx
            itMaxX(itN) = mxx
            itMinY(itN) = mny
            itMaxY(itN) = mxy
            itSig(itN) = GL_Sig(mnx, mny)
            itRect(itN) = GL_IsAxisRect(mnx, mxx, mny, mxy)
            itN = itN + 1
        Else
            itSkipped = itSkipped + 1
        End If
    Next i
    CD_ExtractAll = itN
End Function

'---------------------------------------------------------------------
'---------------------------------------------------------------------
Private Function CD_Ask(ByVal prompt As String, ByVal defLine As String, ByRef nums() As Double, ByVal need As Long, _
                        ByRef lineOut As String) As Boolean
    Dim s As String, n As Long
    s = CDA_Input(prompt, Tx("title"), defLine)
    If Len(s) = 0 Then
        CD_Ask = False
        Exit Function
    End If
    n = GL_ParseNums(s, nums)
    Do While n < need
        nums(n) = -1
        n = n + 1
    Loop
    lineOut = s
    CD_Ask = True
End Function

Private Function CD_Settings(ByVal selCount As Long) As Boolean
    Dim v() As Double, w() As Double, l1 As String, l2 As String, d1 As String, d2 As String, dd As String
    CD_Settings = False
    d1 = CDA_GetCfg("L1", "1,2,3,15,3,3,0")
    d2 = CDA_GetCfg("L2", "")
    If Len(d2) = 0 Then
        If selCount >= 2 Then
            dd = "1"
        Else
            dd = "2"
        End If
        d2 = dd & ",1,0,0,1,20"
    End If
    If Not CD_Ask(Tx("dlg1"), d1, v, 7, l1) Then
        Exit Function
    End If
    If Not CD_Ask(Tx("dlg2"), d2, w, 6, l2) Then
        Exit Function
    End If
    cdMode = CLng(v(0))
    If cdMode < 1 Or cdMode > 2 Then
        cdMode = 1
    End If
    Select Case CLng(v(1))
        Case 1
            cdCellMM = 2#
        Case 3
            cdCellMM = 0.5
        Case Else
            cdCellMM = 1#
    End Select
    cdRot = CLng(v(2))
    If cdRot < 1 Or cdRot > 4 Then
        cdRot = 3
    End If
    cdTime = v(3)
    If cdTime < 0 Then
        cdTime = 0
    End If
    cdGapMM = v(4)
    If cdGapMM < 0 Then
        cdGapMM = 3
    End If
    cdMarginMM = v(5)
    If cdMarginMM < 0 Then
        cdMarginMM = 3
    End If
    cdSort = CLng(v(6))
    If cdSort < 0 Or cdSort > 3 Then
        cdSort = 0
    End If
    cdSource = CLng(w(0))
    If cdSource < 1 Or cdSource > 3 Then
        cdSource = 1
    End If
    cdOvf = (w(1) <> 0)
    cdNew = (w(2) > 0)
    cdMaxS = CLng(w(3))
    If cdMaxS < 0 Then
        cdMaxS = 0
    End If
    cdNewPages = (w(4) > 0)
    cdSheetGapMM = w(5)
    If cdSheetGapMM < 0 Then
        cdSheetGapMM = 20
    End If
    CDA_SetCfg "L1", l1
    CDA_SetCfg "L2", l2
    CD_Settings = True
End Function

Private Function CD_Angles(ByVal rotMode As Long) As Variant
    Dim a() As Double, i As Long
    Select Case rotMode
        Case 1
            ReDim a(0 To 0)
        Case 2
            ReDim a(0 To 1)
            a(1) = 90
        Case 4
            ReDim a(0 To 7)
            For i = 0 To 7
                a(i) = 45# * i
            Next i
        Case Else
            ReDim a(0 To 3)
            For i = 0 To 3
                a(i) = 90# * i
            Next i
    End Select
    CD_Angles = a
End Function

'---------------------------------------------------------------------
'---------------------------------------------------------------------
Public Sub LaserNesting()
    Dim oldUnit As Long, haveUnit As Boolean, curIdx As Long, grpOpen As Boolean, fastOn As Boolean
    Dim rep As String, em As String
    On Error GoTo EH
    If CDA_DocCount() = 0 Then
        CDA_Msg Tx("noDoc"), vbExclamation, Tx("title")
        Exit Sub
    End If
    If CDA_SelCount() = 0 Then
        CDA_Msg Tx("noSel"), vbExclamation, Tx("title")
        Exit Sub
    End If
    If Not CD_Settings(CDA_SelCount()) Then
        Exit Sub
    End If

    oldUnit = CDA_UnitGet()
    haveUnit = True
    CDA_UnitSet CDA_UnitMM()
    curIdx = CDA_ActivePageIndex()
    On Error Resume Next
    CDA_BeginGroup Tx("title")
    If Err.Number = 0 Then
        grpOpen = True
    End If
    Err.Clear
    CDA_Fast True
    If Err.Number = 0 Then
        fastOn = True
    End If
    Err.Clear
    On Error GoTo EH

    rep = CD_Run(curIdx)

    On Error Resume Next
    If fastOn Then
        CDA_Fast False
    End If
    If grpOpen Then
        CDA_EndGroup
    End If
    If haveUnit Then
        CDA_UnitSet oldUnit
    End If
    CDA_ActivatePage curIdx
    CDA_Refresh
    CDA_ClearReg
    On Error GoTo 0
    If Len(rep) > 0 Then
        CDA_Msg rep, vbInformation, Tx("title")
    End If
    Exit Sub
EH:
    em = Err.Description
    On Error Resume Next
    If fastOn Then
        CDA_Fast False
    End If
    If grpOpen Then
        CDA_EndGroup
    End If
    If haveUnit Then
        CDA_UnitSet oldUnit
    End If
    CDA_ClearReg
    On Error GoTo 0
    CDA_Msg Tx("err") & em, vbCritical, Tx("title")
End Sub

Private Function CD_Run(ByVal curIdx As Long) As String
    Dim cell As Double, gap As Double, margin As Double, sheetGap As Double, shapeMode As Boolean
    Dim i As Long, k As Long, p As Long, nSel As Long
    cell = cdCellMM
    gap = cdGapMM
    margin = cdMarginMM
    sheetGap = cdSheetGapMM
    shapeMode = (cdMode = 1)
    nSel = CD_ExtractAll(cell)
    If nSel = 0 Then
        CDA_Msg Tx("noItems"), vbExclamation, Tx("title")
        CD_Run = ""
        Exit Function
    End If

    Dim shL() As Double, shT() As Double, shW() As Double, shH() As Double, shOX() As Double, shOY() As Double, shPage() As Long
    Dim nEx As Long, frameIdx As Long, nPg As Long, cap As Long
    cap = nSel + 70
    ReDim shL(0 To cap)
    ReDim shT(0 To cap)
    ReDim shW(0 To cap)
    ReDim shH(0 To cap)
    ReDim shOX(0 To cap)
    ReDim shOY(0 To cap)
    ReDim shPage(0 To cap)
    frameIdx = -1
    Dim partItem() As Long, nParts As Long
    ReDim partItem(0 To nSel)
    Dim bigA As Double, ar As Double
    If cdSource = 1 Then
        If nSel < 2 Then
            CDA_Msg Tx("needTwo"), vbExclamation, Tx("title")
            CD_Run = ""
            Exit Function
        End If
        bigA = -1
        For i = 0 To nSel - 1
            ar = (itMaxX(i) - itMinX(i)) * (itMaxY(i) - itMinY(i))
            If ar > bigA Then
                bigA = ar
                frameIdx = i
            End If
        Next i
        shL(0) = itMinX(frameIdx)
        shT(0) = itMaxY(frameIdx)
        shW(0) = itMaxX(frameIdx) - itMinX(frameIdx)
        shH(0) = itMaxY(frameIdx) - itMinY(frameIdx)
        shPage(0) = 0
        nEx = 1
    ElseIf cdSource = 2 Then
        CDA_PageRect curIdx, shL(0), shT(0), shW(0), shH(0)
        shPage(0) = curIdx
        nEx = 1
    Else
        nPg = CDA_PageCount()
        If nPg > 60 Then
            nPg = 60
        End If
        For k = 1 To nPg
            CDA_PageRect k, shL(k - 1), shT(k - 1), shW(k - 1), shH(k - 1)
            shPage(k - 1) = k
        Next k
        nEx = nPg
    End If
    For i = 0 To nSel - 1
        If i <> frameIdx Then
            partItem(nParts) = i
            nParts = nParts + 1
        End If
    Next i
    For k = 0 To nEx - 1
        If shW(k) - 2# * margin <= 0 Or shH(k) - 2# * margin <= 0 Then
            CDA_Msg Tx("badSheet"), vbExclamation, Tx("title")
            CD_Run = ""
            Exit Function
        End If
    Next k

    Dim nPlaced As Long, nUn As Long, sheetCount As Long, gens As Long
    Dim mvPart() As Long, mvSheet() As Long, mvX() As Double, mvY() As Double, mvAng() As Double
    ReDim mvPart(0 To nParts)
    ReDim mvSheet(0 To nParts)
    ReDim mvX(0 To nParts)
    ReDim mvY(0 To nParts)
    ReDim mvAng(0 To nParts)
    Dim tplDef As Long, d As Long, angs As Variant, nA As Long
    If shapeMode Then
        angs = CD_Angles(cdRot)
        nA = UBound(angs) + 1
        NE_Reset
        NE_SetParams cell, gap, nA, angs, cdNew, cdMaxS, cdOvf, cdTime, 0, 12345
        For p = 0 To nParts - 1
            i = partItem(p)
            NE_AddPart itPts(i), itRS(i), itRC(i), itRK(i), itSig(i)
        Next p
        For k = 0 To nEx - 1
            If k = 0 And frameIdx >= 0 Then
                If itRect(frameIdx) Then
                    d = NE_AddRectSheet(shW(k), shH(k), margin)
                    shOX(k) = margin
                    shOY(k) = margin
                Else
                    NE_SetFrame itPts(frameIdx), itRS(frameIdx), itRC(frameIdx), itRK(frameIdx)
                    d = NE_AddFrameSheet(shW(k), shH(k), margin, shL(k), shT(k))
                    shOX(k) = 0#
                    shOY(k) = 0#
                End If
            Else
                d = NE_AddRectSheet(shW(k), shH(k), margin)
                shOX(k) = margin
                shOY(k) = margin
            End If
            If frameIdx >= 0 Then
                If k = 0 Then
                    tplDef = d
                End If
            Else
                tplDef = d
            End If
        Next k
        NE_SetTemplate tplDef
        NE_Solve
        nPlaced = NE_ResCount()
        nUn = NE_ResUnCount()
        sheetCount = NE_ResSheetCount()
        gens = NE_ResGenerations()
        For i = 0 To nPlaced - 1
            mvPart(i) = NE_ResPart(i)
            mvSheet(i) = NE_ResSheet(i)
            mvX(i) = NE_ResX(i)
            mvY(i) = NE_ResY(i)
            mvAng(i) = NE_ResAngle(i)
        Next i
    Else
        RE_Init gap, margin, (cdRot <> 1), cdNew, cdMaxS, cdOvf, cdSort
        For p = 0 To nParts - 1
            i = partItem(p)
            RE_AddItem itMaxX(i) - itMinX(i), itMaxY(i) - itMinY(i)
        Next p
        For k = 0 To nEx - 1
            RE_AddSheet shW(k), shH(k)
            shOX(k) = 0#
            shOY(k) = 0#
        Next k
        If frameIdx >= 0 Then
            RE_SetTemplate shW(0), shH(0)
        Else
            RE_SetTemplate shW(nEx - 1), shH(nEx - 1)
        End If
        RE_Solve
        nPlaced = RE_ResCount()
        nUn = RE_ResUnCount()
        sheetCount = RE_ResSheetCount()
        gens = 0
        For i = 0 To nPlaced - 1
            mvPart(i) = RE_ResId(i)
            mvSheet(i) = RE_ResSheet(i)
            mvX(i) = RE_ResX(i)
            mvY(i) = RE_ResY(i)
            If RE_ResRotated(i) Then
                mvAng(i) = 90#
            Else
                mvAng(i) = 0#
            End If
        Next i
    End If

    Dim newCount As Long, tL As Double, tT As Double, tW As Double, tH As Double, nextLeft As Double, maxRight As Double
    Dim dup As Long, refK As Long, newIdx As Long
    newCount = sheetCount - nEx
    If newCount < 0 Then
        newCount = 0
    End If
    If newCount > 0 Then
        If newCount + nEx > cap Then
            newCount = cap - nEx
        End If
        If frameIdx >= 0 Then
            refK = 0
        Else
            refK = nEx - 1
        End If
        tL = shL(refK)
        tT = shT(refK)
        tW = shW(refK)
        tH = shH(refK)
        maxRight = -1E+30
        For k = 0 To nEx - 1
            If shL(k) + shW(k) > maxRight Then
                maxRight = shL(k) + shW(k)
            End If
        Next k
        nextLeft = maxRight + sheetGap
        For k = nEx To nEx + newCount - 1
            shW(k) = tW
            shH(k) = tH
            shOX(k) = shOX(refK)
            shOY(k) = shOY(refK)
            If frameIdx >= 0 And (Not cdNewPages) Then
                shL(k) = nextLeft
                shT(k) = tT
                shPage(k) = 0
                dup = CDA_Dup(itObj(frameIdx), nextLeft - tL, 0)
                nextLeft = nextLeft + tW + sheetGap
            Else
                CDA_AddPage tW, tH
                newIdx = CDA_PageCount()
                shPage(k) = newIdx
                If frameIdx >= 0 Then
                    shL(k) = tL
                    shT(k) = tT
                    dup = CDA_Dup(itObj(frameIdx), 0, 0)
                    If dup <> CD_NONE Then
                        CDA_MoveToLayer dup, CDA_PageLayer(newIdx)
                    End If
                Else
                    CDA_PageRect newIdx, shL(k), shT(k), shW(k), shH(k)
                End If
            End If
        Next k
    End If

    Dim lowest As Double, ovLeft As Double, ovTop As Double, ovSheet As Long
    ovSheet = 0
    If cdSource = 3 Then
        For k = 0 To nEx - 1
            If shPage(k) = curIdx Then
                ovSheet = k
            End If
        Next k
    End If
    lowest = shT(ovSheet) - shH(ovSheet)
    ovLeft = shL(ovSheet) + margin
    ovTop = lowest - sheetGap

    Dim inside As Long, outside As Long, rotCount As Long, failed As Long
    Dim signR As Long, needSign As Boolean, ang As Double, it As Long, tgL As Double, tgT As Double
    Dim cx As Double, cy As Double, mnx As Double, mxy As Double, sg As Long, tgtPage() As Long
    ReDim tgtPage(0 To nPlaced)
    needSign = False
    For i = 0 To nPlaced - 1
        If mvAng(i) <> 0 Then
            needSign = True
        End If
    Next i
    signR = 1
    If needSign Then
        signR = CDA_ProbeRotSign()
    End If
    For i = 0 To nPlaced - 1
        it = partItem(mvPart(i))
        sg = mvSheet(i)
        If shapeMode Then
            If sg >= 0 Then
                tgL = shL(sg) + shOX(sg) + mvX(i) * cell
                tgT = shT(sg) - shOY(sg) - mvY(i) * cell
            Else
                tgL = ovLeft + mvX(i) * cell
                tgT = ovTop - mvY(i) * cell
            End If
        Else
            If sg >= 0 Then
                tgL = shL(sg) + mvX(i)
                tgT = shT(sg) - mvY(i)
            Else
                tgL = ovLeft + mvX(i)
                tgT = ovTop - mvY(i)
            End If
        End If
        cx = (itMinX(it) + itMaxX(it)) / 2#
        cy = (itMinY(it) + itMaxY(it)) / 2#
        ang = mvAng(i)
        GL_RotBBox itPts(it), cx, cy, ang, mnx, mxy
        On Error Resume Next
        If ang <> 0 Then
            CDA_Rotate itObj(it), ang * signR, cx, cy
            rotCount = rotCount + 1
        End If
        CDA_Move itObj(it), tgL - mnx, tgT - mxy
        If Err.Number <> 0 Then
            failed = failed + 1
            Err.Clear
            tgtPage(i) = 0
        Else
            If sg >= 0 Then
                inside = inside + 1
                tgtPage(i) = shPage(sg)
            Else
                outside = outside + 1
                tgtPage(i) = 0
            End If
        End If
        On Error GoTo 0
    Next i

    CDA_Fast False
    For i = 0 To nPlaced - 1
        If tgtPage(i) > 0 And tgtPage(i) <> curIdx Then
            it = partItem(mvPart(i))
            On Error Resume Next
            CDA_MoveToLayer itObj(it), CDA_PageLayer(tgtPage(i))
            If Err.Number <> 0 Then
                failed = failed + 1
                Err.Clear
            End If
            On Error GoTo 0
        End If
    Next i

    Dim r As String
    r = Tx("doneTitle") & vbCrLf & vbCrLf
    r = r & Tx("rItems") & nParts & vbCrLf
    r = r & Tx("rInside") & inside & vbCrLf
    If outside > 0 Then
        r = r & Tx("rOutside") & outside & vbCrLf
    End If
    If nUn > 0 Then
        r = r & Tx("rLeft") & nUn & vbCrLf
    End If
    r = r & Tx("rSheets") & sheetCount & vbCrLf
    If newCount > 0 Then
        r = r & Tx("rNew") & newCount & vbCrLf
    End If
    If rotCount > 0 Then
        r = r & Tx("rRotated") & rotCount & vbCrLf
    End If
    If itSkipped > 0 Then
        r = r & Tx("rSkipped") & itSkipped & vbCrLf
    End If
    If failed > 0 Then
        r = r & Tx("rFailed") & failed & vbCrLf
    End If
    If gens > 0 Then
        r = r & Tx("rGen") & gens & vbCrLf
    End If
    If nUn > 0 Then
        r = r & Tx("rHint") & vbCrLf
    End If
    r = r & Tx("rUndo")
    CD_Run = r
End Function

'#LO_SKIP_BEGIN

Private Function CDA_Reg(ByVal o As Object) As Long
    If cdRegN = 0 Then
        ReDim cdReg(0 To 255)
    End If
    If cdRegN > UBound(cdReg) Then
        ReDim Preserve cdReg(0 To (UBound(cdReg) + 1) * 2 - 1)
    End If
    Set cdReg(cdRegN) = o
    CDA_Reg = cdRegN
    cdRegN = cdRegN + 1
End Function

Private Sub CDA_ClearReg()
    Dim i As Long
    For i = 0 To cdRegN - 1
        Set cdReg(i) = Nothing
    Next i
    cdRegN = 0
End Sub

Private Sub CDA_Msg(ByVal text As String, ByVal style As Long, ByVal ttl As String)
    MsgBox text, style, ttl
End Sub

Private Function CDA_Input(ByVal prompt As String, ByVal ttl As String, ByVal def As String) As String
    CDA_Input = InputBox(prompt, ttl, def)
End Function

Private Function CDA_GetCfg(ByVal key As String, ByVal def As String) As String
    CDA_GetCfg = def
    On Error Resume Next
    CDA_GetCfg = GetSetting("LaserNestingV3", "Cfg", key, def)
    Err.Clear
End Function

Private Sub CDA_SetCfg(ByVal key As String, ByVal value As String)
    On Error Resume Next
    SaveSetting "LaserNestingV3", "Cfg", key, value
    Err.Clear
End Sub

Private Function CDA_Esc() As Boolean
    CDA_Esc = (GetAsyncKeyState(27) < 0)
End Function

Private Function CDA_DocCount() As Long
    CDA_DocCount = Documents.Count
End Function

Private Function CDA_UnitGet() As Long
    CDA_UnitGet = ActiveDocument.Unit
End Function

Private Sub CDA_UnitSet(ByVal u As Long)
    ActiveDocument.Unit = u
End Sub

Private Function CDA_UnitMM() As Long
    CDA_UnitMM = cdrMillimeter
End Function

Private Sub CDA_BeginGroup(ByVal nm As String)
    ActiveDocument.BeginCommandGroup nm
End Sub

Private Sub CDA_EndGroup()
    ActiveDocument.EndCommandGroup
End Sub

Private Sub CDA_Fast(ByVal on_ As Boolean)
    Application.EventsEnabled = Not on_
    Application.Optimization = on_
End Sub

Private Sub CDA_Refresh()
    Application.Refresh
End Sub

Private Function CDA_PageCount() As Long
    CDA_PageCount = ActiveDocument.Pages.Count
End Function

Private Function CDA_ActivePageIndex() As Long
    CDA_ActivePageIndex = ActivePage.Index
End Function

Private Sub CDA_ActivatePage(ByVal idx As Long)
    ActiveDocument.Pages(idx).Activate
End Sub

Private Sub CDA_PageRect(ByVal idx As Long, ByRef l As Double, ByRef t As Double, ByRef w As Double, ByRef h As Double)
    Dim pg As Object, cx As Double, cy As Double
    Set pg = ActiveDocument.Pages(idx)
    w = pg.SizeWidth
    h = pg.SizeHeight
    l = 0#
    t = h
    On Error Resume Next
    cx = pg.CenterX
    cy = pg.CenterY
    If Err.Number = 0 Then
        l = cx - w / 2#
        t = cy + h / 2#
    End If
    Err.Clear
End Sub

Private Sub CDA_AddPage(ByVal w As Double, ByVal h As Double)
    Dim pg As Object
    ActiveDocument.AddPages 1
    Set pg = ActiveDocument.Pages(ActiveDocument.Pages.Count)
    On Error Resume Next
    pg.SetSize w, h
    Err.Clear
End Sub

Private Function CDA_PageLayer(ByVal idx As Long) As Long
    CDA_PageLayer = CDA_Reg(ActiveDocument.Pages(idx).ActiveLayer)
End Function

Private Function CDA_SelCount() As Long
    CDA_SelCount = ActiveSelectionRange.Count
End Function

Private Function CDA_SelShape(ByVal i As Long) As Long
    CDA_SelShape = CDA_Reg(ActiveSelectionRange(i))
End Function

Private Function CDA_Kind(ByVal h As Long) As Long
    Dim t As Long
    t = cdReg(h).Type
    If t = cdrCurveShape Then
        CDA_Kind = 1
    ElseIf t = cdrGroupShape Then
        CDA_Kind = 2
    Else
        CDA_Kind = 0
    End If
End Function

Private Function CDA_GroupCount(ByVal h As Long) As Long
    CDA_GroupCount = cdReg(h).Shapes.Count
End Function

Private Function CDA_GroupChild(ByVal h As Long, ByVal i As Long) As Long
    CDA_GroupChild = CDA_Reg(cdReg(h).Shapes(i))
End Function

Private Function CDA_SubCount(ByVal h As Long) As Long
    CDA_SubCount = cdReg(h).Curve.SubPaths.Count
End Function

Private Function CDA_SubClosed(ByVal h As Long, ByVal i As Long) As Boolean
    CDA_SubClosed = cdReg(h).Curve.SubPaths(i).Closed
End Function

Private Function CDA_SegCount(ByVal h As Long, ByVal i As Long) As Long
    CDA_SegCount = cdReg(h).Curve.SubPaths(i).Segments.Count
End Function

Private Sub CDA_FirstNode(ByVal h As Long, ByVal i As Long, ByRef x As Double, ByRef y As Double)
    x = cdReg(h).Curve.SubPaths(i).Nodes(1).PositionX
    y = cdReg(h).Curve.SubPaths(i).Nodes(1).PositionY
End Sub

Private Sub CDA_Seg(ByVal h As Long, ByVal i As Long, ByVal j As Long, ByRef x0 As Double, ByRef y0 As Double, _
                    ByRef c1x As Double, ByRef c1y As Double, ByRef c2x As Double, ByRef c2y As Double, _
                    ByRef x1 As Double, ByRef y1 As Double, ByRef isC As Boolean)
    Dim sg As Object
    Set sg = cdReg(h).Curve.SubPaths(i).Segments(j)
    x0 = sg.StartNode.PositionX
    y0 = sg.StartNode.PositionY
    x1 = sg.EndNode.PositionX
    y1 = sg.EndNode.PositionY
    isC = (sg.Type = cdrCurveSegment)
    If isC Then
        On Error Resume Next
        c1x = sg.StartingControlPointX
        c1y = sg.StartingControlPointY
        c2x = sg.EndingControlPointX
        c2y = sg.EndingControlPointY
        If Err.Number <> 0 Then
            Err.Clear
            sg.GetStartingControlPointPosition c1x, c1y
            sg.GetEndingControlPointPosition c2x, c2y
        End If
    End If
End Sub

Private Sub CDA_BBox(ByVal h As Long, ByRef l As Double, ByRef t As Double, ByRef r As Double, ByRef b As Double)
    l = cdReg(h).LeftX
    r = cdReg(h).RightX
    t = cdReg(h).TopY
    b = cdReg(h).BottomY
End Sub

Private Function CDA_Dup(ByVal h As Long, ByVal dx As Double, ByVal dy As Double) As Long
    On Error GoTo Fail
    CDA_Dup = CDA_Reg(cdReg(h).Duplicate(dx, dy))
    Exit Function
Fail:
    CDA_Dup = -1
End Function

Private Function CDA_ToCurves(ByVal h As Long) As Boolean
    Dim t As Long
    CDA_ToCurves = False
    On Error GoTo Fail
    cdReg(h).ConvertToCurves
    t = cdReg(h).Type
    CDA_ToCurves = (t = cdrCurveShape Or t = cdrGroupShape)
    Exit Function
Fail:
    CDA_ToCurves = False
End Function

Private Sub CDA_Delete(ByVal h As Long)
    On Error Resume Next
    cdReg(h).Delete
End Sub

Private Sub CDA_Rotate(ByVal h As Long, ByVal ang As Double, ByVal cx As Double, ByVal cy As Double)
    cdReg(h).RotateEx ang, cx, cy
End Sub

Private Sub CDA_Move(ByVal h As Long, ByVal dx As Double, ByVal dy As Double)
    cdReg(h).Move dx, dy
End Sub

Private Sub CDA_MoveToLayer(ByVal h As Long, ByVal layerH As Long)
    cdReg(h).MoveToLayer cdReg(layerH)
End Sub

Private Function CDA_ProbeRotSign() As Long
    Dim t As Object, i As Long, mn As Double, v As Double
    CDA_ProbeRotSign = 1
    On Error GoTo Fail
    Set t = ActiveLayer.CreateRectangle2(0, 0, 10, 4)
    t.ConvertToCurves
    t.RotateEx 90, 0, 0
    mn = 1E+30
    For i = 1 To t.Curve.Nodes.Count
        v = t.Curve.Nodes(i).PositionX
        If v < mn Then
            mn = v
        End If
    Next i
    t.Delete
    If mn > -1 Then
        CDA_ProbeRotSign = -1
    End If
    Exit Function
Fail:
    On Error Resume Next
    t.Delete
    CDA_ProbeRotSign = 1
End Function
'#LO_SKIP_END

Private Function Tx(ByVal id As String) As String
    Tx = ""
    If UI_ARABIC Then
        Select Case id
            Case "title"
                Tx = U("~062A~0631~062A~064A~0628 ~0627~0644~0639~0646~0627~0635")
                Tx = Tx & U("~0631 ~0644~0642~0635 ~0627~0644~0644~064A~0632~0631 v3")
            Case "noDoc"
                Tx = U("~0627~0641~062A~062D ~0645~0633~062A~0646~062F~0627~064B ")
                Tx = Tx & U("~0641~064A ~0643~0648~0631~064A~0644 ~062F~0631~0648 ~0623")
                Tx = Tx & U("~0648~0644~0627~064B.")
            Case "noSel"
                Tx = U("~062D~062F~0651~062F ~0627~0644~0639~0646~0627~0635~0631 ")
                Tx = Tx & U("~0627~0644~0645~0631~0627~062F ~062A~0631~062A~064A~0628")
                Tx = Tx & U("~0647~0627 (~0648~0645~0639~0647~0627 ~0627~0644~0625~0637")
                Tx = Tx & U("~0627~0631 ~0625~0646 ~0623~0631~062F~062A ~0627~0633~062A")
                Tx = Tx & U("~062E~062F~0627~0645 ~0625~0637~0627~0631).")
            Case "needTwo"
                Tx = U("~0648~0636~0639 ~00AB~0623~0643~0628~0631 ~0639~0646~0635")
                Tx = Tx & U("~0631 ~0645~062D~062F~062F = ~0627~0644~0625~0637~0627~0631")
                Tx = Tx & U("~00BB ~064A~062D~062A~0627~062C ~062A~062D~062F~064A~062F ")
                Tx = Tx & U("~0639~0646~0635~0631~064A~0646 ~0639~0644~0649 ~0627~0644")
                Tx = Tx & U("~0623~0642~0644: ~0627~0644~0625~0637~0627~0631 + ~0639~0646")
                Tx = Tx & U("~0635~0631 ~0648~0627~062D~062F ~0644~0644~062A~0648~0632")
                Tx = Tx & U("~064A~0639.|n|n~062D~062F~0651~062F ~0627~0644~0645~0632")
                Tx = Tx & U("~064A~062F~060C ~0623~0648 ~0627~062E~062A~0631 ~00AB~0627")
                Tx = Tx & U("~0644~0635~0641~062D~0629 ~0627~0644~062D~0627~0644~064A")
                Tx = Tx & U("~0629~00BB ~0643~0645~0633~0627~062D~0629.")
            Case "badSheet"
                Tx = U("~0645~0633~0627~062D~0629 ~0627~0644~0639~0645~0644 ~0623")
                Tx = Tx & U("~0635~063A~0631 ~0645~0646 ~0627~0644~0647~0648~0627~0645")
                Tx = Tx & U("~0634 ~0627~0644~0645~062D~062F~062F~0629. ~0642~0644~0651")
                Tx = Tx & U("~0644 ~0627~0644~0647~0627~0645~0634 ~0623~0648 ~0643~0628")
                Tx = Tx & U("~0651~0631 ~0627~0644~0645~0633~0627~062D~0629.")
            Case "noItems"
                Tx = U("~0644~0627 ~062A~0648~062C~062F ~0639~0646~0627~0635~0631 ")
                Tx = Tx & U("~0635~0627~0644~062D~0629 ~0644~0644~062A~0648~0632~064A")
                Tx = Tx & U("~0639.")
            Case "dlg1"
                Tx = U("~0627~0644~0625~0639~062F~0627~062F~0627~062A (~0627~0643")
                Tx = Tx & U("~062A~0628 ~0627~0644~0623~0631~0642~0627~0645 ~0645~0641")
                Tx = Tx & U("~0635~0648~0644~0629 ~0628~0641~0648~0627~0635~0644 ~0628")
                Tx = Tx & U("~0646~0641~0633 ~0627~0644~062A~0631~062A~064A~0628):|n|n1) ")
                Tx = Tx & U("~0627~0644~0637~0631~064A~0642~0629:  1 = ~062A~062F~0627")
                Tx = Tx & U("~062E~0644 ~0627~0644~0623~0634~0643~0627~0644 ~0627~0644")
                Tx = Tx & U("~0641~0639~0644~064A~0629 (~0623~062F~0642)   2 = ~0645~0633")
                Tx = Tx & U("~062A~0637~064A~0644~0627~062A (~0633~0631~064A~0639)|n2) ")
                Tx = Tx & U("~0627~0644~062F~0642~0629:  1 = 2 ~0645~0645 (~0633~0631")
                Tx = Tx & U("~064A~0639)   2 = 1 ~0645~0645   3 = 0.5 ~0645~0645 (~062F")
                Tx = Tx & U("~0642~064A~0642)|n3) ~0627~0644~062A~062F~0648~064A~0631:  1")
                Tx = Tx & U(" = ~0628~062F~0648~0646   2 = 0 ~0648 90   3 = ~0643~0644 90")
                Tx = Tx & U("   4 = ~0643~0644 45|n4) ~0632~0645~0646 ~062A~062D~0633")
                Tx = Tx & U("~064A~0646 ~0627~0644~062A~0631~062A~064A~0628 ~0628~0627")
                Tx = Tx & U("~0644~062B~0648~0627~0646~064A (0 = ~0628~062F~0648~0646 ")
                Tx = Tx & U("~062A~062D~0633~064A~0646)|n5) ~0627~0644~0645~0633~0627")
                Tx = Tx & U("~0641~0629 ~0628~064A~0646 ~0627~0644~0642~0637~0639 (~0645")
                Tx = Tx & U("~0645)|n6) ~0627~0644~0647~0627~0645~0634 ~0645~0646 ~062D")
                Tx = Tx & U("~0627~0641~0629 ~0627~0644~0648~0631~0642~0629 (~0645~0645)")
                Tx = Tx & U("|n7) ~062A~0631~062A~064A~0628 ~0627~0644~0645~0633~062A")
                Tx = Tx & U("~0637~064A~0644~0627~062A:  0 = ~062A~0644~0642~0627~0626")
                Tx = Tx & U("~064A   1 = ~0645~0633~0627~062D~0629   2 = ~0636~0644~0639 ")
                Tx = Tx & U("  3 = ~0643~0645~0627 ~0647~064A|n|n~0642~062F ~064A~0628")
                Tx = Tx & U("~062F~0648 ~0643~0648~0631~064A~0644 ~0645~062A~0648~0642")
                Tx = Tx & U("~0641~0627~064B ~0623~062B~0646~0627~0621 ~0627~0644~062D")
                Tx = Tx & U("~0633~0627~0628. ~0623~0628~0642~0650 ~0645~0641~062A~0627")
                Tx = Tx & U("~062D Esc ~0645~0636~063A~0648~0637~0627~064B ~0644~0644")
                Tx = Tx & U("~0625~064A~0642~0627~0641.")
            Case "dlg2"
                Tx = U("~0627~0644~0623~0648~0631~0627~0642 ~0648~0645~0627 ~064A")
                Tx = Tx & U("~062D~062F~062B ~0639~0646~062F ~0639~062F~0645 ~0627~0644")
                Tx = Tx & U("~0627~062A~0633~0627~0639:|n|n1) ~0627~0644~0648~0631~0642")
                Tx = Tx & U("~0629:  1 = ~0623~0643~0628~0631 ~0639~0646~0635~0631 ~0645")
                Tx = Tx & U("~062D~062F~062F (~0625~0637~0627~0631)   2 = ~0627~0644~0635")
                Tx = Tx & U("~0641~062D~0629 ~0627~0644~062D~0627~0644~064A~0629   3 = ")
                Tx = Tx & U("~0643~0644 ~0627~0644~0635~0641~062D~0627~062A|n2) ~0627")
                Tx = Tx & U("~0644~0633~0645~0627~062D ~0628~0627~0644~062A~062C~0645")
                Tx = Tx & U("~064A~0639 ~062E~0627~0631~062C ~0627~0644~0645~0633~0627")
                Tx = Tx & U("~062D~0629:  1 = ~0646~0639~0645   0 = ~0644~0627|n3) ~062A")
                Tx = Tx & U("~0648~0632~064A~0639 ~0627~0644~0628~0627~0642~064A ~0639")
                Tx = Tx & U("~0644~0649 ~0623~0648~0631~0627~0642 ~0625~0636~0627~0641")
                Tx = Tx & U("~064A~0629:  1 = ~0646~0639~0645   0 = ~0644~0627|n4) ~0627")
                Tx = Tx & U("~0644~062D~062F ~0627~0644~0623~0642~0635~0649 ~0644~0639")
                Tx = Tx & U("~062F~062F ~0627~0644~0623~0648~0631~0627~0642 (0 = ~0628")
                Tx = Tx & U("~0644~0627 ~062D~062F)|n5) ~0623~0648~0631~0627~0642 ~0627")
                Tx = Tx & U("~0644~0625~0637~0627~0631 ~0627~0644~062C~062F~064A~062F")
                Tx = Tx & U("~0629 ~062A~0643~0648~0646 ~0635~0641~062D~0627~062A ~062C")
                Tx = Tx & U("~062F~064A~062F~0629:  1 = ~0646~0639~0645   0 = ~0644~0627 ")
                Tx = Tx & U("(~0628~062C~0627~0646~0628 ~0627~0644~0625~0637~0627~0631)|n")
                Tx = Tx & U("6) ~0627~0644~0645~0633~0627~0641~0629 ~0628~064A~0646 ~0627")
                Tx = Tx & U("~0644~0623~0648~0631~0627~0642 (~0645~0645)")
            Case "err"
                Tx = U("~062D~062F~062B ~062E~0637~0623 ~0623~062B~0646~0627~0621 ")
                Tx = Tx & U("~0627~0644~062A~0646~0641~064A~0630:|n")
            Case "doneTitle"
                Tx = U("~062A~0645 ~0627~0644~0627~0646~062A~0647~0627~0621 ~0645")
                Tx = Tx & U("~0646 ~0627~0644~062A~0631~062A~064A~0628")
            Case "rItems"
                Tx = U("~0639~062F~062F ~0627~0644~0639~0646~0627~0635~0631: ")
            Case "rInside"
                Tx = U("~062F~0627~062E~0644 ~0627~0644~0645~0633~0627~062D~0627")
                Tx = Tx & U("~062A: ")
            Case "rOutside"
                Tx = U("~062E~0627~0631~062C ~0627~0644~0645~0633~0627~062D~0629 (")
                Tx = Tx & U("~062A~062C~0627~0648~0632 ~0627~0644~062D~062F~0648~062F): ")
            Case "rLeft"
                Tx = U("~0644~0645 ~062A~064F~0646~0642~0644 (~0644~0627 ~062A~062A")
                Tx = Tx & U("~0633~0639): ")
            Case "rSheets"
                Tx = U("~0639~062F~062F ~0627~0644~0645~0633~0627~062D~0627~062A ")
                Tx = Tx & U("~0627~0644~0645~0633~062A~062E~062F~0645~0629: ")
            Case "rNew"
                Tx = U("~0645~0633~0627~062D~0627~062A ~062C~062F~064A~062F~0629 ")
                Tx = Tx & U("~0623~064F~0646~0634~0626~062A: ")
            Case "rRotated"
                Tx = U("~0639~0646~0627~0635~0631 ~062A~0645 ~062A~062F~0648~064A")
                Tx = Tx & U("~0631~0647~0627: ")
            Case "rSkipped"
                Tx = U("~0639~0646~0627~0635~0631 ~062A~0645 ~062A~062C~0627~0647")
                Tx = Tx & U("~0644~0647~0627 (~062D~062C~0645~0647~0627 ~0635~0641~0631):")
                Tx = Tx & U(" ")
            Case "rFailed"
                Tx = U("~0639~0646~0627~0635~0631 ~0641~0634~0644 ~0646~0642~0644")
                Tx = Tx & U("~0647~0627: ")
            Case "rGen"
                Tx = U("~0645~062D~0627~0648~0644~0627~062A ~0627~0644~062A~062D")
                Tx = Tx & U("~0633~064A~0646: ")
            Case "rHint"
                Tx = U("~0644~062A~062C~0645~064A~0639 ~0627~0644~0639~0646~0627")
                Tx = Tx & U("~0635~0631 ~0627~0644~0645~062A~0628~0642~064A~0629: ~0641")
                Tx = Tx & U("~0639~0651~0644 ~00AB~0627~0644~0633~0645~0627~062D ~0628")
                Tx = Tx & U("~0627~0644~062A~062C~0645~064A~0639 ~062E~0627~0631~062C ")
                Tx = Tx & U("~0627~0644~0645~0633~0627~062D~0629~00BB ~0623~0648 ~00AB")
                Tx = Tx & U("~062A~0648~0632~064A~0639 ~0627~0644~0628~0627~0642~064A ")
                Tx = Tx & U("~0639~0644~0649 ~0623~0648~0631~0627~0642 ~0625~0636~0627")
                Tx = Tx & U("~0641~064A~0629~00BB.")
            Case "rUndo"
                Tx = U("(~0644~0644~062A~0631~0627~062C~0639: Ctrl+Z ~0645~0631~0629")
                Tx = Tx & U(" ~0648~0627~062D~062F~0629)")
        End Select
    Else
        Select Case id
            Case "title"
                Tx = U("Laser Nesting v3")
            Case "noDoc"
                Tx = U("Open a document in CorelDRAW first.")
            Case "noSel"
                Tx = U("Select the shapes to nest (plus a frame shape if you want to")
                Tx = Tx & U(" use one).")
            Case "needTwo"
                Tx = U("The 'largest selected = frame' mode needs at least two selec")
                Tx = Tx & U("ted shapes: the frame + one shape to place.|n|nSelect more s")
                Tx = Tx & U("hapes, or choose 'current page' as the sheet.")
            Case "badSheet"
                Tx = U("The sheet is smaller than the margins. Reduce the margin or ")
                Tx = Tx & U("enlarge the sheet.")
            Case "noItems"
                Tx = U("No valid shapes to place.")
            Case "dlg1"
                Tx = U("Settings (type numbers separated by commas, in this order):")
                Tx = Tx & U("|n|n1) Method:  1 = real shape nesting (accurate)   2 = boun")
                Tx = Tx & U("ding rectangles (fast)|n2) Precision:  1 = 2 mm (fast)   2 =")
                Tx = Tx & U(" 1 mm   3 = 0.5 mm (fine)|n3) Rotation:  1 = none   2 = 0 an")
                Tx = Tx & U("d 90   3 = every 90   4 = every 45|n4) Optimization time in ")
                Tx = Tx & U("seconds (0 = none)|n5) Gap between parts (mm)|n6) Margin fro")
                Tx = Tx & U("m sheet edge (mm)|n7) Rectangles order:  0 = auto   1 = area")
                Tx = Tx & U("   2 = side   3 = as is|n|nCorelDRAW may look frozen while c")
                Tx = Tx & U("omputing. Hold Esc to stop.")
            Case "dlg2"
                Tx = U("Sheets and what happens when parts do not fit:|n|n1) Sheet: ")
                Tx = Tx & U(" 1 = largest selected shape (frame)   2 = current page   3 =")
                Tx = Tx & U(" all pages|n2) Allow placing outside the sheet:  1 = yes   0")
                Tx = Tx & U(" = no|n3) Put the rest on extra sheets:  1 = yes   0 = no|n4")
                Tx = Tx & U(") Maximum number of sheets (0 = unlimited)|n5) New frame she")
                Tx = Tx & U("ets become new pages:  1 = yes   0 = no (beside the frame)|n")
                Tx = Tx & U("6) Gap between sheets (mm)")
            Case "err"
                Tx = U("An error occurred:|n")
            Case "doneTitle"
                Tx = U("Nesting finished")
            Case "rItems"
                Tx = U("Parts: ")
            Case "rInside"
                Tx = U("Inside sheets: ")
            Case "rOutside"
                Tx = U("Outside the sheet: ")
            Case "rLeft"
                Tx = U("Not moved (did not fit): ")
            Case "rSheets"
                Tx = U("Sheets used: ")
            Case "rNew"
                Tx = U("New sheets created: ")
            Case "rRotated"
                Tx = U("Rotated parts: ")
            Case "rSkipped"
                Tx = U("Skipped (zero size): ")
            Case "rFailed"
                Tx = U("Failed moves: ")
            Case "rGen"
                Tx = U("Optimization tries: ")
            Case "rHint"
                Tx = U("To place the remaining parts: enable 'outside the sheet' or ")
                Tx = Tx & U("'extra sheets'.")
            Case "rUndo"
                Tx = U("(Undo: Ctrl+Z once)")
        End Select
    End If
End Function
