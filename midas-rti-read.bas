Attribute VB_Name = "MIDAS_RTI"
Option Explicit
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal h As LongPtr, ByVal c As Long) As LongPtr
Private Declare PtrSafe Function GetDesktopWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal h As LongPtr, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal h As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal h As LongPtr, ByVal n As Long) As Long
' ============================================================================
'  MIDAS_RTI - results of the RTI model (MIDAS_KOPRU, rail-track interaction) into
'  sheet RTI_SONUC of the main workbook; 3-5_RTI K166, K167, J207:J211 read it.
'
'  Macro window (MAKROLAR) > MIDAS sonuclari > RTI sonuclari, or MIDAS_RTI_OKU.
'  Reads the model OPEN in Civil NX through the MAPI, read only: GET db/PJCF, GRUP,
'  NODE, ELEM, STAG and post/TABLE. The results are not changed; the pictures change the view.
'
'  What it reads (groups made by MIDAS_KOPRU 2026-11-09b and later):
'     SG_RAY_t  rail elements and rail nodes of track t,  SG_IZ_t  track nodes,
'     DE_<axis>_L / _R  deck end node left / right of each axis (A1 only R, A2 only L).
'  Stages: every stage except TU+, TU-, END and LL_* is a braking / traction window.
'  Results are Summation(CS) at the last step of a stage: the per-type CS results are
'  not used (measured 2026-11-09: they mix after the window stages).
'
'  D5 / D6 rail stress (old 3B Excel rule, per rail element end):
'       window min + TU+ or TU- + LM71 min,  window max + LM71 max + TU+ or TU-
'       D5 = largest of the four sums (tension +), D6 = smallest (compression -);
'       Beam Stress table, axial column (N / A), kN/m2 / 1000 = N/mm2.
'       COMBINED RUN (MIDAS_KOPRU 2026-12-21b, stages <window>_TP / _TM = train + LM71 + TU+ / TU- in one stage):
'       D5 / D6 = largest / smallest value of these stages; no sum of separate cases.
'       SMALL MODEL (MIDAS_KOPRU 2026-12-21b2, bridges with more than 25 piers): only the governing stages of the
'       full run; D5-D7 (ballast: D10, D11) must equal the record <model>_TAM.txt of the full run, else nothing is written.
'       SHORT RUN (MIDAS_KOPRU 2026-12-22b): the open model is the second one, with the stages chosen by the ranking. D5 / D6
'       from its combined stages; D7 (ballast: D10, D11) and TU+ / TU- must equal the record <model>_SIRA.txt.
'  Page 3 (combined models): five rail stress diagrams drawn from the values, see PAGE 3 below; other models keep the
'  places for pictures pasted by hand.
'  D7 dB   per window, deck end movement along the track: |left - right| at a pier,
'          |end| at an abutment (ground fixed); largest.
'  D8 dH   LM71 moving load, same difference from the envelopes (upper bound: the
'          max of one side against the min of the other).
'  D9 dV   same with DZ.
'  D10 du  per window, rail node minus its track node along the track; largest.
'  D11 dabs per window, deck end movement along the track; largest.
'  Along the track = horizontal DX, DY projected on the rail direction at the point.
'  Track type (G_HAT_TIPI): D10 and D11 only on ballasted track (owner 2026-11-09).
'  Column E = where, F = which window / case. B3 = model and time stamp.
'
'  Window field 'islem': read + pictures (default), pictures only (no read: the windows and places
'  come from RTI_SONUC E / F, whose B3 stamp must name the open model), read only. Pictures: 2
'  model views into 3-5_RTI_Y (the sheet of the name M_RTI_SON_SAYFA) and 5 places for pictures pasted by hand, see PICTURES below; field
'  'res' = picture width (4000 / 3000 / 2000 px or screen).
'  MAPI key: read by MIDAS_CORE (name G_MAPI_KEY, then INPUT!T3, then MIDAS_MAPI_KEY, then asked; memory only).
'  Tests: MIDAS_RTI_RECORD <folder> runs live and saves every answer to the folder;
'  MIDAS_RTI_TEST <folder> replays a saved run without Civil NX; with pictures True it only lists
'  the picture requests (picture_plan.txt in the folder).
' ============================================================================

Private Const SCRIPT_ID As String = "midas-rti-read"
Private Const SCRIPT_VERSION As String = "2026-12-28a"
Private Const SCRIPT_CHANGELOG As String = "The records of the full and the first model (_TAM.txt, _SIRA.txt) are found in a model folder with Turkish letters too. Before: 2026-12-22a second model of the short ranked run of MIDAS_KOPRU 2026-12-22b (owner 2026-12-22): read as a combined model, dB and the temperature stages compared with its record (_SIRA.txt), warning when a governing position stands low in its list. Page 3 of a combined model is drawn from the values read: LM71, TU+, TU-, worst tension, worst compression with limits and train; pictures pasted by hand go only after a yes. " & _
    "2026-12-21b: Small model of MIDAS_KOPRU 2026-12-21b2 (owner 2026-12-21): its values are compared with the record of the full run beside the model (_TAM.txt), a difference stops the macro before anything is written; the stamp says that every stage was searched. A full combined model with more than 25 piers is refused: make the small model first. " & _
    "2026-12-21a: Combined run of MIDAS_KOPRU 2026-12-21b (owner 2026-12-21): with stages <window>_TP / _TM in the model the rail stress is the largest and smallest of these stages, nothing is added from separate cases; dB (du, dabs) from the braking stages, dH and dV from the LM71 envelope as before. Other models are read as before. " & _
    "2026-12-03a: Window: the picture size shows only when pictures are taken (PANEL 2026-12-03a). 2026-11-24a: The picture sheet is found by the name M_RTI_SON_SAYFA, so it may be renamed (3-5_RTI_Y); Its macro-window row is declared in this module ('@TOOL line), so a changed or new tool needs no PANEL release; Cells read and written found by M_ names (MIDAS_CORE McAnchor), created at the old address when missing; Shared helpers (key, HTTP, JSON, files) are in the module MIDAS_CORE, which UPDATE adds; MAPI key order: G_MAPI_KEY, INPUT!T3, MIDAS_MAPI_KEY, prompt; Model pictures (pages 1 and 2) get a thin black border, as the owner frames them; Rail stress page: each place gets only its short label, on top of the picture in the corner away from the governing element; pictures there are never deleted (pasted by hand or captured earlier), an empty place gets a grey picture to replace"
Private Const SCRIPT_NEEDS As String = "midas-core"   ' UPDATE adds this module when the workbook lacks it
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 90|MIDAS sonu\u00E7lar\u0131|RTI sonu\u00E7lar\u0131|MIDAS_RTI_OKU||Civil NX'teki RTI modelinden ray gerilmesini ve yer de\u011Fi\u015Ftirmeleri RTI_SONUC'a, resimleri RTI yatay sayfas\u0131na yazar. Sonu\u00E7lar\u0131 de\u011Fi\u015Ftirmez.|islem~\u0130\u015Flem~c~Oku + resimle/Yaln\u0131z resimle/Yaln\u0131z oku;res~\u00C7\u00F6z\u00FCn\u00FCrl\u00FCk (px)~c~4000 px/3000 px/2000 px/Ekran boyutu~islem=1,2

Private Const MSG_TITLE As String = "MIDAS_RTI"
Private Const OUT_SHEET As String = "RTI_SONUC"
Private Const CHUNK_ROWS As Long = 30000
Private Const BIG As Double = 1E+300
' pictures: landscape sheet of the RTI chapter, see FigSheet; the names it had so far, newest first
Private Const FIG_SHEETS As String = "3-5_RTI_Y;3B_RTI_Y"
Private Const PAGE_ROWS As String = "29,61,93"      ' caption rows, pages 1-3 (owner removed the displacement page)
Private Const CAM_H As Double = 30                  ' model pictures: camera as MIDAS_SEKIL
Private Const CAM_V As Double = 30
Private Const CAM_V_STRIP As Double = 0             ' result strips: side view
Private Const REG_SPANS As Double = 2               ' close-ups: +- this many spans (owner: a)
Private Const CS_CASE As String = "Summation"
Private Const MV_CASE As String = "LM71"
Private Const MV_MINMAX As String = "All"
Private Const MV_STAGE As String = "PostCS"
Private Const N_COLOR As Long = 12
Private Const WAIT_S As Long = 30
Private Const FILL As Double = 0.9
Private Const K_FIT As Double = 0.627               ' zoom fit height / 3D diagonal (MIDAS_SEKIL, measured)
Private Const ZOOM_RATE As Double = 0.0203
Private Const RES_W As String = "4000,3000,2000,0"  ' window field res; 0 = screen size
Private Const PIC_PREFIX As String = "RTI_RESIM_"
Private Const LBL_PREFIX As String = "RTI_ETIKET_"
Private Const LIMIT_PCT As Double = 0.01             ' values: MinMax Only, Min & Max, Limit Scale 0.01 % (owner's GUI)
Private Const SLOT_PREFIX As String = "RTI_YER_"     ' place for a stage picture pasted by hand
Private Const DRAW_PREFIX As String = "RTI_CIZIM_"   ' drawing of page 3
Private Const TRAIN_L As Double = 300                ' m, braking train = BRAKE_L of MIDAS_KOPRU
Private Const RANK_LOW As Long = 10                  ' short run: warning when the governing position stands below this place
Private Const FRAME_TAG As String = "RTI_FRAME"      ' frame of a page, kept in the alternative text

Private Const BIG_PIERS As Long = 25                 ' more piers: full run + small model (owner 2026-12-21, as CB_PIERS of MIDAS_KOPRU)
Private Const TOL_SAX As Double = 0.05               ' N/mm2, small model against the full run
Private Const TOL_MM As Double = 0.01                ' mm
Private mShort As Boolean, mAsk As Boolean, mPage3 As Boolean, mPj As String   ' short run; questions allowed; test: draw page 3 over pasted pictures; db/PJCF
Private p3() As Double   ' page 3, kN/m2 per element end: 1 / 2 LM71 max / min, 3 TU+, 4 TU-, 5 worst tension stage, 6 worst compression stage
Private dNm() As String, dN As Long   ' shapes of the drawing
Private dPre As String
Private mSmall As Boolean, mFull As Object           ' small model; record of the full run: key -> fields of its line
Private mRec As String, mPlay As String, mSeq As Long

' rail element ends: index k = (element index - 1) * 2 + 1 (end I) or + 2 (end J)
Private eId() As Long, eTrk() As Long, nEl As Long, elIx As Object
Private fMax() As Double, fMin() As Double, fMaxW() As String, fMinW() As String
Private tuP() As Double, tuN() As Double, lmMax() As Double, lmMin() As Double
' nodes read for displacements
Private nId() As Long, nN As Long, ndIx As Object
Private nX() As Double, nY() As Double, tX() As Double, tY() As Double
Private wNm() As String, nW As Long
Private cNm() As String, nCb As Long        ' combined stages (<window>_TP / _TM); 0 = separate run, values are added
Private nKind() As Long, pairIx() As Long   ' kind: t = rail node of track t, -t = track node, 0 = deck end
Private mDeGr As String, hasTUp As Boolean, hasTUn As Boolean
Private uX() As Double, uY() As Double
' pictures: all nodes and elements, the governing places, camera state
Private gnX() As Double, gnY() As Double, gnZ() As Double, gnN As Long, gnIx As Object
Private aeId() As Long, aeA() As Long, aeB() As Long, aeN As Long, aeIx As Object
Private rgIdx() As Long, rgN As Long, mDeK As Object
Private mAxDeg As Double, mX0 As Double, mY0 As Double, mSpan As Double
Private gTenE As Long, gTenWin As String, gCmpE As Long, gCmpWin As String
Private gDbAx As String, gDbWin As String, gDhAx As String, gDaAx As String, gDaWin As String
Private mPics As Boolean, mOnly As Boolean, mResW As Long, mLastMode As String, mAspect As Double, mPlanLog As String
Private mWm As Double, mHm As Double, mD As Double
Private mNoLimit As Boolean   ' Civil NX refused LIMIT_SCALE as a decimal: sent without it
Private mDiag As Double       ' diagram scale of a rail stress capture (1; page 3 is pasted by hand since 09f)

' ============================================================================
Public Sub MIDAS_RTI_OKU()
    Dim msg As String
    On Error GoTo Fail
    mRec = "": mPlay = "": mSeq = 0: mPage3 = False
    ' field islem: 1 read + pictures, 2 pictures only (windows from RTI_SONUC), 3 read only
    mPics = (UiIdx("islem", 1) <> 3): mOnly = (UiIdx("islem", 1) = 2)
    mResW = ResWidth(UiIdx("res", 1))
    mDiag = 1
    msg = RunAll(True)
    UiMsg msg, IIf(Left$(msg, 4) = "Done", vbInformation, vbExclamation), MSG_TITLE
    Exit Sub
Fail:
    Application.StatusBar = False
    UiMsg "STOPPED: " & Err.Description, vbExclamation, MSG_TITLE
End Sub

' live run that also saves every request and answer to folder (for the offline test)
Public Function MIDAS_RTI_RECORD(ByVal folder As String, Optional ByVal withPics As Boolean = False, Optional ByVal resW As Long = 4000, Optional ByVal onlyPics As Boolean = False) As String
    On Error GoTo Fail
    mRec = folder: mPlay = "": mSeq = 0: mPage3 = False: mPics = withPics Or onlyPics: mOnly = onlyPics: mResW = resW: mDiag = 1
    MIDAS_RTI_RECORD = RunAll(False)
    mRec = ""
    Exit Function
Fail:
    mRec = ""
    Application.StatusBar = False
    MIDAS_RTI_RECORD = "STOPPED: " & Err.Description
End Function

' offline run on a folder saved by MIDAS_RTI_RECORD (pictures: only the requests are listed)
Public Function MIDAS_RTI_TEST(ByVal folder As String, Optional ByVal withPics As Boolean = False, Optional ByVal resW As Long = 4000, Optional ByVal onlyPics As Boolean = False, Optional ByVal page3 As Boolean = False) As String
    On Error GoTo Fail
    mPage3 = page3       ' True: page 3 is drawn also over pictures pasted by hand (test copies only)
    mPlay = folder: mRec = "": mSeq = 0: mPics = withPics Or onlyPics: mOnly = onlyPics: mResW = resW: mDiag = 1
    MIDAS_RTI_TEST = RunAll(False)
    mPlay = ""
    Exit Function
Fail:
    mPlay = ""
    Application.StatusBar = False
    MIDAS_RTI_TEST = "STOPPED: " & Err.Description
End Function

' test: puts an image file as the picture of page 1 or 2 through the same path as a capture
' (frame, crop, border, name, rerun rule); "placed" when done
Public Function MIDAS_RTI_PLACETEST(ByVal page As Long, ByVal img As String) As String
    Dim ws As Worksheet, fr As Variant, capRow As Long, res As String
    Dim f(1 To 1) As String, lbl(1 To 1) As String, man(1 To 1) As Boolean, rgt(1 To 1) As Boolean
    Set ws = FigSheet()
    If ws Is Nothing Then MIDAS_RTI_PLACETEST = "no RTI landscape sheet": Exit Function
    capRow = CLng(Split(PAGE_ROWS, ",")(page - 1))
    fr = PageFrame(ws, page, capRow)
    If IsEmpty(fr) Then MIDAS_RTI_PLACETEST = "no picture frame on page " & page: Exit Function
    f(1) = img
    res = PlaceStrips(ws, page, capRow, fr, f, lbl, man, rgt, 1)
    MIDAS_RTI_PLACETEST = IIf(res = "", "placed", res)
End Function

' ============================================================================
Private Function RunAll(ByVal ask As Boolean) As String
    Dim msg As String, pj As String, resp As String, ballast As Boolean, t0 As Double
    Dim ws As Worksheet, tag As String
    t0 = Timer
    If Not LayoutOk(msg) Then RunAll = msg: Exit Function
    ballast = IsBallast()
    If mPlay = "" Then
        If Not GetKey() Then RunAll = "No MAPI key: nothing was read.": Exit Function
    End If

    Note 1, "read model data (db/PJCF)"
    If Not Api("GET", "db/PJCF", "", pj) Then
        If Left$(pj, 10) = "HTTP error" Or pj = "" Then RunAll = "Civil NX does not answer (is it open, is the MAPI connected?)." & vbCrLf & Left$(pj, 200): Exit Function
        pj = ""
    End If
    If InStr(1, pj, " RTI", vbBinaryCompare) = 0 Or InStr(1, pj, "midas-bridge-build", vbBinaryCompare) = 0 Then
        If Not ask Then RunAll = "STOPPED: the open model is not a MIDAS_KOPRU RTI model (db/PJCF).": Exit Function
        If UiMsg("The model open in Civil NX is not a MIDAS_KOPRU RTI model." & vbCrLf & vbCrLf & _
                 "Read its results into " & OUT_SHEET & " anyway?", vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE) <> vbYes Then
            RunAll = "Stopped: nothing was read.": Exit Function
        End If
    End If
    tag = ModelTag(pj)
    mAsk = ask: mPj = pj
    If InStr(1, pj, "RTI combined ranking step", vbBinaryCompare) > 0 Then RunAll = "STOPPED: this is the first model of the short ranked run, it only ranks the train positions. Open the second one (without _SIRALAMA). Nothing was written.": Exit Function
    mShort = (InStr(1, pj, "RTI combined short run", vbBinaryCompare) > 0)
    If mShort Then tag = tag & " (" & JStr(pj, "FILE_NAME") & ")"

    mSmall = (InStr(1, pj, "RTI combined small", vbBinaryCompare) > 0)
    If mSmall And Not mOnly Then
        If Not ReadFullRecord(pj, msg) Then RunAll = "STOPPED: " & msg: Exit Function
    End If
    If mShort And Not mOnly Then
        If Not ReadRankRecord(pj, msg) Then RunAll = "STOPPED: " & msg: Exit Function
    End If
    ReadGeometry
    If mOnly Then RunAll = PicturesOnly(ask, pj): Application.StatusBar = False: Exit Function
    ReadStages
    If nCb > 0 And Not mSmall And Not mShort And PierCount() > BIG_PIERS Then
        Application.StatusBar = False
        RunAll = "STOPPED: this is the full combined model of a bridge with " & PierCount() & " piers. Above " & BIG_PIERS & " piers make the small model first: MIDAS_KOPRU, live load entry 'K" & ChrW(252) & ChrW(231) & ChrW(252) & "k model', then run this on the small model, or use the short ranked run. Nothing was written."
        Exit Function
    End If
    If ask Then
        If UiMsg("RTI results: " & nEl & " rail elements, " & (nN) & " nodes, " & nW & " windows" & IIf(nCb > 0, ", " & nCb & " combined stages", "") & "." & vbCrLf & _
                 "Reading takes several minutes and keeps Civil NX busy." & IIf(mPics, vbCrLf & "Then 2 model pictures go into " & FigName() & IIf(nCb > 0, ", and page 3 is drawn from the values", ", and 5 labelled places for the rail stress pictures pasted by hand") & ": Civil NX shows each view.", "") & vbCrLf & "Continue?", vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then
            RunAll = "Stopped: nothing was written.": Exit Function
        End If
    End If
    ReadRailStress
    ReadWindowDisp
    msg = Evaluate_(ballast, tag)
    If Left$(msg, 7) = "STOPPED" Then RunAll = msg: Application.StatusBar = False: Exit Function
    If mShort Then msg = msg & vbCrLf & RankText()
    If mPics Then msg = msg & vbCrLf & Pictures()
    Application.StatusBar = False
    RunAll = msg & vbCrLf & "  Read time " & Format$((Timer - t0) / 60#, "0.0") & " min."
End Function

' ---- groups, nodes, rail direction ----
Private Sub ReadGeometry()
    Dim gr As String, nd As String, el As String, t As Long, i As Long, k As Long
    Dim eLs As Variant, rN As Variant, iz As Variant, de As Variant, nm As Variant
    Dim allN As Object, v As Variant, key As String
    Note 3, "read groups (db/GRUP)"
    If Not Api("GET", "db/GRUP", "", gr) Then Err.Raise vbObjectError + 10, , "No structure groups in the model. " & Left$(gr, 200)
    gr = Compact(gr)
    Set elIx = CreateObject("Scripting.Dictionary")
    Set ndIx = CreateObject("Scripting.Dictionary")
    Set allN = CreateObject("Scripting.Dictionary")
    nEl = 0: nN = 0
    ReDim eId(1 To 1): ReDim eTrk(1 To 1)
    For t = 1 To 2
        eLs = GroupList(gr, "SG_RAY_" & t, "E_LIST")
        If IsEmpty(eLs) Then
            If t = 1 Then Err.Raise vbObjectError + 10, , "Group SG_RAY_1 is missing: the model was built before MIDAS_KOPRU 2026-11-09b. Build it again."
            Exit For
        End If
        ReDim Preserve eId(1 To nEl + UBound(eLs) + 1): ReDim Preserve eTrk(1 To nEl + UBound(eLs) + 1)
        For i = 0 To UBound(eLs)
            If Not elIx.Exists(eLs(i)) Then
                nEl = nEl + 1: eId(nEl) = eLs(i): eTrk(nEl) = t: elIx(eLs(i)) = nEl
            End If
        Next i
        rN = GroupList(gr, "SG_RAY_" & t, "N_LIST")
        iz = GroupList(gr, "SG_IZ_" & t, "N_LIST")
        If IsEmpty(rN) Or IsEmpty(iz) Then Err.Raise vbObjectError + 10, , "Group SG_RAY_" & t & " or SG_IZ_" & t & " has no nodes."
        For i = 0 To UBound(rN)
            allN(rN(i)) = t
        Next i
        For i = 0 To UBound(iz)
            If Not allN.Exists(iz(i)) Then allN(iz(i)) = -t
        Next i
    Next t
    ReDim Preserve eId(1 To nEl): ReDim Preserve eTrk(1 To nEl)
    For Each nm In GroupNames(gr, "DE_")
        de = GroupList(gr, CStr(nm), "N_LIST")
        If Not IsEmpty(de) Then If Not allN.Exists(de(0)) Then allN(de(0)) = 0
    Next nm
    ReDim nId(1 To allN.Count): ReDim nKind(1 To allN.Count)
    For Each v In allN.keys
        nN = nN + 1: nId(nN) = v: nKind(nN) = allN(v): ndIx(v) = nN
    Next v
    mDeGr = gr

    Note 5, "read nodes (db/NODE)"
    If Not Api("GET", "db/NODE", "", nd) Then Err.Raise vbObjectError + 11, , "Nodes could not be read. " & Left$(nd, 200)
    ReDim nX(1 To nN): ReDim nY(1 To nN): ReDim tX(1 To nN): ReDim tY(1 To nN)
    ReadNodes Compact(nd)

    Note 7, "read elements (db/ELEM)"
    If Not Api("GET", "db/ELEM", "", el) Then Err.Raise vbObjectError + 11, , "Elements could not be read. " & Left$(el, 200)
    RailDirections Compact(el)
    BuildPairs
End Sub

' all nodes (kept for the pictures); the group nodes also into nX / nY
Private Sub ReadNodes(ByRef s As String)
    Dim p As Long, a As Long, id As Long, cnt As Long, kk As Long, nAll As Long
    p = 1
    Do
        p = InStr(p, s, "{""X"":", vbBinaryCompare)
        If p = 0 Then Exit Do
        nAll = nAll + 1: p = p + 5
    Loop
    gnN = 0
    Set gnIx = CreateObject("Scripting.Dictionary")
    ReDim gnX(1 To IIf(nAll > 0, nAll, 1)): ReDim gnY(1 To IIf(nAll > 0, nAll, 1)): ReDim gnZ(1 To IIf(nAll > 0, nAll, 1))
    p = 1
    Do
        p = InStr(p, s, "{""X"":", vbBinaryCompare)
        If p = 0 Then Exit Do
        a = InStrRev(s, """", p - 3, vbBinaryCompare)
        id = CLng(Val(Mid$(s, a + 1, p - 3 - a)))
        gnN = gnN + 1
        gnX(gnN) = NumAfter(s, p, """X"":"): gnY(gnN) = NumAfter(s, p, """Y"":"): gnZ(gnN) = NumAfter(s, p, """Z"":")
        gnIx(id) = gnN
        If ndIx.Exists(id) Then
            kk = ndIx(id)
            nX(kk) = gnX(gnN): nY(kk) = gnY(gnN)
            cnt = cnt + 1
        End If
        p = p + 5
    Loop
    If cnt <> nN Then Err.Raise vbObjectError + 11, , "Only " & cnt & " of " & nN & " group nodes were found in db/NODE."
End Sub

' all elements (kept for the pictures); rail direction at every rail node
Private Sub RailDirections(ByRef s As String)
    Dim p As Long, a As Long, b As Long, id As Long, i1 As Long, i2 As Long, parts As Variant, nAll As Long
    Dim k1 As Long, k2 As Long, dx As Double, dy As Double, L As Double, k As Long, nr As Long
    p = 1
    Do
        p = InStr(p, s, """NODE"":[", vbBinaryCompare)
        If p = 0 Then Exit Do
        nAll = nAll + 1: p = p + 8
    Loop
    aeN = 0
    Set aeIx = CreateObject("Scripting.Dictionary")
    ReDim aeId(1 To IIf(nAll > 0, nAll, 1)): ReDim aeA(1 To IIf(nAll > 0, nAll, 1)): ReDim aeB(1 To IIf(nAll > 0, nAll, 1))
    p = 1
    Do
        p = InStr(p, s, """NODE"":[", vbBinaryCompare)
        If p = 0 Then Exit Do
        a = InStrRev(s, """:{", p, vbBinaryCompare)
        b = InStrRev(s, """", a - 1, vbBinaryCompare)
        id = CLng(Val(Mid$(s, b + 1, a - b - 1)))
        parts = Split(Mid$(s, p + 8, InStr(p + 8, s, "]", vbBinaryCompare) - p - 8), ",")
        i1 = CLng(Val(parts(0))): i2 = CLng(Val(parts(1)))
        aeN = aeN + 1: aeId(aeN) = id: aeA(aeN) = i1: aeB(aeN) = i2: aeIx(id) = aeN
        If elIx.Exists(id) Then
            If ndIx.Exists(i1) And ndIx.Exists(i2) Then
                k1 = ndIx(i1): k2 = ndIx(i2)
                dx = nX(k2) - nX(k1): dy = nY(k2) - nY(k1): L = Sqr(dx * dx + dy * dy)
                If L > 0 Then
                    tX(k1) = tX(k1) + dx / L: tY(k1) = tY(k1) + dy / L
                    tX(k2) = tX(k2) + dx / L: tY(k2) = tY(k2) + dy / L
                    nr = nr + 1
                End If
            End If
        End If
        p = p + 8
    Loop
    If nr <> nEl Then Err.Raise vbObjectError + 11, , "Only " & nr & " of " & nEl & " rail elements were found in db/ELEM."
    For k = 1 To nN
        L = Sqr(tX(k) * tX(k) + tY(k) * tY(k))
        If L > 0 Then tX(k) = tX(k) / L: tY(k) = tY(k) / L
    Next k
End Sub

Private Sub ReadStages()
    Dim s As String, p As Long, q As Long, nm As String
    Note 9, "read stages (db/STAG)"
    If Not Api("GET", "db/STAG", "", s) Then Err.Raise vbObjectError + 12, , "No construction stages in the model. " & Left$(s, 200)
    s = Compact(s)
    nW = 0: ReDim wNm(1 To 1)
    nCb = 0: ReDim cNm(1 To 1)
    hasTUp = False: hasTUn = False
    p = 1
    Do
        p = InStr(p, s, """NAME"":""", vbBinaryCompare)
        If p = 0 Then Exit Do
        q = InStr(p + 8, s, """", vbBinaryCompare)
        nm = Mid$(s, p + 8, q - p - 8)
        Select Case nm
            Case "TU+": hasTUp = True
            Case "TU-": hasTUn = True
            Case "END"
            Case Else
                If Right$(nm, 3) = "_TP" Or Right$(nm, 3) = "_TM" Then
                    nCb = nCb + 1
                    If nCb > UBound(cNm) Then ReDim Preserve cNm(1 To 2 * nCb)
                    cNm(nCb) = nm
                ElseIf Left$(nm, 3) <> "LL_" Then
                    nW = nW + 1
                    ReDim Preserve wNm(1 To nW)
                    wNm(nW) = nm
                End If
        End Select
        p = q
    Loop
    If nW = 0 Then Err.Raise vbObjectError + 12, , "No braking / traction window stages in the model."
    If Not (hasTUp And hasTUn) Then Err.Raise vbObjectError + 12, , "Stage TU+ or TU- is missing."
End Sub

' ---- rail stress ----
Private Sub ReadRailStress()
    Dim i As Long, i0 As Long, chunk As Long, keys As String, resp As String, body As String
    Dim d As Variant, n As Long, r As Long, k As Long, v As Double, nm As String, steps As String, w As Long
    ReDim fMax(1 To 2 * nEl): ReDim fMin(1 To 2 * nEl): ReDim fMaxW(1 To 2 * nEl): ReDim fMinW(1 To 2 * nEl)
    ReDim tuP(1 To 2 * nEl): ReDim tuN(1 To 2 * nEl): ReDim lmMax(1 To 2 * nEl): ReDim lmMin(1 To 2 * nEl)
    For k = 1 To 2 * nEl: fMax(k) = -BIG: fMin(k) = BIG: Next k
    If nCb > 0 Then ReadCombinedStress: Exit Sub
    For w = 1 To nW: steps = steps & IIf(w = 1, "", ",") & """" & wNm(w) & ":001(last)""": Next w

    ' windows
    chunk = CHUNK_ROWS \ (2 * nW): If chunk < 1 Then chunk = 1
    For i0 = 1 To nEl Step chunk
        Note 10 + 50 * (i0 - 1) / nEl, "read rail stress, windows: elements " & i0 & "-" & Min_(i0 + chunk - 1, nEl) & " / " & nEl
        body = StressBody(i0, Min_(i0 + chunk - 1, nEl), """OPT_CS"":true,""LOAD_CASE_NAMES"":[""Summation(CS)""],""STAGE_STEP"":[" & steps & "]")
        If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 13, , "Rail stress could not be read (has the model been analysed?). " & Left$(resp, 300)
        d = TableData(resp, Array("Elem", "Stage", "Part", "Axial"), n)
        For r = 1 To n
            k = EndIx(d(r, 0), d(r, 2))
            If k > 0 Then
                v = Val(d(r, 3))
                If v > fMax(k) Then fMax(k) = v: fMaxW(k) = d(r, 1)
                If v < fMin(k) Then fMin(k) = v: fMinW(k) = d(r, 1)
            End If
        Next r
    Next i0
    ' temperature
    chunk = CHUNK_ROWS \ 4
    For i0 = 1 To nEl Step chunk
        Note 62, "read rail stress TU+ / TU-: elements " & i0 & "-" & Min_(i0 + chunk - 1, nEl)
        body = StressBody(i0, Min_(i0 + chunk - 1, nEl), """OPT_CS"":true,""LOAD_CASE_NAMES"":[""Summation(CS)""],""STAGE_STEP"":[""TU+:001(last)"",""TU-:001(last)""]")
        If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 13, , "Rail stress at TU+ / TU- could not be read. " & Left$(resp, 300)
        d = TableData(resp, Array("Elem", "Stage", "Part", "Axial"), n)
        For r = 1 To n
            k = EndIx(d(r, 0), d(r, 2))
            If k > 0 Then
                If d(r, 1) = "TU+" Then tuP(k) = Val(d(r, 3)) Else If d(r, 1) = "TU-" Then tuN(k) = Val(d(r, 3))
            End If
        Next r
    Next i0
    ' LM71 moving load
    For i0 = 1 To nEl Step chunk
        Note 66, "read rail stress LM71: elements " & i0 & "-" & Min_(i0 + chunk - 1, nEl)
        body = StressBody(i0, Min_(i0 + chunk - 1, nEl), """LOAD_CASE_NAMES"":[""LM71(MV:max)"",""LM71(MV:min)""]")
        If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 13, , "No LM71 moving-load results (the nonlinear LM71 option is not read by this version). " & Left$(resp, 300)
        d = TableData(resp, Array("Elem", "Load", "Part", "Axial"), n)
        For r = 1 To n
            k = EndIx(d(r, 0), d(r, 2))
            If k > 0 Then
                If InStr(1, d(r, 1), "max", vbTextCompare) > 0 Then lmMax(k) = Val(d(r, 3)) Else lmMin(k) = Val(d(r, 3))
            End If
        Next r
    Next i0
End Sub

' combined run: largest and smallest rail stress of the combined stages, per element end. The stage names go in
' parts, so one request stays below CHUNK_ROWS rows; every value must have come at the end
Private Sub ReadCombinedStress()
    Dim i0 As Long, i1 As Long, w0 As Long, w1 As Long, w As Long, stp As Long, chunk As Long, steps As String, body As String, resp As String, d As Variant, n As Long, r As Long, k As Long, v As Double, got As Double, nReq As Long, iReq As Long
    stp = 400: If stp > nCb Then stp = nCb
    chunk = CHUNK_ROWS \ (2 * stp): If chunk < 1 Then chunk = 1
    nReq = ((nCb - 1) \ stp + 1) * ((nEl - 1) \ chunk + 1)
    For w0 = 1 To nCb Step stp
        w1 = Min_(w0 + stp - 1, nCb)
        steps = ""
        For w = w0 To w1: steps = steps & IIf(w = w0, "", ",") & """" & cNm(w) & ":001(last)""": Next w
        For i0 = 1 To nEl Step chunk
            i1 = Min_(i0 + chunk - 1, nEl)
            Note 10 + 58 * iReq / nReq, "read rail stress, combined stages: " & iReq + 1 & " / " & nReq
            iReq = iReq + 1
            body = StressBody(i0, i1, """OPT_CS"":true,""LOAD_CASE_NAMES"":[""Summation(CS)""],""STAGE_STEP"":[" & steps & "]")
            If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 13, , "Rail stress of the combined stages could not be read (has the model been analysed?). " & Left$(resp, 300)
            d = TableData(resp, Array("Elem", "Stage", "Part", "Axial"), n)
            For r = 1 To n
                k = EndIx(d(r, 0), d(r, 2))
                If k > 0 Then
                    v = Val(d(r, 3)): got = got + 1
                    If v > fMax(k) Then fMax(k) = v: fMaxW(k) = d(r, 1)
                    If v < fMin(k) Then fMin(k) = v: fMinW(k) = d(r, 1)
                End If
            Next r
        Next i0
    Next w0
    If got <> 2# * nEl * nCb Then Err.Raise vbObjectError + 13, , "Combined stages: " & got & " rail stress values came, " & 2# * nEl * nCb & " expected (analysis not finished?). Nothing was written."
End Sub

Private Function StressBody(ByVal i1 As Long, ByVal i2 As Long, ByVal tail As String) As String
    Dim i As Long, keys As String
    For i = i1 To i2: keys = keys & IIf(i = i1, "", ",") & eId(i): Next i
    StressBody = "{""Argument"":{""TABLE_NAME"":""T"",""TABLE_TYPE"":""BEAMSTRESS"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Fixed"",""PLACE"":4}," & _
        """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""PARTS"":[""PartI"",""PartJ""],""COMPONENTS"":[""Elem"",""Load"",""Stage"",""Part"",""Axial""]," & tail & "}}"
End Function

Private Function EndIx(ByVal elem As String, ByVal part As String) As Long
    Dim id As Long
    id = CLng(Val(elem))
    If Not elIx.Exists(id) Then Exit Function
    EndIx = (elIx(id) - 1) * 2 + IIf(Left$(part, 1) = "J", 2, 1)
End Function

' ---- displacements in the windows ----
Private Sub ReadWindowDisp()
    Dim i0 As Long, chunk As Long, i As Long, keys As String, resp As String, body As String, steps As String
    Dim d As Variant, n As Long, r As Long, k As Long, w As Long, wIx As Object, got As Double
    Set wIx = CreateObject("Scripting.Dictionary")
    For w = 1 To nW: wIx(wNm(w)) = w: steps = steps & IIf(w = 1, "", ",") & """" & wNm(w) & ":001(last)""": Next w
    ReDim uX(1 To nN, 1 To nW): ReDim uY(1 To nN, 1 To nW)
    chunk = CHUNK_ROWS \ nW: If chunk < 1 Then chunk = 1
    For i0 = 1 To nN Step chunk
        Note 70 + 25 * (i0 - 1) / nN, "read displacements, windows: nodes " & i0 & "-" & Min_(i0 + chunk - 1, nN) & " / " & nN
        keys = ""
        For i = i0 To Min_(i0 + chunk - 1, nN): keys = keys & IIf(i = i0, "", ",") & nId(i): Next i
        body = "{""Argument"":{""TABLE_NAME"":""T"",""TABLE_TYPE"":""DISPLACEMENTG"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Scientific"",""PLACE"":6}," & _
            """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""OPT_CS"":true,""LOAD_CASE_NAMES"":[""Summation(CS)""],""STAGE_STEP"":[" & steps & "]}}"
        If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 14, , "Displacements could not be read. " & Left$(resp, 300)
        d = TableData(resp, Array("Node", "Stage", "DX", "DY"), n)
        For r = 1 To n
            k = ndIx(CLng(Val(d(r, 0))))
            If wIx.Exists(d(r, 1)) Then
                w = wIx(d(r, 1))
                uX(k, w) = Val(d(r, 2)): uY(k, w) = Val(d(r, 3)): got = got + 1
            End If
        Next r
    Next i0
    If mShort And got <> CDbl(nN) * nW Then Err.Raise vbObjectError + 14, , "Displacements: " & got & " values came, " & CDbl(nN) * nW & " expected. Nothing was written."
End Sub

' ---- the values ----
Private Function Evaluate_(ByVal ballast As Boolean, ByVal tag As String) As String
    Dim k As Long, s(1 To 4) As Double, j As Long, best As Double, worst As Double, bk As Long, bj As Long, wk As Long, wj As Long
    Dim ws As Worksheet, sTxt As Variant, w As Long, i As Long
    Dim dB As Double, dBw As String, dBe As String, dA As Double, dAw As String, dAe As String
    Dim dU As Double, dUw As String, dUe As String, v As Double, kn As Long, kt As Long
    Dim dH As Double, dHe As String, dV As Double, dVe As String
    Dim ax As Variant, kL As Long, kR As Long, ttx As Double, tty As Double
    Dim mvX() As Double, mvY() As Double, mvZ() As Double, deK As Object, lo As Double, hi As Double

    ' rail stress, four sums per element end
    best = -BIG: worst = BIG
    gTenE = 0: gCmpE = 0: gTenWin = "": gCmpWin = "": gDbAx = "": gDhAx = "": gDaAx = ""
    For k = 1 To 2 * nEl
        If fMax(k) = -BIG Then fMax(k) = 0: fMin(k) = 0
        If nCb > 0 Then
            ' one stage holds every load: nothing to add
            If fMax(k) > best Then best = fMax(k): bk = k: bj = 3
            If fMin(k) < worst Then worst = fMin(k): wk = k: wj = 1
            GoTo NextK
        End If
        s(1) = fMin(k) + tuP(k) + lmMin(k)
        s(2) = fMin(k) + tuN(k) + lmMin(k)
        s(3) = fMax(k) + lmMax(k) + tuP(k)
        s(4) = fMax(k) + lmMax(k) + tuN(k)
        For j = 1 To 4
            If s(j) > best Then best = s(j): bk = k: bj = j
            If s(j) < worst Then worst = s(j): wk = k: wj = j
        Next j
NextK:
    Next k

    ' deck ends: label -> node index
    Set deK = DeckEnds()
    Set mDeK = deK
    If bk > 0 Then gTenE = (bk + 1) \ 2: gTenWin = IIf(bj <= 2, fMinW(bk), fMaxW(bk))
    If wk > 0 Then gCmpE = (wk + 1) \ 2: gCmpWin = IIf(wj <= 2, fMinW(wk), fMaxW(wk))

    ' windows: dB, dabs at the deck ends; du at the rail nodes
    For w = 1 To nW
        For Each ax In deK.keys
            kL = deK(ax)(0): kR = deK(ax)(1)
            If kL > 0 Then ttx = tX(kL): tty = tY(kL) Else ttx = tX(kR): tty = tY(kR)
            v = 0
            If kL > 0 Then v = v + uX(kL, w) * ttx + uY(kL, w) * tty
            If kR > 0 Then v = v - (uX(kR, w) * ttx + uY(kR, w) * tty)
            If Abs(v) > dB Then dB = Abs(v): dBw = wNm(w): dBe = "Aks " & ax & IIf(kL = 0 Or kR = 0, " (kenar ayak)", ""): gDbAx = CStr(ax)
            If kL > 0 Then
                v = Abs(uX(kL, w) * ttx + uY(kL, w) * tty)
                If v > dA Then dA = v: dAw = wNm(w): dAe = "Aks " & ax & ", sol tabliye ucu": gDaAx = CStr(ax)
            End If
            If kR > 0 Then
                v = Abs(uX(kR, w) * ttx + uY(kR, w) * tty)
                If v > dA Then dA = v: dAw = wNm(w): dAe = "Aks " & ax & ", sa" & ChrW(287) & " tabliye ucu": gDaAx = CStr(ax)
            End If
        Next ax
        For kn = 1 To nN
            kt = pairIx(kn)
            If kt > 0 Then
                v = Abs((uX(kn, w) - uX(kt, w)) * tX(kn) + (uY(kn, w) - uY(kt, w)) * tY(kn))
                If v > dU Then dU = v: dUw = wNm(w): dUe = "Hat " & nKind(kn) & ", ray d" & ChrW(252) & ChrW(287) & ChrW(252) & "m" & ChrW(252) & " " & nId(kn)
            End If
        Next kn
    Next w

    ' LM71 envelopes at the deck ends: dH, dV
    ReadMvDeckEnds deK, mvX, mvY, mvZ
    For Each ax In deK.keys
        kL = deK(ax)(0): kR = deK(ax)(1)
        If kL > 0 Then ttx = tX(kL): tty = tY(kL) Else ttx = tX(kR): tty = tY(kR)
        ' along the track: hi / lo bounds of (left - right)
        hi = 0: lo = 0
        If kL > 0 Then
            hi = hi + Max_(ttx * mvX(kL, 1), ttx * mvX(kL, 2)) + Max_(tty * mvY(kL, 1), tty * mvY(kL, 2))
            lo = lo + Min2(ttx * mvX(kL, 1), ttx * mvX(kL, 2)) + Min2(tty * mvY(kL, 1), tty * mvY(kL, 2))
        End If
        If kR > 0 Then
            hi = hi - Min2(ttx * mvX(kR, 1), ttx * mvX(kR, 2)) - Min2(tty * mvY(kR, 1), tty * mvY(kR, 2))
            lo = lo - Max_(ttx * mvX(kR, 1), ttx * mvX(kR, 2)) - Max_(tty * mvY(kR, 1), tty * mvY(kR, 2))
        End If
        v = Max_(Abs(hi), Abs(lo))
        If v > dH Then dH = v: dHe = "Aks " & ax & IIf(kL = 0 Or kR = 0, " (kenar ayak)", ""): gDhAx = CStr(ax)
        hi = 0: lo = 0
        If kL > 0 Then hi = hi + mvZ(kL, 1): lo = lo + mvZ(kL, 2)
        If kR > 0 Then hi = hi - mvZ(kR, 2): lo = lo - mvZ(kR, 1)
        v = Max_(Abs(hi), Abs(lo))
        If v > dV Then dV = v: dVe = "Aks " & ax & IIf(kL = 0 Or kR = 0, " (kenar ayak)", "")
    Next ax

    gDbWin = dBw: gDaWin = dAw
    If mSmall Then
        Evaluate_ = FullDiff(best / 1000#, worst / 1000#, dB * 1000#, dU * 1000#, dA * 1000#, ballast)
        If Evaluate_ <> "" Then Exit Function
    End If
    If nCb > 0 And (mPics Or mShort) Then
        Evaluate_ = ReadPage3(best, worst)
        If Evaluate_ = "" And mShort Then Evaluate_ = ShortDiff(dB * 1000#, dU * 1000#, dA * 1000#, ballast)
        If Evaluate_ <> "" Then Evaluate_ = "STOPPED: " & Evaluate_ & vbCrLf & "Nothing was written.": Exit Function
    End If
    ' write
    sTxt = Array("", "pencere min + TU+ + LM71 min", "pencere min + TU- + LM71 min", "pencere maks + LM71 maks + TU+", "pencere maks + LM71 maks + TU-")
    Set ws = ThisWorkbook.Worksheets(OUT_SHEET)
    ResultBlock().Range("C3:E9").ClearContents
    ResultBlock().Cells(1, 1).Value = "MIDAS: " & tag & " / " & Format$(Now, "yyyy-mm-dd hh:nn") & " / " & IIf(mSmall, FullStamp(), "") & ShortStamp() & nW & " pencere, " & IIf(nCb > 0, nCb & " birle" & ChrW(351) & "ik a" & ChrW(351) & "ama, ", "") & nEl & " ray eleman" & ChrW(305)
    PutRow ws, 5, best / 1000#, EndText(bk), IIf(bj <= 2, fMinW(bk), fMaxW(bk)) & ": " & IIf(nCb > 0, CbWhat(fMaxW(bk)), sTxt(bj))
    PutRow ws, 6, worst / 1000#, EndText(wk), IIf(wj <= 2, fMinW(wk), fMaxW(wk)) & ": " & IIf(nCb > 0, CbWhat(fMinW(wk)), sTxt(wj))
    PutRow ws, 7, dB * 1000#, dBe, dBw
    PutRow ws, 8, dH * 1000#, dHe, "LM71 zarf" & ChrW(305) & ", " & ChrW(252) & "st s" & ChrW(305) & "n" & ChrW(305) & "r"
    PutRow ws, 9, dV * 1000#, dVe, "LM71 zarf" & ChrW(305) & ", " & ChrW(252) & "st s" & ChrW(305) & "n" & ChrW(305) & "r"
    If ballast Then
        PutRow ws, 10, dU * 1000#, dUe, dUw
        PutRow ws, 11, dA * 1000#, dAe, dAw
    End If
    Application.Calculate

    Evaluate_ = "Done: RTI results written to " & OUT_SHEET & " (" & nW & " windows, " & IIf(nCb > 0, nCb & " combined stages, ", "") & nEl & " rail elements, " & deK.Count & " axes)." & vbCrLf & _
        "  Rail stress  max " & Format$(best / 1000#, "0.00") & " / min " & Format$(worst / 1000#, "0.00") & " N/mm2" & vbCrLf & _
        "  dB " & Format$(dB * 1000#, "0.000") & " mm, dH " & Format$(dH * 1000#, "0.000") & " mm, dV " & Format$(dV * 1000#, "0.000") & " mm" & vbCrLf & _
        IIf(ballast, "  du " & Format$(dU * 1000#, "0.000") & " mm, dabs " & Format$(dA * 1000#, "0.000") & " mm", "  Slab track: du and dabs are not checked (left empty).")
    If mSmall Then Evaluate_ = Evaluate_ & vbCrLf & "  Small model: equal to the full run (all " & mFull("STAGES")(1) & " stages searched)." & vbCrLf & _
        "  Full run, for information only: dV braking " & Format$(Val(mFull("DV")(1)), "0.000") & " mm (" & mFull("DV")(2) & "); combined stages dV " & Format$(Val(mFull("DVC")(1)), "0.000") & " mm (" & mFull("DVC")(2) & "), dH " & Format$(Val(mFull("DHC")(1)), "0.000") & " mm (" & mFull("DHC")(2) & ")."
End Function

' ---- small model (MIDAS_KOPRU 2026-12-21b2) ----
' piers of the model: every pier has a deck end on its left
Private Function PierCount() As Long
    Dim nm As Variant
    For Each nm In GroupNames(mDeGr, "DE_P")
        If Right$(nm, 2) = "_L" Then PierCount = PierCount + 1
    Next nm
End Function

' record of the full run beside the model: lines key|value|stage|place. A recording keeps a copy for the replay
Private Function ReadFullRecord(ByVal pj As String, ByRef msg As String) As Boolean
    Dim f As String, s As String, ln As Variant, a As Variant, k As Variant
    If mPlay <> "" Then
        f = mPlay & "\small_record.txt"
    Else
        f = JText(JStr(pj, "DIR"))
        If Right$(f, 1) <> "\" Then f = f & "\"
        f = f & JText(JStr(pj, "FILE_NAME")) & "_TAM.txt"
    End If
    If Not CreateObject("Scripting.FileSystemObject").FileExists(f) Then msg = "the small model needs the values of its full run, but there is no file " & f & ". Nothing was written.": Exit Function
    s = Replace(ReadUtf8(f), ChrW(&HFEFF), "")
    Set mFull = CreateObject("Scripting.Dictionary")
    For Each ln In Split(Replace(s, vbCr, ""), vbLf)
        a = Split(ln, "|")
        If UBound(a) >= 1 Then mFull(a(0)) = a
    Next ln
    For Each k In Array("RTI_TAM_COZUM", "STAGES", "SAXMAX", "SAXMIN", "DB", "DV", "DU", "DABS", "DVC", "DHC")
        If Not mFull.Exists(k) Then msg = "the file " & f & " has no line " & k & ". Nothing was written.": Exit Function
        If k <> "RTI_TAM_COZUM" And UBound(mFull(k)) < 3 Then msg = "the line " & k & " of " & f & " is not complete. Nothing was written.": Exit Function
    Next k
    If mRec <> "" Then WriteUtf8 mRec & "\small_record.txt", s
    ReadFullRecord = True
End Function

' "" when the small model gives the values of the full run
Private Function FullDiff(ByVal sMax As Double, ByVal sMin As Double, ByVal b As Double, ByVal u As Double, ByVal da As Double, ByVal ballast As Boolean) As String
    Dim s As String
    s = OneDiff("SAXMAX", "rail stress max", sMax, TOL_SAX) & OneDiff("SAXMIN", "rail stress min", sMin, TOL_SAX) & OneDiff("DB", "dB", b, TOL_MM)
    If ballast Then s = s & OneDiff("DU", "du", u, TOL_MM) & OneDiff("DABS", "dabs", da, TOL_MM)
    If s <> "" Then FullDiff = "STOPPED: the small model does not give the values of the full run. Nothing was written." & s & vbCrLf & "Were the inputs, or one of the two models, changed after the full run?"
End Function

Private Function OneDiff(ByVal key As String, ByVal what As String, ByVal v As Double, ByVal tol As Double) As String
    Dim f As Double
    f = Val(mFull(key)(1))
    If Abs(v - f) > tol Then OneDiff = vbCrLf & "  " & what & ": " & Format$(v, "0.000") & " here, " & Format$(f, "0.000") & " in the full run (" & mFull(key)(2) & ")"
End Function

' stamp: every train position was searched in the full run, this model holds the governing stages
Private Function FullStamp() As String
    If Not mSmall Then Exit Function          ' IIf works out both of its values
    FullStamp = "t" & ChrW(252) & "m tren konumlar" & ChrW(305) & " tam " & ChrW(231) & ChrW(246) & "z" & ChrW(252) & "mde arand" & ChrW(305) & " (" & mFull("STAGES")(1) & " a" & ChrW(351) & "ama: " & mFull("STAGES")(2) & " fren, " & _
        mFull("STAGES")(3) & " birle" & ChrW(351) & "ik), en elveri" & ChrW(351) & "siz a" & ChrW(351) & "amalar bu modelde: "
End Function

' ---- short ranked run (MIDAS_KOPRU 2026-12-22b) ----
' record of the first model beside the second: DB / DV / DU / DABS / TUP / TUN, and the two lists T:<position>|place|sum, C:...
Private Function ReadRankRecord(ByVal pj As String, ByRef msg As String) As Boolean
    Dim f As String, s As String, ln As Variant, a As Variant, k As Variant
    If mPlay <> "" Then
        f = mPlay & "\short_record.txt"
    Else
        f = JText(JStr(pj, "DIR"))
        If Right$(f, 1) <> "\" Then f = f & "\"
        f = f & JText(JStr(pj, "FILE_NAME")) & "_SIRA.txt"
    End If
    If Not CreateObject("Scripting.FileSystemObject").FileExists(f) Then msg = "the short run needs the lists of its first model, but there is no file " & f & ". Nothing was written.": Exit Function
    s = Replace(ReadUtf8(f), ChrW(&HFEFF), "")
    Set mFull = CreateObject("Scripting.Dictionary")
    For Each ln In Split(Replace(s, vbCr, ""), vbLf)
        a = Split(ln, "|")
        If UBound(a) >= 1 Then mFull(a(0)) = a
    Next ln
    For Each k In Array("RTI_KISA_COZUM", "STAGES", "N", "DB", "DU", "DABS", "TUP", "TUN")
        If Not mFull.Exists(k) Then msg = "the file " & f & " has no line " & k & ". Nothing was written.": Exit Function
        If k <> "RTI_KISA_COZUM" And k <> "N" And UBound(mFull(k)) < 2 Then msg = "the line " & k & " of " & f & " is not complete. Nothing was written.": Exit Function
    Next k
    If mRec <> "" Then WriteUtf8 mRec & "\short_record.txt", s
    ReadRankRecord = True
End Function

' "" when the second model gives the values of the first one where both have the stage
Private Function ShortDiff(ByVal b As Double, ByVal u As Double, ByVal da As Double, ByVal ballast As Boolean) As String
    Dim s As String, q As Long, k As Long, hi As Double, lo As Double, key As String
    s = OneDiff("DB", "dB", b, TOL_MM)
    If ballast Then s = s & OneDiff("DU", "du", u, TOL_MM) & OneDiff("DABS", "dabs", da, TOL_MM)
    For q = 3 To 4
        hi = -BIG: lo = BIG: key = IIf(q = 3, "TUP", "TUN")
        For k = 1 To 2 * nEl
            If p3(q, k) > hi Then hi = p3(q, k)
            If p3(q, k) < lo Then lo = p3(q, k)
        Next k
        If Abs(hi / 1000# - Val(mFull(key)(1))) > TOL_SAX Or Abs(lo / 1000# - Val(mFull(key)(2))) > TOL_SAX Then s = s & vbCrLf & "  rail stress " & IIf(q = 3, "TU+", "TU-") & ": " & Format$(hi / 1000#, "0.00") & " / " & Format$(lo / 1000#, "0.00") & " here, " & mFull(key)(1) & " / " & mFull(key)(2) & " in the first model"
    Next q
    If s <> "" Then ShortDiff = "the second model of the short run does not give the values of the first one." & Replace(s, "in the full run", "in the first model") & vbCrLf & "Were the inputs, or one of the two models, changed after the ranking?"
End Function

' place of a governing stage in its list: 0 = acceleration (no list), -1 = not chosen by the list of its sign
Private Function RankOf(ByVal nm As String, ByVal tension As Boolean) As Long
    Dim k As String
    If InStr(nm, "_T_T") > 0 Then Exit Function
    RankOf = -1
    If Right$(nm, 3) <> IIf(tension, "_TM", "_TP") Then Exit Function
    k = IIf(tension, "T:", "C:") & Left$(nm, Len(nm) - 3)
    If mFull.Exists(k) Then RankOf = CLng(Val(mFull(k)(1)))
End Function

Private Function RankText() As String
    Dim i As Long, r As Long, s As String, w As String, nm As String
    For i = 1 To 2
        nm = IIf(i = 1, gTenWin, gCmpWin): r = RankOf(nm, i = 1)
        s = s & IIf(i = 1, "tension ", ", compression ") & nm & IIf(r > 0, " place " & r, IIf(r = 0, " (acceleration, by rule)", " (not from its own list)"))
        If r > RANK_LOW Then w = w & vbCrLf & "  ! WARNING: " & nm & " stands at place " & r & " of its list, below " & RANK_LOW & ": the ranking is weak for this bridge. Take more positions or make the full run."
        If r < 0 Then w = w & vbCrLf & "  ! WARNING: " & nm & " governs but was chosen for the other sign: the ranking is weak for this bridge. Take more positions or make the full run."
    Next i
    RankText = "  Short run: " & mFull("STAGES")(2) & " positions ranked, first " & mFull("N")(1) & " of each list solved. Governing: " & s & "." & w
End Function

Private Function ShortStamp() As String
    Dim a As Long, b As Long
    If Not mShort Then Exit Function
    a = RankOf(gTenWin, True): b = RankOf(gCmpWin, False)
    ShortStamp = UTxt("k\u0131sa ko\u015Fu: ") & mFull("STAGES")(2) & UTxt(" fren konumu s\u0131raland\u0131, her listeden ilk ") & mFull("N")(1) & UTxt(" konum \u00E7\u00F6z\u00FCld\u00FC (\u00E7ekme ") & IIf(a > 0, a & UTxt(". s\u0131ra"), IIf(a = 0, "ivme", UTxt("liste d\u0131\u015F\u0131"))) & UTxt(", bas\u0131n\u00E7 ") & IIf(b > 0, b & UTxt(". s\u0131ra"), IIf(b = 0, "ivme", UTxt("liste d\u0131\u015F\u0131"))) & "): "
End Function

' ============================================================================
'  PAGE 3 (owner 2026-12-22: 'lets do the drawing instead of figures'; layout B, order LM71, TU+, TU-, worst tension,
'  worst compression). Combined models only: axial rail stress along the bridge, drawn from the values read, one group of
'  shapes. The largest and smallest value of the two worst diagrams must equal D5 / D6 of RTI_SONUC.
' ============================================================================
Private Function IsComb() As Boolean
    IsComb = (Right$(gTenWin, 3) = "_TP" Or Right$(gTenWin, 3) = "_TM") And (Right$(gCmpWin, 3) = "_TP" Or Right$(gCmpWin, 3) = "_TM")
End Function

' \uXXXX -> letter
Private Function UTxt(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "\u")
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p, s, "\u")
    Loop
    UTxt = s
End Function

' values of the five diagrams; best / worst = D5 / D6 in kN/m2; "" = all there and equal to them
Private Function ReadPage3(ByVal best As Double, ByVal worst As Double) As String
    Dim nm(3 To 6) As String, steps As String, nS As Long, q As Long, i0 As Long, i1 As Long, chunk As Long, resp As String, d As Variant, n As Long, r As Long, k As Long, v As Double, got As Double, gotM As Double, hi As Double, lo As Double
    ReDim p3(1 To 6, 1 To 2 * nEl)
    nm(3) = "TU+": nm(4) = "TU-": nm(5) = gTenWin: nm(6) = gCmpWin
    For q = 3 To 6
        If Not (q = 6 And nm(6) = nm(5)) Then nS = nS + 1: steps = steps & IIf(steps = "", "", ",") & """" & nm(q) & ":001(last)"""
    Next q
    chunk = CHUNK_ROWS \ 8
    For i0 = 1 To nEl Step chunk
        i1 = Min_(i0 + chunk - 1, nEl)
        Note 96, "read rail stress for page 3: elements " & i0 & "-" & i1
        If Not Api("POST", "post/TABLE", StressBody(i0, i1, """OPT_CS"":true,""LOAD_CASE_NAMES"":[""Summation(CS)""],""STAGE_STEP"":[" & steps & "]"), resp) Then ReadPage3 = "the rail stress of page 3 could not be read. " & Left$(resp, 300): Exit Function
        d = TableData(resp, Array("Elem", "Stage", "Part", "Axial"), n)
        For r = 1 To n
            k = EndIx(d(r, 0), d(r, 2))
            If k > 0 Then
                For q = 3 To 6
                    If d(r, 1) = nm(q) Then p3(q, k) = Val(d(r, 3)): If Not (q = 6 And nm(6) = nm(5)) Then got = got + 1
                Next q
            End If
        Next r
        If Not Api("POST", "post/TABLE", StressBody(i0, i1, """LOAD_CASE_NAMES"":[""LM71(MV:max)"",""LM71(MV:min)""]"), resp) Then ReadPage3 = "no LM71 moving load rail stress. " & Left$(resp, 300): Exit Function
        d = TableData(resp, Array("Elem", "Load", "Part", "Axial"), n)
        For r = 1 To n
            k = EndIx(d(r, 0), d(r, 2))
            If k > 0 Then
                If InStr(1, d(r, 1), "max", vbTextCompare) > 0 Then
                    p3(1, k) = Val(d(r, 3)): gotM = gotM + 1
                ElseIf InStr(1, d(r, 1), "min", vbTextCompare) > 0 Then
                    p3(2, k) = Val(d(r, 3)): gotM = gotM + 1
                End If
            End If
        Next r
    Next i0
    If got <> 2# * nEl * nS Then ReadPage3 = "page 3: " & got & " stage values came, " & 2# * nEl * nS & " expected.": Exit Function
    If gotM <> 4# * nEl Then ReadPage3 = "page 3: " & gotM & " LM71 values came, " & 4# * nEl & " expected.": Exit Function
    hi = -BIG: lo = BIG
    For k = 1 To 2 * nEl
        If p3(5, k) > hi Then hi = p3(5, k)
        If p3(6, k) < lo Then lo = p3(6, k)
    Next k
    If Abs(hi - best) > 1 Or Abs(lo - worst) > 1 Then ReadPage3 = "page 3: the worst stages give " & Format$(hi / 1000#, "0.000") & " / " & Format$(lo / 1000#, "0.000") & " N/mm2, the sheet has " & Format$(best / 1000#, "0.000") & " / " & Format$(worst / 1000#, "0.000") & "."
End Function

' limit beside the value in the RTI sheet: column O of the row whose column K reads RTI_SONUC cell adr
Private Function LimitOf(ByVal adr As String, ByVal def As Double) As Double
    Dim c As Range, ws As Worksheet
    LimitOf = def
    On Error Resume Next
    Set ws = ThisWorkbook.Names("M_RTI_SAYFA").RefersToRange.Worksheet
    If ws Is Nothing Then Exit Function
    Set c = ws.Columns("K").Find(What:=OUT_SHEET & "!" & adr, LookIn:=xlFormulas, LookAt:=xlPart)
    If c Is Nothing Then Exit Function
    If VarType(c.Offset(0, 4).Value) = vbDouble Then If c.Offset(0, 4).Value > 0 Then LimitOf = c.Offset(0, 4).Value
End Function

' frame of the drawing: the white page of the last drawing (also after it was moved), else the pictures as they stand now.
' The frame kept in the alternative text is not used: it is wrong after the pictures were moved. Never over the caption row
Private Function DrawFrame(ws As Worksheet, ByVal capRow As Long) As Variant
    Dim shp As Shape, fr As Variant, b As Double, t As Double
    For Each shp In ws.Shapes
        If shp.Type = msoGroup And Left$(shp.Name, Len(DRAW_PREFIX & "3_")) = DRAW_PREFIX & "3_" Then
            With shp.GroupItems(1)
                fr = Array(CDbl(.Left), CDbl(.Top), CDbl(.Width), CDbl(.Height))
            End With
            Exit For
        End If
    Next shp
    If IsEmpty(fr) Then fr = PageFrame(ws, 3, capRow, False)
    If IsEmpty(fr) Then Exit Function
    b = ws.Rows(capRow).Top - 2: t = ws.Rows(capRow - 27).Top
    If fr(1) + fr(3) > b Then fr(1) = b - fr(3)
    If fr(1) < t Then fr(1) = t: If fr(3) > b - t Then fr(3) = b - t
    DrawFrame = fr
End Function

Private Function DrawPage3(ws As Worksheet, ByVal capRow As Long) As String
    Dim fr As Variant, shp As Shape, old As New Collection, nHand As Long, r As Long, g As Shape, scr As Boolean
    fr = DrawFrame(ws, capRow)
    If IsEmpty(fr) Then DrawPage3 = "no picture on the page (rows " & capRow - 27 & "-" & capRow - 1 & "), nothing drawn": Exit Function
    For Each shp In ws.Shapes
        r = 0
        On Error Resume Next
        r = shp.TopLeftCell.Row
        On Error GoTo 0
        If Left$(shp.Name, Len(DRAW_PREFIX & "3_")) = DRAW_PREFIX & "3_" Or Left$(shp.Name, Len(LBL_PREFIX & "3_")) = LBL_PREFIX & "3_" Then
            old.Add shp
        ElseIf IsPic(shp) And (IsOurs(shp.Name, 3) Or (r >= capRow - 27 And r < capRow)) Then
            ' a pasted picture, or a place that may have been filled by hand
            old.Add shp: nHand = nHand + 1
        End If
    Next shp
    If nHand > 0 And Not mPage3 Then
        If Not mAsk Then DrawPage3 = nHand & " pictures pasted by hand are on the page: not drawn, nothing deleted": Exit Function
        If UiMsg("Page 3 of " & ws.Name & " holds " & nHand & " pictures pasted by hand." & vbCrLf & vbCrLf & "YES = delete them and draw the five rail stress diagrams there." & vbCrLf & "NO = leave the page as it is.", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbYes Then DrawPage3 = "left as it was (pictures pasted by hand)": Exit Function
    End If
    Note 98, "draw page 3"
    scr = Application.ScreenUpdating
    dN = 0: ReDim dNm(0 To 511)
    dPre = "RTI_C3_" & Format$(Now, "yymmddhhnnss") & "_"      ' own names per run: the shapes inside the last drawing answer to their names too
    On Error GoTo Bad
    Application.ScreenUpdating = False
    DrawAll ws, CDbl(fr(0)), CDbl(fr(1)), CDbl(fr(2)), CDbl(fr(3))
    ReDim Preserve dNm(0 To dN - 1)
    Set g = ws.Shapes.Range(dNm).Group
    g.Name = DRAW_PREFIX & "3_1": g.Placement = 1: g.AlternativeText = FrameTag(fr)
    For Each shp In old
        shp.Delete
    Next shp
    Application.ScreenUpdating = scr
    Exit Function
Bad:
    DrawPage3 = "not drawn (" & Err.Description & "); the page was not changed"
    On Error Resume Next
    For r = 0 To dN - 1: ws.Shapes(dNm(r)).Delete: Next r
    Application.ScreenUpdating = scr
End Function

' stations along track t: the rail elements in order (o), their two ends (s1, s2), the rail nodes (nS: node -> station)
Private Sub RailStations(ByVal t As Long, o() As Long, s1() As Double, s2() As Double, ByRef m As Long, nS As Object)
    Dim nx As Object, isB As Object, e As Long, k As Long, a As Long, b As Long, s As Double, key As Variant, l As Double, cnt As Long
    Set nx = CreateObject("Scripting.Dictionary"): Set isB = CreateObject("Scripting.Dictionary"): Set nS = CreateObject("Scripting.Dictionary")
    For e = 1 To nEl
        If eTrk(e) = t Then k = aeIx(eId(e)): nx(aeA(k)) = e: isB(aeB(k)) = 1: cnt = cnt + 1
    Next e
    ReDim o(1 To cnt): ReDim s1(1 To cnt): ReDim s2(1 To cnt)
    m = 0: a = 0
    For Each key In nx.keys
        If Not isB.Exists(key) Then a = key: Exit For
    Next key
    nS(a) = 0#
    Do While nx.Exists(a)
        e = nx(a): b = aeB(aeIx(eId(e))): l = Sqr((gnX(gnIx(b)) - gnX(gnIx(a))) ^ 2 + (gnY(gnIx(b)) - gnY(gnIx(a))) ^ 2)
        m = m + 1: If m > cnt Then Exit Do
        o(m) = e: s1(m) = s: s = s + l: s2(m) = s: nS(b) = s: a = b
    Loop
    If m <> cnt Then Err.Raise vbObjectError + 21, , "the rail elements of track " & t & " are not one line"
End Sub

' the axes in order with their stations: the rail node nearest to the deck ends
Private Sub AxisStations(nS As Object, lab() As String, st() As Double, ByRef n As Long)
    Dim key As Variant, k As Variant, x As Double, y As Double, d As Double, bd As Double, bs As Double, i As Long, j As Long, ts As Double, tl As String
    ReDim lab(1 To mDeK.Count): ReDim st(1 To mDeK.Count): n = 0
    For Each key In mDeK.keys
        If AxisPoint(CStr(key), x, y) Then
            bd = BIG
            For Each k In nS.keys
                d = (gnX(gnIx(k)) - x) ^ 2 + (gnY(gnIx(k)) - y) ^ 2
                If d < bd Then bd = d: bs = nS(k)
            Next k
            n = n + 1: lab(n) = key: st(n) = bs
        End If
    Next key
    For i = 2 To n
        ts = st(i): tl = lab(i): j = i - 1
        Do While j >= 1
            If st(j) <= ts Then Exit Do
            st(j + 1) = st(j): lab(j + 1) = lab(j): j = j - 1
        Loop
        st(j + 1) = ts: lab(j + 1) = tl
    Next i
End Sub

' the five strips in the frame l, t, w, h (points)
Private Sub DrawAll(ws As Worksheet, ByVal l As Double, ByVal t As Double, ByVal w As Double, ByVal h As Double)
    Dim i As Long, q As Long, k As Long, y As Double, f As Double, hh As Variant, big As Boolean, tt As String, trk As Long, r1 As Double, hi As Double, lo As Double, lT As Double, lC As Double, nT As Long, xl As Double, xr As Double, nm As String, br As String
    lT = LimitOf("D5", 92): lC = LimitOf("D6", 72)
    f = h / 404.1: hh = Array(58, 56, 56, 104, 104): y = t + 2 * f
    xl = l + 24: xr = l + w - 36
    For i = 1 To nEl
        If eTrk(i) > nT Then nT = eTrk(i)
    Next i
    For q = 1 To 4
        For k = 1 To 2 * nEl
            If Abs(p3(q, k)) / 1000# > r1 Then r1 = Abs(p3(q, k)) / 1000#
        Next k
    Next q
    For i = 5 To 6
        For k = 1 To 2 * nEl
            If p3(i, k) / 1000# > hi Then hi = p3(i, k) / 1000#
            If p3(i, k) / 1000# < lo Then lo = p3(i, k) / 1000#
        Next k
    Next i
    r1 = 1.5 * r1: If r1 < 10 Then r1 = 10
    If hi < lT Then hi = lT
    If lo > -lC Then lo = -lC
    ' white page under the strips
    DBox ws, l, t, w, h, RGB(255, 255, 255), 0, -1
    DBox ws, xr - 118, t + 4 * f, 7, 4.6, RGB(37, 125, 224), 0.45, -1
    DText ws, xr - 109, t + 1.5 * f, 40, 9, UTxt("\u00E7ekme (+)"), 6, False, 1, RGB(102, 102, 102)
    DBox ws, xr - 72, t + 4 * f, 7, 4.6, RGB(236, 70, 71), 0.45, -1
    DText ws, xr - 63, t + 1.5 * f, 40, 9, UTxt("bas\u0131n\u00E7 (\u2212)"), 6, False, 1, RGB(102, 102, 102)
    DText ws, l + w - 66, t + 1.5 * f, 60, 9, UTxt("Sax (N/mm\u00B2)"), 6.2, False, 3, RGB(102, 102, 102)
    For i = 1 To 5
        big = (i >= 4)
        Select Case i
            Case 1: tt = UTxt("LM71 (hareketli y\u00FCk, dinamik katsay\u0131 dahil): en b\u00FCy\u00FCk / en k\u00FC\u00E7\u00FCk"): nm = "": trk = BigTrack(1, 2)
            Case 2: tt = "TU+": trk = BigTrack(3, 3)
            Case 3: tt = UTxt("TU\u2212"): trk = BigTrack(4, 4)
            Case Else
                nm = IIf(i = 4, gTenWin, gCmpWin): trk = eTrk(IIf(i = 4, gTenE, gCmpE))
                br = IIf(InStr(nm, "_T_T") > 0, "ivme", "fren")
                tt = UTxt(IIf(i = 4, "En b\u00FCy\u00FCk \u00E7ekme: ", "En b\u00FCy\u00FCk bas\u0131n\u00E7: ")) & nm & "  (" & br & UTxt(" + dinamik katsay\u0131s\u0131z LM71 + ") & IIf(Right$(nm, 3) = "_TP", "TU+", UTxt("TU\u2212")) & ")"
        End Select
        If nT > 1 Then tt = tt & ", hat " & trk
        DText ws, xl, y - 1.5 * f, 420, 11, tt, 7, True, 1, RGB(25, 25, 25)
        DrawStrip ws, i, trk, nm, xl, xr, y + 10.5 * f, y + (hh(i - 1) - IIf(big, 9.5, 2.5)) * f, IIf(big, hi + 20, r1), IIf(big, lo - 24, -r1), lT, lC
        y = y + (hh(i - 1) + 5.4) * f
    Next i
End Sub

' track that holds the largest absolute value of the sets q1 to q2
Private Function BigTrack(ByVal q1 As Long, ByVal q2 As Long) As Long
    Dim q As Long, k As Long, v As Double
    v = -1
    For q = q1 To q2
        For k = 1 To 2 * nEl
            If Abs(p3(q, k)) > v Then v = Abs(p3(q, k)): BigTrack = eTrk((k + 1) \ 2)
        Next k
    Next q
End Function

Private Sub DrawStrip(ws As Worksheet, ByVal i As Long, ByVal trk As Long, ByVal nm As String, ByVal xl As Double, ByVal xr As Double, ByVal yt As Double, ByVal yb As Double, ByVal vT As Double, ByVal vB As Double, ByVal lT As Double, ByVal lC As Double)
    Dim o() As Long, s1() As Double, s2() As Double, m As Long, nS As Object, lab() As String, st() As Double, nA As Long, j As Long, k As Long, q As Long, e As Long, n As Long, px() As Double, py() As Double, pz() As Double, sL As Double, fx As Double, fy As Double, y0 As Double, v As Double, tk As Double, c As Long, big As Boolean
    Dim hi As Double, lo As Double, eH As Long, eL As Long, sH As Double, sLo As Double, a As Variant, s As Double, x1 As Double, x2 As Double, dirn As Long, yy As Double, pl As String, sg As Long
    Const INK As Long = 1644825, GREY As Long = 6710886
    big = (i >= 4)
    RailStations trk, o, s1, s2, m, nS
    AxisStations nS, lab, st, nA
    sL = s2(m): fx = (xr - xl) / sL: fy = (yb - yt) / (vT - vB): y0 = yt + vT * fy
    ' embankments, axes, grid
    If st(1) > 1 Then DBox ws, xl, yt, st(1) * fx, yb - yt, RGB(243, 243, 243), 0, -1
    If sL - st(nA) > 1 Then DBox ws, xl + st(nA) * fx, yt, (sL - st(nA)) * fx, yb - yt, RGB(243, 243, 243), 0, -1
    ReDim px(1 To 2 * nA): ReDim py(1 To 2 * nA)
    For j = 1 To nA
        px(2 * j - 1) = xl + st(j) * fx: px(2 * j) = px(2 * j - 1)
        py(2 * j - 1) = IIf(j Mod 2 = 1, yb, yt): py(2 * j) = IIf(j Mod 2 = 1, yt, yb)
    Next j
    DPoly ws, px, py, 2 * nA, False, 0, 0, RGB(228, 228, 228), 0.45
    tk = IIf(-vB >= 50, 50, IIf(-vB >= 25, 25, 10))
    For v = tk * Int(vB / tk) To vT Step tk
        If v > vB And v < vT Then
            If Abs(v) > 0.001 Then DLine ws, xl, y0 - v * fy, xr, y0 - v * fy, RGB(221, 221, 221), 0.45, False
            DText ws, xl - 24, y0 - v * fy - 4.5, 21.5, 9, IIf(v < 0, ChrW(8722), "") & Format$(Abs(v), "0"), 5.8, False, 3, GREY
        End If
    Next v
    If big Then
        ' train: braking or driving force on the rail toward +station (F) or - (B); same places as BuildWindows of MIDAS_KOPRU
        a = Split(nm, "_"): pl = a(2): s = -1
        For j = 1 To nA
            If lab(j) = pl Then s = st(j)
        Next j
        If s < 0 And Left$(pl, 1) = "S" Then j = CLng(Val(Mid$(pl, 2))): If j >= 1 And j < nA Then s = (st(j) + st(j + 1)) / 2
        If s < 0 Then Err.Raise vbObjectError + 21, , "train position " & nm & " not found on the axes"
        sg = IIf(a(0) = "F", 1, -1)
        If (a(0) = "F") = (a(1) = "BAS") Then x1 = s - TRAIN_L: x2 = s Else x1 = s: x2 = s + TRAIN_L
        If x1 < 0 Then x1 = 0
        If x2 > sL Then x2 = sL
        x1 = xl + x1 * fx: x2 = xl + x2 * fx
        DBox ws, x1, yt, x2 - x1, yb - yt, RGB(242, 166, 0), 0.87, -1
        DLine ws, xl, y0 - lT * fy, xr, y0 - lT * fy, GREY, 0.9, True
        DLine ws, xl, y0 + lC * fy, xr, y0 + lC * fy, GREY, 0.9, True
        DText ws, xr + 1.5, y0 - lT * fy - 4.5, 36, 9, UTxt("s\u0131n\u0131r +") & Format$(lT, "0"), 5.6, False, 1, GREY
        DText ws, xr + 1.5, y0 + lC * fy - 4.5, 36, 9, UTxt("s\u0131n\u0131r \u2212") & Format$(lC, "0"), 5.6, False, 1, GREY
    End If
    ' values: area above zero blue, below red, then the line
    ReDim px(1 To 2 * m + 2): ReDim py(1 To 2 * m + 2): ReDim pz(1 To 2 * m)
    For q = IIf(i = 1, 1, i + 1) To IIf(i = 1, 2, i + 1)
        hi = -BIG: lo = BIG
        For j = 1 To m
            e = o(j)
            For k = 0 To 1
                v = p3(q, 2 * e - 1 + k) / 1000#: n = 2 * j - 1 + k
                px(n) = xl + IIf(k = 0, s1(j), s2(j)) * fx: pz(n) = v
                If v > hi Then hi = v: eH = e: sH = px(n)
                If v < lo Then lo = v: eL = e: sLo = px(n)
            Next k
        Next j
        px(2 * m + 1) = px(2 * m): px(2 * m + 2) = px(1): py(2 * m + 1) = y0: py(2 * m + 2) = y0
        For c = 1 To 2
            If (c = 1 And hi > 0) Or (c = 2 And lo < 0) Then
                For n = 1 To 2 * m
                    If (c = 1 And pz(n) > 0) Or (c = 2 And pz(n) < 0) Then py(n) = y0 - pz(n) * fy Else py(n) = y0
                Next n
                DPoly ws, px, py, 2 * m + 2, True, IIf(c = 1, RGB(37, 125, 224), RGB(236, 70, 71)), 0.68, -1, 0
            End If
        Next c
        For n = 1 To 2 * m: py(n) = y0 - pz(n) * fy: Next n
        DPoly ws, px, py, 2 * m, False, 0, 0, IIf(i > 1, INK, IIf(q = 1, RGB(37, 125, 224), RGB(236, 70, 71))), 0.75
        If i > 1 Or q = 1 Then DMark ws, sH, y0 - hi * fy, True, hi, eH, nS, lab, st, nA, xr, yt, yb
        If i > 1 Or q = 2 Then DMark ws, sLo, y0 - lo * fy, False, lo, eL, nS, lab, st, nA, xr, yt, yb
    Next q
    DLine ws, xl, y0, xr, y0, INK, 0.7, False
    If big Then
        yy = IIf(i = 4, yb - 4.2, yt + 4.2)
        DBox ws, x1, yy - 2.8, x2 - x1, 5.6, RGB(138, 93, 0), 0, -1
        ' a train at the end of the drawing: no room for the arrow, its text has one
        If (sg > 0 And x2 + 17 < xr) Or (sg < 0 And x1 - 17 > xl) Then DArrow ws, IIf(sg > 0, x2, x1), yy, IIf(sg > 0, x2, x1) + sg * 17, RGB(138, 93, 0)
        DText ws, x1, yy - 4.5, x2 - x1, 9, "tren " & Format$(TRAIN_L, "0") & " m, " & IIf(InStr(nm, "_T_T") > 0, "ivme ", "fren ") & ChrW(IIf(sg > 0, 8594, 8592)), 5.2, False, 2, RGB(255, 255, 255)
    End If
    DBox ws, xl, yt, xr - xl, yb - yt, -1, 0, RGB(153, 153, 153)
    If big Then
        n = Int(nA / 12) + 1: If n > 2 Then n = 5 * Int((n + 4) / 5)
        For j = 1 To nA
            If j = 1 Or j = nA Or ((j - 1) Mod n = 0 And (nA - j) * n > 0 And (st(nA) - st(j)) * fx > 13) Then
                DText ws, xl + st(j) * fx - 12, yb + 0.5, 24, 8, lab(j), 5.5, False, 2, GREY
            End If
        Next j
    End If
End Sub

' dot at an extreme value and its text: value, nearest axis, element; above / below it when there is room, else beside it
Private Sub DMark(ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal up As Boolean, ByVal v As Double, ByVal e As Long, nS As Object, lab() As String, st() As Double, ByVal nA As Long, ByVal xr As Double, ByVal yt As Double, ByVal yb As Double)
    Dim j As Long, b As Long, s As Double, tx As String, rt As Boolean, room As Boolean, tl As Double, tp As Double, sh As Shape
    s = (nS(aeA(aeIx(eId(e)))) + nS(aeB(aeIx(eId(e))))) / 2: b = 1
    For j = 2 To nA
        If Abs(st(j) - s) < Abs(st(b) - s) Then b = j
    Next j
    tx = IIf(v > 0, "+", IIf(v < 0, ChrW(8722), "")) & Format$(Abs(v), "0.0") & "  (" & lab(b) & ", el. " & eId(e) & ")"
    Set sh = ws.Shapes.AddShape(msoShapeOval, x - 1.9, y - 1.9, 3.8, 3.8)
    sh.Fill.ForeColor.RGB = IIf(up, RGB(37, 125, 224), RGB(236, 70, 71))
    sh.Line.ForeColor.RGB = RGB(255, 255, 255): sh.Line.Weight = 0.6
    DAdd sh
    rt = (x < xr - 95)
    If up Then room = (y - yt > 9.5) Else room = (yb - y > 9.5)
    If room Then
        tp = IIf(up, y - 10.5, y + 1.5): tl = IIf(rt, x, x - 90)
    Else
        tp = y - 4.5: tl = IIf(rt, x + 3.5, x - 93.5)
    End If
    b = 2.75 * Len(tx)      ' white behind the text, so the curves do not run through it
    DBox ws, IIf(rt, tl - 0.5, tl + 90.5 - b), tp + 0.8, b, 7.4, RGB(255, 255, 255), 0.2, -1
    DText ws, tl, tp, 90, 9, tx, 6.6, True, IIf(rt, 1, 3), RGB(25, 25, 25)
End Sub

' ---- shapes of the drawing: every one is named and kept in dNm ----
Private Sub DAdd(shp As Shape)
    shp.Name = dPre & Format$(dN, "000")
    If dN > UBound(dNm) Then ReDim Preserve dNm(0 To 2 * dN)
    dNm(dN) = shp.Name: dN = dN + 1
End Sub

' filled box; fillC -1 = no fill, lineC -1 = no line
Private Sub DBox(ws As Worksheet, ByVal l As Double, ByVal t As Double, ByVal w As Double, ByVal h As Double, ByVal fillC As Long, ByVal transp As Double, ByVal lineC As Long)
    Dim s As Shape
    If w < 0.1 Then w = 0.1
    Set s = ws.Shapes.AddShape(msoShapeRectangle, l, t, w, h)
    If fillC < 0 Then s.Fill.Visible = msoFalse Else s.Fill.ForeColor.RGB = fillC: s.Fill.Transparency = transp
    If lineC < 0 Then s.Line.Visible = msoFalse Else s.Line.ForeColor.RGB = lineC: s.Line.Weight = 0.5
    s.Shadow.Visible = msoFalse
    DAdd s
End Sub

Private Sub DLine(ws As Worksheet, ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, ByVal c As Long, ByVal w As Double, ByVal dash As Boolean)
    Dim s As Shape
    Set s = ws.Shapes.AddLine(x1, y1, x2, y2)
    s.Line.ForeColor.RGB = c: s.Line.Weight = w
    If dash Then s.Line.DashStyle = msoLineDash
    s.Shadow.Visible = msoFalse
    DAdd s
End Sub

Private Sub DArrow(ws As Worksheet, ByVal x1 As Double, ByVal y As Double, ByVal x2 As Double, ByVal c As Long)
    Dim s As Shape
    Set s = ws.Shapes.AddLine(x1, y, x2, y)
    s.Line.ForeColor.RGB = c: s.Line.Weight = 1.1: s.Line.EndArrowheadStyle = msoArrowheadTriangle
    s.Shadow.Visible = msoFalse
    DAdd s
End Sub

' line or closed area through n points
Private Sub DPoly(ws As Worksheet, x() As Double, y() As Double, ByVal n As Long, ByVal area As Boolean, ByVal fillC As Long, ByVal transp As Double, ByVal lineC As Long, ByVal w As Double)
    Dim b As FreeformBuilder, i As Long, s As Shape
    Set b = ws.Shapes.BuildFreeform(msoEditingAuto, x(1), y(1))
    For i = 2 To n: b.AddNodes msoSegmentLine, msoEditingAuto, x(i), y(i): Next i
    If area Then b.AddNodes msoSegmentLine, msoEditingAuto, x(1), y(1)
    Set s = b.ConvertToShape
    If area Then s.Fill.ForeColor.RGB = fillC: s.Fill.Transparency = transp Else s.Fill.Visible = msoFalse
    If lineC < 0 Then s.Line.Visible = msoFalse Else s.Line.ForeColor.RGB = lineC: s.Line.Weight = w
    s.Shadow.Visible = msoFalse
    DAdd s
End Sub

' text in a fixed box; al 1 left, 2 middle, 3 right
Private Sub DText(ws As Worksheet, ByVal l As Double, ByVal t As Double, ByVal w As Double, ByVal h As Double, ByVal tx As String, ByVal sz As Double, ByVal bold As Boolean, ByVal al As Long, ByVal c As Long)
    Dim s As Shape
    Set s = ws.Shapes.AddTextbox(1, l, t, w, h)
    s.Line.Visible = msoFalse: s.Fill.Visible = msoFalse
    With s.TextFrame2
        .WordWrap = msoFalse: .AutoSize = 0
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = tx
        .TextRange.Font.Size = sz: .TextRange.Font.Name = "Calibri"
        .TextRange.Font.Bold = IIf(bold, msoTrue, msoFalse)
        .TextRange.Font.Fill.ForeColor.RGB = c
        .TextRange.ParagraphFormat.Alignment = al
    End With
    s.Left = l: s.Top = t: s.Width = w: s.Height = h
    DAdd s
End Sub

' text of a combined stage: what acts together in it
Private Function CbWhat(ByVal nm As String) As String
    CbWhat = IIf(InStr(nm, "_T_T") > 0, "ivme", "fren") & " + LM71 + " & IIf(Right$(nm, 3) = "_TP", "TU+", "TU-") & " birlikte (toplama yok)"
End Function

' r = row of the original layout (5..11); the block M_RTI_SONUC starts at its stamp row 3
Private Sub PutRow(ws As Worksheet, ByVal r As Long, ByVal v As Double, ByVal where As String, ByVal what As String)
    With ResultBlock()
        .Cells(r - 2, 3).Value = v
        .Cells(r - 2, 4).Value = where
        .Cells(r - 2, 5).Value = what
    End With
End Sub

' the result block of RTI_SONUC (B3:F11 of the original layout): stamp in its first cell,
' labels in its first column, values / place / window in its columns 3-5 (owner 2026-11-12)
Private Function ResultBlock() As Range
    Set ResultBlock = McAnchor(ThisWorkbook.Worksheets(OUT_SHEET), "M_RTI_SONUC", "B3:F11")
End Function

Private Function EndText(ByVal k As Long) As String
    Dim e As Long
    If k = 0 Then Exit Function
    e = (k + 1) \ 2
    EndText = "Hat " & eTrk(e) & ", eleman " & eId(e) & IIf(k Mod 2 = 1, " (I ucu)", " (J ucu)")
End Function

' axis label -> Array(left node index, right node index), 0 when that side has no deck
Private Function DeckEnds() As Object
    Dim d As Object, nm As Variant, ax As String, de As Variant, a As Variant
    Set d = CreateObject("Scripting.Dictionary")
    For Each nm In GroupNames(mDeGr, "DE_")
        de = GroupList(mDeGr, CStr(nm), "N_LIST")
        If Not IsEmpty(de) Then
            ax = Mid$(nm, 4, Len(nm) - 5)
            If Not d.Exists(ax) Then d(ax) = Array(0, 0)
            a = d(ax)
            If Right$(nm, 2) = "_L" Then a(0) = ndIx(de(0)) Else a(1) = ndIx(de(0))
            d(ax) = a
        End If
    Next nm
    ' deck end direction: the nearest rail node of track 1
    DeckDirections d
    Set DeckEnds = d
End Function

Private Sub DeckDirections(d As Object)
    Dim ax As Variant, j As Long, k As Long, kb As Long, i As Long, dd As Double, bd As Double
    For Each ax In d.keys
        For j = 0 To 1
            k = d(ax)(j)
            If k > 0 Then
                bd = BIG: kb = 0
                For i = 1 To nN
                    If nKind(i) = 1 Then
                        dd = (nX(i) - nX(k)) ^ 2 + (nY(i) - nY(k)) ^ 2
                        If dd < bd Then bd = dd: kb = i
                    End If
                Next i
                If kb > 0 Then tX(k) = tX(kb): tY(k) = tY(kb)
            End If
        Next j
    Next ax
End Sub

' rail node index -> track node index of the same track at the same plan point (0 when none)
Private Sub BuildPairs()
    Dim xy As Object, i As Long, key As String, n As Long
    Set xy = CreateObject("Scripting.Dictionary")
    ReDim pairIx(1 To nN)
    For i = 1 To nN
        If nKind(i) < 0 Then xy(CStr(-nKind(i)) & "|" & PlanKey(i)) = i
    Next i
    For i = 1 To nN
        If nKind(i) > 0 Then
            key = CStr(nKind(i)) & "|" & PlanKey(i)
            If xy.Exists(key) Then pairIx(i) = xy(key): n = n + 1
        End If
    Next i
    If n = 0 Then Err.Raise vbObjectError + 11, , "No rail node has a track node at the same plan point."
End Sub

Private Function PlanKey(ByVal i As Long) As String
    PlanKey = Format$(Round(nX(i) * 1000#, 0), "0") & "_" & Format$(Round(nY(i) * 1000#, 0), "0")
End Function

Private Sub ReadMvDeckEnds(deK As Object, mvX() As Double, mvY() As Double, mvZ() As Double)
    Dim ax As Variant, j As Long, k As Long, keys As String, resp As String, body As String
    Dim d As Variant, n As Long, r As Long, c As Long
    ReDim mvX(1 To nN, 1 To 2): ReDim mvY(1 To nN, 1 To 2): ReDim mvZ(1 To nN, 1 To 2)
    For Each ax In deK.keys
        For j = 0 To 1
            k = deK(ax)(j)
            If k > 0 Then keys = keys & IIf(keys = "", "", ",") & nId(k)
        Next j
    Next ax
    Note 97, "read deck end displacements LM71"
    body = "{""Argument"":{""TABLE_NAME"":""T"",""TABLE_TYPE"":""DISPLACEMENTG"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Scientific"",""PLACE"":6}," & _
        """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[""LM71(MV:max)"",""LM71(MV:min)""]}}"
    If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 15, , "LM71 displacements could not be read. " & Left$(resp, 300)
    d = TableData(resp, Array("Node", "Load", "DX", "DY", "DZ"), n)
    For r = 1 To n
        k = ndIx(CLng(Val(d(r, 0))))
        c = IIf(InStr(1, d(r, 1), "max", vbTextCompare) > 0, 1, 2)
        mvX(k, c) = Val(d(r, 2)): mvY(k, c) = Val(d(r, 3)): mvZ(k, c) = Val(d(r, 4))
    Next r
End Sub

' ---- table and JSON helpers ----
' DATA of a post/TABLE answer: String(1..rows, 0..UBound(want)); every DATA value is a quoted string
Private Function TableData(ByRef resp As String, ByVal want As Variant, ByRef nRows As Long) As Variant
    Dim pH As Long, pE As Long, pD As Long, head As Variant, nC As Long, colTo() As Long, j As Long, c As Long
    Dim p As Long, q1 As Long, q2 As Long, r As Long, out() As String, found As Boolean
    nRows = 0
    pH = InStr(1, resp, """HEAD"":[", vbBinaryCompare)
    If pH = 0 Then Err.Raise vbObjectError + 16, , "The answer has no table. " & Left$(resp, 300)
    pE = InStr(pH, resp, "]", vbBinaryCompare)
    head = Split(Replace(Replace(Mid$(resp, pH + 8, pE - pH - 8), """", ""), " ", ""), ",")
    nC = UBound(head) + 1
    ReDim colTo(0 To nC - 1)
    For c = 0 To nC - 1: colTo(c) = -1: Next c
    For j = 0 To UBound(want)
        found = False
        For c = 0 To nC - 1
            If StrComp(head(c), want(j), vbTextCompare) = 0 Then colTo(c) = j: found = True: Exit For
        Next c
        If Not found Then Err.Raise vbObjectError + 16, , "The table has no column " & want(j) & " (" & Join(head, ", ") & ")."
    Next j
    pD = InStr(pE, resp, """DATA"":[", vbBinaryCompare)
    If pD = 0 Then TableData = Empty: Exit Function
    p = pD + 8
    If Mid$(resp, p, 1) = "]" Then TableData = Empty: Exit Function
    nRows = 1
    q1 = p
    Do
        q1 = InStr(q1, resp, "],[", vbBinaryCompare)
        If q1 = 0 Then Exit Do
        nRows = nRows + 1: q1 = q1 + 3
    Loop
    ReDim out(1 To nRows, 0 To UBound(want))
    For r = 1 To nRows
        For c = 0 To nC - 1
            q1 = InStr(p, resp, """", vbBinaryCompare)
            q2 = InStr(q1 + 1, resp, """", vbBinaryCompare)
            If q1 = 0 Or q2 = 0 Then Err.Raise vbObjectError + 16, , "Table row " & r & " is cut short."
            If colTo(c) >= 0 Then out(r, colTo(c)) = Mid$(resp, q1 + 1, q2 - q1 - 1)
            p = q2 + 1
        Next c
    Next r
    TableData = out
End Function

' numbers of key in the record of group name; Empty when missing
Private Function GroupList(ByRef s As String, ByVal nm As String, ByVal key As String) As Variant
    Dim p As Long, pn As Long, pk As Long, pe As Long, parts As Variant, a() As Long, i As Long
    p = InStr(1, s, """NAME"":""" & nm & """", vbBinaryCompare)
    If p = 0 Then Exit Function
    pn = InStr(p + 1, s, """NAME"":""", vbBinaryCompare)
    If pn = 0 Then pn = Len(s) + 1
    pk = InStr(p, s, """" & key & """:[", vbBinaryCompare)
    If pk = 0 Or pk > pn Then Exit Function
    pe = InStr(pk, s, "]", vbBinaryCompare)
    If pe = pk + Len(key) + 4 Then Exit Function
    parts = Split(Mid$(s, pk + Len(key) + 4, pe - pk - Len(key) - 4), ",")
    ReDim a(0 To UBound(parts))
    For i = 0 To UBound(parts): a(i) = CLng(Val(parts(i))): Next i
    GroupList = a
End Function

Private Function GroupNames(ByRef s As String, ByVal prefix As String) As Collection
    Dim c As New Collection, p As Long, q As Long
    p = 1
    Do
        p = InStr(p, s, """NAME"":""" & prefix, vbBinaryCompare)
        If p = 0 Then Exit Do
        q = InStr(p + 8, s, """", vbBinaryCompare)
        c.Add Mid$(s, p + 8, q - p - 8)
        p = q
    Loop
    Set GroupNames = c
End Function

Private Function NumAfter(ByRef s As String, ByVal p As Long, ByVal key As String) As Double
    Dim a As Long, b As Long
    a = InStr(p, s, key, vbBinaryCompare)
    If a = 0 Then Exit Function
    a = a + Len(key)
    b = a
    Do While InStr(1, "+-0123456789.eE", Mid$(s, b, 1), vbBinaryCompare) > 0: b = b + 1: Loop
    NumAfter = Val(Mid$(s, a, b - a))
End Function

' JSON without line breaks and blanks around the separators
Private Function Compact(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCr, ""), vbLf, ""), vbTab, "")
    Do While InStr(1, s, "  ", vbBinaryCompare) > 0: s = Replace(s, "  ", " "): Loop
    s = Replace(Replace(Replace(Replace(s, """: ", """:"), ", """, ","""), "{ ", "{"), " }", "}")
    s = Replace(Replace(Replace(Replace(s, "[ ", "["), " ]", "]"), ", ", ","), " :", ":")
    Compact = s
End Function

' ---- checks ----
Private Function LayoutOk(ByRef msg As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(OUT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then msg = "STOPPED: no sheet " & OUT_SHEET & " in this workbook.": Exit Function
    If InStr(1, CStr(ResultBlock().Cells(3, 1).Value), "Ray gerilmesi", vbTextCompare) <> 1 Or CStr(ResultBlock().Cells(9, 1).Value) <> ChrW(&H3B4) & "abs" Then
        msg = "STOPPED: sheet " & OUT_SHEET & " has another layout (B5 'Ray gerilmesi...', B11 '" & ChrW(&H3B4) & "abs' expected). Nothing was written."
        Exit Function
    End If
    LayoutOk = True
End Function

Private Function IsBallast() As Boolean
    Dim v As String
    On Error Resume Next
    v = CStr(ThisWorkbook.Names("G_HAT_TIPI").RefersToRange.Cells(1, 1).Value)
    On Error GoTo 0
    IsBallast = (InStr(1, v, "Balast", vbTextCompare) = 1)
End Function

Private Function ModelTag(ByVal pj As String) As String
    Dim p As Long, q As Long
    p = InStr(1, pj, """COMMENT"":", vbBinaryCompare)
    If p > 0 Then
        p = InStr(p + 10, pj, """", vbBinaryCompare)
        q = InStr(p + 1, pj, """", vbBinaryCompare)
        If p > 0 And q > p Then ModelTag = Mid$(pj, p + 1, q - p - 1)
    End If
    If ModelTag = "" Then ModelTag = "model without project data"
End Function

' progress: status bar, and the macro window bar and log when the window runs it
Private Sub Note(ByVal pct As Double, ByVal txt As String)
    Application.StatusBar = "MIDAS_RTI: " & txt
    If mPlay = "" And mRec = "" Then UiProgress pct, txt
    DoEvents
End Sub

Private Function Min_(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then Min_ = a Else Min_ = b
End Function

Private Function Max_(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then Max_ = a Else Max_ = b
End Function

Private Function Min2(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Min2 = a Else Min2 = b
End Function

' ---- API (live, record or replay) ----
Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Dim f As String, req As String, side As Boolean
    ' picture calls (view/, db/UNIT) are not numbered or recorded; a replay only lists them
    side = (Left$(ep, 5) = "view/" Or ep = "db/UNIT")
    req = method & " " & ep & vbLf & body
    If side And mPlay <> "" Then
        mPlanLog = mPlanLog & vbLf & "  " & method & " " & ep & " " & body
        If method = "GET" Then resp = "{""UNIT"":{""1"":{""FORCE"":""KN"",""DIST"":""M"",""HEAT"":""KJ"",""TEMPER"":""C""}}}" Else resp = "{""message"":""dry run""}"
        Api = True
        Exit Function
    End If
    If Not side Then mSeq = mSeq + 1
    If mPlay <> "" Then
        f = mPlay & "\" & Format$(mSeq, "000")
        If Dir$(f & ".req") = "" Then Err.Raise vbObjectError + 20, , "Test folder has no answer " & mSeq & " (" & method & " " & ep & ")."
        If ReadUtf8(f & ".req") <> req Then Err.Raise vbObjectError + 20, , "Test answer " & mSeq & " was saved for another request (" & method & " " & ep & ")."
        resp = ReadUtf8(f & ".json")
        Api = (InStr(1, resp, """error""", vbTextCompare) = 0)
        Exit Function
    End If
    ' live: up to 3 tries on a broken relay answer (MIDAS_CORE)
    Api = McApi(method, ep, body, resp, 3, 900000, mRec <> "")
    If McStatus() = 404 Then McForgetKey
    If mRec <> "" And Not side And McStatus() <> 0 Then      ' no answer at all: nothing to record
        f = mRec & "\" & Format$(mSeq, "000")
        WriteUtf8 f & ".req", req
        WriteUtf8 f & ".json", resp
    End If
End Function

Private Function GetKey() As Boolean
    GetKey = McGetKey(ThisWorkbook, mRec = "", MSG_TITLE)
End Function

' ============================================================================
'  PICTURES in 3-5_RTI_Y (owner 2026-11-09: one macro with the result pull)
'  page 1  model, line view with supports, whole bridge
'  page 2  model, solid, +-REG_SPANS spans around the axis of the largest dB
'  page 3  5 places for rail axial stress pictures (Sax, N/mm2) pasted by hand: LM71, the window of
'          the largest tension, the window of the largest compression, TU+, TU-. Civil NX ignores
'          STAGE_NAME in a capture, and the owner chose to do the LM71 one by hand too (2026-11-09).
'          As the owner laid it out (2026-11-10): each place has only a short label, on top of the
'          picture, in the top corner away from the governing element (A1 at the left of the
'          picture); the macro never deletes a picture on this page (pasted by hand or captured
'          earlier), an empty place gets a grey placeholder picture (Change Picture keeps its
'          place, size and layer), and the labels are drawn again on every run
'  (the displacement page was removed by the owner 2026-11-09)
'  Every captured picture gets a thin black border (0.75 pt, solid), as the owner framed the
'  model views by hand (2026-11-10); a run replaces the picture, so the border is set here.
'  The strips fill the frame of the page (kept in the alternative text of the macro's shapes); on
'  the first run the old pictures go only after all the new ones are in; later runs replace only
'  the macro's own shapes, so pictures pasted by hand stay.
' ============================================================================
' the landscape sheet of the RTI chapter: the sheet of the name M_RTI_SON_SAYFA (BOLUM_YONETICI; it follows a sheet the
' owner renames, 2026-11-24: 3B_RTI_Y -> 3-5_RTI_Y), without the name by the known names; Nothing when there is none
Private Function FigSheet() As Worksheet
    Dim r As Range, k As Variant, ws As Worksheet
    On Error Resume Next
    Set r = ThisWorkbook.Names("M_RTI_SON_SAYFA").RefersToRange
    If Not r Is Nothing Then Set FigSheet = r.Worksheet: Exit Function
    For Each k In Split(FIG_SHEETS, ";")
        Set ws = ThisWorkbook.Worksheets(CStr(k))
        If Not ws Is Nothing Then Set FigSheet = ws: Exit Function
    Next k
End Function

Private Function FigName() As String
    Dim ws As Worksheet
    Set ws = FigSheet()
    If ws Is Nothing Then FigName = "the RTI landscape sheet" Else FigName = ws.Name
End Function

Private Function Pictures() As String
    Dim ws As Worksheet, rows As Variant, p As Long, res As String, rep As String, nOk As Long
    Dim uOld As String, uSet As Boolean, folder As String
    On Error GoTo Fail
    Set ws = FigSheet()
    If ws Is Nothing Then Pictures = "  Pictures: no RTI landscape sheet (name M_RTI_SON_SAYFA, or " & Replace(FIG_SHEETS, ";", " / ") & ") in this workbook, none taken.": Exit Function
    folder = Environ$("TEMP") & "\Bridge_RTI_Y"
    If mPlay = "" Then
        If Len(Dir(folder, vbDirectory)) = 0 Then MkDir folder
    End If
    mLastMode = "": mAspect = 0: mPlanLog = "": mNoLimit = False
    PicGeometry
    rows = Split(PAGE_ROWS, ",")
    For p = 1 To 3
        res = PicturePage(ws, p, CLng(rows(p - 1)), folder)
        If res = "" Then nOk = nOk + 1 Else rep = rep & vbCrLf & "  ! " & ws.Name & " page " & p & ": " & res
    Next p
Done:
    On Error Resume Next
    If uSet Then UnitsBack uOld, rep
    ActiveAll
    If mPlay = "" Then MaximizeCivil
    If mPlay <> "" Then WriteUtf8 mPlay & "\picture_plan.txt", mPlanLog
    Pictures = "  Pictures in " & ws.Name & ": " & nOk & " of 3 pages " & IIf(mPlay = "", "replaced", "planned (dry run, list in picture_plan.txt)") & rep
    Exit Function
Fail:
    rep = rep & vbCrLf & "  ! STOPPED: " & Err.Description
    Resume Done
End Function

' one page: captures its pictures, then puts them into the frame of the page; page 3 (rail stress,
' 5 strips) gets labelled places to paste the pictures by hand; when a capture fails the page
' is left as it was; "" = done
Private Function PicturePage(ws As Worksheet, ByVal page As Long, ByVal capRow As Long, ByVal folder As String) As String
    Dim fr As Variant, n As Long, i As Long, f() As String, lbl() As String, res As String, man() As Boolean
    Dim rgt() As Boolean, axn As String, hand As Boolean
    If page = 3 And IsComb() Then PicturePage = DrawPage3(ws, capRow): Exit Function
    fr = PageFrame(ws, page, capRow)
    If IsEmpty(fr) Then PicturePage = "no picture on the page (rows " & capRow - 27 & "-" & capRow - 1 & "), nothing captured": Exit Function
    n = Choose(page, 1, 1, 5)
    ReDim f(1 To n): ReDim lbl(1 To n): ReDim man(1 To n): ReDim rgt(1 To n)
    hand = True
    For i = 1 To n
        man(i) = (page = 3)
        hand = hand And man(i)
        If man(i) Then
            lbl(i) = SlotText(i, rgt(i), axn)
            mPlanLog = mPlanLog & vbLf & "page " & page & ", strip " & i & " / " & n & ": by hand: " & lbl(i) & "  (label " & IIf(rgt(i), "right", "left") & ", element near " & axn & ")"
        Else
            Note 97, "picture: page " & page & IIf(n > 1, ", strip " & i & " / " & n, "")
            f(i) = folder & "\RTI_Y_" & page & "_" & i & ".png"
            res = CaptureStrip(page, i, n, fr, f(i), lbl(i))
            If res <> "" Then PicturePage = IIf(n > 1, "strip " & i & ": ", "") & res & "; the page was not changed": Exit Function
        End If
    Next i
    ' a dry run also lays out a page made only of hand places (no image needed), so tests see it
    If mPlay <> "" And Not hand Then Exit Function
    PicturePage = PlaceStrips(ws, page, capRow, fr, f, lbl, man, rgt, n)
End Function

' one capture; "" = the image file is there (dry run: the request is only listed)
Private Function CaptureStrip(ByVal page As Long, ByVal i As Long, ByVal n As Long, fr As Variant, ByVal f As String, ByRef lbl As String) As String
    Dim kind As String, cType As String, stg As String, cx As Double, cy As Double, trk As Long, axl As String
    Dim eL As String, nL As String, axDeg As Double, hor As Double, vert As Double, cnt As Long
    Dim frameAsp As Double, asp As Double, w As Long, h As Long, zoom As Long, z2 As Long, body As String, resp As String
    Dim pass As Long, pw As Long, ph As Long, pMode As String, bb As String
    bb = "en b" & ChrW(252) & "y" & ChrW(252) & "k "
    Select Case page
        Case 1
            kind = "model"
        Case 2
            kind = "solid": axl = gDbAx
            If Not AxisPoint(axl, cx, cy) Then CaptureStrip = "no deck end axis for the close-up": Exit Function
        Case 3
            kind = "stress"
            Select Case i
                Case 1: cType = "MV": ElemPoint gTenE, cx, cy, trk: lbl = "LM71"
                Case 2: cType = "CS": stg = gTenWin: ElemPoint gTenE, cx, cy, trk: lbl = "Fren + ivme, " & stg & " (" & bb & ChrW(231) & "ekme)"
                Case 3: cType = "CS": stg = gCmpWin: ElemPoint gCmpE, cx, cy, trk: lbl = "Fren + ivme, " & stg & " (" & bb & "bas" & ChrW(305) & "n" & ChrW(231) & ")"
                Case 4: cType = "CS": stg = "TU+": ElemPoint gTenE, cx, cy, trk: lbl = "TU+"
                Case Else: cType = "CS": stg = "TU-": ElemPoint gCmpE, cx, cy, trk: lbl = "TU-"
            End Select
            If trk = 0 Then CaptureStrip = "no governing rail element": Exit Function
            lbl = lbl & ", hat " & trk & ", Sax (N/mm" & ChrW(178) & ")"
        Case Else
            kind = "disp"
            Select Case i
                Case 1: cType = "MV": axl = gDhAx: lbl = "LM71"
                Case 2: cType = "CS": stg = gDbWin: axl = gDbAx: lbl = "Fren + ivme, " & stg & " (" & bb & ChrW(948) & "B)"
                Case Else: cType = "CS": stg = gDaWin: axl = gDaAx: lbl = "Fren + ivme, " & stg & " (" & bb & ChrW(948) & "abs)"
            End Select
            lbl = lbl & ", aks " & axl & ", DX (mm)"
            If Not AxisPoint(axl, cx, cy) Then CaptureStrip = "no deck end axis " & axl: Exit Function
    End Select
    If cType = "CS" And stg = "" Then CaptureStrip = "no governing window": Exit Function
    ' active part, its direction and extents, camera
    frameAsp = fr(2) / (fr(3) / n)
    If kind = "model" Then
        UseAllNodes
        axDeg = mAxDeg: cnt = aeN
    Else
        cnt = PicRegion(kind, cx, cy, trk, eL, nL, axDeg)
        If cnt = 0 Then CaptureStrip = "no elements in the region": Exit Function
    End If
    If kind = "model" Or kind = "solid" Then
        hor = CAM_H - axDeg: vert = CAM_V: pMode = "pre"
    Else
        hor = -axDeg: vert = CAM_V_STRIP: pMode = "post"
    End If
    hor = hor - 360 * Int(hor / 360)
    PicExtents hor, vert
    If mResW > 0 Then
        w = mResW: h = CLng(mResW / frameAsp): asp = w / h
    ElseIf mAspect > 0 Then
        asp = mAspect
    Else
        asp = frameAsp
    End If
    zoom = ZoomFor(asp, frameAsp)
    ' the computed zoom also holds for the side view of the whole rail: zoom 100 (Civil NX fit) left the
    ' rail at 17 % of the strip width (owner's run 2026-11-09), i.e. the fit height is 0.627 x the 3D
    ' diagonal of the active elements, as on the 3D model views
    mPlanLog = mPlanLog & vbLf & "page " & page & ", strip " & i & " / " & n & ": " & kind & " " & cType & " " & stg & ", " & cnt & " elements, direction " & JNum(Round(axDeg, 2)) & " deg, frame " & JNum(Round(frameAsp, 2)) & ":1, zoom " & zoom & IIf(w > 0, ", " & w & " x " & h & " px", "") & ", label: " & lbl
    ' Civil NX drops ZOOM_LEVEL on the capture that switches between model and result view
    ' (MIDAS_SEKIL, measured 2026-11-09): that capture is sent once more
    If pMode <> mLastMode Then
        body = CapBody(kind, cType, stg, Replace(f, "\", "\\"), w, h, zoom, hor, vert, eL, nL)
        If Not Api("POST", "view/CAPTURE", body, resp) Then
            ' the schema types LIMIT_SCALE as an integer: a refused capture is sent once more without it
            If InStr(body, "LIMIT_SCALE") = 0 Then CaptureStrip = "Civil NX: " & Left$(resp, 200): Exit Function
            mNoLimit = True
            If mPlay = "" And mRec = "" Then UiLog "! Civil NX refused LIMIT_SCALE " & JNum(LIMIT_PCT) & ", values shown without it: " & Left$(resp, 120)
            body = CapBody(kind, cType, stg, Replace(f, "\", "\\"), w, h, zoom, hor, vert, eL, nL)
            If Not Api("POST", "view/CAPTURE", body, resp) Then CaptureStrip = "Civil NX: " & Left$(resp, 200): Exit Function
        End If
        If mPlay = "" Then
            Call WaitForFile(f, WAIT_S)
            If mResW > 0 Then MaximizeCivil
        End If
        mLastMode = pMode
    End If
    For pass = 1 To 2
        If mPlay = "" Then
            If Len(Dir(f)) > 0 Then
                On Error Resume Next
                Kill f
                On Error GoTo 0
                If Len(Dir(f)) > 0 Then CaptureStrip = "cannot delete the old image " & f: Exit Function
            End If
        End If
        body = CapBody(kind, cType, stg, Replace(f, "\", "\\"), w, h, zoom, hor, vert, eL, nL)
        If Not Api("POST", "view/CAPTURE", body, resp) Then
            ' the schema types LIMIT_SCALE as an integer: a refused capture is sent once more without it
            If InStr(body, "LIMIT_SCALE") = 0 Then CaptureStrip = "Civil NX: " & Left$(resp, 200): Exit Function
            mNoLimit = True
            If mPlay = "" And mRec = "" Then UiLog "! Civil NX refused LIMIT_SCALE " & JNum(LIMIT_PCT) & ", values shown without it: " & Left$(resp, 120)
            body = CapBody(kind, cType, stg, Replace(f, "\", "\\"), w, h, zoom, hor, vert, eL, nL)
            If Not Api("POST", "view/CAPTURE", body, resp) Then CaptureStrip = "Civil NX: " & Left$(resp, 200): Exit Function
        End If
        If mPlay <> "" Then Exit For
        If Not WaitForFile(f, WAIT_S) Then
            If mResW > 0 Then MaximizeCivil
            CaptureStrip = "Civil NX accepted the request, but no image appeared": Exit Function
        End If
        If mResW > 0 Then MaximizeCivil
        If mResW > 0 Or mAspect > 0 Then Exit For
        ' screen size: the first image tells the picture shape
        If Not PngSize(f, pw, ph) Then Exit For
        mAspect = pw / ph
        z2 = ZoomFor(mAspect, frameAsp)
        If z2 = zoom Then Exit For
        zoom = z2
    Next pass
End Function

' request body of one capture (manual pages Capture, Active, Beam Stresses Diagram, Displacement Contour)
Private Function CapBody(ByVal kind As String, ByVal cType As String, ByVal stg As String, ByVal pathJ As String, ByVal w As Long, ByVal h As Long, ByVal zoom As Long, ByVal hor As Double, ByVal vert As Double, ByVal eL As String, ByVal nL As String) As String
    Dim b As String
    b = "{""Argument"":{""EXPORT_PATH"":""" & pathJ & ""","
    If w > 0 And h > 0 Then b = b & """WIDTH"":" & w & ",""HEIGHT"":" & h & ","
    b = b & """ZOOM_LEVEL"":" & zoom & ",""ANGLE"":{""HORIZONTAL"":" & JNum(hor) & ",""VERTICAL"":" & JNum(vert) & "},"
    If eL = "" Then
        b = b & """ACTIVE"":{""ACTIVE_MODE"":""All""},"
    Else
        b = b & """ACTIVE"":{""ACTIVE_MODE"":""Active"",""N_LIST"":[" & nL & "],""E_LIST"":[" & eL & "]},"
    End If
    Select Case kind
        Case "model"
            ' elastic link symbols cover a long bridge (MIDAS_SEKIL), so supports only
            b = b & """SET_MODE"":""pre"",""SET_HIDDEN"":false,""DISPLAY"":{""BOUNDARY"":{""SUPPORT"":true,""ELASTIC_LINK"":false}}"
        Case "solid"
            b = b & """SET_MODE"":""pre"",""SET_HIDDEN"":true,""DISPLAY"":{""BOUNDARY"":{""SUPPORT"":false,""ELASTIC_LINK"":false}}"
        Case Else
            b = b & """STAGE_NAME"":" & QJ(IIf(cType = "MV", MV_STAGE, stg)) & ","
            b = b & """SET_MODE"":""post"",""SET_HIDDEN"":" & IIf(kind = "disp", "true", "false") & ","
            b = b & """DISPLAY"":{""BOUNDARY"":{""SUPPORT"":false,""ELASTIC_LINK"":false}},"
            b = b & """RESULT_GRAPHIC"":{""CURRENT_MODE"":" & IIf(kind = "stress", """BeamStressesDiagram""", """DisplacementContour""") & ","
            If cType = "MV" Then
                b = b & """LOAD_CASE_COMB"":{""TYPE"":""MV"",""NAME"":" & QJ(MV_CASE) & ",""MINMAX"":" & QJ(MV_MINMAX) & "},"
            Else
                b = b & """LOAD_CASE_COMB"":{""TYPE"":""CS"",""NAME"":" & QJ(CS_CASE) & "},"
            End If
            If kind = "stress" Then
                b = b & """COMPONENTS"":{""PART"":""Total"",""COMP"":""Sax""},""DISPLAY_OPTIONS"":{""SCALE"":" & JNum(mDiag) & ",""FILL"":""Solid""},"
            Else
                b = b & """COMPONENTS"":{""COMP"":""DX""},"
            End If
            b = b & """TYPE_OF_DISPLAY"":{""CONTOUR"":{""OPT_CHECK"":true,""NUM_OF_COLOR"":" & N_COLOR & ",""COLOR_TYPE"":""rgb""},"
            If kind = "disp" Then b = b & """DEFORM"":{""OPT_CHECK"":false},"
            b = b & """VALUES"":{""OPT_CHECK"":true,""DECIMAL_PT"":" & IIf(kind = "stress", 1, 2) & ",""MINMAX_ONLY"":{""MAXMIN"":""Min&Max""" & IIf(mNoLimit, "", ",""LIMIT_SCALE"":" & JNum(LIMIT_PCT)) & "}},"
            b = b & """LEGEND"":{""OPT_CHECK"":false}}}"
    End Select
    CapBody = b & "}}"
End Function

' ---- geometry for the pictures ----
' bridge direction (principal axis of all nodes), station origin and the span length
' (median distance of consecutive axes along the bridge)
Private Sub PicGeometry()
    Dim i As Long, j As Long, n As Long, key As Variant, cx As Double, cy As Double, t As Double
    Dim st() As Double, d() As Double
    UseAllNodes
    mX0 = 0: mY0 = 0
    For i = 1 To gnN
        mX0 = mX0 + gnX(i): mY0 = mY0 + gnY(i)
    Next i
    If gnN > 0 Then mX0 = mX0 / gnN: mY0 = mY0 / gnN
    mAxDeg = AxisOfSet(0)
    mSpan = 30
    If mDeK Is Nothing Then Exit Sub
    If mDeK.Count < 2 Then Exit Sub
    ReDim st(1 To mDeK.Count)
    For Each key In mDeK.keys
        If AxisPoint(CStr(key), cx, cy) Then n = n + 1: st(n) = Sta(cx, cy)
    Next key
    If n < 2 Then Exit Sub
    For i = 1 To n - 1
        For j = i + 1 To n
            If st(j) < st(i) Then t = st(i): st(i) = st(j): st(j) = t
        Next j
    Next i
    ReDim d(1 To n - 1)
    For i = 1 To n - 1: d(i) = st(i + 1) - st(i): Next i
    For i = 1 To n - 2
        For j = i + 1 To n - 1
            If d(j) < d(i) Then t = d(i): d(i) = d(j): d(j) = t
        Next j
    Next i
    mSpan = d(n \ 2)
    If mSpan <= 0 Then mSpan = 30
End Sub

Private Sub UseAllNodes()
    Dim i As Long
    rgN = gnN
    ReDim rgIdx(1 To IIf(gnN > 0, gnN, 1))
    For i = 1 To gnN: rgIdx(i) = i: Next i
End Sub

' elements within +-REG_SPANS spans of the point along the bridge (stress: the rail of track trk,
' disp: all but the rail, solid: all); their nodes become the active set; returns the count
Private Function PicRegion(ByVal kind As String, ByVal cx As Double, ByVal cy As Double, ByVal trk As Long, ByRef eL As String, ByRef nL As String, ByRef axDeg As Double) As Long
    Dim s0 As Double, rr As Double, i As Long, ka As Long, kb As Long, sm As Double, take As Boolean, t As Long
    Dim seen As Object, key As Variant
    s0 = Sta(cx, cy): rr = REG_SPANS * mSpan
    If kind = "stress" Then rr = BIG          ' rail stress strip: the whole rail of the track (owner 2026-11-09)
    Set seen = CreateObject("Scripting.Dictionary")
    eL = "": nL = ""
    For i = 1 To aeN
        If gnIx.Exists(aeA(i)) And gnIx.Exists(aeB(i)) Then
            ka = gnIx(aeA(i)): kb = gnIx(aeB(i))
            sm = (Sta(gnX(ka), gnY(ka)) + Sta(gnX(kb), gnY(kb))) / 2
            If Abs(sm - s0) <= rr Then
                t = 0
                If elIx.Exists(aeId(i)) Then t = eTrk(elIx(aeId(i)))
                Select Case kind
                    Case "stress": take = (t = trk)
                    Case "disp": take = (t = 0)
                    Case Else: take = True
                End Select
                If take Then
                    eL = eL & IIf(eL = "", "", ",") & aeId(i)
                    PicRegion = PicRegion + 1
                    If Not seen.Exists(ka) Then seen(ka) = 1: nL = nL & IIf(nL = "", "", ",") & aeA(i)
                    If Not seen.Exists(kb) Then seen(kb) = 1: nL = nL & IIf(nL = "", "", ",") & aeB(i)
                End If
            End If
        End If
    Next i
    rgN = 0
    ReDim rgIdx(1 To IIf(seen.Count > 0, seen.Count, 1))
    For Each key In seen.keys
        rgN = rgN + 1: rgIdx(rgN) = key
    Next key
    axDeg = AxisOfSet(mAxDeg)
End Function

' principal axis of the active nodes in degrees from +X, turned to within 90 deg of ref
Private Function AxisOfSet(ByVal ref As Double) As Double
    Dim i As Long, k As Long, mx As Double, my As Double, sxx As Double, syy As Double, sxy As Double, a As Double
    AxisOfSet = ref
    If rgN < 2 Then Exit Function
    For i = 1 To rgN
        k = rgIdx(i): mx = mx + gnX(k): my = my + gnY(k)
    Next i
    mx = mx / rgN: my = my / rgN
    For i = 1 To rgN
        k = rgIdx(i)
        sxx = sxx + (gnX(k) - mx) ^ 2: syy = syy + (gnY(k) - my) ^ 2: sxy = sxy + (gnX(k) - mx) * (gnY(k) - my)
    Next i
    a = 0.5 * Atan2(2 * sxy, sxx - syy) * 45 / Atn(1)
    If Cos((a - ref) * Atn(1) / 45) < 0 Then a = a + 180
    AxisOfSet = a
End Function

Private Function Sta(ByVal x As Double, ByVal y As Double) As Double
    Dim r As Double
    r = mAxDeg * Atn(1) / 45
    Sta = (x - mX0) * Cos(r) + (y - mY0) * Sin(r)
End Function

Private Function AxisPoint(ByVal lab As String, ByRef cx As Double, ByRef cy As Double) As Boolean
    Dim a As Variant, c As Long, j As Long
    If mDeK Is Nothing Or lab = "" Then Exit Function
    If Not mDeK.Exists(lab) Then Exit Function
    a = mDeK(lab): cx = 0: cy = 0
    For j = 0 To 1
        If a(j) > 0 Then cx = cx + nX(a(j)): cy = cy + nY(a(j)): c = c + 1
    Next j
    If c = 0 Then Exit Function
    cx = cx / c: cy = cy / c
    AxisPoint = True
End Function

' middle of rail element e (index into eId) and its track
Private Function ElemPoint(ByVal e As Long, ByRef cx As Double, ByRef cy As Double, ByRef trk As Long) As Boolean
    Dim k As Long, ka As Long, kb As Long
    trk = 0
    If e < 1 Or e > nEl Then Exit Function
    If Not aeIx.Exists(eId(e)) Then Exit Function
    k = aeIx(eId(e))
    If Not (gnIx.Exists(aeA(k)) And gnIx.Exists(aeB(k))) Then Exit Function
    ka = gnIx(aeA(k)): kb = gnIx(aeB(k))
    cx = (gnX(ka) + gnX(kb)) / 2: cy = (gnY(ka) + gnY(kb)) / 2
    trk = eTrk(e)
    ElemPoint = True
End Function

' projected width and height of the active nodes for the camera, and their 3D diagonal
' (camera at plan bearing 270 - HORIZONTAL from +X, elevation VERTICAL; MIDAS_SEKIL)
Private Sub PicExtents(ByVal hor As Double, ByVal vert As Double)
    Dim i As Long, k As Long, dg As Double, bt As Double, ev As Double
    Dim rx As Double, ry As Double, ux As Double, uy As Double, uz As Double, pr As Double, pu As Double
    Dim r0 As Double, r1 As Double, u0 As Double, u1 As Double
    Dim x0 As Double, x1 As Double, y0 As Double, y1 As Double, z0 As Double, z1 As Double
    mWm = 0: mHm = 0: mD = 0
    If rgN < 1 Then Exit Sub
    dg = Atn(1) / 45
    bt = (270 - hor) * dg: ev = vert * dg
    rx = -Sin(bt): ry = Cos(bt)
    ux = -Sin(ev) * Cos(bt): uy = -Sin(ev) * Sin(bt): uz = Cos(ev)
    For i = 1 To rgN
        k = rgIdx(i)
        pr = gnX(k) * rx + gnY(k) * ry
        pu = gnX(k) * ux + gnY(k) * uy + gnZ(k) * uz
        If i = 1 Then
            r0 = pr: r1 = pr: u0 = pu: u1 = pu
            x0 = gnX(k): x1 = x0: y0 = gnY(k): y1 = y0: z0 = gnZ(k): z1 = z0
        Else
            If pr < r0 Then r0 = pr
            If pr > r1 Then r1 = pr
            If pu < u0 Then u0 = pu
            If pu > u1 Then u1 = pu
            If gnX(k) < x0 Then x0 = gnX(k)
            If gnX(k) > x1 Then x1 = gnX(k)
            If gnY(k) < y0 Then y0 = gnY(k)
            If gnY(k) > y1 Then y1 = gnY(k)
            If gnZ(k) < z0 Then z0 = gnZ(k)
            If gnZ(k) > z1 Then z1 = gnZ(k)
        End If
    Next i
    mWm = r1 - r0: mHm = u1 - u0
    mD = Sqr((x1 - x0) ^ 2 + (y1 - y0) ^ 2 + (z1 - z0) ^ 2)
End Sub

' zoom at which the active part fills FILL of the kept part of the image (MIDAS_SEKIL); a flat
' part (rail in a side view, height 0) is fitted by its width alone; 100 when unknown
Private Function ZoomFor(ByVal aspect As Double, ByVal frameAsp As Double) As Long
    Dim fw As Double, fh As Double, s As Double, zz As Double
    ZoomFor = 100
    If mD <= 0 Or mWm <= 0 Or mHm < 0 Or aspect <= 0 Or frameAsp <= 0 Then Exit Function
    If aspect >= frameAsp Then
        fw = mWm / (K_FIT * mD * frameAsp): fh = mHm / (K_FIT * mD)
    Else
        fw = mWm / (K_FIT * mD * aspect): fh = mHm / (K_FIT * mD) * frameAsp / aspect
    End If
    s = FILL / fw
    If fh > 0 Then
        If FILL / fh < s Then s = FILL / fh
    End If
    zz = 100 + Log(s) / ZOOM_RATE
    If zz < 25 Then zz = 25
    If zz > 200 Then zz = 200
    ZoomFor = CLng(zz)
End Function

' ---- the sheet ----
' frame of a page: kept by the macro in the alternative text of its shapes (RTI_FRAME|l|t|w|h);
' first run: the box around the pictures and picture groups in rows capRow-27 .. capRow-1; Empty
' when there is none
Private Function PageFrame(ws As Worksheet, ByVal page As Long, ByVal capRow As Long, Optional ByVal tagged As Boolean = True) As Variant
    Dim shp As Shape, r As Long, l0 As Double, t0 As Double, l1 As Double, t1 As Double, n As Long, v As Variant
    For Each shp In ws.Shapes
        If tagged And IsOurs(shp.Name, page) Then
            v = Split(shp.AlternativeText, "|")
            If UBound(v) = 4 Then
                If v(0) = FRAME_TAG Then PageFrame = Array(Val(v(1)), Val(v(2)), Val(v(3)), Val(v(4))): Exit Function
            End If
        End If
    Next shp
    For Each shp In ws.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Or shp.Type = msoGroup Then
            r = 0
            On Error Resume Next
            r = shp.TopLeftCell.Row
            On Error GoTo 0
            If r >= capRow - 27 And r < capRow Then
                If n = 0 Then
                    l0 = shp.Left: t0 = shp.Top: l1 = shp.Left + shp.Width: t1 = shp.Top + shp.Height
                Else
                    If shp.Left < l0 Then l0 = shp.Left
                    If shp.Top < t0 Then t0 = shp.Top
                    If shp.Left + shp.Width > l1 Then l1 = shp.Left + shp.Width
                    If shp.Top + shp.Height > t1 Then t1 = shp.Top + shp.Height
                End If
                n = n + 1
            End If
        End If
    Next shp
    If n > 0 Then PageFrame = Array(l0, t0, l1 - l0, t1 - t0)
End Function

Private Function IsOurs(ByVal nm As String, ByVal page As Long) As Boolean
    Dim pre As Variant
    For Each pre In Array(PIC_PREFIX, LBL_PREFIX, SLOT_PREFIX, DRAW_PREFIX)
        If Left$(nm, Len(pre & page & "_")) = pre & page & "_" Then IsOurs = True: Exit Function
    Next pre
End Function

Private Function FrameTag(fr As Variant) As String
    FrameTag = FRAME_TAG & "|" & Trim$(Str$(fr(0))) & "|" & Trim$(Str$(fr(1))) & "|" & Trim$(Str$(fr(2))) & "|" & Trim$(Str$(fr(3)))
End Function

' the page's new pictures and hand-paste places stacked in the frame, then the old ones deleted:
' the macro's own shapes always, the other pictures of the page only on the first run (the original
' layout). A page made only of hand places (page 3) never loses a picture: a picture covering a
' place stays (pasted by hand, a placeholder or an earlier capture), an empty place gets a grey
' placeholder picture, and the short labels are drawn again on top
Private Function PlaceStrips(ws As Worksheet, ByVal page As Long, ByVal capRow As Long, fr As Variant, f() As String, lbl() As String, man() As Boolean, rgt() As Boolean, ByVal n As Long) As String
    Dim i As Long, shp As Shape, newS() As Shape, hs As Double, old As New Collection, plc As Long, r As Long
    Dim firstRun As Boolean, tg As String, hand As Boolean, cov As Shape
    hs = fr(3) / n
    plc = 1
    tg = FrameTag(fr)
    hand = True
    For i = 1 To n: hand = hand And man(i): Next i
    firstRun = True
    For Each shp In ws.Shapes
        If IsOurs(shp.Name, page) Then firstRun = False: Exit For
    Next shp
    For Each shp In ws.Shapes
        r = 0
        On Error Resume Next
        r = shp.TopLeftCell.Row
        On Error GoTo 0
        If IsOurs(shp.Name, page) Then
            If Not (hand And IsPic(shp)) Or Left$(shp.Name, Len(DRAW_PREFIX)) = DRAW_PREFIX Then old.Add shp
            If Left$(shp.Name, Len(PIC_PREFIX)) = PIC_PREFIX Then plc = shp.Placement
        ElseIf firstRun And IsPic(shp) And r >= capRow - 27 And r < capRow Then
            ' a page of hand places keeps strip pictures pasted by hand: only a picture of the
            ' original layout (taller than 1.5 strips) goes
            If Not hand Or shp.Height > 1.5 * hs Then old.Add shp: plc = shp.Placement
        End If
    Next shp
    ReDim newS(1 To n)
    On Error GoTo Bad
    For i = 1 To n
        If Not man(i) Then
            Set newS(i) = ws.Shapes.AddPicture(f(i), msoFalse, msoTrue, fr(0), fr(1) + (i - 1) * hs, -1, -1)
            FitInto newS(i), fr(0), fr(1) + (i - 1) * hs, fr(2), hs
            newS(i).Placement = plc
            newS(i).AlternativeText = tg
            With newS(i).Line
                .Visible = msoTrue: .ForeColor.RGB = RGB(0, 0, 0): .Weight = 0.75: .DashStyle = msoLineSolid
            End With
        End If
    Next i
    On Error GoTo 0
    For Each shp In old
        shp.Delete
    Next shp
    For i = 1 To n
        If man(i) Then
            If CoverPicture(ws, fr(0) + fr(2) / 2, fr(1) + (i - 0.5) * hs) Is Nothing Then AddPlaceholder ws, page, i, fr(0), fr(1) + (i - 1) * hs, fr(2), hs, tg
        Else
            newS(i).Name = PIC_PREFIX & page & "_" & i
        End If
    Next i
    ' labels last, so they lie on top of the pictures: at the picture that covers the place
    For i = 1 To n
        If man(i) Then
            Set cov = CoverPicture(ws, fr(0) + fr(2) / 2, fr(1) + (i - 0.5) * hs)
            If cov Is Nothing Then
                AddLabel ws, page, i, lbl(i), fr(0), fr(1) + (i - 1) * hs, fr(2), rgt(i), tg
            Else
                AddLabel ws, page, i, lbl(i), cov.Left, cov.Top, cov.Width, rgt(i), tg
            End If
        ElseIf n > 1 Then
            AddLabel ws, page, i, lbl(i), fr(0), fr(1) + (i - 1) * hs, fr(2), False, tg
        End If
    Next i
    Exit Function
Bad:
    PlaceStrips = "captured, but a picture could not be put in (" & Err.Description & "); the old one was kept"
    On Error Resume Next
    For i = 1 To n
        If Not newS(i) Is Nothing Then newS(i).Delete
    Next i
End Function

' topmost picture covering the point: pasted by hand, a placeholder or an earlier capture
Private Function CoverPicture(ws As Worksheet, ByVal px As Double, ByVal py As Double) As Shape
    Dim shp As Shape, z As Long
    For Each shp In ws.Shapes
        If IsPic(shp) Then
            If px >= shp.Left And px <= shp.Left + shp.Width And py >= shp.Top And py <= shp.Top + shp.Height Then
                If shp.ZOrderPosition > z Then z = shp.ZOrderPosition: Set CoverPicture = shp
            End If
        End If
    Next shp
End Function

Private Function IsPic(shp As Shape) As Boolean
    IsPic = (shp.Type = msoPicture Or shp.Type = msoLinkedPicture Or shp.Type = msoGroup)
End Function

' grey placeholder picture with a dashed border where a picture is pasted by hand: right-click >
' Change Picture swaps it and keeps its place, size and layer, so the label stays on top
Private Sub AddPlaceholder(ws As Worksheet, ByVal page As Long, ByVal i As Long, ByVal bl As Double, ByVal bt As Double, ByVal bw As Double, ByVal bh As Double, ByVal tg As String)
    Dim sh As Shape
    Set sh = ws.Shapes.AddPicture(PlaceholderFile(), msoFalse, msoTrue, bl, bt, bw, bh)
    With sh
        .Name = SLOT_PREFIX & page & "_" & i
        .Placement = 1
        .AlternativeText = tg
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(150, 150, 150): .Line.Weight = 0.75: .Line.DashStyle = 4
    End With
End Sub

' a 1 x 1 pixel light grey bitmap in the picture folder, stretched to the place
Private Function PlaceholderFile() As String
    Dim b(0 To 57) As Byte, v As Variant, i As Long, fn As Integer, p As String
    p = Environ$("TEMP") & "\Bridge_RTI_Y"
    If Len(Dir(p, vbDirectory)) = 0 Then MkDir p
    p = p & "\yer.bmp"
    v = Array(66, 77, 58, 0, 0, 0, 0, 0, 0, 0, 54, 0, 0, 0, 40, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 24, 0, _
        0, 0, 0, 0, 4, 0, 0, 0, 19, 11, 0, 0, 19, 11, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 245, 245, 245, 0)
    For i = 0 To 57: b(i) = v(i): Next i
    If Len(Dir(p)) > 0 Then Kill p
    fn = FreeFile
    Open p For Binary Access Write As #fn
    Put #fn, 1, b
    Close #fn
    PlaceholderFile = p
End Function

' short label of a place for a rail stress picture pasted by hand (page 3, strips 1-5); onRight =
' the label goes to the right corner, away from the governing element (A1 at the left of the
' picture, as in the owner's layout 2026-11-10); axn = the axis near the governing element
Private Function WinWhat(ByVal nm As String) As String
    WinWhat = "Fren + ivme"
    If Right$(nm, 3) = "_TP" Or Right$(nm, 3) = "_TM" Then WinWhat = "Birle" & ChrW(351) & "ik"
End Function

Private Function SlotText(ByVal i As Long, ByRef onRight As Boolean, ByRef axn As String) As String
    Dim e As Long, stg As String, what As String, cx As Double, cy As Double, trk As Long, bb As String
    bb = "en b" & ChrW(252) & "y" & ChrW(252) & "k "
    Select Case i
        Case 1: e = gTenE: stg = "PostCS": what = "LM71"
        Case 2: e = gTenE: stg = gTenWin: what = WinWhat(stg) & ", " & stg & " (" & bb & ChrW(231) & "ekme)"
        Case 3: e = gCmpE: stg = gCmpWin: what = WinWhat(stg) & ", " & stg & " (" & bb & "bas" & ChrW(305) & "n" & ChrW(231) & ")"
        Case 4: e = gTenE: stg = "TU+": what = "TU+"
        Case Else: e = gCmpE: stg = "TU-": what = "TU-"
    End Select
    ElemPoint e, cx, cy, trk
    axn = AxisNear(cx, cy)        ' the governing rail element is near this axis
    onRight = (FromStart(cx, cy) < 0.5)
    SlotText = what & ", hat " & trk & ", Sax (N/mm" & ChrW(178) & ")"
End Function

' share of the bridge length from the first deck end (an axis with deck only ahead of it) to the
' last one; 1 when the ends are not known (the label then goes left)
Private Function FromStart(ByVal px As Double, ByVal py As Double) As Double
    Dim key As Variant, a As Variant, x0 As Double, y0 As Double, x1 As Double, y1 As Double, s0 As Boolean, s1 As Boolean
    FromStart = 1
    If mDeK Is Nothing Then Exit Function
    For Each key In mDeK.keys
        a = mDeK(key)
        If a(0) = 0 And a(1) > 0 Then s0 = AxisPoint(CStr(key), x0, y0)
        If a(1) = 0 And a(0) > 0 Then s1 = AxisPoint(CStr(key), x1, y1)
    Next key
    If Not (s0 And s1) Then Exit Function
    If Abs(Sta(x1, y1) - Sta(x0, y0)) < 0.001 Then Exit Function
    FromStart = (Sta(px, py) - Sta(x0, y0)) / (Sta(x1, y1) - Sta(x0, y0))
End Function

' label of the axis nearest to the point
Private Function AxisNear(ByVal px As Double, ByVal py As Double) As String
    Dim key As Variant, ax2 As Double, ay2 As Double, dd As Double, bd As Double
    bd = BIG
    If mDeK Is Nothing Then Exit Function
    For Each key In mDeK.keys
        If AxisPoint(CStr(key), ax2, ay2) Then
            dd = (ax2 - px) ^ 2 + (ay2 - py) ^ 2
            If dd < bd Then bd = dd: AxisNear = CStr(key)
        End If
    Next key
End Function

' crop the image (centred) to the shape of the box, then give it the box
Private Sub FitInto(shp As Shape, ByVal bl As Double, ByVal bt As Double, ByVal bw As Double, ByVal bh As Double)
    Dim w0 As Double, h0 As Double, fa As Double, c As Double
    w0 = shp.Width: h0 = shp.Height: fa = bw / bh
    If w0 / h0 > fa Then
        c = (w0 - h0 * fa) / 2
        shp.PictureFormat.CropLeft = c: shp.PictureFormat.CropRight = c
    Else
        c = (h0 - w0 / fa) / 2
        shp.PictureFormat.CropTop = c: shp.PictureFormat.CropBottom = c
    End If
    shp.LockAspectRatio = msoFalse
    shp.Width = bw: shp.Height = bh: shp.Left = bl: shp.Top = bt
    shp.LockAspectRatio = msoTrue
End Sub

' short label in a top corner of a strip (onRight: the right one), on top of its picture
Private Sub AddLabel(ws As Worksheet, ByVal page As Long, ByVal i As Long, ByVal txt As String, ByVal bl As Double, ByVal bt As Double, ByVal bw As Double, ByVal onRight As Boolean, ByVal tg As String)
    Dim tb As Shape
    Set tb = ws.Shapes.AddTextbox(1, bl + 2, bt + 2, 300, 12)
    With tb
        .Name = LBL_PREFIX & page & "_" & i
        .Placement = 1
        .AlternativeText = tg
        .Line.Visible = msoFalse
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Fill.Transparency = 0.2
        With .TextFrame2
            .WordWrap = msoFalse
            .AutoSize = 1
            .MarginLeft = 2: .MarginRight = 2: .MarginTop = 1: .MarginBottom = 1
            .TextRange.Text = txt
            .TextRange.Font.Size = 7
            .TextRange.Font.Name = "Calibri"
            .TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
        End With
        If onRight Then .Left = bl + bw - .Width - 2
    End With
End Sub

' ---- Civil NX state: units, active elements, window ----
' unit system to N, mm for the result pictures; the old record is kept for UnitsBack
Private Function UnitsTo(ByRef old As String) As Boolean
    Dim resp As String, body As String
    If Not Api("GET", "db/UNIT", "", resp) Then Exit Function
    If JStr(resp, "FORCE") = "" Then Exit Function
    old = resp
    body = "{""Assign"":{""1"":{""FORCE"":""N"",""DIST"":""MM"",""HEAT"":" & QJ(JStr(old, "HEAT")) & ",""TEMPER"":" & QJ(JStr(old, "TEMPER")) & "}}}"
    UnitsTo = Api("PUT", "db/UNIT", body, resp)
End Function

Private Sub UnitsBack(ByVal old As String, ByRef rep As String)
    Dim body As String, resp As String, ok As Boolean
    body = "{""Assign"":{""1"":{""FORCE"":" & QJ(JStr(old, "FORCE")) & ",""DIST"":" & QJ(JStr(old, "DIST")) & ",""HEAT"":" & QJ(JStr(old, "HEAT")) & ",""TEMPER"":" & QJ(JStr(old, "TEMPER")) & "}}}"
    ok = Api("PUT", "db/UNIT", body, resp)
    If ok And mPlay = "" Then
        ok = Api("GET", "db/UNIT", "", resp)
        If ok Then ok = (JStr(resp, "FORCE") = JStr(old, "FORCE") And JStr(resp, "DIST") = JStr(old, "DIST"))
    End If
    If Not ok Then rep = rep & vbCrLf & "  ! the unit system was not set back: set it to " & JStr(old, "FORCE") & ", " & JStr(old, "DIST") & " in Civil NX"
End Sub

Private Sub ActiveAll()
    Dim resp As String
    Call Api("POST", "view/ACTIVE", "{""Argument"":{""ACTIVE_MODE"":""All""}}", resp)
End Sub

Private Sub MaximizeCivil()
    Dim hw As LongPtr, buf As String, n As Long
    On Error Resume Next
    hw = GetWindow(GetDesktopWindow(), 5)          ' GW_CHILD: first top-level window
    Do While hw <> 0
        If IsWindowVisible(hw) <> 0 Then
            buf = String$(512, vbNullChar)
            n = GetWindowTextW(hw, StrPtr(buf), 512)
            If n > 0 Then
                If InStr(1, Left$(buf, n), "MIDAS CIVIL NX", vbTextCompare) = 1 Then ShowWindow hw, 3: Exit Sub
            End If
        End If
        hw = GetWindow(hw, 2)                       ' GW_HWNDNEXT
    Loop
End Sub

Private Function ResWidth(ByVal choice As Long) As Long
    Dim v As Variant
    v = Split(RES_W, ",")
    If choice >= 1 And choice <= UBound(v) + 1 Then ResWidth = CLng(v(choice - 1))
End Function

' width and height of a PNG file from its IHDR header
Private Function PngSize(ByVal f As String, ByRef w As Long, ByRef h As Long) As Boolean
    Dim fn As Integer, b(0 To 23) As Byte
    On Error GoTo Bad
    fn = FreeFile
    Open f For Binary Access Read As #fn
    Get #fn, 1, b
    Close #fn
    If b(1) <> 80 Or b(2) <> 78 Or b(3) <> 71 Then Exit Function
    w = ((CLng(b(16)) * 256 + b(17)) * 256 + b(18)) * 256 + b(19)
    h = ((CLng(b(20)) * 256 + b(21)) * 256 + b(22)) * 256 + b(23)
    PngSize = (w > 0 And h > 0)
    Exit Function
Bad:
    On Error Resume Next
    Close #fn
End Function

Private Function Atan2(ByVal y As Double, ByVal x As Double) As Double
    Const PI As Double = 3.14159265358979
    If x > 0 Then
        Atan2 = Atn(y / x)
    ElseIf x < 0 Then
        Atan2 = Atn(y / x) + IIf(y >= 0, PI, -PI)
    Else
        Atan2 = IIf(y > 0, PI / 2, IIf(y < 0, -PI / 2, 0))
    End If
End Function

Private Function QJ(ByVal s As String) As String
    QJ = """" & Replace(s, """", "\""") & """"
End Function

' value of a flat string field of a JSON answer (first occurrence)
Private Function JStr(ByVal s As String, ByVal key As String) As String
    Dim p As Long, q As Long
    p = InStr(1, s, """" & key & """", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = InStr(p + Len(key) + 2, s, """", vbBinaryCompare)
    If p = 0 Then Exit Function
    q = InStr(p + 1, s, """", vbBinaryCompare)
    If q > p Then JStr = Mid$(s, p + 1, q - p - 1)
End Function

' text of a JSON value as it stands in the model, read in one pass: escapes (\\, \/, \u00D6) become letters, then FromUtf8
Private Function JText(ByVal s As String) As String
    Dim p As Long, c As String, o As String
    If InStr(1, s, "\", vbBinaryCompare) = 0 Then JText = FromUtf8(s): Exit Function
    p = 1
    Do While p <= Len(s)
        c = Mid$(s, p, 1)
        If c = "\" Then
            p = p + 1: c = Mid$(s, p, 1)
            Select Case c
                Case "u": c = ChrW$(CLng("&H" & Mid$(s, p + 1, 4))): p = p + 4
                Case "n": c = vbLf
                Case "r": c = vbCr
                Case "t": c = vbTab
            End Select
        End If
        o = o & c: p = p + 1
    Loop
    JText = FromUtf8(o)
End Function

' an answer in UTF-8 whose header names no charset comes out of WinHTTP with one letter per byte (measured 2026-12-28 on a test server): the bytes
' are put together again. Text that is not such bytes stays as it is
Private Function FromUtf8(ByVal s As String) As String
    Dim i As Long, j As Long, n As Long, c As Long, k As Long, o As String
    FromUtf8 = s
    i = 1
    Do While i <= Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c < 128 Then
            n = 0
        ElseIf c >= &HC2 And c <= &HDF Then
            n = 1: c = c And &H1F
        ElseIf c >= &HE0 And c <= &HEF Then
            n = 2: c = c And &HF
        Else
            Exit Function
        End If
        For j = 1 To n
            k = 0
            If i + j <= Len(s) Then k = AscW(Mid$(s, i + j, 1)) And &HFFFF&
            If k < &H80 Or k > &HBF Then Exit Function
            c = c * 64 + (k And &H3F)
        Next j
        o = o & ChrW$(c): i = i + n + 1
    Loop
    FromUtf8 = o
End Function

' pictures without the read: the governing windows and places come from RTI_SONUC (E / F)
Private Function PicturesOnly(ByVal ask As Boolean, ByVal pj As String) As String
    Dim ws As Worksheet, msg As String, stamp As String, cm As String, r As String
    Set ws = ThisWorkbook.Worksheets(OUT_SHEET)
    If Not FromSheet(ws, msg) Then PicturesOnly = "STOPPED: " & msg: Exit Function
    stamp = CStr(ResultBlock().Cells(1, 1).Value)
    cm = JStr(pj, "COMMENT")
    If cm = "" Or InStr(1, stamp, cm, vbTextCompare) = 0 Then
        msg = OUT_SHEET & " was not read from the model open in Civil NX:" & vbCrLf & "  " & OUT_SHEET & " B3: " & IIf(stamp = "", "(no stamp)", stamp) & vbCrLf & "  Civil NX: " & IIf(cm = "", "(no project comment)", cm)
        If Not ask Then PicturesOnly = "STOPPED: " & msg: Exit Function
        If UiMsg(msg & vbCrLf & vbCrLf & "Take the pictures with these windows anyway?", vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE) <> vbYes Then PicturesOnly = "Stopped: nothing was captured.": Exit Function
    End If
    If ask Then
        If UiMsg("Pictures only: 2 model pictures and " & IIf(IsComb(), "the drawn page 3", "5 places for the rail stress pictures") & " go into " & FigName() & ", windows and places from " & OUT_SHEET & " (" & gTenWin & ", " & gCmpWin & ", " & gDbWin & ")." & vbCrLf & _
                 "Civil NX shows each view. Continue?", vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then PicturesOnly = "Stopped: nothing was captured.": Exit Function
    End If
    Set mDeK = DeckEnds()
    If IsComb() Then
        r = ReadPage3(ResultBlock().Cells(3, 3).Value * 1000#, ResultBlock().Cells(4, 3).Value * 1000#)
        If r <> "" Then PicturesOnly = "STOPPED: " & r & vbCrLf & "Nothing was captured.": Exit Function
    End If
    r = Pictures()
    PicturesOnly = IIf(InStr(r, "!") > 0, "Finished with problems: ", "Done: ") & "pictures from the windows in " & OUT_SHEET & "." & vbCrLf & r
End Function

' the governing places written by the last read: rail elements (E5, E6), windows (F5, F6, F7, F11),
' axes (E7, E8, E11)
Private Function FromSheet(ws As Worksheet, ByRef msg As String) As Boolean
    Dim id As Long
    gTenE = 0: gCmpE = 0
    id = CLng(Val(After(CStr(ResultBlock().Cells(3, 4).Value), "eleman ")))
    If elIx.Exists(id) Then gTenE = elIx(id)
    id = CLng(Val(After(CStr(ResultBlock().Cells(4, 4).Value), "eleman ")))
    If elIx.Exists(id) Then gCmpE = elIx(id)
    gTenWin = WinOf(ResultBlock().Cells(3, 5).Value): gCmpWin = WinOf(ResultBlock().Cells(4, 5).Value)
    gDbAx = AxOf(ResultBlock().Cells(5, 4).Value): gDbWin = WinOf(ResultBlock().Cells(5, 5).Value)
    gDhAx = AxOf(ResultBlock().Cells(6, 4).Value)
    gDaAx = AxOf(ResultBlock().Cells(9, 4).Value): gDaWin = WinOf(ResultBlock().Cells(9, 5).Value)
    If gTenE = 0 Or gCmpE = 0 Or gTenWin = "" Or gCmpWin = "" Or gDbAx = "" Then
        msg = OUT_SHEET & " holds no results of this model (E5:F7 empty or other rail elements): run it with " & ChrW(39) & "Oku + resimle" & ChrW(39) & " first. Nothing was captured."
        Exit Function
    End If
    FromSheet = True
End Function

Private Function After(ByVal s As String, ByVal key As String) As String
    Dim p As Long
    p = InStr(1, s, key, vbTextCompare)
    If p > 0 Then After = Mid$(s, p + Len(key))
End Function

' window name of an F cell ('F_SON_P1: pencere maks + ...' -> F_SON_P1)
Private Function WinOf(ByVal v As Variant) As String
    Dim t As String
    t = Trim$(CStr(v))
    If InStr(t, ":") > 0 Then t = Left$(t, InStr(t, ":") - 1)
    WinOf = Trim$(t)
End Function

' axis of an E cell ('Aks P1, sol tabliye ucu' -> P1)
Private Function AxOf(ByVal v As Variant) As String
    Dim t As String, i As Long
    t = After(CStr(v), "Aks ")
    For i = 1 To Len(t)
        If InStr(1, " ,(", Mid$(t, i, 1)) > 0 Then t = Left$(t, i - 1): Exit For
    Next i
    AxOf = Trim$(t)
End Function
