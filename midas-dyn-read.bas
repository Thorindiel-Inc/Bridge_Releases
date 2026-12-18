Attribute VB_Name = "MIDAS_DYN"
Option Explicit
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal h As LongPtr, ByVal c As Long) As LongPtr
Private Declare PtrSafe Function GetDesktopWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal h As LongPtr, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal h As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal h As LongPtr, ByVal n As Long) As Long
' ============================================================================
'  MIDAS_DYN - modal frequencies, EN 1990 Annex A2 traffic-safety / comfort
'  displacements, and the 4 model / mode-shape pictures of the dynamic
'  superstructure model (MIDAS_USTYAPI, Dinamik) into the span's 3<X>_DYN and
'  3<X>_DYN_Y sheets of the main workbook.
'
'  Macro window (MAKROLAR) > MIDAS sonuclari > Ustyapi dinamik sonuclari, or
'  MIDAS_DYN_OKU. Reads the model OPEN in Civil NX through the MAPI; nothing
'  is written to the model. The pictures only change the view (view/CAPTURE)
'  and leave the post-processing view active so later table reads work.
'
'  Span routing:
'    Window field 'span': Otomatik (from db/PJCF 'Hesap Acikligi - n') or 1..6.
'    Finds 3<X>_DYN by its sheet-level M_ZINCIR span index (CF2 = n; fallback
'    3<letter>_DYN) and its companion 3<X>_DYN_Y, and checks the model's
'    bearing-to-bearing length against G_HESAP_ACIKLIK(n).
'
'  Values written (all found by sheet-level M_DYN_* anchors via McAnchor):
'    3<X>_DYN_Y  S38 (M_DYN_N0)      n0  vertical bending frequency (max TRAN-Z %)
'                S70 (M_DYN_NT)      nT  torsion frequency (max ROTN-X %, not the n0 mode)
'                BN8 (M_DYN_DAMGA)   model and run stamp
'    3<X>_DYN    T291:T294 (M_DYN_BUKULME)  d1..d4 deck twist over 3.0 m across
'                                           girder pairs spaced s' (T290), deck end to deck end, worse of LM71 / LM71 - S, +/- CF
'                F317 (M_DYN_DV)     dv  max downward girder |DZ| under LM71
'                F323 (M_DYN_DV_UC)  dv  max |DZ| at deck-end track centres under LM71
'                E359 (M_DYN_DY)     d   max girder |LM71| + |WS-Y + WL + MOVE + CF| DY
'                E363 (M_DYN_RZ)     a   max girder-end |LM71| + |WS-Y + WL + MOVE + CF| RZ
'                E367 (M_DYN_FH)     fh  transverse frequency (max TRAN-Y %)
'                Q433 (M_DYN_KONFOR) d   max downward girder |DZ| under single-track a=1
'                                        (LM71 - a=1; fallback LM71 - S / LM71 when a=1)
'                Z231 (M_DYN_KUTLE)  m   deck mass per metre (kg/m), outside the print area, for
'                                        reading EN 1991-2 Annex F Table F1 / F2: post/TABLE
'                                        MASS_SUMMARY_Z total ('Sum' column) / deck length (first
'                                        to last girder node); label in AA231
'
'  Pictures on 3<X>_DYN_Y (4 shapes across 3 landscape pages, MIDAS_MOD style):
'    Page 1 (M_DYN_SEKIL_1, C29)  left: solid view with supports & point springs
'                                 right: line view with supports & point springs
'    Page 2 (M_DYN_SEKIL_2, C61)  Mode m0 (n0), solid, Md-XYZ contour, scale 1, right legend
'    Page 3 (M_DYN_SEKIL_3, C93)  Mode mT (nT), solid, Md-XYZ contour, scale 1, right legend
'
'  Test / scripted entries:
'    MIDAS_DYN_RUN reportFile [, spanArg] [, islem] [, resW]
'    MIDAS_DYN_RECORD folder [, spanArg] [, withPics] [, resW]
'    MIDAS_DYN_TEST folder [, spanArg] [, withPics] [, resW]
'    MIDAS_DYN_PLAN [spanArg]
'    MIDAS_DYN_PLACETEST imgFolderOrFile [, spanArg]
' ============================================================================

Private Const SCRIPT_ID As String = "midas-dyn-read"
Private Const SCRIPT_VERSION As String = "2026-12-18a"
Private Const SCRIPT_CHANGELOG As String = "2026-12-18a: deck mass per metre (MASS_SUMMARY_Z total / deck length, kg/m) into 3_DYN Z231 (M_DYN_KUTLE) outside the print area, for EN 1991-2 Annex F Table F1 / F2 (owner 2026-12-18); 2026-12-08c: nT never the n0 mode; twist the larger of LM71 and LM71 - S, deck end to deck end (owner 2026-12-10); picked-width pictures 1-2 never narrower than the Civil NX view; stops instead of writing 0 mm on a missing case; Civil NX left in post mode and maximized also after an error; mass columns checked by name; 2026-12-08b: mode-shape pictures with the full right-hand legend; 2026-12-08a: frequencies, Annex A2 displacements and 4 model / mode-shape pictures into the span's 3_DYN and 3_DYN_Y sheets"
Private Const SCRIPT_NEEDS As String = "midas-core"
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 75|MIDAS sonu\u00E7lar\u0131|\u00DCstyap\u0131 dinamik sonu\u00E7lar\u0131|MIDAS_DYN_OKU||Civil NX'te a\u00E7\u0131k \u00FCstyap\u0131 dinamik modelinden frekanslar\u0131, deplasmanlar\u0131 ve 4 model / mod g\u00F6r\u00FCnt\u00FCs\u00FCn\u00FC a\u00E7\u0131kl\u0131\u011F\u0131n 3_DYN / 3_DYN_Y sayfalar\u0131na yazar. Modele bir \u015Fey yazmaz.|islem~\u0130\u015Flem~c~Oku + resimle/Yaln\u0131z resimle/Yaln\u0131z oku;span~A\u00E7\u0131kl\u0131k~c~Otomatik (modelden)/1/2/3/4/5/6;res~\u00C7\u00F6z\u00FCn\u00FCrl\u00FCk (px)~c~Ekran boyutu/4000 px/3000 px/2000 px~islem=1,2

Private Const MSG_TITLE As String = "MIDAS_DYN"
Private Const RES_W As String = "0,4000,3000,2000"
Private Const MAX_SPANS As Long = 6
Private Const CAM_H As Double = 30
Private Const CAM_V As Double = 30
Private Const MODE_SCALE As Double = 1#
Private Const N_COLOR As Long = 12
Private Const WAIT_S As Long = 30
Private Const FILL_PRE As Double = 0.9
Private Const FILL_POST As Double = 0.76
Private Const POST_DEF_W As Long = 2200
Private Const MAX_PX As Long = 8000                 ' largest capture side (as MIDAS_KA_SEKIL)
Private Const FIT_MARGIN As Double = 1.15
Private Const ZOOM_RATE As Double = 0.0203
Private Const TWIST_LEN As Double = 3#
Private Const GAUGE_M As Double = 1.435
Private Const TOL_M As Double = 0.002

Private mRec As String, mPlay As String, mSeq As Long, mPlanLog As String
Private mResW As Long, mAspect As Double, mLastMode As String, mScripted As Boolean
Private mWm As Double, mHm As Double
Private mViewAsp As Double, mResized As Boolean, mNeedPost As Boolean, rMissSt As String, rTwCase As String

' computed values of the current run
Private rMode0 As Long, rModeT As Long, rModeH As Long
Private rN0 As Double, rNT As Double, rFH As Double
Private rD1 As Double, rD2 As Double, rD3 As Double, rD4 As Double, rTwist As Double
Private rDvMid As Double, rDvEnd As Double, rDyLat As Double, rRzLat As Double, rDvComf As Double
Private rComfCase As String, rSpanModel As Double
Private rMassKg As Double, rDeckLen As Double, rMassPerM As Double

' ============================================================================
Public Sub MIDAS_DYN_OKU()
    Dim islem As Long, spanPick As Long, pxW As Long, msg As String
    On Error GoTo Fail
    mRec = "": mPlay = "": mSeq = 0
    islem = UiIdx("islem", 1)
    If islem < 1 Or islem > 3 Then islem = 1
    spanPick = UiIdx("span", 1) - 1
    If spanPick < 0 Or spanPick > MAX_SPANS Then spanPick = 0
    pxW = ResWidth(UiIdx("res", 1))
    msg = RunDyn(islem, spanPick, pxW, True)
    If msg <> "" Then UiMsg msg, IIf(Left$(msg, 4) = "Done", vbInformation, vbExclamation), MSG_TITLE
    Exit Sub
Fail:
    msg = Err.Description          ' kept before RestoreCivil resets Err
    RestoreCivil
    UiMsg "STOPPED: " & msg, vbExclamation, MSG_TITLE
End Sub

' scripted live run without dialogs; summary written to reportFile
Public Sub MIDAS_DYN_RUN(ByVal reportFile As String, Optional ByVal spanArg As Long = 0, Optional ByVal islem As Long = 1, Optional ByVal resW As Long = 0)
    Dim msg As String
    On Error GoTo Fail
    mRec = "": mPlay = "": mSeq = 0
    If islem < 1 Or islem > 3 Then islem = 1
    msg = RunDyn(islem, spanArg, resW, False)
    WriteUtf8 reportFile, msg
    Exit Sub
Fail:
    msg = Err.Description          ' kept before RestoreCivil resets Err
    RestoreCivil
    WriteUtf8 reportFile, "STOPPED: " & msg
End Sub

' live run that saves every db/ and post/TABLE request + answer into folder
Public Function MIDAS_DYN_RECORD(ByVal folder As String, Optional ByVal spanArg As Long = 0, Optional ByVal withPics As Boolean = False, Optional ByVal resW As Long = 0) As String
    On Error GoTo Fail
    MakeDir folder
    mRec = folder: mPlay = "": mSeq = 0
    MIDAS_DYN_RECORD = RunDyn(IIf(withPics, 1, 3), spanArg, resW, False)
    mRec = ""
    Exit Function
Fail:
    mRec = ""
    MIDAS_DYN_RECORD = "STOPPED: " & Err.Description
    RestoreCivil
End Function

' offline replay from a folder saved by MIDAS_DYN_RECORD (no Civil NX calls)
Public Function MIDAS_DYN_TEST(ByVal folder As String, Optional ByVal spanArg As Long = 0, Optional ByVal withPics As Boolean = False, Optional ByVal resW As Long = 0) As String
    On Error GoTo Fail
    mPlay = folder: mRec = "": mSeq = 0
    MIDAS_DYN_TEST = RunDyn(IIf(withPics, 1, 3), spanArg, resW, False)
    mPlay = ""
    Exit Function
Fail:
    mPlay = ""
    MIDAS_DYN_TEST = "STOPPED: " & Err.Description
End Function

' offline check of the span sheets and their 4 picture slots (nothing sent)
Public Function MIDAS_DYN_PLAN(Optional ByVal spanArg As Long = 1) As String
    Dim wsDyn As Worksheet, wsFig As Worksheet, why As String, shps(1 To 4) As Shape, i As Long, s As String
    On Error GoTo Fail
    If spanArg < 1 Or spanArg > MAX_SPANS Then spanArg = 1
    If Not FindSpanSheets(ThisWorkbook, spanArg, wsDyn, wsFig, why) Then MIDAS_DYN_PLAN = why: Exit Function
    If Not LayoutOk(ThisWorkbook, spanArg, wsDyn, wsFig, True, True, why) Then MIDAS_DYN_PLAN = why: Exit Function
    If Not FindFourShapes(wsFig, shps, why) Then MIDAS_DYN_PLAN = why: Exit Function
    s = "PLAN span " & spanArg & ": " & wsDyn.Name & " + " & wsFig.Name
    For i = 1 To 4
        s = s & vbCrLf & "  Slot " & i & ": " & shps(i).Name & " at " & shps(i).TopLeftCell.Address(False, False) & _
            ", " & Format$(shps(i).Width, "0.0") & " x " & Format$(shps(i).Height, "0.0") & " pt"
    Next i
    MIDAS_DYN_PLAN = s
    Exit Function
Fail:
    MIDAS_DYN_PLAN = "STOPPED: " & Err.Description
End Function

' places either 1 image file or 4 named files (cap1_solid.png .. cap4_nT.png in a folder) into 3<X>_DYN_Y
Public Function MIDAS_DYN_PLACETEST(ByVal imgFolderOrFile As String, Optional ByVal spanArg As Long = 1) As String
    Dim wsDyn As Worksheet, wsFig As Worksheet, why As String, shps(1 To 4) As Shape
    Dim files(1 To 4) As String, names As Variant, i As Long, res As String, isDir As Boolean
    On Error GoTo Fail
    If spanArg < 1 Or spanArg > MAX_SPANS Then spanArg = 1
    If Not FindSpanSheets(ThisWorkbook, spanArg, wsDyn, wsFig, why) Then MIDAS_DYN_PLACETEST = why: Exit Function
    If Not FindFourShapes(wsFig, shps, why) Then MIDAS_DYN_PLACETEST = why: Exit Function
    isDir = (Len(Dir$(imgFolderOrFile, vbDirectory)) > 0 And LCase$(Right$(imgFolderOrFile, 4)) <> ".png")
    names = Array("cap1_solid.png", "cap2_wire.png", "cap3_n0.png", "cap4_nT.png")
    For i = 1 To 4
        If isDir Then files(i) = imgFolderOrFile & "\" & CStr(names(i - 1)) Else files(i) = imgFolderOrFile
        If Len(Dir$(files(i))) = 0 Then MIDAS_DYN_PLACETEST = "STOPPED: missing image " & files(i): Exit Function
    Next i
    For i = 1 To 4
        res = ReplacePicture(shps(i), files(i))
        If res <> "" Then MIDAS_DYN_PLACETEST = "Slot " & i & ": " & res: Exit Function
    Next i
    MIDAS_DYN_PLACETEST = "placed 4 in " & wsFig.Name
    Exit Function
Fail:
    MIDAS_DYN_PLACETEST = "STOPPED: " & Err.Description
End Function

' ============================================================================
'  MAIN FLOW
' ============================================================================
Private Function RunDyn(ByVal islem As Long, ByVal spanArg As Long, ByVal pxW As Long, ByVal ask As Boolean) As String
    Dim wb As Workbook, pj As String, tag As String, pjSpan As Long, spanNo As Long
    Dim needRead As Boolean, needPics As Boolean, why As String
    Dim wsDyn As Worksheet, wsFig As Worksheet, lcSpan As Double, sPrimeM As Double
    Dim nodes As Object, eigResp As String, picsRep As String, w206Txt As String, okPics As Boolean

    Set wb = ThisWorkbook
    mScripted = Not ask
    mResW = pxW: mAspect = 0: mLastMode = "": mPlanLog = ""
    mViewAsp = 0: mResized = False: mNeedPost = False: rMissSt = ""
    needRead = (islem <> 2)
    needPics = (islem <> 3)

    If mPlay = "" Then
        If Not McGetKey(wb, ask And mRec = "", MSG_TITLE) Then
            RunDyn = "STOPPED: no MAPI key: nothing was read."
            Exit Function
        End If
    End If

    Logp "Civil NX: model check"
    If Not Api("GET", "db/PJCF", "", pj) Then
        RunDyn = "STOPPED: Civil NX does not answer (is it open, is the MAPI connected?). " & Left$(pj, 200)
        Exit Function
    End If
    tag = ModelTag(pj)
    pjSpan = ParsePjcfSpan(pj)

    If InStr(1, pj, " DYNAMIC", vbTextCompare) = 0 Then
        If Not ask Then
            RunDyn = "STOPPED: the model open in Civil NX (" & tag & ") is not a MIDAS_USTYAPI DYNAMIC model."
            Exit Function
        End If
        If UiMsg("The model open in Civil NX (" & tag & ") is not marked DYNAMIC." & vbCrLf & vbCrLf & _
                 "Continue anyway?", vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE) <> vbYes Then
            RunDyn = ""
            Exit Function
        End If
    End If

    If spanArg > 0 Then
        spanNo = spanArg
        If pjSpan > 0 And pjSpan <> spanNo Then
            If Not ask Then
                RunDyn = "STOPPED: model is Hesap Acikligi - " & pjSpan & ", but span " & spanNo & " was requested."
                Exit Function
            End If
            If UiMsg("The open model is Hesap Acikligi - " & pjSpan & ", while you selected span " & spanNo & "." & vbCrLf & vbCrLf & _
                     "Write to span " & spanNo & " anyway?", vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE) <> vbYes Then
                RunDyn = ""
                Exit Function
            End If
        End If
    ElseIf pjSpan > 0 Then
        spanNo = pjSpan
    Else
        spanNo = OnlyFilledSpan(wb)
        If spanNo = 0 Or Not ask Then
            RunDyn = "STOPPED: db/PJCF does not name 'Hesap Acikligi - n' (" & tag & "); select the span (1..6) in the window."
            Exit Function
        End If
        If UiMsg("db/PJCF does not name 'Hesap Acikligi - n' (" & tag & ")." & vbCrLf & _
                 "Use filled span " & spanNo & "?", vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then
            RunDyn = ""
            Exit Function
        End If
    End If

    If Not FindSpanSheets(wb, spanNo, wsDyn, wsFig, why) Then RunDyn = why: Exit Function
    If Not LayoutOk(wb, spanNo, wsDyn, wsFig, needRead, needPics, why) Then RunDyn = why: Exit Function
    lcSpan = Num(NmRange(wb, "G_HESAP_ACIKLIK").Cells(spanNo).Value, "G_HESAP_ACIKLIK span " & spanNo)

    If ask Then
        If UiMsg("Model: " & tag & vbCrLf & _
                 "Target span " & spanNo & " (L = " & Format$(lcSpan, "0.##") & " m): " & wsDyn.Name & " + " & wsFig.Name & vbCrLf & _
                 IIf(needRead, "- Frequencies (n0, nT, fh) and EN 1990 Annex A2 displacements will be written." & vbCrLf, "") & _
                 IIf(needPics, "- 4 views will be captured into " & wsFig.Name & " (" & IIf(mResW > 0, mResW & " px wide; Civil NX window resized per capture and maximized after", "at screen size; Civil NX window resized for the 2 mode-shape pictures and maximized after") & ")." & vbCrLf, "") & _
                 vbCrLf & "Continue?", vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then
            RunDyn = ""
            Exit Function
        End If
    End If

    Prog 10, "Reading eigenvalue modes"
    eigResp = ReadEigenTable()
    PickEigenModes eigResp

    Prog 25, "Reading nodes"
    Set nodes = TableObj("NODE")
    If nodes Is Nothing Then Err.Raise vbObjectError + 10, , "Could not read db/NODE from Civil NX."

    If needRead Then
        sPrimeM = Num(McAnchor(wsDyn, "M_DYN_BUKULME", "T291:T294", True).Cells(1, 1).Offset(-1, 0).Value, wsDyn.Name & " s'") / 1000#
        Prog 40, "Reading elements, supports and displacements"
        ComputeDisplacements wb, spanNo, lcSpan, sPrimeM, nodes, ask
        Prog 60, "Reading the mass summary"
        ReadMassPerMetre
        Prog 65, "Writing values to " & wsDyn.Name & " and " & wsFig.Name
        WriteValues wsDyn, wsFig, tag
    End If

    okPics = True
    If needPics Then
        picsRep = CaptureFour(wsFig, nodes, okPics)
        If mPlay <> "" Then WriteUtf8 mPlay & "\picture_plan.txt", Mid$(mPlanLog, 2)
    End If

    Prog 100, "Done"
    w206Txt = CheckRatioNote()
    If needRead And needPics Then
        RunDyn = IIf(okPics, "Done: ", "Finished with problems: ") & "span " & spanNo & " (" & wsDyn.Name & " + " & wsFig.Name & ")." & vbCrLf & _
                 ValueSummary() & w206Txt & vbCrLf & "  Pictures: " & picsRep
    ElseIf needRead Then
        RunDyn = "Done: span " & spanNo & " (" & wsDyn.Name & " + " & wsFig.Name & ")." & vbCrLf & ValueSummary() & w206Txt
    Else
        RunDyn = IIf(okPics, "Done: ", "Finished with problems: ") & picsRep
    End If
End Function

Private Function ValueSummary() As String
    ValueSummary = "  n0 = " & Format$(rN0, "0.0000") & " Hz (Mode " & rMode0 & "), nT = " & Format$(rNT, "0.0000") & " Hz (Mode " & rModeT & "), fh = " & Format$(rFH, "0.0000") & " Hz (Mode " & rModeH & ")" & vbCrLf & _
                   "  Twist t = " & Format$(rTwist, "0.000") & " mm/3m, " & rTwCase & " (d1..d4 = " & Format$(rD1, "0.000") & ", " & Format$(rD2, "0.000") & ", " & Format$(rD3, "0.000") & ", " & Format$(rD4, "0.000") & " mm)" & vbCrLf & _
                   "  dv = " & Format$(rDvMid, "0.00") & " mm, end dv = " & Format$(rDvEnd, "0.000") & " mm, lateral d = " & Format$(rDyLat, "0.00") & " mm, end a = " & Format$(rRzLat, "0.000000") & " rad" & vbCrLf & _
                   "  Comfort d (" & rComfCase & ") = " & Format$(rDvComf, "0.00") & " mm" & vbCrLf & _
                   "  Deck mass m = " & Format$(rMassPerM, "#,##0") & " kg/m (" & Format$(rMassKg, "#,##0") & " kg / deck " & Format$(rDeckLen, "0.###") & " m)" & _
                   IIf(rMissSt <> "", vbCrLf & "  ! Not in the model, left out of lateral d and end a: " & Mid$(rMissSt, 3), "")
End Function

Private Function CheckRatioNote() As String
    If rN0 <= 0 Then Exit Function
    If rNT <= 1.2 * rN0 Then
        CheckRatioNote = vbCrLf & "  ! Note: nT / n0 = " & Format$(rNT / rN0, "0.000") & " <= 1.2 (EN 1991-2 Annex F criterion nT > 1.2 n0 is not satisfied)."
    End If
End Function

' ============================================================================
'  SPAN SHEETS & LAYOUT CHECKS
' ============================================================================
Private Function ParsePjcfSpan(ByVal pj As String) As Long
    Dim p As Long, v As Long
    p = InStr(1, pj, "Hesap Acikligi -", vbTextCompare)
    If p = 0 Then Exit Function
    v = CLng(Val(Mid$(pj, p + 16)))
    If v >= 1 And v <= MAX_SPANS Then ParsePjcfSpan = v
End Function

Private Function OnlyFilledSpan(wb As Workbook) As Long
    Dim r As Range, i As Long, hit As Long, cnt As Long, v As Variant
    On Error Resume Next
    Set r = wb.Names("G_HESAP_ACIKLIK").RefersToRange
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    For i = 1 To MAX_SPANS
        If i > r.Cells.Count Then Exit For
        v = r.Cells(i).Value
        If Not IsError(v) And Not IsEmpty(v) And IsNumeric(v) Then
            If CDbl(v) > 0 Then cnt = cnt + 1: hit = i
        End If
    Next i
    If cnt = 1 Then OnlyFilledSpan = hit
End Function

Private Function FindSpanSheets(wb As Workbook, ByVal spanNo As Long, ByRef wsDyn As Worksheet, ByRef wsFig As Worksheet, ByRef why As String) As Boolean
    Dim ws As Worksheet, idx As Long, fallback As String
    Set wsDyn = Nothing: Set wsFig = Nothing
    For Each ws In wb.Worksheets
        If UCase$(Right$(ws.Name, 4)) = "_DYN" Then
            On Error Resume Next
            idx = CLng(NumOr0(McAnchor(ws, "M_ZINCIR", "CF2:CI2", True).Cells(1, 1).Value))
            On Error GoTo 0
            If idx = spanNo Then Set wsDyn = ws: Exit For
        End If
    Next ws
    If wsDyn Is Nothing Then
        fallback = "3" & Chr$(64 + spanNo) & "_DYN"
        Set wsDyn = SheetOrNothing(wb, fallback)
    End If
    If wsDyn Is Nothing Then
        why = "STOPPED: span " & spanNo & " has no 3" & Chr$(64 + spanNo) & "_DYN sheet in this workbook (run 'Aciklik bolumlerini guncelle' first)."
        Exit Function
    End If
    Set wsFig = SheetOrNothing(wb, wsDyn.Name & "_Y")
    If wsFig Is Nothing Then Set wsFig = SheetOrNothing(wb, wsDyn.Name & "_YATAY")
    If wsFig Is Nothing Then
        why = "STOPPED: companion figure sheet " & wsDyn.Name & "_Y was not found."
        Exit Function
    End If
    FindSpanSheets = True
End Function

Private Function LayoutOk(wb As Workbook, ByVal spanNo As Long, wsDyn As Worksheet, wsFig As Worksheet, ByVal needRead As Boolean, ByVal needPics As Boolean, ByRef why As String) As Boolean
    Dim rSpan As Range, v As Variant, bad As String
    Dim cN0 As Range, cNT As Range, cTw As Range, cDv As Range, cDvU As Range, cDy As Range, cRz As Range, cFh As Range, cKf As Range, cKt As Range
    Dim shps(1 To 4) As Shape

    On Error Resume Next
    Set rSpan = wb.Names("G_HESAP_ACIKLIK").RefersToRange
    On Error GoTo 0
    If rSpan Is Nothing Then why = "STOPPED: name G_HESAP_ACIKLIK is missing.": Exit Function
    v = rSpan.Cells(spanNo).Value
    If IsError(v) Or IsEmpty(v) Or Not IsNumeric(v) Then
        why = "STOPPED: G_HESAP_ACIKLIK span " & spanNo & " is empty."
        Exit Function
    End If
    If CDbl(v) <= 0 Then
        why = "STOPPED: G_HESAP_ACIKLIK span " & spanNo & " must be > 0."
        Exit Function
    End If

    If needRead Then
        Set cN0 = McAnchor(wsFig, "M_DYN_N0", "S38", True)
        Set cNT = McAnchor(wsFig, "M_DYN_NT", "S70", True)
        If LCase$(Trim$(CStr(cN0.Offset(0, -2).Value))) <> "n0" Then bad = bad & " " & wsFig.Name & "!" & cN0.Address(False, False) & "(n0)"
        If LCase$(Trim$(CStr(cNT.Offset(0, -2).Value))) <> "nt" Then bad = bad & " " & wsFig.Name & "!" & cNT.Address(False, False) & "(nT)"

        Set cTw = McAnchor(wsDyn, "M_DYN_BUKULME", "T291:T294", True)
        If cTw.Rows.Count <> 4 Or LCase$(Trim$(CStr(cTw.Cells(1, 1).Offset(0, -1).Value))) <> "d1" Or _
           LCase$(Trim$(CStr(cTw.Cells(4, 1).Offset(0, -1).Value))) <> "d4" Then
            bad = bad & " " & wsDyn.Name & "!" & cTw.Address(False, False) & "(d1..d4)"
        ElseIf NumOr0(cTw.Cells(1, 1).Offset(-1, 0).Value) <= 0 Then
            bad = bad & " " & wsDyn.Name & " s'<=0"
        End If

        Set cDv = McAnchor(wsDyn, "M_DYN_DV", "F317", True)
        Set cDvU = McAnchor(wsDyn, "M_DYN_DV_UC", "F323", True)
        Set cDy = McAnchor(wsDyn, "M_DYN_DY", "E359", True)
        Set cRz = McAnchor(wsDyn, "M_DYN_RZ", "E363", True)
        Set cFh = McAnchor(wsDyn, "M_DYN_FH", "E367", True)
        Set cKf = McAnchor(wsDyn, "M_DYN_KONFOR", "Q433", True)

        If LCase$(Trim$(CStr(cDv.Offset(0, -2).Value))) <> "dv" Then bad = bad & " " & cDv.Address(False, False) & "(dv)"
        If LCase$(Trim$(CStr(cDvU.Offset(0, -2).Value))) <> "dv" Then bad = bad & " " & cDvU.Address(False, False) & "(dv_uc)"
        If LCase$(Trim$(CStr(cDy.Offset(0, -2).Value))) <> "d" Then bad = bad & " " & cDy.Address(False, False) & "(d)"
        If LCase$(Trim$(CStr(cRz.Offset(0, -2).Value))) <> "a" Then bad = bad & " " & cRz.Address(False, False) & "(a)"
        If LCase$(Trim$(CStr(cFh.Offset(0, -2).Value))) <> "fh" Then bad = bad & " " & cFh.Address(False, False) & "(fh)"
        If Trim$(CStr(cKf.Offset(0, -1).Value)) <> "/" Then bad = bad & " " & cKf.Address(False, False) & "(L/d)"
        Set cKt = McAnchor(wsDyn, "M_DYN_KUTLE", "Z231", True)
        If cKt.Cells.Count <> 1 Or cKt.HasFormula Then
            bad = bad & " " & cKt.Address(False, False) & "(m kg/m: one value cell)"
        ElseIf Not IsEmpty(cKt.Value) And Not IsNumeric(cKt.Value) Then
            bad = bad & " " & cKt.Address(False, False) & "(m kg/m: holds text)"
        End If

        If bad <> "" Then
            why = "STOPPED: unexpected cell layout (" & Mid$(bad, 2) & "). Nothing was written."
            Exit Function
        End If
    End If

    If needPics Then
        If Not FindFourShapes(wsFig, shps, why) Then Exit Function
    End If

    LayoutOk = True
End Function

' ============================================================================
'  EIGENVALUE MODES (n0, nT, fh)
' ============================================================================
Private Function ReadEigenTable() As String
    Dim base As String, body As String, resp As String, sw As String, pf As String
    base = """TABLE_NAME"":""E"",""TABLE_TYPE"":""EIGENVALUEMODE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Fixed"",""PLACE"":6}"
    body = "{""Argument"":{" & base & ",""NODE_ELEMS"":{""KEYS"":[1]}}}"
    If Api("POST", "post/TABLE", body, resp) Then
        If SubStart(resp, "EIGENVALUE ANALYSIS") > 0 Then ReadEigenTable = resp: Exit Function
    ElseIf mPlay = "" And InStr(1, resp, "no analysis result", vbTextCompare) > 0 Then
        ' Civil NX 2027 v1.1 refuses post/TABLE while its view is in pre mode; switch to post and retry
        pf = Environ$("TEMP") & "\Bridge_DYN_Y"
        MakeDir pf
        Call Api("POST", "view/CAPTURE", "{""Argument"":{""EXPORT_PATH"":""" & PathJ(pf & "\_post.png") & """,""SET_MODE"":""post"",""SET_HIDDEN"":true}}", sw)
        If Api("POST", "post/TABLE", body, resp) Then
            If SubStart(resp, "EIGENVALUE ANALYSIS") > 0 Then ReadEigenTable = resp: Exit Function
        End If
    End If
    body = "{""Argument"":{" & base & ",""NODE_ELEMS"":{""KEYS"":[" & FirstNodeKey() & "]}}}"
    If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 11, , "No eigenvalue results (has the dynamic model been analysed?). " & Left$(resp, 250)
    If SubStart(resp, "EIGENVALUE ANALYSIS") = 0 Then Err.Raise vbObjectError + 11, , "Eigenvalue answer has no EIGENVALUE ANALYSIS sub-table."
    ReadEigenTable = resp
End Function

Private Sub PickEigenModes(ByVal resp As String)
    Dim eig As Variant, pct As Variant, n As Long, i As Long
    Dim bZ As Long, bRX As Long, bY As Long
    eig = SubData(resp, "EIGENVALUE ANALYSIS", 5)
    pct = SubData(resp, "MODAL PARTICIPATION MASSES PRINTOUT (1)", 13)
    If IsEmpty(eig) Or IsEmpty(pct) Then Err.Raise vbObjectError + 12, , "Eigenvalue or modal participation mass table is missing."
    CheckMassHead resp
    n = UBound(eig)
    If UBound(pct) < n Then n = UBound(pct)
    If n < 2 Then Err.Raise vbObjectError + 12, , "Dynamic model has fewer than 2 modes."
    bZ = 1: bY = 1
    For i = 2 To n
        If pct(i)(6) > pct(bZ)(6) Then bZ = i     ' col 6 = TRAN-ZMASS(%)
        If pct(i)(4) > pct(bY)(4) Then bY = i     ' col 4 = TRAN-YMASS(%)
    Next i
    ' nT: largest ROTN-X share, never the n0 mode (owner 2026-12-10: ROTN-X about the origin also loads bending)
    bRX = IIf(bZ = 1, 2, 1)
    For i = 1 To n
        If i <> bZ Then
            If pct(i)(8) > pct(bRX)(8) Then bRX = i   ' col 8 = ROTN-XMASS(%)
        End If
    Next i
    rMode0 = CLng(eig(bZ)(1)): rN0 = Round(eig(bZ)(3), 6)
    rModeT = CLng(eig(bRX)(1)): rNT = Round(eig(bRX)(3), 6)
    rModeH = CLng(eig(bY)(1)): rFH = Round(eig(bY)(3), 6)
End Sub

' ============================================================================
'  DECK MASS PER METRE (EN 1991-2 Annex F Table F1 / F2)
' ============================================================================
' Total mass of the model = sum of the 'Sum' column of MASS_SUMMARY_Z (nodal + load-to-mass
' + structure mass per node). Mass comes in force / acceleration units of the table: kN with
' m gives kN.s2/m = t, so kg = value x (force unit in N) / (length unit in m).
' Divided by the deck length (first to last girder node, set in ComputeDisplacements).
Private Sub ReadMassPerMetre()
    Dim body As String, resp As String, p As Long, q As Long, root As Object
    Dim head As Variant, data As Variant, j As Long, r As Long, iSum As Long, iNode As Long
    Dim tot As Double, nRow As Long, fN As Double, dM As Double, uF As String, uD As String
    body = "{""Argument"":{""TABLE_NAME"":""MASS_Z"",""TABLE_TYPE"":""MASS_SUMMARY_Z"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Fixed"",""PLACE"":6}}}"
    If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z could not be read. " & Left$(resp, 250)
    p = SubStart(resp, "MASS_Z")
    If p > 0 Then q = MatchBrace(resp, p)
    If p = 0 Or q = 0 Then Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z answer has no MASS_Z table. " & Left$(resp, 250)
    Set root = ParseJson(Mid$(resp, p, q - p + 1))
    If root Is Nothing Then Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z answer could not be parsed."
    If Not root.Exists("HEAD") Or Not root.Exists("DATA") Then Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z answer has no HEAD / DATA."
    head = root("HEAD"): data = root("DATA")
    If IsEmpty(head) Or IsEmpty(data) Then Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z is empty (no mass in the model?)."
    For j = 1 To UBound(head)
        Select Case LCase$(Trim$(CStr(head(j))))
            Case "sum": iSum = j
            Case "node": iNode = j
        End Select
    Next j
    If iSum = 0 Or iNode = 0 Then Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z has no 'Node' / 'Sum' column."
    For r = 1 To UBound(data)
        If IsNumeric(CStr(data(r)(iNode))) Then        ' node rows only; a total row, if any, is left out
            tot = tot + Val(CStr(data(r)(iSum)))
            nRow = nRow + 1
        End If
    Next r
    If nRow = 0 Or tot <= 0 Then Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z total is zero (" & nRow & " node rows)."

    If Not root.Exists("FORCE") Or Not root.Exists("DIST") Then Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z answer has no unit keys (FORCE / DIST)."
    uF = UCase$(Trim$(CStr(root("FORCE"))))
    uD = UCase$(Trim$(CStr(root("DIST"))))
    Select Case uF
        Case "N": fN = 1#
        Case "KN": fN = 1000#
        Case "KGF": fN = 9.80665
        Case "TONF": fN = 9806.65
        Case Else: Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z force unit '" & uF & "' is not handled."
    End Select
    Select Case uD
        Case "M": dM = 1#
        Case "CM": dM = 0.01
        Case "MM": dM = 0.001
        Case Else: Err.Raise vbObjectError + 14, , "MASS_SUMMARY_Z length unit '" & uD & "' is not handled."
    End Select
    If rDeckLen <= 0 Then Err.Raise vbObjectError + 14, , "Deck length is unknown (girder nodes not read)."
    rMassKg = tot * fN / dM
    rMassPerM = rMassKg / rDeckLen
End Sub

Private Function SubData(ByVal resp As String, ByVal prefix As String, ByVal nCols As Long) As Variant
    Dim p As Long, q As Long, root As Object, head As Variant, data As Variant
    Dim rows() As Variant, r As Long, j As Long, row() As Double
    p = SubStart(resp, prefix)
    If p = 0 Then Exit Function
    q = MatchBrace(resp, p)
    If q = 0 Then Exit Function
    Set root = ParseJson(Mid$(resp, p, q - p + 1))
    If root Is Nothing Then Exit Function
    If Not root.Exists("HEAD") Or Not root.Exists("DATA") Then Exit Function
    head = root("HEAD"): data = root("DATA")
    If IsEmpty(data) Then Exit Function
    If UBound(head) < nCols Then Err.Raise vbObjectError + 13, , prefix & ": expected " & nCols & " columns, got " & UBound(head) & "."
    ReDim rows(1 To UBound(data))
    For r = 1 To UBound(data)
        ReDim row(1 To nCols)
        For j = 1 To nCols
            row(j) = Val(CStr(data(r)(j)))
        Next j
        rows(r) = row
    Next r
    SubData = rows
End Function

Private Function SubStart(ByVal resp As String, ByVal prefix As String) As Long
    Dim p As Long, q As Long
    p = InStr(1, resp, """" & prefix, vbBinaryCompare)
    If p = 0 Then Exit Function
    q = InStr(p + 1, resp, """:", vbBinaryCompare)
    If q = 0 Then Exit Function
    q = q + 2
    Do While q <= Len(resp) And (Mid$(resp, q, 1) = " " Or Mid$(resp, q, 1) = vbCr Or Mid$(resp, q, 1) = vbLf Or Mid$(resp, q, 1) = vbTab)
        q = q + 1
    Loop
    If Mid$(resp, q, 1) = "{" Then SubStart = q
End Function

Private Function MatchBrace(ByRef s As String, ByVal p As Long) As Long
    Dim depth As Long, i As Long, ch As String, inStr_ As Boolean
    For i = p To Len(s)
        ch = Mid$(s, i, 1)
        If inStr_ Then
            If ch = "\" Then
                i = i + 1
            ElseIf ch = """" Then
                inStr_ = False
            End If
        Else
            Select Case ch
                Case """": inStr_ = True
                Case "{": depth = depth + 1
                Case "}"
                    depth = depth - 1
                    If depth = 0 Then MatchBrace = i: Exit Function
            End Select
        End If
    Next i
End Function

' ============================================================================
'  DISPLACEMENTS (d1..d4, dv, end dv, dy, rz, comfort d)
' ============================================================================
Private Sub ComputeDisplacements(wb As Workbook, ByVal spanNo As Long, ByVal lcWorkbook As Double, ByVal sPrimeM As Double, nodes As Object, ByVal ask As Boolean)
    Dim elems As Object, sects As Object, cons As Object, stld As Object, mvCases As Object
    Dim compSect As Object, gNodes As Object, gYDict As Object, gXDict As Object, brgXDict As Object
    Dim k As Variant, rec As Object, nds As Variant, ni As Long, nj As Long
    Dim xi As Double, yi As Double, zi As Double, xj As Double, yj As Double, zj As Double
    Dim gYs As Variant, gXs As Variant, brgXs As Variant, nGird As Long, xMin As Double, xMax As Double, xBrg1 As Double, xBrg2 As Double
    Dim trYs() As Double, nTr As Long, endTrkNodes As Collection, keyList As String, qNodes As Object
    Dim stNames As Object, lcReq As String, lm As String, alphaVal As Double
    Dim dispResp As String, dMap As Object, miss As String, twCases As String, tc As Variant
    Dim i As Long, j As Long, j2 As Long, nd As Long, sgModel As Double, gStep As Long
    Dim profX() As Variant, profLm() As Variant, profCf() As Variant
    Dim candDict As Object, candXs As Variant, xa As Double, xb As Double, cfSign As Double
    Dim da1 As Double, da2 As Double, db1 As Double, db2 As Double, d1 As Double, d2 As Double, d3 As Double, d4 As Double, tVal As Double
    Dim dyLm As Double, dySt As Double, rzLm As Double, rzSt As Double, xVal As Double

    Set elems = TableObj("ELEM")
    Set sects = TableObj("SECT")
    Set cons = TableObj("CONS")
    Set stld = TableObj("STLD")
    Set mvCases = MovingCaseDict()
    If elems Is Nothing Or sects Is Nothing Then Err.Raise vbObjectError + 20, , "Could not read db/ELEM or db/SECT from Civil NX."

    Set compSect = CreateObject("Scripting.Dictionary")
    For Each k In sects.keys
        Set rec = sects(k)
        If rec.Exists("SECTTYPE") Then
            If UCase$(CStr(rec("SECTTYPE"))) = "COMPOSITE" Then compSect(CStr(k)) = 1
        End If
    Next k
    If compSect.Count = 0 Then Err.Raise vbObjectError + 21, , "Model has no COMPOSITE girder sections - is this a MIDAS_USTYAPI model?"

    Set gNodes = CreateObject("Scripting.Dictionary")
    Set gYDict = CreateObject("Scripting.Dictionary")
    Set gXDict = CreateObject("Scripting.Dictionary")
    For Each k In elems.keys
        Set rec = elems(k)
        If compSect.Exists(CStr(rec("SECT"))) Then
            nds = rec("NODE")
            ni = CLng(nds(1)): nj = CLng(nds(2))
            If nodes.Exists(CStr(ni)) And nodes.Exists(CStr(nj)) Then
                zi = CDbl(nodes(CStr(ni))("Z")): zj = CDbl(nodes(CStr(nj))("Z"))
                If Abs(zi) < TOL_M And Abs(zj) < TOL_M Then
                    xi = CDbl(nodes(CStr(ni))("X")): yi = CDbl(nodes(CStr(ni))("Y"))
                    xj = CDbl(nodes(CStr(nj))("X")): yj = CDbl(nodes(CStr(nj))("Y"))
                    gNodes(CStr(ni)) = Array(xi, yi)
                    gNodes(CStr(nj)) = Array(xj, yj)
                    AddUniqueCoord gYDict, yi
                    AddUniqueCoord gXDict, xi
                    AddUniqueCoord gXDict, xj
                End If
            End If
        End If
    Next k
    If gNodes.Count < 4 Or gYDict.Count < 2 Then Err.Raise vbObjectError + 22, , "Could not identify girder nodes at Z = 0."

    gYs = SortDoubleDict(gYDict)
    gXs = SortDoubleDict(gXDict)
    nGird = UBound(gYs)
    xMin = gXs(1): xMax = gXs(UBound(gXs))
    rDeckLen = xMax - xMin

    Set brgXDict = CreateObject("Scripting.Dictionary")
    If Not cons Is Nothing Then
        For Each k In cons.keys
            If gNodes.Exists(CStr(k)) Then AddUniqueCoord brgXDict, CDbl(gNodes(CStr(k))(0))
        Next k
    End If
    If brgXDict.Count >= 2 Then
        brgXs = SortDoubleDict(brgXDict)
        xBrg1 = brgXs(1): xBrg2 = brgXs(UBound(brgXs))
    Else
        Dim sarkM As Double
        sarkM = Num(NmRange(wb, "G_SARKIKLIK").Cells(1).Value, "G_SARKIKLIK") / 100#
        xBrg1 = xMin + sarkM: xBrg2 = xMax - sarkM
    End If
    rSpanModel = xBrg2 - xBrg1
    If Abs(rSpanModel - lcWorkbook) > 0.05 Then
        If Not ask Then
            Err.Raise vbObjectError + 23, , "Model span (" & Format$(rSpanModel, "0.###") & " m) differs from G_HESAP_ACIKLIK span " & spanNo & " (" & Format$(lcWorkbook, "0.###") & " m)."
        End If
        If UiMsg("The open model's bearing span is " & Format$(rSpanModel, "0.###") & " m, while span " & spanNo & " in INPUT is " & Format$(lcWorkbook, "0.###") & " m." & vbCrLf & vbCrLf & _
                 "Continue anyway?", vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE) <> vbYes Then
            Err.Raise vbObjectError + 23, , "Cancelled by user (span mismatch)."
        End If
    End If

    ReadTrackYs wb, spanNo, nGird, trYs, nTr
    Set endTrkNodes = New Collection
    Set qNodes = CreateObject("Scripting.Dictionary")
    For Each k In gNodes.keys
        qNodes(CStr(k)) = 1
    Next k
    For Each k In nodes.keys
        Set rec = nodes(k)
        If Abs(CDbl(rec("Z"))) < TOL_M Then
            xi = CDbl(rec("X")): yi = CDbl(rec("Y"))
            If Abs(xi - xMin) < TOL_M Or Abs(xi - xMax) < TOL_M Then
                For i = 1 To nTr
                    If Abs(yi - trYs(i)) < TOL_M Then
                        endTrkNodes.Add CLng(k)
                        qNodes(CStr(k)) = 1
                        Exit For
                    End If
                Next i
            End If
        End If
    Next k
    If endTrkNodes.Count = 0 Then Err.Raise vbObjectError + 24, , "No track-centre nodes found at deck ends X = " & Format$(xMin, "0.###") & " / " & Format$(xMax, "0.###") & " m."

    lm = LmName()
    If Not mvCases.Exists(UCase$(lm)) Then Err.Raise vbObjectError + 25, , "Model has no moving-load case '" & lm & "'."
    alphaVal = ReadAlpha(wb)
    If mvCases.Exists(UCase$(lm & " - a=1")) Then
        rComfCase = CStr(mvCases(UCase$(lm & " - a=1")))
    ElseIf Abs(alphaVal - 1#) < 0.00001 And mvCases.Exists(UCase$(lm & " - S")) Then
        rComfCase = CStr(mvCases(UCase$(lm & " - S")))
    ElseIf Abs(alphaVal - 1#) < 0.00001 And nTr = 1 Then
        rComfCase = CStr(mvCases(UCase$(lm)))
    Else
        Err.Raise vbObjectError + 25, , "Model has no '" & lm & " - a=1' case for passenger comfort (rebuild with MIDAS_USTYAPI)."
    End If

    Set stNames = CreateObject("Scripting.Dictionary")
    If Not stld Is Nothing Then
        For Each k In stld.keys
            If stld(k).Exists("NAME") Then stNames(UCase$(CStr(stld(k)("NAME")))) = CStr(stld(k)("NAME"))
        Next k
    End If

    lcReq = QS(lm & "(MV:max)") & "," & QS(lm & "(MV:min)")
    If UCase$(rComfCase) <> UCase$(lm) Then lcReq = lcReq & "," & QS(rComfCase & "(MV:min)")
    ' twist also under the one-track case when the model has it (owner 2026-12-10)
    twCases = lm
    If mvCases.Exists(UCase$(lm & " - S")) Then
        twCases = twCases & "|" & CStr(mvCases(UCase$(lm & " - S")))
        If UCase$(CStr(mvCases(UCase$(lm & " - S")))) <> UCase$(rComfCase) Then lcReq = lcReq & "," & QS(CStr(mvCases(UCase$(lm & " - S"))) & "(MV:min)")
    End If
    For Each k In Array("CF", "WS-Y", "WL", "MOVE")
        If stNames.Exists(CStr(k)) Then lcReq = lcReq & "," & QS(CStr(stNames(CStr(k))) & "(ST)")
    Next k

    For Each k In qNodes.keys
        keyList = keyList & IIf(keyList = "", "", ",") & CStr(k)
    Next k

    If Not Api("POST", "post/TABLE", "{""Argument"":{""TABLE_NAME"":""D"",""TABLE_TYPE"":""DISPLACEMENTG"",""UNIT"":{""FORCE"":""KN"",""DIST"":""MM""},""STYLES"":{""FORMAT"":""Fixed"",""PLACE"":6},""NODE_ELEMS"":{""KEYS"":[" & keyList & "]},""LOAD_CASE_NAMES"":[" & lcReq & "]}}", dispResp) Then
        Err.Raise vbObjectError + 26, , "Could not read DISPLACEMENTG results (has the model been analysed?). " & Left$(dispResp, 250)
    End If
    Set dMap = ParseDispMap(dispResp)
    ' a case missing from the answer would read as 0 mm: stop instead of writing it
    If dMap Is Nothing Then Err.Raise vbObjectError + 26, , "DISPLACEMENTG answer has no rows: nothing was written."
    For Each k In Array(lm & "(max)", lm & "(min)", rComfCase & "(min)")
        If Not CaseSeen(dMap, CStr(k)) Then miss = miss & ", " & CStr(k)
    Next k
    For Each k In Split(twCases, "|")
        If Not CaseSeen(dMap, CStr(k) & "(min)") Then miss = miss & ", " & CStr(k) & "(min)"
    Next k
    For Each k In Array("CF", "WS-Y", "WL", "MOVE")
        If stNames.Exists(CStr(k)) Then
            If Not CaseSeen(dMap, CStr(k)) Then miss = miss & ", " & CStr(k)
        Else
            rMissSt = rMissSt & ", " & CStr(k)
        End If
    Next k
    If miss <> "" Then Err.Raise vbObjectError + 26, , "DISPLACEMENTG has no rows for " & Mid$(miss, 3) & " (case renamed or not analysed?): nothing was written."

    ' 1. F317 (LM71) and Q433 (comfort case): max downward |DZ| on girders
    rDvMid = 0: rDvComf = 0
    For Each k In gNodes.keys
        nd = CLng(k)
        If -DispComp(dMap, lm & "(min)", nd, 1) > rDvMid Then rDvMid = -DispComp(dMap, lm & "(min)", nd, 1)
        If -DispComp(dMap, rComfCase & "(min)", nd, 1) > rDvComf Then rDvComf = -DispComp(dMap, rComfCase & "(min)", nd, 1)
    Next k
    rDvMid = Round(rDvMid, 6)
    rDvComf = Round(rDvComf, 6)

    ' 2. F323: max |DZ| at deck-end track centres under LM71
    rDvEnd = 0
    For i = 1 To endTrkNodes.Count
        nd = CLng(endTrkNodes(i))
        If Abs(DispComp(dMap, lm & "(min)", nd, 1)) > rDvEnd Then rDvEnd = Abs(DispComp(dMap, lm & "(min)", nd, 1))
        If Abs(DispComp(dMap, lm & "(max)", nd, 1)) > rDvEnd Then rDvEnd = Abs(DispComp(dMap, lm & "(max)", nd, 1))
    Next i
    rDvEnd = Round(rDvEnd, 6)

    ' 3. T291:T294: deck twist over 3.0 m across all girder pairs spaced s' under LM71(min) or LM71 - S(min) +/- CF
    sgModel = (gYs(nGird) - gYs(1)) / (nGird - 1)
    gStep = CLng(Round(sPrimeM / sgModel, 0))
    If gStep < 1 Or gStep >= nGird Or Abs(gStep * sgModel - sPrimeM) > 0.01 Then
        Err.Raise vbObjectError + 27, , "Sheet s' (" & Format$(sPrimeM * 1000#, "0") & " mm) does not match a girder pair spacing (sG = " & Format$(sgModel * 1000#, "0") & " mm)."
    End If

    ' candidate 3 m sections from deck end to deck end, overhangs past the bearings included (owner 2026-12-10)
    Set candDict = CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(gXs)
        If gXs(i) + TWIST_LEN <= xMax + 0.0001 Then AddUniqueCoord candDict, CDbl(gXs(i))
    Next i
    If xMax - TWIST_LEN >= xMin - 0.0001 Then AddUniqueCoord candDict, xMax - TWIST_LEN
    If candDict.Count = 0 Then AddUniqueCoord candDict, xMin
    candXs = SortDoubleDict(candDict)

    ' twist under LM71 and under the one-track LM71 - S when the model has it; the larger is written
    rTwist = -1#: rTwCase = ""
    For Each tc In Split(twCases, "|")
        ReDim profX(1 To nGird): ReDim profLm(1 To nGird): ReDim profCf(1 To nGird)
        For j = 1 To nGird
            BuildGirderProfile j, CDbl(gYs(j)), gNodes, dMap, CStr(tc), profX(j), profLm(j), profCf(j)
        Next j
        For j = 1 To nGird - gStep
            j2 = j + gStep
            For i = 1 To UBound(candXs)
                xa = CDbl(candXs(i)): xb = xa + TWIST_LEN
                For cfSign = 1# To -1# Step -2#
                    da1 = InterpLine(profX(j), profLm(j), xa) + cfSign * InterpLine(profX(j), profCf(j), xa)
                    da2 = InterpLine(profX(j2), profLm(j2), xa) + cfSign * InterpLine(profX(j2), profCf(j2), xa)
                    db1 = InterpLine(profX(j), profLm(j), xb) + cfSign * InterpLine(profX(j), profCf(j), xb)
                    db2 = InterpLine(profX(j2), profLm(j2), xb) + cfSign * InterpLine(profX(j2), profCf(j2), xb)
                    If da1 + da2 >= db1 + db2 Then
                        d1 = da1: d2 = da2: d3 = db1: d4 = db2
                    Else
                        d1 = db1: d2 = db2: d3 = da1: d4 = da2
                    End If
                    If (d2 - d1) - (d4 - d3) < 0# Then
                        da1 = d1: d1 = d2: d2 = da1
                        da2 = d3: d3 = d4: d4 = da2
                    End If
                    tVal = ((d2 - d1) - (d4 - d3)) * (GAUGE_M / sPrimeM)
                    If tVal > rTwist Then
                        rTwist = tVal
                        rD1 = Round(d1, 6): rD2 = Round(d2, 6): rD3 = Round(d3, 6): rD4 = Round(d4, 6)
                        rTwCase = CStr(tc)
                    End If
                Next cfSign
            Next i
        Next j
    Next tc
    rTwist = Round(rTwist, 6)

    ' 4. E359 & E363: |LM71| + |WS-Y + WL + MOVE + CF| on girders (RZ at girder ends / bearings)
    rDyLat = 0: rRzLat = 0
    For Each k In gNodes.keys
        nd = CLng(k)
        xVal = CDbl(gNodes(k)(0))
        dyLm = Abs(DispComp(dMap, lm & "(max)", nd, 0))
        If Abs(DispComp(dMap, lm & "(min)", nd, 0)) > dyLm Then dyLm = Abs(DispComp(dMap, lm & "(min)", nd, 0))
        dySt = Abs(DispComp(dMap, "WS-Y", nd, 0) + DispComp(dMap, "WL", nd, 0) + DispComp(dMap, "MOVE", nd, 0) + DispComp(dMap, "CF", nd, 0))
        If dyLm + dySt > rDyLat Then rDyLat = dyLm + dySt

        If Abs(xVal - xMin) < TOL_M Or Abs(xVal - xBrg1) < TOL_M Or Abs(xVal - xBrg2) < TOL_M Or Abs(xVal - xMax) < TOL_M Then
            rzLm = Abs(DispComp(dMap, lm & "(max)", nd, 2))
            If Abs(DispComp(dMap, lm & "(min)", nd, 2)) > rzLm Then rzLm = Abs(DispComp(dMap, lm & "(min)", nd, 2))
            rzSt = Abs(DispComp(dMap, "WS-Y", nd, 2) + DispComp(dMap, "WL", nd, 2) + DispComp(dMap, "MOVE", nd, 2) + DispComp(dMap, "CF", nd, 2))
            If rzLm + rzSt > rRzLat Then rRzLat = rzLm + rzSt
        End If
    Next k
    rDyLat = Round(rDyLat, 6)
    rRzLat = Round(rRzLat, 6)
End Sub

Private Sub BuildGirderProfile(ByVal gIdx As Long, ByVal gy As Double, gNodes As Object, dMap As Object, ByVal lm As String, ByRef xsOut As Variant, ByRef lmOut As Variant, ByRef cfOut As Variant)
    Dim k As Variant, cnt As Long, xs() As Double, ns() As Long, i As Long, j As Long, tx As Double, tn As Long
    Dim vLm() As Double, vCf() As Double
    ReDim xs(1 To gNodes.Count): ReDim ns(1 To gNodes.Count)
    For Each k In gNodes.keys
        If Abs(CDbl(gNodes(k)(1)) - gy) < TOL_M Then
            cnt = cnt + 1
            xs(cnt) = CDbl(gNodes(k)(0))
            ns(cnt) = CLng(k)
        End If
    Next k
    If cnt < 2 Then Err.Raise vbObjectError + 28, , "Girder " & gIdx & " has fewer than 2 nodes."
    ReDim Preserve xs(1 To cnt): ReDim Preserve ns(1 To cnt)
    For i = 1 To cnt - 1
        For j = i + 1 To cnt
            If xs(j) < xs(i) Then
                tx = xs(i): xs(i) = xs(j): xs(j) = tx
                tn = ns(i): ns(i) = ns(j): ns(j) = tn
            End If
        Next j
    Next i
    ReDim vLm(1 To cnt): ReDim vCf(1 To cnt)
    For i = 1 To cnt
        vLm(i) = -DispComp(dMap, lm & "(min)", ns(i), 1)
        vCf(i) = DispComp(dMap, "CF", ns(i), 1)
    Next i
    xsOut = xs: lmOut = vLm: cfOut = vCf
End Sub

Private Function InterpLine(xs As Variant, vs As Variant, ByVal x As Double) As Double
    Dim i As Long, n As Long, t As Double
    n = UBound(xs)
    For i = 1 To n
        If Abs(CDbl(xs(i)) - x) < 0.0001 Then InterpLine = CDbl(vs(i)): Exit Function
    Next i
    If x <= CDbl(xs(1)) Then InterpLine = CDbl(vs(1)): Exit Function
    If x >= CDbl(xs(n)) Then InterpLine = CDbl(vs(n)): Exit Function
    For i = 1 To n - 1
        If x >= CDbl(xs(i)) And x <= CDbl(xs(i + 1)) Then
            t = (x - CDbl(xs(i))) / (CDbl(xs(i + 1)) - CDbl(xs(i)))
            InterpLine = CDbl(vs(i)) + t * (CDbl(vs(i + 1)) - CDbl(vs(i)))
            Exit Function
        End If
    Next i
End Function

Private Function ParseDispMap(ByVal resp As String) As Object
    Dim root As Object, tbl As Object, head As Variant, data As Variant, out As Object
    Dim i As Long, cNd As Long, cLc As Long, cDy As Long, cDz As Long, cRz As Long, r As Long, row As Variant
    Set out = CreateObject("Scripting.Dictionary")
    Set root = ParseJson(resp)
    If root Is Nothing Then Err.Raise vbObjectError + 29, , "DISPLACEMENTG answer is not valid JSON."
    If Not root.Exists("D") Then Err.Raise vbObjectError + 29, , "DISPLACEMENTG answer has no table D."
    Set tbl = root("D")
    If Not tbl.Exists("HEAD") Or Not tbl.Exists("DATA") Then Exit Function
    head = tbl("HEAD"): data = tbl("DATA")
    If IsEmpty(data) Then Exit Function
    For i = LBound(head) To UBound(head)
        Select Case UCase$(Trim$(CStr(head(i))))
            Case "NODE": cNd = i
            Case "LOAD": cLc = i
            Case "DY": cDy = i
            Case "DZ": cDz = i
            Case "RZ": cRz = i
        End Select
    Next i
    If cNd = 0 Or cLc = 0 Or cDy = 0 Or cDz = 0 Or cRz = 0 Then
        Err.Raise vbObjectError + 29, , "DISPLACEMENTG columns missing (" & Join(head, ", ") & ")."
    End If
    For r = LBound(data) To UBound(data)
        row = data(r)
        out(UCase$(Trim$(CStr(row(cLc)))) & "|" & CLng(Val(CStr(row(cNd))))) = Array(Val(CStr(row(cDy))), Val(CStr(row(cDz))), Val(CStr(row(cRz))))
    Next r
    Set ParseDispMap = out
End Function

' comp: 0 = DY, 1 = DZ, 2 = RZ
Private Function DispComp(dMap As Object, ByVal lc As String, ByVal nd As Long, ByVal comp As Long) As Double
    Dim key As String
    key = UCase$(lc) & "|" & nd
    If dMap.Exists(key) Then DispComp = CDbl(dMap(key)(comp))
End Function

Private Sub ReadTrackYs(wb As Workbook, ByVal spanNo As Long, ByVal nGModel As Long, ByRef trYs() As Double, ByRef nTr As Long)
    Dim sG As Double, gcol As Long, kSol As Double, h1 As Double, h2 As Double, kSag As Double, wDeck As Double, yc As Double, yL As Double
    sG = Num(NmRange(wb, "G_KIRIS_ARALIK").Cells(spanNo).Value, "G_KIRIS_ARALIK span " & spanNo)
    gcol = CLng(Num(NmRange(wb, "G_KIRIS_GABARI").Cells(spanNo).Value, "G_KIRIS_GABARI span " & spanNo))
    kSol = Num(NmRange(wb, "G_GABARI_KALDIRIM_SOL").Cells(gcol).Value, "G_GABARI_KALDIRIM_SOL")
    h1 = Num(NmRange(wb, "G_GABARI_HAT_1").Cells(gcol).Value, "G_GABARI_HAT_1")
    h2 = NumOr0(NmRange(wb, "G_GABARI_HAT_2").Cells(gcol).Value)
    kSag = Num(NmRange(wb, "G_GABARI_KALDIRIM_SAG").Cells(gcol).Value, "G_GABARI_KALDIRIM_SAG")
    wDeck = kSol + h1 + h2 + kSag
    yc = (nGModel - 1) * sG / 2#
    yL = yc - wDeck / 2#
    If h2 > 0# Then
        nTr = 2
        ReDim trYs(1 To 2)
        trYs(1) = yL + kSol + h1 / 2#
        trYs(2) = yL + kSol + h1 + h2 / 2#
    Else
        nTr = 1
        ReDim trYs(1 To 1)
        trYs(1) = yL + kSol + h1 / 2#
    End If
End Sub

Private Function ReadAlpha(wb As Workbook) As Double
    Dim ws As Worksheet, c As Range
    ReadAlpha = 1.33
    Set ws = SheetOrNothing(wb, "2_YUKLER")
    If ws Is Nothing Then Exit Function
    Set c = ws.Cells.Find(What:=ChrW(945), LookIn:=xlValues, LookAt:=xlWhole)
    If c Is Nothing Then Exit Function
    If IsNumeric(c.Offset(1, 0).Value) And Not IsEmpty(c.Offset(1, 0).Value) Then ReadAlpha = CDbl(c.Offset(1, 0).Value)
End Function

Private Function MovingCaseDict() As Object
    Dim d As Object, t As Object, k As Variant, nm As String
    Set d = CreateObject("Scripting.Dictionary")
    Set t = TableObj("MVLDEU")
    If t Is Nothing Then Set t = TableObj("MVLD")
    If Not t Is Nothing Then
        For Each k In t.keys
            If t(k).Exists("LCNAME") Then
                nm = CStr(t(k)("LCNAME"))
                d(UCase$(nm)) = nm
            End If
        Next k
    End If
    Set MovingCaseDict = d
End Function

' ============================================================================
'  WRITE VALUES TO THE SPAN'S SHEETS
' ============================================================================
Private Sub WriteValues(wsDyn As Worksheet, wsFig As Worksheet, ByVal tag As String)
    Dim calcWas As Long, cTw As Range
    calcWas = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False

    McAnchor(wsFig, "M_DYN_N0", "S38", True).Value = rN0
    McAnchor(wsFig, "M_DYN_NT", "S70", True).Value = rNT
    McAnchor(wsFig, "M_DYN_DAMGA", "BN8", True).Value = "MIDAS: " & tag & " / " & Format$(Now, "yyyy-mm-dd hh:nn") & _
        " / n0 Mode " & rMode0 & ", nT Mode " & rModeT & ", fh Mode " & rModeH

    Set cTw = McAnchor(wsDyn, "M_DYN_BUKULME", "T291:T294", True)
    cTw.Cells(1, 1).Value = rD1
    cTw.Cells(2, 1).Value = rD2
    cTw.Cells(3, 1).Value = rD3
    cTw.Cells(4, 1).Value = rD4

    McAnchor(wsDyn, "M_DYN_DV", "F317", True).Value = rDvMid
    McAnchor(wsDyn, "M_DYN_DV_UC", "F323", True).Value = rDvEnd
    McAnchor(wsDyn, "M_DYN_DY", "E359", True).Value = rDyLat
    McAnchor(wsDyn, "M_DYN_RZ", "E363", True).Value = rRzLat
    McAnchor(wsDyn, "M_DYN_FH", "E367", True).Value = rFH
    McAnchor(wsDyn, "M_DYN_KONFOR", "Q433", True).Value = rDvComf
    With McAnchor(wsDyn, "M_DYN_KUTLE", "Z231", True)
        .Value = Round(rMassPerM, 0)
        .Offset(0, 1).Value = "kg/m - MIDAS k" & ChrW(252) & "tle / d" & ChrW(246) & ChrW(351) & "eme boyu " & Format$(rDeckLen, "0.###") & " m"
    End With

    Application.Calculation = calcWas
    Application.ScreenUpdating = True
    Application.Calculate
End Sub

' ============================================================================
'  FOUR PICTURES ON 3<X>_DYN_Y (MIDAS_MOD STYLE)
' ============================================================================
Private Function CaptureFour(wsFig As Worksheet, nodes As Object, ByRef ok As Boolean) As String
    Dim shps(1 To 4) As Shape, why As String, folder As String, i As Long, res As String, nOk As Long, rep As String
    If Not FindFourShapes(wsFig, shps, why) Then ok = False: CaptureFour = why: Exit Function
    ComputeExtents nodes, CAM_H, CAM_V
    folder = Environ$("TEMP") & "\Bridge_DYN_Y"
    If mPlay = "" Then MakeDir folder
    If mPlay = "" And mResW > 0 Then ViewShape folder

    For i = 1 To 4
        Prog 70 + 7 * i, wsFig.Name & " picture " & i & " / 4"
        res = CaptureSlot(i, shps(i), folder)
        If res = "" Then
            nOk = nOk + 1
        Else
            rep = rep & vbCrLf & "    ! picture " & i & ": " & res
        End If
    Next i

    ' leave Civil NX in post mode (post/TABLE answers 400 in pre on 2027 v1.1), maximized, temporary PNGs deleted
    RestoreCivil
    wsFig.Calculate
    ok = (nOk = 4)
    CaptureFour = nOk & " of 4 pictures " & IIf(mPlay = "", "replaced", "planned (dry run)") & " in " & wsFig.Name & _
                  " (Mode " & rMode0 & " & Mode " & rModeT & ", " & IIf(mResW > 0, mResW & " px wide", "screen size") & ")" & rep
End Function

Private Function CaptureSlot(ByVal slotIdx As Long, shp As Shape, ByVal folder As String) As String
    Dim f As String, frameAsp As Double, asp As Double, w As Long, h As Long
    Dim zoom As Long, z2 As Long, share As Double, pMode As String, body As String, resp As String
    Dim pass As Long, pw As Long, ph As Long

    f = folder & "\DYN_Y_" & slotIdx & ".png"
    frameAsp = shp.Width / shp.Height
    share = IIf(slotIdx <= 2, FILL_PRE, FILL_POST)
    pMode = IIf(slotIdx <= 2, "pre", "post")

    If mResW > 0 Then
        w = IIf(slotIdx <= 2, CLng(mResW / 2), mResW)
        If w < 800 Then w = 800
        h = CLng(w / frameAsp)
        If h < 400 Then h = 400
        ' never narrower than the Civil NX view, or the model comes out small (cover crop trims the sides);
        ' slots 3 / 4 keep the frame shape so the crop never cuts the right-hand legend
        If slotIdx <= 2 And mViewAsp > CDbl(w) / CDbl(h) Then w = CLng(h * mViewAsp)
        If w > MAX_PX Then h = CLng(CDbl(h) * MAX_PX / w): w = MAX_PX
        asp = CDbl(w) / CDbl(h)
    ElseIf slotIdx >= 3 Then
        w = POST_DEF_W
        h = CLng(CDbl(w) / frameAsp)
        If h < 400 Then h = 400
        asp = CDbl(w) / CDbl(h)
    ElseIf mAspect > 0 Then
        asp = mAspect
    Else
        asp = frameAsp
    End If
    zoom = ZoomFor(asp, frameAsp, share, (slotIdx >= 3))
    Logp "Civil NX: picture " & slotIdx & "/4, zoom " & zoom

    ' Civil NX drops ZOOM_LEVEL on the capture that switches between pre and post
    If pMode <> mLastMode Then
        If mPlay = "" Then If Not KillFile(f) Then CaptureSlot = "cannot delete " & f: Exit Function
        body = SlotBody(slotIdx, PathJ(f), w, h, zoom)
        MarkCapture pMode, w
        If Not Api("POST", "view/CAPTURE", body, resp) Then CaptureSlot = "Civil NX: " & Left$(resp, 200): Exit Function
        If pMode = "post" Then mNeedPost = False
        If mPlay = "" Then
            Call WaitForFile(f, WAIT_S)
            If w > 0 Then MaximizeCivil
        End If
        mLastMode = pMode
    End If

    For pass = 1 To 2
        If mPlay = "" Then If Not KillFile(f) Then CaptureSlot = "cannot delete " & f: Exit Function
        body = SlotBody(slotIdx, PathJ(f), w, h, zoom)
        MarkCapture pMode, w
        If Not Api("POST", "view/CAPTURE", body, resp) Then CaptureSlot = "Civil NX: " & Left$(resp, 200): Exit Function
        If pMode = "post" Then mNeedPost = False
        If mPlay <> "" Then Exit Function
        If Not WaitForFile(f, WAIT_S) Then
            If w > 0 Then MaximizeCivil
            CaptureSlot = "Civil NX accepted the request, but no image appeared"
            Exit Function
        End If
        If w > 0 Then MaximizeCivil
        If w > 0 Or mAspect > 0 Then Exit For
        If Not PngSize(f, pw, ph) Then Exit For
        mAspect = CDbl(pw) / CDbl(ph)
        z2 = ZoomFor(mAspect, frameAsp, share, (slotIdx >= 3))
        If z2 = zoom Then Exit For
        zoom = z2
    Next pass

    CaptureSlot = ReplacePicture(shp, f)
End Function

Private Function SlotBody(ByVal slotIdx As Long, ByVal pathJson As String, ByVal w As Long, ByVal h As Long, ByVal zoom As Long) As String
    Dim b As String, mno As Long
    b = "{""Argument"":{""EXPORT_PATH"":""" & pathJson & ""","
    If w > 0 And h > 0 Then b = b & """WIDTH"":" & w & ",""HEIGHT"":" & h & ","
    b = b & """ZOOM_LEVEL"":" & zoom & ",""ANGLE"":{""HORIZONTAL"":" & JNum(CAM_H) & ",""VERTICAL"":" & JNum(CAM_V) & "},""ACTIVE"":{""ACTIVE_MODE"":""All""},"
    Select Case slotIdx
        Case 1
            b = b & """SET_MODE"":""pre"",""SET_HIDDEN"":true,""DISPLAY"":{""BOUNDARY"":{""SUPPORT"":true,""POINT_SPRING"":true}}"
        Case 2
            b = b & """SET_MODE"":""pre"",""SET_HIDDEN"":false,""DISPLAY"":{""BOUNDARY"":{""SUPPORT"":true,""POINT_SPRING"":true}}"
        Case Else
            mno = IIf(slotIdx = 3, rMode0, rModeT)
            b = b & """SET_MODE"":""post"",""SET_HIDDEN"":true,""DISPLAY"":{""BOUNDARY"":{""SUPPORT"":false,""POINT_SPRING"":false}},""RESULT_GRAPHIC"":{"
            b = b & """CURRENT_MODE"":""VibrationModeShapes"",""LOAD_CASE_COMB"":{""NAME"":""Mode " & mno & """},""COMPONENTS"":{""COMP"":""Md-XYZ""},"
            b = b & """TYPE_OF_DISPLAY"":{""MODE_SHAPE"":{""OPT_CHECK"":true,""SCALE_FACTOR"":" & JNum(MODE_SCALE) & "},"
            b = b & """CONTOUR"":{""OPT_CHECK"":true,""NUM_OF_COLOR"":" & N_COLOR & ",""COLOR_TYPE"":""rgb"",""OPTIONS"":{""CONTOUR_FILL"":true,""GRADIENT_FILL"":false}},"
            b = b & """LEGEND"":{""OPT_CHECK"":true,""POSITION"":""right"",""VALUE_EXP"":true}}}"
    End Select
    SlotBody = b & "}}"
End Function

Private Function FindFourShapes(wsFig As Worksheet, shps() As Shape, ByRef why As String) As Boolean
    Dim r1 As Long, r2 As Long, r3 As Long, p1a As Shape, p1b As Shape
    r1 = McAnchor(wsFig, "M_DYN_SEKIL_1", "C29", True).Row
    r2 = McAnchor(wsFig, "M_DYN_SEKIL_2", "C61", True).Row
    r3 = McAnchor(wsFig, "M_DYN_SEKIL_3", "C93", True).Row

    TwoPicturesBetween wsFig, 1, r1 - 1, p1a, p1b
    If p1a Is Nothing Or p1b Is Nothing Then
        why = "STOPPED: " & wsFig.Name & " page 1 (above row " & r1 & ") does not hold the 2 side-by-side model pictures."
        Exit Function
    End If
    Set shps(1) = p1a: Set shps(2) = p1b
    Set shps(3) = LargestPictureBetween(wsFig, r1 + 1, r2 - 1)
    If shps(3) Is Nothing Then
        why = "STOPPED: " & wsFig.Name & " page 2 (rows " & (r1 + 1) & "-" & (r2 - 1) & ") has no picture."
        Exit Function
    End If
    Set shps(4) = LargestPictureBetween(wsFig, r2 + 1, r3 - 1)
    If shps(4) Is Nothing Then
        why = "STOPPED: " & wsFig.Name & " page 3 (rows " & (r2 + 1) & "-" & (r3 - 1) & ") has no picture."
        Exit Function
    End If
    FindFourShapes = True
End Function

Private Sub TwoPicturesBetween(ws As Worksheet, ByVal rowLo As Long, ByVal rowHi As Long, ByRef leftShp As Shape, ByRef rightShp As Shape)
    Dim shp As Shape, r As Long, a1 As Double, a2 As Double, area As Double, tmp As Shape
    Set leftShp = Nothing: Set rightShp = Nothing
    For Each shp In ws.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            r = shp.TopLeftCell.Row
            If r >= rowLo And r <= rowHi Then
                area = shp.Width * shp.Height
                If area > a1 Then
                    Set rightShp = leftShp: a2 = a1
                    Set leftShp = shp: a1 = area
                ElseIf area > a2 Then
                    Set rightShp = shp: a2 = area
                End If
            End If
        End If
    Next shp
    If Not leftShp Is Nothing And Not rightShp Is Nothing Then
        If leftShp.Left > rightShp.Left Then
            Set tmp = leftShp: Set leftShp = rightShp: Set rightShp = tmp
        End If
    End If
End Sub

Private Function LargestPictureBetween(ws As Worksheet, ByVal rowLo As Long, ByVal rowHi As Long) As Shape
    Dim shp As Shape, r As Long, best As Shape
    For Each shp In ws.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            r = shp.TopLeftCell.Row
            If r >= rowLo And r <= rowHi Then
                If best Is Nothing Then
                    Set best = shp
                ElseIf shp.Width * shp.Height > best.Width * best.Height Then
                    Set best = shp
                End If
            End If
        End If
    Next shp
    Set LargestPictureBetween = best
End Function

Private Function ReplacePicture(oldShp As Shape, ByVal f As String) As String
    Dim ws As Worksheet, newShp As Shape, nm As String
    Dim w0 As Double, h0 As Double, tW As Double, tH As Double, tL As Double, tT As Double, sc As Double
    Set ws = oldShp.Parent
    nm = oldShp.Name
    tW = oldShp.Width: tH = oldShp.Height: tL = oldShp.Left: tT = oldShp.Top
    On Error Resume Next
    Set newShp = ws.Shapes.AddPicture(f, msoFalse, msoTrue, tL, tT, -1, -1)
    If Err.Number <> 0 Or newShp Is Nothing Then
        ReplacePicture = "FAIL: picture could not be inserted (" & Err.Description & "); old one kept"
        Exit Function
    End If
    On Error GoTo 0
    w0 = newShp.Width: h0 = newShp.Height
    sc = tW / w0
    If (tH / h0) > sc Then sc = tH / h0
    With newShp.PictureFormat.Crop
        .PictureWidth = w0 * sc
        .PictureHeight = h0 * sc
        .ShapeWidth = tW
        .ShapeHeight = tH
        .ShapeLeft = tL
        .ShapeTop = tT
        .PictureOffsetX = 0
        .PictureOffsetY = 0
    End With
    newShp.LockAspectRatio = msoTrue
    newShp.Placement = oldShp.Placement
    With newShp.Line
        .Visible = msoTrue: .ForeColor.RGB = RGB(0, 0, 0): .Weight = 0.75: .DashStyle = msoLineSolid
    End With
    oldShp.Delete
    newShp.Name = nm
End Function

Private Sub ComputeExtents(nodes As Object, ByVal hor As Double, ByVal vert As Double)
    Dim dg As Double, bt As Double, el As Double, rx As Double, ry As Double, ux As Double, uy As Double, uz As Double
    Dim k As Variant, rec As Object, x As Double, y As Double, z As Double, pr As Double, pu As Double
    Dim first As Boolean, r0 As Double, r1 As Double, u0 As Double, u1 As Double
    mWm = 0: mHm = 0
    dg = 4# * Atn(1#) / 180#
    bt = (270# - hor) * dg: el = vert * dg
    rx = -Sin(bt): ry = Cos(bt)
    ux = -Sin(el) * Cos(bt): uy = -Sin(el) * Sin(bt): uz = Cos(el)
    first = True
    For Each k In nodes.keys
        Set rec = nodes(k)
        x = CDbl(rec("X")): y = CDbl(rec("Y")): z = CDbl(rec("Z"))
        pr = x * rx + y * ry
        pu = x * ux + y * uy + z * uz
        If first Then
            r0 = pr: r1 = pr: u0 = pu: u1 = pu: first = False
        Else
            If pr < r0 Then r0 = pr
            If pr > r1 Then r1 = pr
            If pu < u0 Then u0 = pu
            If pu > u1 Then u1 = pu
        End If
    Next k
    mWm = r1 - r0: mHm = u1 - u0
End Sub

Private Function ZoomFor(ByVal aspect As Double, ByVal frameAsp As Double, ByVal share As Double, ByVal isPost As Boolean) As Long
    Dim hv As Double, kw As Double, kh As Double, hEff As Double, f As Double, zz As Double
    ZoomFor = 100
    If aspect <= 0 Or frameAsp <= 0 Or share <= 0 Then Exit Function
    If mWm <= 0 And mHm <= 0 Then Exit Function
    hv = mHm
    If mWm / aspect > hv Then hv = mWm / aspect
    hv = hv * FIT_MARGIN
    If aspect >= frameAsp Then
        kh = hv: kw = hv * frameAsp
    Else
        kw = hv * aspect: kh = hv * aspect / frameAsp
    End If
    hEff = IIf(isPost, mHm + 2.2# + 2.2# * MODE_SCALE, mHm)
    f = mWm / kw
    If hEff / kh > f Then f = hEff / kh
    If f <= 0 Then Exit Function
    zz = 100# + Log(share / f) / ZOOM_RATE
    If zz < 25 Then zz = 25
    If zz > 200 Then zz = 200
    ZoomFor = CLng(zz)
End Function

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

' ============================================================================
'  API (LIVE, RECORD, REPLAY) & SMALL HELPERS
' ============================================================================
Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Dim f As String, req As String, side As Boolean
    side = (Left$(ep, 5) = "view/")
    req = method & " " & ep & vbLf & body
    If side And mPlay <> "" Then
        mPlanLog = mPlanLog & vbLf & method & " " & ep & " " & body
        resp = "{""message"":""dry run""}"
        Api = True
        Exit Function
    End If
    If Not side Then mSeq = mSeq + 1
    If mPlay <> "" Then
        f = mPlay & "\" & Format$(mSeq, "000")
        If Dir$(f & ".req") = "" Then Err.Raise vbObjectError + 30, , "Test folder has no answer " & mSeq & " (" & method & " " & ep & ")."
        If ReadUtf8(f & ".req") <> req Then Err.Raise vbObjectError + 30, , "Test answer " & mSeq & " was saved for another request (" & method & " " & ep & ")."
        resp = ReadUtf8(f & ".json")
        Api = (InStr(1, resp, """error""", vbTextCompare) = 0)
        Exit Function
    End If
    Api = McApi(method, ep, body, resp)
    If McStatus() = 404 Then McForgetKey
    If mRec <> "" And Not side And McStatus() <> 0 Then
        f = mRec & "\" & Format$(mSeq, "000")
        WriteUtf8 f & ".req", req
        WriteUtf8 f & ".json", resp
    End If
End Function

Private Function TableObj(ByVal tbl As String) As Object
    Dim resp As String, root As Object, k As Variant
    If Not Api("GET", "db/" & tbl, "", resp) Then Exit Function
    Set root = ParseJson(resp)
    If root Is Nothing Then Exit Function
    For Each k In root.keys
        If UCase$(CStr(k)) = UCase$(tbl) Then
            If IsObject(root(k)) Then Set TableObj = root(k)
            Exit Function
        End If
    Next k
End Function

Private Function ModelTag(ByVal pj As String) As String
    Dim root As Object, k As Variant, rec As Object
    On Error GoTo Done
    Set root = ParseJson(pj)
    If root Is Nothing Then GoTo Done
    If Not root.Exists("PJCF") Then GoTo Done
    For Each k In root("PJCF").keys
        Set rec = root("PJCF")(k)
        If rec.Exists("FILE_NAME") Then ModelTag = CStr(rec("FILE_NAME"))
        If rec.Exists("COMMENT") Then ModelTag = ModelTag & IIf(ModelTag = "", "", " (") & CStr(rec("COMMENT")) & IIf(ModelTag = "", "", ")")
        Exit For
    Next k
Done:
    If ModelTag = "" Then ModelTag = "model without project data"
End Function

Private Sub AddUniqueCoord(d As Object, ByVal v As Double)
    Dim k As Variant
    For Each k In d.keys
        If Abs(CDbl(d(k)) - v) < 0.0005 Then Exit Sub
    Next k
    d(CStr(d.Count + 1)) = Round(v, 6)
End Sub

Private Function SortDoubleDict(d As Object) As Variant
    Dim a() As Double, k As Variant, i As Long, j As Long, t As Double
    ReDim a(1 To d.Count)
    For Each k In d.keys
        i = i + 1: a(i) = CDbl(d(k))
    Next k
    For i = 1 To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If a(j) < a(i) Then t = a(i): a(i) = a(j): a(j) = t
        Next j
    Next i
    SortDoubleDict = a
End Function

Private Function LmName() As String
    LmName = "LM" & "71"
End Function

Private Function ResWidth(ByVal choice As Long) As Long
    Dim v As Variant
    v = Split(RES_W, ",")
    If choice >= 1 And choice <= UBound(v) + 1 Then ResWidth = CLng(v(choice - 1))
End Function

Private Function SheetOrNothing(wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set SheetOrNothing = wb.Worksheets(nm)
End Function

Private Function PathJ(ByVal s As String) As String
    PathJ = Replace(s, "\", "\\")
End Function

Private Sub MarkCapture(ByVal pMode As String, ByVal w As Long)
    If mPlay <> "" Then Exit Sub
    If w > 0 Then mResized = True
    If pMode = "pre" Then mNeedPost = True
End Sub

' end of the picture part and every error exit: post mode back on, window maximized, temporary PNGs deleted
Private Sub RestoreCivil()
    Dim folder As String, rep As String, i As Long
    If mPlay <> "" Then Exit Sub
    On Error Resume Next
    folder = Environ$("TEMP") & "\Bridge_DYN_Y"
    If mNeedPost Then
        MakeDir folder
        KillFile folder & "\_post.png"
        If Api("POST", "view/CAPTURE", "{""Argument"":{""EXPORT_PATH"":""" & PathJ(folder & "\_post.png") & """,""SET_MODE"":""post"",""SET_HIDDEN"":true}}", rep) Then Call WaitForFile(folder & "\_post.png", 5)
        mNeedPost = False
        mLastMode = "post"
    End If
    If mResized Then MaximizeCivil
    mResized = False
    KillFile folder & "\_post.png"
    KillFile folder & "\_view.png"
    For i = 1 To 4
        KillFile folder & "\DYN_Y_" & i & ".png"
    Next i
    On Error GoTo 0
End Sub

' shape of the maximized Civil NX view, measured once per run with a picked width (as MIDAS_KA_SEKIL)
Private Sub ViewShape(ByVal folder As String)
    Dim f As String, resp As String, pw As Long, ph As Long
    f = folder & "\_view.png"
    Logp "Civil NX: shape of the view"
    MaximizeCivil
    If Not KillFile(f) Then GoTo NoShape
    mNeedPost = True
    If Not Api("POST", "view/CAPTURE", "{""Argument"":{""EXPORT_PATH"":""" & PathJ(f) & """,""SET_MODE"":""pre"",""SET_HIDDEN"":true," & _
               """ANGLE"":{""HORIZONTAL"":" & JNum(CAM_H) & ",""VERTICAL"":" & JNum(CAM_V) & "},""ACTIVE"":{""ACTIVE_MODE"":""All""}}}", resp) Then GoTo NoShape
    If Not WaitForFile(f, WAIT_S) Then GoTo NoShape
    If Not PngSize(f, pw, ph) Then GoTo NoShape
    KillFile f
    If pw > 0 And ph > 0 Then mViewAsp = CDbl(pw) / CDbl(ph): Exit Sub
NoShape:
    Logp "Civil NX: the shape of the view could not be measured; pictures 1 and 2 may come out small"
End Sub

Private Function CaseSeen(dMap As Object, ByVal lc As String) As Boolean
    Dim k As Variant, pre As String
    pre = UCase$(lc) & "|"
    For Each k In dMap.keys
        If Left$(CStr(k), Len(pre)) = pre Then CaseSeen = True: Exit Function
    Next k
End Function

' first node of the model, so the fallback eigenvalue request is filtered too
Private Function FirstNodeKey() As String
    Dim nd As Object, k As Variant
    Set nd = TableObj("NODE")
    If nd Is Nothing Then Err.Raise vbObjectError + 10, , "Could not read db/NODE from Civil NX."
    For Each k In nd.keys
        FirstNodeKey = CStr(k): Exit Function
    Next k
    Err.Raise vbObjectError + 10, , "The model has no nodes."
End Function

' columns 4 / 6 / 8 of the modal mass table are read by position: stop if another axis sits there
Private Sub CheckMassHead(ByVal resp As String)
    Dim p As Long, q As Long, root As Object, head As Variant, j As Long, t As String, ax As Variant, want As Variant, col As Variant
    p = SubStart(resp, "MODAL PARTICIPATION MASSES PRINTOUT (1)")
    If p = 0 Then Exit Sub
    q = MatchBrace(resp, p)
    If q = 0 Then Exit Sub
    Set root = ParseJson(Mid$(resp, p, q - p + 1))
    If root Is Nothing Then Exit Sub
    If Not root.Exists("HEAD") Then Exit Sub
    head = root("HEAD")
    col = Array(4, 6, 8): want = Array("TRAN-Y", "TRAN-Z", "ROTN-X")
    For j = 0 To 2
        If col(j) > UBound(head) Then Exit Sub
        t = UCase$(Replace(CStr(head(col(j))), " ", ""))
        If InStr(t, "SUM") > 0 Then GoTo Wrong
        For Each ax In Array("TRAN-X", "TRAN-Y", "TRAN-Z", "ROTN-X", "ROTN-Y", "ROTN-Z")
            If ax <> want(j) And InStr(t, ax) > 0 Then GoTo Wrong
        Next ax
    Next j
    Exit Sub
Wrong:
    Err.Raise vbObjectError + 13, , "Modal mass column " & col(j) & " is '" & CStr(head(col(j))) & "', expected " & want(j) & " MASS(%): this Civil NX version lays out the table differently."
End Sub

Private Function KillFile(ByVal f As String) As Boolean
    If Len(Dir$(f)) > 0 Then
        On Error Resume Next
        Kill f
        On Error GoTo 0
    End If
    KillFile = (Len(Dir$(f)) = 0)
End Function

Private Sub Logp(ByVal s As String)
    If mScripted Then Exit Sub
    On Error Resume Next
    UiLog s
End Sub

Private Sub Prog(ByVal pct As Double, ByVal s As String)
    If mScripted Then Exit Sub
    On Error Resume Next
    UiProgress pct, s
End Sub

Private Sub MaximizeCivil()
    Dim hw As LongPtr, buf As String, n As Long
    On Error Resume Next
    hw = GetWindow(GetDesktopWindow(), 5)
    Do While hw <> 0
        If IsWindowVisible(hw) <> 0 Then
            buf = String$(512, vbNullChar)
            n = GetWindowTextW(hw, StrPtr(buf), 512)
            If n > 0 Then
                If InStr(1, Left$(buf, n), "MIDAS CIVIL NX", vbTextCompare) = 1 Then ShowWindow hw, 3: Exit Sub
            End If
        End If
        hw = GetWindow(hw, 2)
    Loop
End Sub
