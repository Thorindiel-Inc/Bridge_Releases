Attribute VB_Name = "MIDAS_KINEMATIK"
Option Explicit
' ============================================================================
'  MIDAS_KINEMATIK - kinematic soil-pile interaction (TKDY 2020 7.4, KKZE-B)
'  for one pile group, in MIDAS Civil NX over the MAPI.
' ----------------------------------------------------------------------------
'  VBA port of tools/kinematic (kin_model.py, run_sequenced.py, inertial.py,
'  kincore.py); the Python tools stay as the test oracle. Plan and owner
'  decisions K1-K25: docs/global-input/kinematic-plan.md.
'
'  One data sheet per pile group (KKZE_<group>, from the template of the EK-2
'  workbook). Its blocks, by sheet-level names:
'    columns A:J rows 2-1304  curves in the 8'8 PY band layout (band 0):
'                             A2 group number, block A Pm by row, p-y curves,
'                             t-z layers, Q-z (tools/foundation_build/PY_SAYFA.bas);
'                             rows 3-1304 link to the PY band of No A2 (stage D,
'                             KKZE_GRUP), K2 = M_KIN_PYSUTUN its column
'    M_KIN_AYAR   settings and stamps (one column of values, labels left of it)
'    M_KIN_PROFIL free-field profile: depth from the pile head (m), uX, uY (m)
'    M_KIN_SONUC  first data row of the results list (one row per pile node)
'
'  Steps (window field Islem, owner K20):
'    1 snapshot of the open inertial model: NODE, ELEM, GRUP, RIGD, NSPR, PJCF
'      saved as JSON in the group folder; cap load DC + EV read from its reactions
'    2 kinematic model: new file next to the inertial model, piles (0.5 EI),
'      cap = the model's footing plates + head rigid links (or one rigid master),
'      per pile node 4 one-sided multilinear links to ground nodes 0.1 m away
'      (active behind, passive in front, Pm on the passive links only, K22),
'      t-z / Q-z at initial stiffness, DL on the cap, pushes +X and +Y (K23) by
'      the free-field profile on the active ground nodes; no DL / gravity since 2026-12-18b (owner: no P-delta in the kinematic run; was DL first by LDSQ, K9),
'      one analysis per push; k_eq = passive reaction / L / pile displacement;
'      after each analysis the pile-head forces (head end of the top element) of the
'      push's last step and of the DL state go into kuvvet_<group>.csv beside the k_eq
'      file: increment = push - DL state (owner S11-S14, abutment-second-phase-plan.md),
'      read by MIDAS_KAZIK (Okunacak tesir = Kinematik) into KAZIK_UC_KIN
'    3 springs into the open inertial model (one linear NSPR item per pile node):
'      gate 1 k_eq of step 2 (2. asama), gate 2 secant at the typed y_EQ of the
'      nearest curve x Pm by row (1. and 2. asama), K21. Gate 1 per pile, or the mean of all
'      piles at each depth on every pile (X and Y apart; owner 2026-12-15: the pushes are +X / +Y only)
'  Curves are typed or imported on the PY sheet (EK2_PY 'PY egrilerini ice aktar'); the
'  import of this module left with stage D (2026-12-11).
'
'  Scripted entries (tests; no question box):
'    MIDAS_KINEMATIK_PAYLOAD(outDir, sheet, snapDir)        kinematic model, one JSON per table
'    MIDAS_KINEMATIK_YAY_PAYLOAD(outDir, sheet, snapDir, gate, vertical, dist)   NSPR of step 3 (dist 1 = depth average, 2 = per pile)
'    MIDAS_KINEMATIK_RUN(reportFile, apiKey, sheet, step, gate, vertical, dist)  live steps 1-3
'    MIDAS_KINEMATIK_KEQ_AL(sheet, keqFile)                  results list from a k_eq file
'
'  Needs MIDAS_CORE (key, HTTP, JSON, files) and PANEL (UiLog, UiProgress, UiIdx).
' ============================================================================

Private Const SCRIPT_ID As String = "midas-kinematic"
Private Const SCRIPT_VERSION As String = "2026-12-18b"
Private Const SCRIPT_CHANGELOG As String = "Step 2 also writes the pile-head forces of each push (last step minus the DL state, and the DL axial) to kuvvet_<group>.csv beside the k_eq file, for MIDAS_KAZIK Kinematik in the second phase abutment workbook. 2026-12-15a: Step 3 can write the depth average of k_eq over all piles to every pile (window default), or k_eq per pile as before. 2026-12-11a: The curves come from the PY sheet through the KKZE sheet's band links; the curve import left this module (PY sheet import). 2026-12-03a: Window: Yay and Dusey yaylar show only for step 3 (PANEL 2026-12-03a). 2026-12-01a: New: kinematic soil-pile interaction (TKDY 7.4 KKZE-B) for one pile group: snapshot of the inertial model, kinematic model build + DL-first pushes + k_eq, springs into the inertial model (k_eq or typed y), curve import"
Private Const SCRIPT_NEEDS As String = "midas-core"
Private Const MSG_TITLE As String = "MIDAS_KINEMATIK"
'@TOOL 74|MIDAS modelleri|Kinematik etkile\u015Fim (KKZE-B)|MIDAS_KINEMATIK_AC|KKZE_*|Se\u00E7ilen KKZE grup sayfas\u0131 i\u00E7in: 1 Civil NX'te a\u00E7\u0131k atalet modelinin anl\u0131k g\u00F6r\u00FCnt\u00FCs\u00FC (kaz\u0131klar, ba\u015Fl\u0131k plaklar\u0131, DC + EV), 2 kinematik modeli yeni dosyada kur, \u00F6nce d\u00FC\u015Fey y\u00FCk sonra +X / +Y itme ile \u00E7\u00F6z, k_eq oku, 3 yaylar\u0131 a\u00E7\u0131k atalet modeline yaz.|islem~\u0130\u015Flem~c~1 Atalet modelinin anl\u0131k g\u00F6r\u00FCnt\u00FCs\u00FC/2 Kinematik model: kur + \u00E7\u00F6z + oku/3 Yaylar\u0131 atalet modeline yaz;yay~Yay (3)~c~Kinematik k_eq (2. a\u015Fama)/Yaz\u0131lan y_EQ (1. ve 2. a\u015Fama)~islem=3;kdag~k_eq da\u011F\u0131l\u0131m\u0131 (3)~c~Derinlik ortalamas\u0131 (y\u00F6n belirsiz)/Kaz\u0131k baz\u0131nda (+X, +Y itme)~islem=3&yay=1;dusey~D\u00FC\u015Fey yaylar (3)~c~Ba\u015Flang\u0131\u00E7 rijitli\u011Fi/Yaz\u0131lan z_EQ~islem=3

' ---- data sheet layout (shared with tools/kinematic/KKZE_SAYFA.bas) ----
Private Const N_AYAR As String = "M_KIN_AYAR"
Private Const N_PROFIL As String = "M_KIN_PROFIL"
Private Const N_SONUC As String = "M_KIN_SONUC"
Private Const A_AYAR As String = "$M$4:$M$45"
Private Const A_PROFIL As String = "$P$4:$R$203"
Private Const A_SONUC As String = "$T$4:$AO$4"
Private Const N_PYCOL As String = "M_KIN_PYSUTUN"   ' column of the linked PY band (KKZE_GRUP, stage D)
Private Const A_PYCOL As String = "$K$2"
' settings, 0-based offsets in M_KIN_AYAR
Private Const K_AD As Long = 0
Private Const K_D As Long = 1
Private Const K_SX As Long = 2
Private Const K_SY As Long = 3
Private Const K_EI As Long = 4
Private Const K_E As Long = 5
Private Const K_GEO As Long = 6
Private Const K_KGR As Long = 7
Private Const K_CAP As Long = 8
Private Const K_CAPGR As Long = 9
Private Const K_CAPT As Long = 10
Private Const K_DLCASE As Long = 11
Private Const K_DLMOD As Long = 12
Private Const K_DLTYP As Long = 13
Private Const K_DLUSE As Long = 14
Private Const K_DLFIRST As Long = 15
Private Const K_PUSH As Long = 16
Private Const K_NSTEP As Long = 17
Private Const K_ZTOL As Long = 18
Private Const K_SPRGR As Long = 19
Private Const K_PRLAB As Long = 20
Private Const K_CURSRC As Long = 21
Private Const K_DIR As Long = 22
Private Const K_MCB As Long = 23
Private Const K_NX As Long = 24
Private Const K_NY As Long = 25
Private Const K_X0 As Long = 26
Private Const K_Y0 As Long = 27
Private Const K_LP As Long = 28
Private Const K_LS As Long = 29
Private Const K_HZ As Long = 30
Private Const K_S_SNAP As Long = 32
Private Const K_S_SNAPT As Long = 33
Private Const K_S_CNT As Long = 34
Private Const K_S_KIN As Long = 35
Private Const K_S_KINT As Long = 36
Private Const K_S_WX As Long = 37
Private Const K_S_WY As Long = 38
Private Const K_S_RX As Long = 39
Private Const K_S_RY As Long = 40
Private Const K_S_YAY As Long = 41
' results columns (1-based in the M_KIN_SONUC row)
Private Const NRC As Long = 22
' PY band (copies of tools/foundation_build/PY_SAYFA.bas; band 0 = column A)
Private Const PY_A0 As Long = 4
Private Const PY_B0 As Long = 15
Private Const PY_NC As Long = 40
Private Const PY_CR As Long = 28
Private Const PY_NPT As Long = 25
Private Const PY_C0 As Long = 1137
Private Const PY_NL As Long = 10
Private Const PY_LR As Long = 15
Private Const PY_NTZ As Long = 12
Private Const PY_D0 As Long = 1289
Private Const PY_NQZ As Long = 12
Private Const PYC As Long = 1
' model numbering (kin_model.py)
Private Const OFF As Double = 0.1
Private Const SER_AX As Long = 100000
Private Const SER_PX As Long = 200000
Private Const SER_AY As Long = 300000
Private Const SER_PY As Long = 400000
Private Const CHUNK As Long = 1000
Private Const EPS As Double = 0.000001

' ---- state ----
Private ws As Worksheet
Private ayar As Range
Private askUser As Boolean
Private warnText As String
Private grpNo As Long
Private grpName As String
' settings
Private gD As Double, gSX As Double, gSY As Double, gEI As Double, gE As Double
Private geoGrid As Boolean, capPlates As Boolean
Private kGroup As String, capGroup As String, capT As Double
Private keqAvg As Boolean                         ' step 3, gate 1: depth average on every pile
Private dlCases As String, dlLoad As Double, dlFirst As Boolean
Private pushX As Boolean, pushY As Boolean, nStep As Long, zTol As Double
Private sprGroup As String, prLabel As String, curSrc As String, workDir As String, mcbPath As String
' curves
Private pyN As Long, pyD() As Double, pyNp() As Long, pyY() As Double, pyP() As Double, pyYeq() As Double
Private tzN As Long, tzTop() As Double, tzBot() As Double, tzNp() As Long, tzZ() As Double, tzT() As Double, tzZeq() As Double
Private qzNp As Long, qzZ() As Double, qzQ() As Double, qzZeq As Double
Private pmX(1 To 4) As Double, pmY(1 To 4) As Double
' profile
Private pfN As Long, pfD() As Double, pfX() As Double, pfY() As Double
' snapshot
Private snapName As String, snapDirTxt As String
Private sNid As Object, sNX() As Double, sNY() As Double, sNZ() As Double, sNN As Long
Private sEl As Object        ' element id -> Array(type, nodes(), angle, stype)
Private sRigd As Object      ' parsed RIGD table
Private sKazikE As Variant, sCapE As Variant
' piles
Private nP As Long, nPN As Long, segL As Double
Private pHead() As Long, pX() As Double, pY() As Double, pNode() As Long, pDep() As Double, pElem() As Long
Private pI() As Long, pJ() As Long, pRX() As Long, pRY() As Long
' payload
Private tbl As Object         ' name -> Collection of record texts
Private extra As Object      ' name -> body text (NLCT, LDSQ)
Private gnMeta() As Variant  ' per pile node: pile, s, curve index, pmx, pmy, ux, uy, kz
Private progStep As Long, progTotal As Long
Private stage As String
Private resW As Object, resR As Object   ' "X|node" / "Y|node" -> pile displacement / passive reaction
Private resF As Object      ' "X|p" / "Y|p" -> Array(N, Vy, Vz, T, My, Mz increments, N of the DL state, Part text) at the head
Private Const KUV_HEAD As String = "group;dir;elem;head_node;part;X;Y;N;Vy;Vz;T;My;Mz;N_DL;N_total"

Private Const ORDER_T As String = "UNIT,MATL,SECT,THIK,BNGR,NODE,ELEM,CONS,RIGD,SECF,NSPR,MLFC,ELNK,STLD,CNLD,SDSP"

' ============================================================================
'  window entries
' ============================================================================
Public Sub MIDAS_KINEMATIK_AC()
    Dim stp As Long, gate As Long, vert As Long, rep As String
    On Error GoTo Fail
    askUser = True
    stp = UiIdx("islem", 1): If stp < 1 Or stp > 3 Then stp = 1
    gate = UiIdx("yay", 1): If gate < 1 Or gate > 2 Then gate = 1
    vert = UiIdx("dusey", 1): If vert < 1 Or vert > 2 Then vert = 1
    keqAvg = (UiIdx("kdag", 1) <> 2)
    rep = RunStep(ActiveSheet, stp, gate, vert)
    UiLog rep
    If InStr(1, rep, "FAIL", vbBinaryCompare) > 0 Or InStr(1, rep, "STOPPED", vbBinaryCompare) > 0 Then
        UiMsg rep, vbExclamation, MSG_TITLE
    End If
    Exit Sub
Fail:
    Application.StatusBar = False
    UiMsg "Stopped: " & Err.Description, vbCritical, MSG_TITLE
End Sub

' ============================================================================
'  scripted entries
' ============================================================================
Public Sub MIDAS_KINEMATIK_PAYLOAD(ByVal outDir As String, ByVal sheetName As String, Optional ByVal snapDir As String = "")
    On Error GoTo Fail
    askUser = False: warnText = ""
    Init ThisWorkbook.Worksheets(sheetName)
    ReadSettings
    ReadCurves False, False
    ReadProfile
    If snapDir = "" Then snapDir = SnapFolder()
    LoadSnapshot snapDir
    BuildKinematic
    WriteTables outDir
    Exit Sub
Fail:
    Dim em As String
    em = Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    On Error Resume Next
    MakeDir outDir
    WriteText outDir & "\ERROR.txt", em
End Sub

Public Sub MIDAS_KINEMATIK_YAY_PAYLOAD(ByVal outDir As String, ByVal sheetName As String, Optional ByVal snapDir As String = "", _
                                       Optional ByVal gate As Long = 1, Optional ByVal vert As Long = 1, Optional ByVal dist As Long = 2)
    Dim body As String
    On Error GoTo Fail
    askUser = False: warnText = ""
    keqAvg = (dist = 1)
    Init ThisWorkbook.Worksheets(sheetName)
    ReadSettings
    ReadCurves (gate = 2), (vert = 2)
    If snapDir = "" Then snapDir = SnapFolder()
    LoadSnapshot snapDir
    body = SpringBody(gate, vert, "")
    MakeDir outDir
    WriteText outDir & "\NSPR.json", "{""Assign"":{" & body & "}}"
    If warnText <> "" Then WriteText outDir & "\warnings.txt", warnText
    Exit Sub
Fail:
    Dim em As String
    em = Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    On Error Resume Next
    MakeDir outDir
    WriteText outDir & "\ERROR.txt", em
End Sub

Public Sub MIDAS_KINEMATIK_RUN(ByVal reportFile As String, ByVal apiKey As String, ByVal sheetName As String, _
                               ByVal stp As Long, Optional ByVal gate As Long = 1, Optional ByVal vert As Long = 1, Optional ByVal dist As Long = 2)
    Dim rep As String
    On Error GoTo Fail
    askUser = False
    If apiKey <> "" Then McSetKey apiKey
    keqAvg = (dist = 1)
    rep = RunStep(ThisWorkbook.Worksheets(sheetName), stp, gate, vert)
    WriteText reportFile, rep
    Exit Sub
Fail:
    Dim em As String
    em = "FAIL: " & Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    On Error Resume Next
    WriteText reportFile, em
End Sub

Public Function MIDAS_KINEMATIK_KEQ_AL(ByVal sheetName As String, ByVal keqFile As String) As String
    Dim t As String, lines As Variant, i As Long, f As Variant, n As Long, out() As Variant, r0 As Range
    On Error GoTo Fail
    Init ThisWorkbook.Worksheets(sheetName)
    t = Replace(ReadUtf8(keqFile), vbCr, "")
    lines = Split(t, vbLf)
    If Left$(lines(0), 1) <> "#" Then Err.Raise vbObjectError + 90, , "k_eq file without the '# key=value' stamp line."
    ReDim out(1 To UBound(lines), 1 To NRC)
    For i = 2 To UBound(lines)
        If Trim$(lines(i)) <> "" Then
            f = Split(lines(i), ";")
            n = n + 1
            out(n, 1) = n: out(n, 2) = Val(f(1)): out(n, 3) = Val(f(2)): out(n, 4) = Val(f(3)): out(n, 5) = Val(f(4))
            out(n, 6) = Val(f(5)): out(n, 7) = Val(f(6)): out(n, 8) = Val(f(7)): out(n, 9) = Val(f(8))
            out(n, 15) = Val(f(11)): out(n, 16) = Val(f(12)): out(n, 19) = Val(f(9)): out(n, 20) = Val(f(10))
            out(n, 22) = "k_eq file"
        End If
    Next i
    Set r0 = SonucRow()
    ClearResults r0
    r0.Resize(n, NRC).Value = SliceRows(out, n)
    MIDAS_KINEMATIK_KEQ_AL = n & " rows" & vbLf & "OK"
    Exit Function
Fail:
    MIDAS_KINEMATIK_KEQ_AL = "FAIL: " & Err.Description
End Function

' ============================================================================
'  steps
' ============================================================================
Private Function RunStep(sh As Worksheet, ByVal stp As Long, ByVal gate As Long, ByVal vert As Long) As String
    Dim t0 As Single
    On Error GoTo Fail
    warnText = ""
    t0 = Timer
    Init sh
    ReadSettings
    Select Case stp
        Case 1: RunStep = StepSnapshot()
        Case 2: RunStep = StepKinematic()
        Case 3: RunStep = StepSprings(gate, vert)
    End Select
    Application.StatusBar = False
    If warnText <> "" Then RunStep = RunStep & vbCrLf & "Warnings:" & vbCrLf & warnText
    RunStep = RunStep & vbCrLf & "Time " & Format$((Timer - t0) / 60#, "0.0") & " min."
    Exit Function
Fail:
    Application.StatusBar = False
    RunStep = "FAIL: " & Err.Number & ": " & Err.Description & " (step: " & stage & ")"
End Function

Private Sub Init(sh As Worksheet)
    Dim v As Variant
    Set ws = sh
    Set ayar = McAnchor(ws, N_AYAR, A_AYAR, True)
    If ayar.Cells.Count < K_S_YAY + 1 Then Err.Raise vbObjectError + 30, , "Name " & N_AYAR & " on " & ws.Name & " is shorter than the settings block."
    If InStr(1, CellTxt(ayar.Cells(1, 1).Offset(0, -1).Value), "Grup", vbTextCompare) <> 1 Then
        Err.Raise vbObjectError + 30, , ws.Name & " is not a KKZE data sheet (no 'Grup' label left of " & N_AYAR & ")."
    End If
    v = ws.Cells(2, PYC).Value
    If Not IsNumeric(v) Or IsEmpty(v) Then Err.Raise vbObjectError + 30, , ws.Name & "!A2 must hold the group number."
    grpNo = CLng(v)
    v = McAnchor(ws, N_PYCOL, A_PYCOL, True).Value
    If IsError(v) Or CellTxt(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 30, , ws.Name & ": no PY band with No " & grpNo & _
        " is linked (" & N_PYCOL & "). Run 'PY bantlarini guncelle', then 'KKZE grup sayfalari'."
    grpName = CellTxt(Av(K_AD))
    If grpName = "" Then grpName = CStr(grpNo)
End Sub

' ---- step 1: snapshot of the open inertial model ----
Private Function StepSnapshot() As String
    Dim dirP As String, t As Variant, resp As String, pj As String, nm As String, dl As Double, msg As String
    stage = "StepSnapshot"
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    ProgReset 9
    Prog "PJCF"
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = JsonStr(pj, "FILE_NAME")
    If nm = "" Then Err.Raise vbObjectError + 31, , "No model is open in Civil NX."
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model: ") & nm & vbCrLf & U("Bu modelin kaz\u0131k grubu ") & kGroup & U(" ve ba\u015Fl\u0131\u011F\u0131 ") & ws.Name & U(" i\u00E7in kaydedilsin mi?"), vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then
            StepSnapshot = "STOPPED: cancelled.": Exit Function
        End If
    End If
    dirP = SnapFolder()
    MakeDirs dirP
    WriteUtf8NoBom dirP & "\PJCF.json", pj
    For Each t In Array("NODE", "ELEM", "GRUP", "RIGD", "NSPR")
        Prog CStr(t)
        If Not Api("GET", "db/" & t, "", resp) Then
            If t = "RIGD" Or t = "NSPR" Then resp = "{""" & t & """:{}}" Else Err.Raise vbObjectError + 31, , "db/" & t & " could not be read. " & Left$(resp, 200)
        End If
        WriteUtf8NoBom dirP & "\" & t & ".json", resp
    Next t
    Prog "check"
    LoadSnapshot dirP
    Prog "DC + EV"
    dl = DeadLoadFromModel(msg)
    If dl > 0 Then Av(K_DLMOD) = Round(dl, 1) Else Av(K_DLMOD) = ""
    Av(K_S_SNAP) = nm
    Av(K_S_SNAPT) = Now
    Av(K_S_CNT) = nP & " / " & nPN
    StepSnapshot = "Snapshot of " & nm & " in " & dirP & ": " & nP & " piles, " & nPN & " pile nodes, segment " & JN(segL) & " m, cap " & _
                   IIf(capPlates, UBound(sCapE) + 1 & " plates", "rigid") & "." & vbCrLf & msg & vbCrLf & "OK"
End Function

' sum of the vertical reactions of the dead-load cases (0 when there are no results)
Private Function DeadLoadFromModel(ByRef msg As String) As Double
    Dim cs As Variant, c As Variant, body As String, resp As String, d As Variant, n As Long, i As Long, s As Double, tot As Double
    cs = Split(dlCases, ",")
    For Each c In cs
        c = Trim$(c)
        If c <> "" Then
            body = "{""Argument"":{""TABLE_NAME"":""R"",""TABLE_TYPE"":""REACTIONG"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
                   """STYLES"":{""FORMAT"":""Scientific"",""PLACE"":7},""COMPONENTS"":[""Node"",""Load"",""FZ""],""LOAD_CASE_NAMES"":[" & QS(c & "(ST)") & "]}}"
            If Not Api("POST", "post/TABLE", body, resp) Then
                msg = msg & "Cap load: no reactions of " & c & " (model not analysed?); type it in the settings." & vbCrLf
                DeadLoadFromModel = 0: Exit Function
            End If
            resp = Compact(resp)
            d = TableData(resp, Array("Node", "Load", "FZ"), n)
            s = 0
            For i = 1 To n
                If IsNumeric(d(i, 0)) Then s = s + Val(d(i, 2))
            Next i
            msg = msg & "Reactions " & c & ": " & Format$(s, "0.0") & " kN" & vbCrLf
            tot = tot + s
        End If
    Next c
    DeadLoadFromModel = tot
End Function

' ---- step 2: kinematic model ----
Private Function StepKinematic() As String
    Dim pj As String, nm As String, resp As String, mcb As String, k As Variant, i As Long, msg As String, t0 As Single
    Dim tA As Single, tB As Single, okX As Boolean, rd As String
    stage = "StepKinematic"
    Set resF = CreateObject("Scripting.Dictionary")
    ReadCurves False, False
    ReadProfile
    LoadSnapshot SnapFolder()
    BuildKinematic
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = JsonStr(pj, "FILE_NAME")
    mcb = mcbPath
    If mcb = "" Then mcb = SnapDir_() & "\" & snapName & "_KIN_" & SafeName(grpName) & ".mcb"
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model (") & nm & U(") kapat\u0131lacak, kaydedilmemi\u015F de\u011Fi\u015Fiklikler kaybolur.") & vbCrLf & _
                 U("Kinematik model yeni dosyada kurulup iki kez \u00E7\u00F6z\u00FClecek:") & vbCrLf & mcb & vbCrLf & U("Devam edilsin mi?"), vbYesNo + vbExclamation, MSG_TITLE) <> vbYes Then
            StepKinematic = "STOPPED: cancelled.": Exit Function
        End If
        If Len(Dir$(mcb)) > 0 Then
            If UiMsg(U("Dosya var, \u00FCzerine yaz\u0131ls\u0131n m\u0131?") & vbCrLf & mcb, vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then StepKinematic = "STOPPED: cancelled.": Exit Function
        End If
    End If
    ProgReset 8 + TableChunks()
    Prog "new model"
    If Not Api("POST", "doc/NEW", "{""Argument"":{}}", resp) Then Err.Raise vbObjectError + 32, , "doc/NEW: " & Left$(resp, 200)
    If Not Api("POST", "doc/SAVEAS", "{""Argument"":" & QS(mcb) & "}", resp) Then Err.Raise vbObjectError + 32, , "doc/SAVEAS: " & Left$(resp, 200)
    t0 = Timer
    SendTables
    msg = "Sent in " & Format$(Timer - t0, "0") & " s." & vbCrLf
    Prog "read back"
    msg = msg & ReadBackCounts()
    If InStr(1, msg, "FAIL", vbBinaryCompare) > 0 Then StepKinematic = msg: Exit Function
    Av(K_S_KIN) = mcb
    ' first push
    If pushX Then
        If dlFirst Then PutLdsq "PUSHX"
        Prog "analysis X"
        tA = Analyse()
        Prog "read X"
        rd = ReadPush("X") & "; " & ReadHead("X")
        msg = msg & "Analysis " & IIf(dlFirst, "DL + PUSHX", "") & " " & Format$(tA, "0") & " s; " & rd & vbCrLf
        okX = True
    End If
    If pushY Then
        If dlFirst Or Not okX Then
            If dlFirst Then PutLdsq "PUSHY"
            Prog "analysis Y"
            tB = Analyse()
            msg = msg & "Analysis " & IIf(dlFirst, "DL + PUSHY", "") & " " & Format$(tB, "0") & " s; "
        End If
        Prog "read Y"
        msg = msg & ReadPush("Y") & "; " & ReadHead("Y") & vbCrLf
    End If
    Prog "results"
    msg = msg & WriteResults() & WriteHeads()
    Av(K_S_KINT) = Now
    RefreshPages
    StepKinematic = "Kinematic model " & mcb & ": " & nP & " piles, " & tbl("NODE").Count & " nodes, " & tbl("ELNK").Count & " links, " & _
                    tbl("MLFC").Count & " laws." & vbCrLf & msg & "OK"
End Function

Private Sub PutLdsq(ByVal push As String)
    Dim resp As String
    If Not Api("PUT", "db/LDSQ", "{""Assign"":{""1"":{""LCNAME_ITEM"":[""DL""," & QS("PUSH" & Right$(push, 1)) & "]}}}", resp) Then Err.Raise vbObjectError + 33, , "db/LDSQ: " & Left$(resp, 200)
End Sub

Private Function Analyse() As Single
    Dim resp As String, t0 As Single
    If Not Api("POST", "doc/SAVE", "{""Argument"":{}}", resp) Then Err.Raise vbObjectError + 34, , "doc/SAVE: " & Left$(resp, 200)
    t0 = Timer
    If Not McApi("POST", "doc/ANAL", "{}", resp, 1, 3600000) Then Err.Raise vbObjectError + 34, , "doc/ANAL: " & Left$(resp, 300)
    Analyse = Timer - t0
    If Analyse < 0 Then Analyse = Analyse + 86400!
End Function

' ---- step 3: springs into the open inertial model ----
Private Function StepSprings(ByVal gate As Long, ByVal vert As Long) As String
    Dim pj As String, nm As String, resp As String, body As String, dirP As String, t As Variant, n As Long, msg As String
    stage = "StepSprings"
    ReadCurves (gate = 2), (vert = 2)
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = JsonStr(pj, "FILE_NAME")
    ' geometry of the open model (its own pile chains)
    dirP = Environ$("TEMP") & "\kkze_open_" & Format$(Now, "yyyymmdd_hhnnss")
    MakeDirs dirP
    WriteUtf8NoBom dirP & "\PJCF.json", pj
    For Each t In Array("NODE", "ELEM", "GRUP", "RIGD")
        If Not Api("GET", "db/" & t, "", resp) Then
            If t = "RIGD" Then resp = "{""RIGD"":{}}" Else Err.Raise vbObjectError + 31, , "db/" & t & ": " & Left$(resp, 200)
        End If
        WriteUtf8NoBom dirP & "\" & t & ".json", resp
    Next t
    LoadSnapshot dirP
    body = SpringBody(gate, vert, nm)
    n = nPN
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model: ") & nm & vbCrLf & n & U(" kaz\u0131k d\u00FC\u011F\u00FCm\u00FCne yay yaz\u0131lacak (") & _
                 IIf(gate = 1, IIf(keqAvg, U("kinematik k_eq, derinlik ortalamas\u0131"), U("kinematik k_eq, kaz\u0131k baz\u0131nda")), U("yaz\u0131lan y_EQ")) & ", " & U("s\u0131n\u0131r grubu ") & sprGroup & ")." & vbCrLf & _
                 U("Bu d\u00FC\u011F\u00FCmlerin \u00F6nceki yaylar\u0131 de\u011Fi\u015Fir. Model kaydedilmez. Devam edilsin mi?"), vbYesNo + vbExclamation, MSG_TITLE) <> vbYes Then
            StepSprings = "STOPPED: cancelled.": Exit Function
        End If
    End If
    ProgReset 3
    Prog "NSPR"
    SendChunked "db/NSPR", body
    Prog "read back"
    msg = SpringCheck(body)
    Av(K_S_YAY) = nm & " | " & Format$(Now, "yyyy-mm-dd hh:nn") & " | " & IIf(gate = 1, IIf(keqAvg, "k_eq ort.", "k_eq"), "y_EQ") & " | " & IIf(vert = 1, "z0", "z_EQ")
    StepSprings = "Springs into " & nm & ": " & n & " pile nodes, gate " & gate & IIf(gate = 1, IIf(keqAvg, " (kinematic k_eq, depth average on every pile)", " (kinematic k_eq per pile)"), " (typed y_EQ)") & _
                  ", vertical " & IIf(vert = 1, "initial", "typed z_EQ") & "." & vbCrLf & msg & vbCrLf & _
                  "The model is not saved: save it in Civil NX after checking." & vbCrLf & IIf(InStr(1, msg, "FAIL", vbBinaryCompare) > 0, "", "OK")
End Function

' NSPR records "<node>":{...} joined by commas
Private Function SpringBody(ByVal gate As Long, ByVal vert As Long, ByVal modelName As String) As String
    Dim kx As Object, ky As Object, r0 As Range, v As Variant, i As Long, p As Long, s As Long, k As Long, key As String
    Dim sdx As Double, sdy As Double, kz As Double, d As Double, c As Long, buf() As String, nb As Long, rx As Long, ry As Long
    stage = "SpringBody"
    Set kx = CreateObject("Scripting.Dictionary"): Set ky = CreateObject("Scripting.Dictionary")
    If gate = 1 Then
        Set r0 = SonucRow()
        If ResultCount(r0) = 0 Then Err.Raise vbObjectError + 80, , ws.Name & ": no k_eq results; run step 2 first."
        v = r0.Resize(ResultCount(r0), NRC).Value
        For i = 1 To UBound(v, 1)
            key = CLng(v(i, 2)) & "|" & CLng(v(i, 3)) & "|" & CLng(v(i, 4))
            kx(key) = CDbl(v(i, 19)): ky(key) = CDbl(v(i, 20))
        Next i
        If keqAvg Then DepthMean kx: DepthMean ky
    End If
    ReDim buf(1 To 2 * nPN + 2)
    For p = 1 To nP
        For s = 0 To nPN \ nP - 1
            k = pNode(p, s): d = pDep(p, s)
            If gate = 1 Then
                key = pI(p) & "|" & pJ(p) & "|" & CLng(Round(d / segL))
                If Not kx.Exists(key) Then Err.Raise vbObjectError + 81, , "No k_eq row for pile (i " & pI(p) & ", j " & pJ(p) & "), depth " & JN(d) & " m: the open model differs from the kinematic run."
                sdx = kx(key) * segL: sdy = ky(key) * segL
            Else
                c = NearestCurve(d)
                If pyYeq(c) <= 0 Then Err.Raise vbObjectError + 82, , "Curve at " & JN(pyD(c)) & " m: y_EQ is not typed."
                rx = pRX(p): If rx > 4 Then rx = 4
                ry = pRY(p): If ry > 4 Then ry = 4
                sdx = CurveSecant(c, pyYeq(c)) * pmX(rx) * segL
                sdy = CurveSecant(c, pyYeq(c)) * pmY(ry) * segL
            End If
            kz = VertK(d, s = nPN \ nP - 1, vert)
            nb = nb + 1
            buf(nb) = QS(CStr(k)) & ":{""ITEMS"":[{""ID"":1,""TYPE"":""LINEAR"",""GROUP_NAME"":" & QS(sprGroup) & ",""FormType"":0,""SDR"":[" & _
                      JN(sdx) & "," & JN(sdy) & "," & JN(kz) & ",0,0,0],""F_S"":[false,false,false,false,false,false],""DAMPING"":false," & _
                      """Cr"":[0,0,0,0,0,0],""EFFAREA"":0,""DK"":[0,0,0]}]}"
        Next s
    Next p
    ReDim Preserve buf(1 To nb)
    SpringBody = Join(buf, ",")
End Function

' every value = the mean of all piles at its depth index (key i|j|s)
Private Sub DepthMean(k As Object)
    Dim sm As Object, cnt As Object, q As Variant, s As String
    Set sm = CreateObject("Scripting.Dictionary"): Set cnt = CreateObject("Scripting.Dictionary")
    For Each q In k.Keys
        s = Split(q, "|")(2)
        sm(s) = sm(s) + k(q): cnt(s) = cnt(s) + 1
    Next q
    For Each q In k.Keys
        s = Split(q, "|")(2)
        k(q) = sm(s) / cnt(s)
    Next q
End Sub

' vertical spring of a pile node: tip Q-z (no length), shaft t-z x segment
Private Function VertK(ByVal d As Double, ByVal isTip As Boolean, ByVal vert As Long) As Double
    Dim L As Long
    If isTip Then
        If qzNp < 2 Then Err.Raise vbObjectError + 74, , "Q-z curve missing (block D)."
        If vert = 2 Then VertK = Secant(qzZ, qzQ, 1, qzNp, qzZeq, False) Else VertK = Secant(qzZ, qzQ, 1, qzNp, 0, True)
    Else
        If tzN = 0 Then Exit Function
        L = TzLayer(d)
        If vert = 2 Then VertK = Secant(tzZ, tzT, L, tzNp(L), tzZeq(L), False) * segL Else VertK = Secant(tzZ, tzT, L, tzNp(L), 0, True) * segL
    End If
End Function

Private Function SpringCheck(ByVal body As String) As String
    Dim resp As String, want As Variant, p As Long, q As Long, k As String, i As Long, bad As Long, a As Variant, b As Variant, n As Long, j As Long
    If Not Api("GET", "db/NSPR", "", resp) Then SpringCheck = "FAIL: db/NSPR could not be read back.": Exit Function
    resp = Compact(resp)
    want = Split(body, "]}]},")
    For i = 0 To UBound(want)
        p = InStr(1, want(i), """:", vbBinaryCompare)
        k = Mid$(want(i), 1, p)
        a = SdrOf(want(i), 1)
        q = InStr(1, resp, k & ":{""ITEMS"":[", vbBinaryCompare)
        If q = 0 Then
            bad = bad + 1
        Else
            b = SdrOf(resp, q)
            For j = 0 To 2
                If Abs(a(j) - b(j)) > 0.000001 * IIf(Abs(a(j)) > 1, Abs(a(j)), 1) Then bad = bad + 1: Exit For
            Next j
        End If
        n = n + 1
    Next i
    SpringCheck = "Read back: " & n & " nodes, " & bad & " off." & IIf(bad > 0, " FAIL", "")
End Function

Private Function SdrOf(ByVal s As String, ByVal p As Long) As Variant
    Dim a As Long, b As Long, parts As Variant, o(0 To 2) As Double, i As Long
    a = InStr(p, s, """SDR"":[", vbBinaryCompare) + 7
    b = InStr(a, s, "]", vbBinaryCompare)
    parts = Split(Mid$(s, a, b - a), ",")
    For i = 0 To 2: o(i) = Val(parts(i)): Next i
    SdrOf = o
End Function

' ============================================================================
'  inputs from the data sheet
' ============================================================================
Private Property Get Av(ByVal k As Long) As Variant
    Av = ayar.Cells(k + 1, 1).Value
End Property

Private Property Let Av(ByVal k As Long, ByVal v As Variant)
    ayar.Cells(k + 1, 1).Value = v
End Property

Private Function AvNum(ByVal k As Long, ByVal what As String, Optional ByVal positive As Boolean = True) As Double
    Dim v As Variant
    v = Av(k)
    If IsError(v) Or CellTxt(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 35, , ws.Name & ": " & what & " must be a number (" & ayar.Cells(k + 1, 1).Address(False, False) & ")."
    AvNum = CDbl(v)
    If positive And AvNum <= 0 Then Err.Raise vbObjectError + 35, , ws.Name & ": " & what & " must be > 0 (" & ayar.Cells(k + 1, 1).Address(False, False) & ")."
End Function

Private Function AvTxt(ByVal k As Long, ByVal def As String) As String
    AvTxt = CellTxt(Av(k))
    If AvTxt = "" Then AvTxt = def
End Function

Private Sub ReadSettings()
    Dim t As String
    stage = "ReadSettings"
    gD = AvNum(K_D, "D (m)")
    gSX = AvNum(K_SX, "sX (m)")
    gSY = AvNum(K_SY, "sY (m)")
    gEI = AvNum(K_EI, "EI factor")
    gE = AvNum(K_E, "E (kN/m2)")
    geoGrid = (InStr(1, Fold(AvTxt(K_GEO, "MODEL")), "IZGARA", vbBinaryCompare) = 1)
    kGroup = AvTxt(K_KGR, "KAZIK")
    capPlates = (InStr(1, Fold(AvTxt(K_CAP, "PLAKA")), "PLAKA", vbBinaryCompare) = 1)
    If geoGrid Then capPlates = False
    capGroup = AvTxt(K_CAPGR, "TEMEL")
    If capPlates Then capT = AvNum(K_CAPT, "cap thickness (m)")
    dlCases = AvTxt(K_DLCASE, "DC,EV")
    dlFirst = False   ' owner 2026-12-18: no gravity / P-delta in the kinematic run; the 'Once dusey yuk' row is not read
    t = Fold(AvTxt(K_PUSH, "X+Y"))
    pushX = (InStr(1, t, "X", vbBinaryCompare) > 0)
    pushY = (InStr(1, t, "Y", vbBinaryCompare) > 0)
    If Not pushX And Not pushY Then Err.Raise vbObjectError + 35, , ws.Name & ": push directions must hold X and / or Y."
    nStep = CLng(AvNum(K_NSTEP, "steps"))
    zTol = AvNum(K_ZTOL, "zero-y tolerance")
    sprGroup = AvTxt(K_SPRGR, "Statik")
    prLabel = AvTxt(K_PRLAB, "")
    curSrc = AvTxt(K_CURSRC, "")
    workDir = AvTxt(K_DIR, "")
    mcbPath = AvTxt(K_MCB, "")
End Sub

Private Function DeadLoad() As Double
    Dim v As Variant
    v = Av(K_DLTYP)
    If CellTxt(v) <> "" And IsNumeric(v) Then DeadLoad = CDbl(v): Exit Function
    v = Av(K_DLMOD)
    If CellTxt(v) <> "" And IsNumeric(v) Then DeadLoad = CDbl(v): Exit Function
    Err.Raise vbObjectError + 36, , ws.Name & ": no cap load (read none from the model in step 1, none typed)."
End Function

Private Function SnapDir_() As String
    Dim t As String
    t = JsonStr(ReadUtf8(SnapFolder() & "\PJCF.json"), "DIR")
    If t = "" Then t = SnapFolder()
    SnapDir_ = t
End Function

Private Function SnapFolder() As String
    If workDir <> "" Then
        SnapFolder = workDir
    Else
        SnapFolder = ThisWorkbook.Path & "\KKZE\" & SafeName(grpName)
    End If
End Function

' curves (y_EQ / z_EQ read only when needed)
Private Sub ReadCurves(ByVal needYeq As Boolean, ByVal needZeq As Boolean)
    Dim n As Long, r As Long, ys() As Double, ps() As Double, np As Long, used As Boolean, dep As Double, lastD As Double, k As Long, i As Long
    Dim top As Double, bot As Double, lastBot As Double, gap As Boolean, what As String
    stage = "ReadCurves"
    For k = 1 To 4
        pmX(k) = PyNumC(ws.Cells(PY_A0 + 5, PYC + k), "Pm X row " & k, True)
        pmY(k) = PyNumC(ws.Cells(PY_A0 + 7, PYC + k), "Pm Y row " & k, True)
    Next k
    ReDim pyD(1 To PY_NC): ReDim pyNp(1 To PY_NC): ReDim pyY(1 To PY_NC, 1 To PY_NPT): ReDim pyP(1 To PY_NC, 1 To PY_NPT): ReDim pyYeq(1 To PY_NC)
    pyN = 0: lastD = -1
    For n = 1 To PY_NC
        r = PY_B0 + 1 + (n - 1) * PY_CR
        what = "p-y curve " & n
        used = Points(r + 3, PY_NPT, ys, ps, np, what)
        If CellTxt(ws.Cells(r + 1, PYC + 1).Value) <> "" Then used = True
        If used Then
            dep = PyNumC(ws.Cells(r + 1, PYC + 1), what & " depth", False)
            If dep < 0 Or dep <= lastD + EPS Then Err.Raise vbObjectError + 72, , what & ": depth " & JN(dep) & " m must be >= 0 and increase."
            If np < 2 Then Err.Raise vbObjectError + 72, , what & " has fewer than 2 points."
            pyN = pyN + 1: pyD(pyN) = dep: lastD = dep: pyNp(pyN) = np
            For i = 1 To np: pyY(pyN, i) = ys(i): pyP(pyN, i) = ps(i): Next i
            If needYeq Then pyYeq(pyN) = PyNumC(ws.Cells(r + 1, PYC + 3), what & " y_EQ", True)
        End If
    Next n
    If pyN = 0 Then Err.Raise vbObjectError + 72, , ws.Name & ": no p-y curve."
    ReDim tzTop(1 To PY_NL): ReDim tzBot(1 To PY_NL): ReDim tzNp(1 To PY_NL): ReDim tzZ(1 To PY_NL, 1 To PY_NTZ): ReDim tzT(1 To PY_NL, 1 To PY_NTZ): ReDim tzZeq(1 To PY_NL)
    tzN = 0: lastBot = 0: gap = False
    For n = 1 To PY_NL
        r = PY_C0 + 1 + (n - 1) * PY_LR
        what = "t-z layer " & n
        used = Points(r + 3, PY_NTZ, ys, ps, np, what)
        If CellTxt(ws.Cells(r + 1, PYC + 1).Value) <> "" Or CellTxt(ws.Cells(r + 1, PYC + 2).Value) <> "" Then used = True
        If used Then
            If gap Then Err.Raise vbObjectError + 73, , what & " follows an empty layer."
            top = PyNumC(ws.Cells(r + 1, PYC + 1), what & " top", False): bot = PyNumC(ws.Cells(r + 1, PYC + 2), what & " bottom", False)
            If Abs(top - lastBot) > EPS Then Err.Raise vbObjectError + 73, , what & ": top " & JN(top) & " m must equal " & JN(lastBot) & " m (no gap, no overlap)."
            If bot <= top + EPS Then Err.Raise vbObjectError + 73, , what & ": bottom must be below the top."
            If np < 2 Then Err.Raise vbObjectError + 73, , what & " has fewer than 2 points."
            tzN = tzN + 1: tzTop(tzN) = top: tzBot(tzN) = bot: lastBot = bot: tzNp(tzN) = np
            For i = 1 To np: tzZ(tzN, i) = ys(i): tzT(tzN, i) = ps(i): Next i
            If needZeq Then tzZeq(tzN) = PyNumC(ws.Cells(r + 1, PYC + 4), what & " z_EQ", True)
        Else
            gap = True
        End If
    Next n
    If tzN = 0 Then Warn "No t-z layer: the pile shafts get no vertical springs (tip Q-z only)."
    r = PY_D0 + 1
    used = Points(r + 3, PY_NQZ, ys, ps, np, "Q-z")
    If np < 2 Then Err.Raise vbObjectError + 74, , ws.Name & ": the Q-z curve (block D) needs at least 2 points."
    qzNp = np
    ReDim qzZ(1 To 1, 1 To np): ReDim qzQ(1 To 1, 1 To np)
    For i = 1 To np: qzZ(1, i) = ys(i): qzQ(1, i) = ps(i): Next i
    If needZeq Then qzZeq = PyNumC(ws.Cells(r + 1, PYC + 2), "Q-z z_EQ", True)
End Sub

Private Function Points(ByVal r0 As Long, ByVal nMax As Long, ys() As Double, ps() As Double, ByRef np As Long, ByVal what As String) As Boolean
    Dim i As Long, a As Variant, b As Variant, ended As Boolean
    ReDim ys(1 To nMax): ReDim ps(1 To nMax): np = 0
    For i = 0 To nMax - 1
        a = ws.Cells(r0 + i, PYC + 1).Value: b = ws.Cells(r0 + i, PYC + 2).Value
        If CellTxt(a) = "" And CellTxt(b) = "" And Not IsError(a) And Not IsError(b) Then
            ended = True
        Else
            Points = True
            If ended Then Err.Raise vbObjectError + 75, , what & ": point row " & i + 1 & " follows an empty row."
            If IsError(a) Or IsError(b) Or Not IsNumeric(a) Or Not IsNumeric(b) Or CellTxt(a) = "" Or CellTxt(b) = "" Then Err.Raise vbObjectError + 75, , what & ": point row " & i + 1 & " needs two numbers."
            np = np + 1: ys(np) = CDbl(a): ps(np) = CDbl(b)
            If np > 1 Then If ys(np) <= ys(np - 1) Then Err.Raise vbObjectError + 75, , what & ": point " & np & " does not increase."
        End If
    Next i
End Function

Private Function PyNumC(ByVal c As Range, ByVal what As String, ByVal positive As Boolean) As Double
    Dim v As Variant
    v = c.Value
    If IsError(v) Or CellTxt(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 76, , ws.Name & "!" & c.Address(False, False) & " (" & what & ") must be a number."
    PyNumC = CDbl(v)
    If positive And PyNumC <= 0 Then Err.Raise vbObjectError + 76, , ws.Name & "!" & c.Address(False, False) & " (" & what & ") must be > 0."
End Function

Private Sub ReadProfile()
    Dim r As Range, v As Variant, i As Long
    stage = "ReadProfile"
    Set r = McAnchor(ws, N_PROFIL, A_PROFIL, True)
    v = r.Value
    pfN = 0
    ReDim pfD(1 To UBound(v, 1)): ReDim pfX(1 To UBound(v, 1)): ReDim pfY(1 To UBound(v, 1))
    For i = 1 To UBound(v, 1)
        If CellTxt(v(i, 1)) <> "" Then
            If Not IsNumeric(v(i, 1)) Or Not IsNumeric(v(i, 2)) Or Not IsNumeric(v(i, 3)) Then Err.Raise vbObjectError + 37, , ws.Name & ": profile row " & i & " needs three numbers."
            pfN = pfN + 1: pfD(pfN) = CDbl(v(i, 1)): pfX(pfN) = CDbl(v(i, 2)): pfY(pfN) = CDbl(v(i, 3))
            If pfN > 1 Then If pfD(pfN) <= pfD(pfN - 1) Then Err.Raise vbObjectError + 37, , ws.Name & ": profile depths must increase (row " & i & ")."
        End If
    Next i
    If pfN = 0 Then Err.Raise vbObjectError + 37, , ws.Name & ": the free-field profile is empty."
    If prLabel = "" Then Warn "Profile label is empty."
End Sub

' ============================================================================
'  curve maths (kincore.py)
' ============================================================================
' secant p(q) / q of curve row c; initial = first-segment slope
Private Function Secant(ys() As Double, ps() As Double, ByVal c As Long, ByVal np As Long, ByVal q As Double, ByVal initial As Boolean) As Double
    Dim i As Long, i1 As Long
    For i = 1 To np
        If ys(c, i) > 0 Then i1 = i: Exit For
    Next i
    If i1 = 0 Then Err.Raise vbObjectError + 77, , "A curve has no point with y > 0."
    If initial Then Secant = ps(c, i1) / ys(c, i1): Exit Function
    q = Abs(q)
    If q <= ys(c, i1) Then Secant = ps(c, i1) / ys(c, i1): Exit Function
    For i = 1 To np - 1
        If ys(c, i) <= q And q <= ys(c, i + 1) Then
            Secant = (ps(c, i) + (ps(c, i + 1) - ps(c, i)) * (q - ys(c, i)) / (ys(c, i + 1) - ys(c, i))) / q
            Exit Function
        End If
    Next i
    Warn "y / z = " & JN(q) & " m is past the last curve point: last value used."
    Secant = ps(c, np) / q
End Function

Private Function CurveSecant(ByVal c As Long, ByVal q As Double) As Double
    CurveSecant = Secant(pyY, pyP, c, pyNp(c), q, False)
End Function

Private Function CurveInitial(ByVal c As Long) As Double
    CurveInitial = Secant(pyY, pyP, c, pyNp(c), 0, True)
End Function

' nearest curve in depth; on a tie the upper one
Private Function NearestCurve(ByVal d As Double) As Long
    Dim c As Long, best As Long
    best = 1
    For c = 2 To pyN
        If Abs(pyD(c) - d) < Abs(pyD(best) - d) - 0.000000001 Then best = c
    Next c
    NearestCurve = best
End Function

' t-z layer whose bottom is deeper than d; the last one below
Private Function TzLayer(ByVal d As Double) As Long
    Dim L As Long
    For L = 1 To tzN
        If tzBot(L) > d + 0.000000001 Then TzLayer = L: Exit Function
    Next L
    TzLayer = tzN
End Function

Private Function ProfileAt(ByVal d As Double, ByVal comp As Long) As Double
    Dim i As Long, a As Double, b As Double
    If d <= pfD(1) Then ProfileAt = IIf(comp = 1, pfX(1), pfY(1)): Exit Function
    For i = 1 To pfN - 1
        If pfD(i) <= d And d <= pfD(i + 1) Then
            If comp = 1 Then a = pfX(i): b = pfX(i + 1) Else a = pfY(i): b = pfY(i + 1)
            ProfileAt = a + (b - a) * (d - pfD(i)) / (pfD(i + 1) - pfD(i))
            Exit Function
        End If
    Next i
    ProfileAt = IIf(comp = 1, pfX(pfN), pfY(pfN))
End Function

' ============================================================================
'  snapshot: files of the GET answers (as the Python tools write them)
' ============================================================================
Private Sub LoadSnapshot(ByVal dirP As String)
    Dim s As String, p As Long, a As Long, b As Long, id As Long, nAll As Long, q As Long, e As Long, rec As String
    Dim typ As String, nd As Variant, kz As Variant, i As Long
    stage = "LoadSnapshot"
    If Len(Dir$(dirP & "\NODE.json")) = 0 Then Err.Raise vbObjectError + 38, , "No snapshot in " & dirP & ": run step 1 with the inertial model open."
    snapDirTxt = dirP
    snapName = JsonStr(ReadUtf8(dirP & "\PJCF.json"), "FILE_NAME")
    If geoGrid Then GridPiles: Exit Sub
    ' nodes
    s = Compact(ReadUtf8(dirP & "\NODE.json"))
    p = 1
    Do
        p = InStr(p, s, "{""X"":", vbBinaryCompare)
        If p = 0 Then Exit Do
        nAll = nAll + 1: p = p + 5
    Loop
    Set sNid = CreateObject("Scripting.Dictionary")
    ReDim sNX(1 To nAll + 1): ReDim sNY(1 To nAll + 1): ReDim sNZ(1 To nAll + 1)
    sNN = 0: p = 1
    Do
        p = InStr(p, s, "{""X"":", vbBinaryCompare)
        If p = 0 Then Exit Do
        a = InStrRev(s, """", p - 3, vbBinaryCompare)
        id = CLng(Val(Mid$(s, a + 1, p - 3 - a)))
        sNN = sNN + 1
        sNX(sNN) = NumAfter(s, p, """X"":"): sNY(sNN) = NumAfter(s, p, """Y"":"): sNZ(sNN) = NumAfter(s, p, """Z"":")
        sNid(id) = sNN
        p = p + 5
    Loop
    ' groups
    s = Compact(ReadUtf8(dirP & "\GRUP.json"))
    sKazikE = GroupList(s, kGroup, "E_LIST")
    If IsEmpty(sKazikE) Then Err.Raise vbObjectError + 50, , "The model has no structure group " & kGroup & " with elements (the piles)."
    If capPlates Then
        sCapE = GroupList(s, capGroup, "E_LIST")
        If IsEmpty(sCapE) Then Err.Raise vbObjectError + 50, , "The model has no structure group " & capGroup & " with elements (the footing plates)."
    End If
    ' elements: only the pile beams and the cap plates are kept
    Set kz = CreateObject("Scripting.Dictionary")
    For i = 0 To UBound(sKazikE): kz(sKazikE(i)) = 1: Next i
    If capPlates Then
        For i = 0 To UBound(sCapE): kz(sCapE(i)) = 2: Next i
    End If
    Set sEl = CreateObject("Scripting.Dictionary")
    s = Compact(ReadUtf8(dirP & "\ELEM.json"))
    p = 1
    Do
        p = InStr(p, s, ":{""TYPE"":""", vbBinaryCompare)
        If p = 0 Then Exit Do
        a = InStrRev(s, """", p - 2, vbBinaryCompare)
        id = CLng(Val(Mid$(s, a + 1, p - 2 - a)))
        q = InStr(p, s, "}", vbBinaryCompare)
        If kz.Exists(id) Then
            rec = Mid$(s, p + 1, q - p)
            typ = JsonStr(rec, "TYPE")
            b = InStr(1, rec, """NODE"":[", vbBinaryCompare)
            nd = Split(Mid$(rec, b + 8, InStr(b, rec, "]", vbBinaryCompare) - b - 8), ",")
            sEl(id) = Array(typ, nd, NumAfter(rec, 1, """ANGLE"":"), NumAfter(rec, 1, """STYPE"":"))
        End If
        p = q
    Loop
    For i = 0 To UBound(sKazikE)
        If Not sEl.Exists(sKazikE(i)) Then Err.Raise vbObjectError + 51, , "Element " & sKazikE(i) & " of group " & kGroup & " is not in db/ELEM."
        If sEl(sKazikE(i))(0) <> "BEAM" Then Err.Raise vbObjectError + 51, , "Element " & sKazikE(i) & " of group " & kGroup & " is not a beam."
    Next i
    Set sRigd = Nothing
    If Len(Dir$(dirP & "\RIGD.json")) > 0 Then Set sRigd = ParseJson(ReadUtf8(dirP & "\RIGD.json"))
    ModelPiles
End Sub

' pile chains of the group's beams: upper node -> lower node, heads = top ends
Private Sub ModelPiles()
    Dim dn As Object, isLow As Object, i As Long, e As Long, nd As Variant, n1 As Long, n2 As Long, hs As Object, h As Variant
    Dim cnt As Long, s As Long, nx As Long, hz As Double, k As Long, chainN() As Long, chainE() As Long, m As Long, lenS As Double
    Dim order() As Long, j As Long, t As Long
    stage = "ModelPiles"
    Set dn = CreateObject("Scripting.Dictionary"): Set isLow = CreateObject("Scripting.Dictionary")
    For i = 0 To UBound(sKazikE)
        e = sKazikE(i): nd = sEl(e)(1)
        n1 = CLng(Val(nd(0))): n2 = CLng(Val(nd(1)))
        If Not sNid.Exists(n1) Or Not sNid.Exists(n2) Then Err.Raise vbObjectError + 52, , "Pile element " & e & ": node missing in db/NODE."
        If sNZ(sNid(n2)) > sNZ(sNid(n1)) Then t = n1: n1 = n2: n2 = t
        If dn.Exists(n1) Then Err.Raise vbObjectError + 52, , "Node " & n1 & " has two pile elements below it."
        dn(n1) = Array(e, n2): isLow(n2) = 1
    Next i
    Set hs = CreateObject("Scripting.Dictionary")
    For Each h In dn.Keys
        If Not isLow.Exists(h) Then hs(h) = 1
    Next h
    nP = hs.Count
    If nP = 0 Then Err.Raise vbObjectError + 52, , "No pile heads found in group " & kGroup & "."
    ' chain lengths must agree
    cnt = -1
    ReDim chainN(1 To nP, 0 To 0)
    k = 0
    For Each h In hs.Keys
        m = 0: nx = h
        Do While dn.Exists(nx)
            nx = dn(nx)(1): m = m + 1
        Loop
        If cnt < 0 Then cnt = m
        If m <> cnt Then Err.Raise vbObjectError + 53, , "Piles differ in element count (" & cnt & " / " & m & "): one length per group."
    Next h
    nPN = nP * (cnt + 1)
    ReDim pHead(1 To nP): ReDim pX(1 To nP): ReDim pY(1 To nP)
    ReDim pNode(1 To nP, 0 To cnt): ReDim pDep(1 To nP, 0 To cnt): ReDim pElem(1 To nP, 0 To cnt)
    ReDim order(1 To nP)
    k = 0
    For Each h In hs.Keys
        k = k + 1: order(k) = h
    Next h
    ' sort heads by X then Y (kincore.piles_from_snapshot)
    For i = 2 To nP
        t = order(i): j = i - 1
        Do While j >= 1
            If Less(t, order(j)) Then order(j + 1) = order(j): j = j - 1 Else Exit Do
        Loop
        order(j + 1) = t
    Next i
    hz = sNZ(sNid(order(1)))
    segL = 0
    For k = 1 To nP
        h = order(k)
        pHead(k) = h: pX(k) = sNX(sNid(h)): pY(k) = sNY(sNid(h))
        If Abs(sNZ(sNid(h)) - hz) > 0.001 Then Warn "Pile heads are not at one level (" & JN(hz) & " / " & JN(sNZ(sNid(h))) & " m)."
        nx = h: s = 0
        pNode(k, 0) = nx: pDep(k, 0) = 0
        Do While dn.Exists(nx)
            pElem(k, s) = dn(nx)(0)
            nx = dn(nx)(1): s = s + 1
            pNode(k, s) = nx
            pDep(k, s) = Round(sNZ(sNid(h)) - sNZ(sNid(nx)), 6)
            lenS = pDep(k, s) - pDep(k, s - 1)
            If segL = 0 Then segL = lenS
            If Abs(lenS - segL) > 0.001 Then Err.Raise vbObjectError + 53, , "Pile " & h & ": element lengths differ (" & JN(segL) & " / " & JN(lenS) & " m); one segment length per group."
        Loop
    Next k
    SetRows
End Sub

Private Function Less(ByVal a As Long, ByVal b As Long) As Boolean
    Dim xa As Double, xb As Double
    xa = sNX(sNid(a)): xb = sNX(sNid(b))
    If xa < xb Then Less = True: Exit Function
    If xa > xb Then Exit Function
    Less = (sNY(sNid(a)) < sNY(sNid(b)))
End Function

' typed grid (second geometry route, K16): nX x nY piles from (X0, Y0) at sX / sY, rigid cap
Private Sub GridPiles()
    Dim nx As Long, ny As Long, x0 As Double, y0 As Double, lp As Double, hz As Double, ns As Long, i As Long, j As Long, k As Long, s As Long, id As Long
    stage = "GridPiles"
    nx = CLng(AvNum(K_NX, "grid nX")): ny = CLng(AvNum(K_NY, "grid nY"))
    x0 = AvNum(K_X0, "grid X0", False): y0 = AvNum(K_Y0, "grid Y0", False)
    lp = AvNum(K_LP, "pile length"): segL = AvNum(K_LS, "element length")
    hz = AvNum(K_HZ, "pile head Z", False)
    ns = CLng(Round(lp / segL))
    If Abs(ns * segL - lp) > 0.001 Then Err.Raise vbObjectError + 53, , "Pile length " & JN(lp) & " m is not a whole number of " & JN(segL) & " m elements."
    nP = nx * ny: nPN = nP * (ns + 1)
    Set sNid = CreateObject("Scripting.Dictionary")
    ReDim sNX(1 To nPN): ReDim sNY(1 To nPN): ReDim sNZ(1 To nPN)
    ReDim pHead(1 To nP): ReDim pX(1 To nP): ReDim pY(1 To nP)
    ReDim pNode(1 To nP, 0 To ns): ReDim pDep(1 To nP, 0 To ns): ReDim pElem(1 To nP, 0 To ns)
    Set sEl = CreateObject("Scripting.Dictionary")
    sNN = 0: k = 0
    For i = 0 To nx - 1
        For j = 0 To ny - 1
            k = k + 1
            pX(k) = x0 + i * gSX: pY(k) = y0 + j * gSY
            For s = 0 To ns
                id = 1000 + (k - 1) * (ns + 1) + s
                sNN = sNN + 1: sNX(sNN) = pX(k): sNY(sNN) = pY(k): sNZ(sNN) = hz - s * segL: sNid(id) = sNN
                pNode(k, s) = id: pDep(k, s) = Round(s * segL, 6)
                If s > 0 Then
                    pElem(k, s - 1) = (k - 1) * ns + s
                    sEl(pElem(k, s - 1)) = Array("BEAM", Array(CStr(id - 1), CStr(id), "0", "0", "0", "0", "0", "0"), 0#, 0#)
                End If
            Next s
            pHead(k) = pNode(k, 0)
        Next j
    Next i
    snapName = "IZGARA"
    SetRows
End Sub

' i / j from the smallest X / Y (0-based), rows from the front (largest X / Y = 1)
Private Sub SetRows()
    Dim xs As Object, ys As Object, k As Long, v As Variant, ax() As Double, ay() As Double
    Set xs = CreateObject("Scripting.Dictionary"): Set ys = CreateObject("Scripting.Dictionary")
    For k = 1 To nP
        xs(Round(pX(k), 3)) = 1: ys(Round(pY(k), 3)) = 1
    Next k
    ax = SortedD(xs): ay = SortedD(ys)
    ReDim pI(1 To nP): ReDim pJ(1 To nP): ReDim pRX(1 To nP): ReDim pRY(1 To nP)
    For k = 1 To nP
        pI(k) = IndexD(ax, Round(pX(k), 3)): pJ(k) = IndexD(ay, Round(pY(k), 3))
        pRX(k) = UBound(ax) - pI(k) + 1: pRY(k) = UBound(ay) - pJ(k) + 1
    Next k
End Sub

Private Function SortedD(d As Object) As Double()
    Dim a() As Double, k As Variant, i As Long, j As Long, t As Double
    ReDim a(0 To d.Count - 1)
    For Each k In d.Keys
        a(i) = CDbl(k): i = i + 1
    Next k
    For i = 1 To UBound(a)
        t = a(i): j = i - 1
        Do While j >= 0
            If a(j) > t Then a(j + 1) = a(j): j = j - 1 Else Exit Do
        Loop
        a(j + 1) = t
    Next i
    SortedD = a
End Function

Private Function IndexD(a() As Double, ByVal v As Double) As Long
    Dim i As Long
    For i = 0 To UBound(a)
        If Abs(a(i) - v) < 0.0000001 Then IndexD = i: Exit Function
    Next i
    IndexD = -1
End Function

' ============================================================================
'  kinematic model payload (kin_model.payload)
' ============================================================================
Private Sub TAdd(ByVal t As String, ByVal key As String, ByVal rec As String)
    If Not tbl.Exists(t) Then tbl.Add t, New Collection
    tbl(t).Add QS(key) & ":" & rec
End Sub

Private Sub BuildKinematic()
    Dim p As Long, s As Long, k As Long, ns As Long, e As Long, i As Long, nd As Variant, el As Variant, ne As Long
    Dim area As Object, tot As Double, a As Double, xs() As Double, ys() As Double, heads As Object, kk As Variant, sl As Variant
    Dim it As Object, nn As Long, c As Long, fac As Variant, links As Variant, gAX As Long, gPX As Long, gAY As Long, gPY As Long
    Dim funcs As Object, fk As String, ek As Long, kz As Double, ux As Double, uy As Double, d As Double, x As Double, y As Double, z As Double
    Dim dl As Double, f0 As String, f1 As String
    stage = "BuildKinematic"
    Set tbl = CreateObject("Scripting.Dictionary"): Set extra = CreateObject("Scripting.Dictionary")
    dl = DeadLoad()
    ns = nPN \ nP - 1
    TAdd "UNIT", "1", "{""FORCE"":""KN"",""DIST"":""M"",""HEAT"":""J"",""TEMPER"":""C""}"
    TAdd "MATL", "1", "{""TYPE"":""CONC"",""NAME"":""C30 (W=0)"",""HE_SPEC"":0,""HE_COND"":0,""bMASS_DENS"":false,""DAMP_RAT"":0.05," & _
                    """PARAM"":[{""P_TYPE"":2,""ELAST"":" & JN(gE) & ",""POISN"":0.2,""THERMAL"":1e-05,""DEN"":0}]}"
    TAdd "SECT", "1", "{""SECTTYPE"":""DBUSER"",""SECT_NAME"":""KAZIK"",""SECT_BEFORE"":{""OFFSET_PT"":""CC"",""OFFSET_CENTER"":0,""USER_OFFSET_REF"":0," & _
                    """HORZ_OFFSET_OPT"":0,""USERDEF_OFFSET_YI"":0,""VERT_OFFSET_OPT"":0,""USERDEF_OFFSET_ZI"":0,""USE_SHEAR_DEFORM"":true," & _
                    """USE_WARPING_EFFECT"":false,""SHAPE"":""SR"",""DATATYPE"":2,""SECT_I"":{""vSIZE"":[" & JN(gD) & ",0,0,0,0,0,0,0,0,0]}}}"
    Set area = CreateObject("Scripting.Dictionary")
    If capPlates Then
        Set heads = CreateObject("Scripting.Dictionary")
        For p = 1 To nP: heads(pHead(p)) = 1: Next p
        TAdd "THIK", "1", "{""NAME"":""CAP"",""TYPE"":""VALUE"",""bINOUT"":false,""T_IN"":" & JN(capT) & ",""T_OUT"":0,""O_VALUE"":0}"
        For i = 0 To UBound(sCapE)
            e = sCapE(i)
            If Not sEl.Exists(e) Then Err.Raise vbObjectError + 54, , "Cap plate " & e & " is not in db/ELEM."
            el = sEl(e): nd = el(1)
            TAdd "ELEM", CStr(e), "{""TYPE"":""PLATE"",""MATL"":1,""SECT"":1,""NODE"":[" & Join(nd, ",") & "],""ANGLE"":0,""STYPE"":" & JN(el(3)) & "}"
            ne = 0
            For k = 0 To UBound(nd)
                If CLng(Val(nd(k))) <> 0 Then ne = ne + 1
            Next k
            ReDim xs(0 To ne - 1): ReDim ys(0 To ne - 1)
            For k = 0 To ne - 1
                nn = CLng(Val(nd(k)))
                xs(k) = sNX(sNid(nn)): ys(k) = sNY(sNid(nn))
            Next k
            a = 0
            For k = 0 To ne - 1
                a = a + xs(k) * ys((k + 1) Mod ne) - xs((k + 1) Mod ne) * ys(k)
            Next k
            a = 0.5 * Abs(a)
            For k = 0 To ne - 1
                nn = CLng(Val(nd(k)))
                If Not area.Exists(nn) Then
                    TAdd "NODE", CStr(nn), "{""X"":" & JN(sNX(sNid(nn))) & ",""Y"":" & JN(sNY(sNid(nn))) & ",""Z"":" & JN(sNZ(sNid(nn))) & "}"
                    area(nn) = 0#
                End If
                area(nn) = area(nn) + a / ne
            Next k
        Next i
        If Not sRigd Is Nothing Then
            If sRigd.Exists("RIGD") Then
                For Each kk In sRigd("RIGD").Keys
                    Set it = sRigd("RIGD")(kk)("ITEMS")(1)
                    sl = it("S_NODE")
                    c = 0
                    If Not IsEmpty(sl) Then
                        For i = LBound(sl) To UBound(sl)
                            If heads.Exists(CLng(sl(i))) Then c = 1
                        Next i
                    End If
                    If c = 1 Then
                        f0 = ""
                        For i = LBound(sl) To UBound(sl): f0 = f0 & IIf(f0 = "", "", ",") & CLng(sl(i)): Next i
                        TAdd "RIGD", CStr(kk), "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""DOF"":111111,""S_NODE"":[" & f0 & "]}]}"
                    End If
                Next kk
            End If
        End If
        If Not tbl.Exists("RIGD") Then Err.Raise vbObjectError + 55, , "No rigid link of the inertial model holds a pile head: the heads would hang free under the plates."
        For Each kk In area.Keys: tot = tot + area(kk): Next kk
    Else
        x = 0: y = 0
        For p = 1 To nP: x = x + pX(p): y = y + pY(p): Next p
        TAdd "NODE", "1", "{""X"":" & JN(x / nP) & ",""Y"":" & JN(y / nP) & ",""Z"":" & JN(sNZ(sNid(pHead(1)))) & "}"
        f0 = ""
        For p = 1 To nP: f0 = f0 & IIf(f0 = "", "", ",") & pHead(p): Next p
        TAdd "RIGD", "1", "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""DOF"":111111,""S_NODE"":[" & f0 & "]}]}"
        area(1) = 1#: tot = 1#
    End If
    TAdd "BNGR", "1", "{""NAME"":""KIN"",""AUTOTYPE"":0}"
    TAdd "SECF", "1", "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""AREA_SF"":1,""ASY_SF"":1,""ASZ_SF"":1,""IXX_SF"":1,""IYY_SF"":" & JN(gEI) & _
                    ",""IZZ_SF"":" & JN(gEI) & ",""WGT_SF"":1,""W_SF"":1,""IPART"":1,""bDiffIJ"":false}]}"
    Set funcs = CreateObject("Scripting.Dictionary")
    ReDim gnMeta(1 To nPN)
    ek = 0
    For p = 1 To nP
        For s = 0 To ns - 1
            e = pElem(p, s): el = sEl(e)
            TAdd "ELEM", CStr(e), "{""TYPE"":""BEAM"",""MATL"":1,""SECT"":1,""NODE"":[" & Join(el(1), ",") & "],""ANGLE"":" & JN(el(2)) & ",""STYPE"":" & JN(el(3)) & "}"
        Next s
        For s = 0 To ns
            k = pNode(p, s): d = pDep(p, s)
            x = sNX(sNid(k)): y = sNY(sNid(k)): z = sNZ(sNid(k))
            TAdd "NODE", CStr(k), "{""X"":" & JN(x) & ",""Y"":" & JN(y) & ",""Z"":" & JN(z) & "}"
            gAX = SER_AX + k: gPX = SER_PX + k: gAY = SER_AY + k: gPY = SER_PY + k
            TAdd "NODE", CStr(gAX), "{""X"":" & JN(x - OFF) & ",""Y"":" & JN(y) & ",""Z"":" & JN(z) & "}"
            TAdd "NODE", CStr(gPX), "{""X"":" & JN(x + OFF) & ",""Y"":" & JN(y) & ",""Z"":" & JN(z) & "}"
            TAdd "NODE", CStr(gAY), "{""X"":" & JN(x) & ",""Y"":" & JN(y - OFF) & ",""Z"":" & JN(z) & "}"
            TAdd "NODE", CStr(gPY), "{""X"":" & JN(x) & ",""Y"":" & JN(y + OFF) & ",""Z"":" & JN(z) & "}"
            For Each kk In Array(gAX, gPX, gAY, gPY)
                TAdd "CONS", CStr(kk), "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""CONSTRAINT"":""1111110""}]}"
            Next kk
            c = NearestCurve(d)
            links = Array(Array(k, gAX, 1#), Array(gPX, k, pmX(Min4(pRX(p)))), Array(k, gAY, 1#), Array(gPY, k, pmY(Min4(pRY(p)))))
            For i = 0 To 3
                ek = ek + 1
                TAdd "ELNK", CStr(ek), "{""NODE"":[" & links(i)(0) & "," & links(i)(1) & "],""ANGLE"":0,""LINK"":""MULTILINEAR"",""DIR"":0,""MLFC"":" & _
                                     FuncId(funcs, c, CDbl(links(i)(2))) & ",""DRENDI"":0.5,""BNGR_NAME"":""KIN""}"
            Next i
            If s = ns Then kz = VertK(d, True, 1) Else kz = VertK(d, False, 1)
            TAdd "NSPR", CStr(k), "{""ITEMS"":[{""ID"":1,""TYPE"":""LINEAR"",""GROUP_NAME"":""KIN"",""FormType"":0,""SDR"":[0,0," & JN(kz) & ",0,0,0]," & _
                                 """F_S"":[false,false,false,false,false,false],""DAMPING"":false,""Cr"":[0,0,0,0,0,0],""EFFAREA"":0,""DK"":[0,0,0]}]}"
            ux = ProfileAt(d, 1): uy = ProfileAt(d, 2)
            TAdd "SDSP", CStr(gAX), "{""ITEMS"":[{""ID"":1,""LCNAME"":""PUSHX"",""GROUP_NAME"":"""",""VALUES"":[{""OPT_FLAG"":true,""DISPLACEMENT"":" & JN(ux) & "}" & _
                                  ",{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0}" & _
                                  ",{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0}]}]}"
            TAdd "SDSP", CStr(gAY), "{""ITEMS"":[{""ID"":1,""LCNAME"":""PUSHY"",""GROUP_NAME"":"""",""VALUES"":[{""OPT_FLAG"":false,""DISPLACEMENT"":0}" & _
                                  ",{""OPT_FLAG"":true,""DISPLACEMENT"":" & JN(uy) & "},{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0}" & _
                                  ",{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0}]}]}"
            gnMeta((p - 1) * (ns + 1) + s + 1) = Array(p, s, c, pmX(Min4(pRX(p))), pmY(Min4(pRY(p))), ux, uy, kz)
        Next s
    Next p
    If dlFirst Then TAdd "STLD", "1", "{""NAME"":""DL"",""TYPE"":""USER"",""DESC"":" & QS(Replace(dlCases, ",", "+") & " on the cap") & "}"
    TAdd "STLD", "2", "{""NAME"":""PUSHX"",""TYPE"":""USER"",""DESC"":" & QS("free-field profile X (" & prLabel & ")") & "}"
    TAdd "STLD", "3", "{""NAME"":""PUSHY"",""TYPE"":""USER"",""DESC"":" & QS("free-field profile Y (" & prLabel & ")") & "}"
    If dlFirst Then
        For Each kk In area.Keys
            TAdd "CNLD", CStr(kk), "{""ITEMS"":[{""ID"":1,""LCNAME"":""DL"",""GROUP_NAME"":"""",""FX"":0,""FY"":0,""FZ"":" & JN(-dl * area(kk) / tot) & _
                                  ",""MX"":0,""MY"":0,""MZ"":0}]}"
        Next kk
    End If
    extra("NLCT") = "{""Assign"":{""1"":{""NONLINEAR_TYPE"":""GEOM"",""ITERATION_METHOD"":""NEWTON"",""NUMBER_STEPS"":" & nStep & _
                    ",""MAX_ITERATIONS"":50,""OPT_ENERGY_NORM"":false,""ENERGY_NORM"":0.001,""OPT_DISPLACEMENT_NORM"":true,""DISPLACEMENT_NORM"":0.0001," & _
                    """OPT_FORCE_NORM"":true,""FORCE_NORM"":0.0001}}}"
    If dlFirst Then extra("LDSQ") = "{""Assign"":{""1"":{""LCNAME_ITEM"":[""DL"",""PUSH" & IIf(pushX, "X", "Y") & """]}}}"
End Sub

Private Function Min4(ByVal r As Long) As Long
    Min4 = IIf(r > 4, 4, r)
End Function

' multilinear law of curve c x factor f (one-sided, compression; flat (1, 0) point after (0, 0), M-K1)
Private Function FuncId(funcs As Object, ByVal c As Long, ByVal f As Double) As Long
    Dim key As String, i As Long, it As String, i1 As Long, np As Long, ff As Double
    key = c & "|" & Format$(Round(f, 6), "0.000000")
    If funcs.Exists(key) Then FuncId = funcs(key): Exit Function
    FuncId = funcs.Count + 1
    funcs(key) = FuncId
    np = pyNp(c): ff = f * segL
    For i = 1 To np
        If pyY(c, i) > 0 Then i1 = i: Exit For
    Next i
    it = "{""X"":" & JN(-(pyY(c, np) + 1#)) & ",""Y"":" & JN(-pyP(c, np) * ff) & "}"
    For i = np To i1 Step -1
        it = it & ",{""X"":" & JN(-pyY(c, i)) & ",""Y"":" & JN(-pyP(c, i) * ff) & "}"
    Next i
    it = it & ",{""X"":0,""Y"":0},{""X"":1,""Y"":0}"
    TAdd "MLFC", CStr(FuncId), "{""NAME"":" & QS("PY" & JN(pyD(c)) & "_" & F4(f)) & ",""TYPE"":""FORCE"",""SYMM"":false,""FUNC_ID"":0,""ITEMS"":[" & it & "]}"
End Function

' f with 4 decimals and a point (Python '{:.4f}')
Private Function F4(ByVal f As Double) As String
    Dim v As Long
    v = CLng(Round(f * 10000#))
    F4 = IIf(v < 0, "-", "") & CStr(Abs(v) \ 10000) & "." & Right$("0000" & CStr(Abs(v) Mod 10000), 4)
End Function

' dry run: one file per table {"Assign":{...}} plus NLCT / LDSQ, as the Python split of payload.json
Private Sub WriteTables(ByVal outDir As String)
    Dim t As Variant
    stage = "WriteTables"
    MakeDirs outDir
    For Each t In Split(ORDER_T, ",")
        If tbl.Exists(t) Then WriteText outDir & "\" & t & ".json", "{""Assign"":{" & JoinCol(tbl(t), 1, tbl(t).Count) & "}}"
    Next t
    For Each t In extra.Keys
        WriteText outDir & "\" & t & ".json", extra(t)
    Next t
    WriteText outDir & "\summary.txt", "piles " & nP & ", pile nodes " & nPN & ", nodes " & tbl("NODE").Count & ", links " & tbl("ELNK").Count & _
              ", laws " & tbl("MLFC").Count & ", segment " & JN(segL) & " m" & vbCrLf & warnText
End Sub

Private Function JoinCol(c As Collection, ByVal i1 As Long, ByVal i2 As Long) As String
    Dim a() As String, i As Long
    If i2 < i1 Then Exit Function
    ReDim a(i1 To i2)
    For i = i1 To i2: a(i) = c(i): Next i
    JoinCol = Join(a, ",")
End Function

Private Function TableChunks() As Long
    Dim t As Variant
    For Each t In tbl.Keys
        TableChunks = TableChunks + (tbl(t).Count - 1) \ CHUNK + 1
    Next t
    TableChunks = TableChunks + extra.Count
End Function

Private Sub SendTables()
    Dim t As Variant, i As Long, n As Long, resp As String
    For Each t In Split(ORDER_T, ",")
        If tbl.Exists(t) Then
            n = tbl(t).Count
            For i = 1 To n Step CHUNK
                Prog "db/" & t
                If Not Api("PUT", "db/" & t, "{""Assign"":{" & JoinCol(tbl(t), i, IIf(i + CHUNK - 1 > n, n, i + CHUNK - 1)) & "}}", resp) Then
                    Err.Raise vbObjectError + 39, , "PUT db/" & t & ": " & Left$(resp, 300)
                End If
            Next i
        End If
    Next t
    For Each t In extra.Keys
        Prog "db/" & t
        If Not Api("PUT", "db/" & t, CStr(extra(t)), resp) Then Err.Raise vbObjectError + 39, , "PUT db/" & t & ": " & Left$(resp, 300)
    Next t
End Sub

Private Sub SendChunked(ByVal ep As String, ByVal body As String)
    Dim recs As Variant, i As Long, n As Long, a() As String, j As Long, resp As String
    recs = Split(body, "]}]},")
    n = UBound(recs) + 1
    For i = 0 To n - 1 Step CHUNK
        ReDim a(0 To IIf(i + CHUNK - 1 > n - 1, n - 1, i + CHUNK - 1) - i)
        For j = 0 To UBound(a)
            a(j) = recs(i + j)
            If i + j < n - 1 Then a(j) = a(j) & "]}]}"
        Next j
        If Not Api("PUT", ep, "{""Assign"":{" & Join(a, ",") & "}}", resp) Then Err.Raise vbObjectError + 39, , "PUT " & ep & ": " & Left$(resp, 300)
    Next i
End Sub

' read back: record counts per table
Private Function ReadBackCounts() As String
    Dim t As Variant, resp As String, n As Long, bad As String
    For Each t In Split("NODE,ELEM,CONS,RIGD,NSPR,MLFC,ELNK,STLD,CNLD,SDSP", ",")
        If tbl.Exists(t) Then
            If Not Api("GET", "db/" & t, "", resp) Then
                bad = bad & t & " (no answer) "
            Else
                n = RecordCount(Compact(resp))
                If n <> tbl(t).Count Then bad = bad & t & " " & n & "/" & tbl(t).Count & " "
            End If
        End If
    Next t
    If bad = "" Then ReadBackCounts = "Read back: every table has its record count." & vbCrLf Else ReadBackCounts = "FAIL: read back counts differ: " & bad & vbCrLf
End Function

' records of {"T":{"k1":{...},"k2":{...}}}: keys at depth 2
Private Function RecordCount(ByRef s As String) As Long
    Dim k As String
    k = TopKeys(s)
    If k = "" Then Exit Function
    RecordCount = UBound(Split(k, ",")) + 1
End Function

' displacements of the pile nodes and reactions of the ground nodes, last step of the push
Private Function ReadPush(ByVal dirn As String) As String
    Dim lc As String, last As String, w As Object, rP As Object, rA As Object, kk As Variant, sa As Double, sp As Double, wm As Double, ser As Long
    If resW Is Nothing Then Set resW = CreateObject("Scripting.Dictionary"): Set resR = CreateObject("Scripting.Dictionary")
    lc = "PUSH" & dirn & "(ST)"
    last = "nl_" & Format$(nStep, "000")
    ser = IIf(dirn = "X", SER_PX, SER_PY)
    Set w = TabVals("DISPLACEMENTG", "D" & dirn, 0, lc, last)
    Set rP = TabVals("REACTIONG", "F" & dirn, ser, lc, last)
    Set rA = TabVals("REACTIONG", "F" & dirn, IIf(dirn = "X", SER_AX, SER_AY), lc, last)
    If w.Count <> nPN Then Err.Raise vbObjectError + 41, , "Push " & dirn & ": " & w.Count & " of " & nPN & " pile displacements at step " & last & " (analysis not converged?)."
    For Each kk In rA.Keys: sa = sa + rA(kk): Next kk
    For Each kk In rP.Keys
        sp = sp + rP(kk)
        resR(dirn & "|" & (CLng(kk) - ser)) = rP(kk)
    Next kk
    For Each kk In w.Keys
        resW(dirn & "|" & kk) = w(kk)
        If Abs(w(kk)) > Abs(wm) Then wm = w(kk)
    Next kk
    If dirn = "X" Then
        Av(K_S_WX) = Round(wm * 1000#, 2): Av(K_S_RX) = Format$(sa, "0.0") & " / " & Format$(sp, "0.0")
    Else
        Av(K_S_WY) = Round(wm * 1000#, 2): Av(K_S_RY) = Format$(sa, "0.0") & " / " & Format$(sp, "0.0")
    End If
    ReadPush = "push " & dirn & ": largest pile displacement " & Format$(wm * 1000#, "0.00") & " mm, active / passive reactions " & _
               Format$(sa, "0.0") & " / " & Format$(sp, "0.0") & " kN (no inertia: they cancel)"
End Function

' pile-head forces of one push: last push step minus the DL state (DL first), or the push alone (no sequence)
Private Function ReadHead(ByVal dirn As String) As String
    ' owner 2026-12-18: no gravity and no DL state in the kinematic run; the head forces are the push results alone
    Dim keys As String, p As Long, pu As Object, k As String, a As Variant, i As Long, sN As Double, sAbs As Double, lastS As String
    stage = "ReadHead " & dirn
    For p = 1 To nP
        keys = keys & IIf(p = 1, "", ",") & pElem(p, 0)
    Next p
    lastS = "nl_" & Format$(nStep, "000")
    Set pu = HeadVals(keys, "PUSH" & dirn & "(ST)", lastS)
    If pu.Count <> 2 * nP Then Err.Raise vbObjectError + 43, , "Push " & dirn & ": " & pu.Count & " beam-force rows at step " & lastS & " for " & nP & " head elements (2 ends each expected)."
    For p = 1 To nP
        k = pElem(p, 0) & "|" & pHead(p)
        If Not pu.Exists(k) Then Err.Raise vbObjectError + 43, , "Push " & dirn & ": no beam force of element " & pElem(p, 0) & " at its head node " & pHead(p) & " at step " & lastS & "."
        a = pu(k)
        resF(dirn & "|" & p) = Array(a(0), a(1), a(2), a(3), a(4), a(5), 0#, a(6))
        sN = sN + a(0): sAbs = sAbs + Abs(a(0))
    Next p
    If Abs(sN) > 0.01 * sAbs + 1 Then Warn "Push " & dirn & ": the head axials sum to " & Format$(sN, "0.0") & " kN, not near 0 (a push adds no vertical load)."
    ReadHead = "head axials: sum " & Format$(sN, "0.0") & " kN (near 0 expected)"
End Function

' beam forces of the head elements for one case at step stp (nl_<nStep>; never the nl_max / nl_min rows):
' "elem|node" (node of the Part text I[n] / J[n]) -> Array(N, Vy, Vz, T, My, Mz, Part text)
Private Function HeadVals(ByVal keys As String, ByVal lc As String, ByVal stp As String) As Object
    Dim d As Object, body As String, resp As String, dat As Variant, nr As Long, i As Long, k As String, q As Long
    Set d = CreateObject("Scripting.Dictionary")
    body = "{""Argument"":{""TABLE_NAME"":""F"",""TABLE_TYPE"":""BEAMFORCE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
           """STYLES"":{""FORMAT"":""Scientific"",""PLACE"":7},""COMPONENTS"":[""Elem"",""Load"",""Step"",""Part"",""Axial"",""Shear-y"",""Shear-z"",""Torsion"",""Moment-y"",""Moment-z""]," & _
           """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(lc) & "],""PARTS"":[""PartI"",""PartJ""]}}"
    If Not McApi("POST", "post/TABLE", body, resp, 3) Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": " & Left$(resp, 300)
    resp = Compact(resp)
    dat = TableData(resp, Array("Elem", "Load", "Step", "Part", "Axial", "Shear-y", "Shear-z", "Torsion", "Moment-y", "Moment-z"), nr)
    If nr = 0 Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": no rows (analysis not run, or the case has no results in the kinematic model)."
    For i = 1 To nr
        If StrComp(dat(i, 2), stp, vbTextCompare) = 0 Then
            q = InStr(1, dat(i, 3), "[", vbBinaryCompare)
            If q = 0 Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": Part '" & dat(i, 3) & "' has no node in brackets."
            k = CLng(Val(dat(i, 0))) & "|" & CLng(Val(Mid$(dat(i, 3), q + 1)))
            If d.Exists(k) Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": element / node " & k & " twice at step " & stp & "."
            d(k) = Array(Val(dat(i, 4)), Val(dat(i, 5)), Val(dat(i, 6)), Val(dat(i, 7)), Val(dat(i, 8)), Val(dat(i, 9)), dat(i, 3))
        End If
    Next i
    Set HeadVals = d
End Function

' kuvvet_<group>.csv: stamp line, header, one row per pile and push; MIDAS signs (axial + = tension)
Private Function WriteHeads() As String
    Dim lines() As String, n As Long, p As Long, dd As Variant, f As Variant, fn As String, i As Long, t As String
    stage = "WriteHeads"
    ReDim lines(0 To 2 * nP + 1)
    lines(0) = "# model=" & snapName & "; kin=" & Av(K_S_KIN) & "; date=" & Format$(Now, "yyyy-mm-ddThh:nn:ss") & "; route=" & IIf(geoGrid, "grid", "model") & _
               "; DL first=" & IIf(dlFirst, "yes", "no") & "; steps=" & nStep & "; profile=" & prLabel & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION
    lines(1) = KUV_HEAD
    n = 1
    For Each dd In Array("X", "Y")
        For p = 1 To nP
            If resF.Exists(dd & "|" & p) Then
                f = resF(dd & "|" & p)
                t = grpName & ";" & dd & ";" & pElem(p, 0) & ";" & pHead(p) & ";" & f(7) & ";" & JN(pX(p)) & ";" & JN(pY(p))
                For i = 0 To 5
                    t = t & ";" & JN(Round(f(i), 4))
                Next i
                n = n + 1
                lines(n) = t & ";" & JN(Round(f(6), 4)) & ";" & JN(Round(f(0) + f(6), 4))
            End If
        Next p
    Next dd
    ReDim Preserve lines(0 To n)
    fn = SnapFolder() & "\kuvvet_" & SafeName(grpName) & ".csv"
    WriteUtf8NoBom fn, Join(lines, vbLf) & vbLf
    WriteHeads = "Pile-head forces: " & (n - 1) & " rows (" & nP & " piles x pushes) in " & fn & "." & vbCrLf
End Function

' one component of a result table at the last step: node -> value (node = pile node + ser)
Private Function TabVals(ByVal tt As String, ByVal comp As String, ByVal ser As Long, ByVal lc As String, ByVal last As String) As Object
    Dim d As Object, p As Long, s As Long, keys As String, n As Long, body As String, resp As String, dat As Variant, nr As Long, i As Long, ns As Long, cnt As Long
    Set d = CreateObject("Scripting.Dictionary")
    ns = nPN \ nP - 1
    For p = 1 To nP
        For s = 0 To ns
            keys = keys & IIf(keys = "", "", ",") & (pNode(p, s) + ser)
            cnt = cnt + 1
            If cnt = 2000 Or (p = nP And s = ns) Then
                body = "{""Argument"":{""TABLE_NAME"":""T"",""TABLE_TYPE"":" & QS(tt) & ",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
                       """STYLES"":{""FORMAT"":""Scientific"",""PLACE"":7},""COMPONENTS"":[""Node"",""Load"",""Step""," & QS(comp) & "]," & _
                       """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(lc) & "]}}"
                If Not McApi("POST", "post/TABLE", body, resp, 3) Then Err.Raise vbObjectError + 42, , "post/TABLE " & tt & " " & lc & ": " & Left$(resp, 300)
                resp = Compact(resp)
                dat = TableData(resp, Array("Node", "Load", "Step", comp), nr)
                For i = 1 To nr
                    If dat(i, 2) = last Then d(CLng(Val(dat(i, 0)))) = Val(dat(i, 3))
                Next i
                keys = "": cnt = 0
            End If
        Next s
    Next p
    Set TabVals = d
End Function

' results list (one row per pile node) and the k_eq file (plan section 9)
Private Function WriteResults() As String
    Dim out() As Variant, p As Long, s As Long, n As Long, m As Variant, k As Long, c As Long, w As Double, f As Double, ns As Long
    Dim kq(1 To 2) As Double, ww(1 To 2) As Double, ff(1 To 2) As Double, dd As Variant, t As Long, note As String, nInit As Long
    Dim r0 As Range, lines() As String, fn As String
    stage = "WriteResults"
    ns = nPN \ nP - 1
    ReDim out(1 To nPN, 1 To NRC)
    ReDim lines(0 To nPN + 1)
    lines(0) = "# profile=" & prLabel & "; curves=" & curSrc & "; date=" & Format$(Now, "yyyy-mm-ddThh:nn:ss") & "; cap=" & _
               IIf(capPlates, "plates", "rigid") & IIf(dlFirst, ", DL first", "") & "; L=" & JN(segL)
    lines(1) = "group;i;j;s;head_node;X;Y;depth_m;node;keqX;keqY;wX_mm;wY_mm"
    For p = 1 To nP
        For s = 0 To ns
            n = n + 1: m = gnMeta(n): k = pNode(p, s): c = m(2): note = ""
            For t = 1 To 2
                dd = IIf(t = 1, "X", "Y")
                If resW.Exists(dd & "|" & k) Then
                    w = resW(dd & "|" & k): f = Abs(resR(dd & "|" & k))
                    ww(t) = w: ff(t) = f
                    If w > zTol And f > 0 Then
                        kq(t) = f / segL / w
                    Else
                        kq(t) = m(2 + t) * CurveInitial(c): note = note & dd & ": y ~ 0, initial x Pm. ": nInit = nInit + 1
                    End If
                Else
                    ww(t) = 0: ff(t) = 0: kq(t) = 0
                End If
            Next t
            out(n, 1) = n: out(n, 2) = pI(p): out(n, 3) = pJ(p): out(n, 4) = CLng(Round(pDep(p, s) / segL))
            out(n, 5) = pHead(p): out(n, 6) = pX(p): out(n, 7) = pY(p): out(n, 8) = pDep(p, s): out(n, 9) = k
            out(n, 10) = pyD(c): out(n, 11) = m(3): out(n, 12) = m(4): out(n, 13) = m(5): out(n, 14) = m(6)
            out(n, 15) = ww(1) * 1000#: out(n, 16) = ww(2) * 1000#: out(n, 17) = ff(1): out(n, 18) = ff(2)
            out(n, 19) = kq(1): out(n, 20) = kq(2): out(n, 21) = m(7): out(n, 22) = note
            lines(n + 1) = grpName & ";" & pI(p) & ";" & pJ(p) & ";" & out(n, 4) & ";" & pHead(p) & ";" & JN(pX(p)) & ";" & JN(pY(p)) & ";" & _
                           JN(pDep(p, s)) & ";" & k & ";" & JN(Round(kq(1), 3)) & ";" & JN(Round(kq(2), 3)) & ";" & _
                           JN(Round(ww(1) * 1000#, 4)) & ";" & JN(Round(ww(2) * 1000#, 4))
        Next s
    Next p
    Set r0 = SonucRow()
    ClearResults r0
    r0.Resize(nPN, NRC).Value = out
    fn = SnapFolder() & "\keq_" & SafeName(grpName) & ".csv"
    WriteUtf8NoBom fn, Join(lines, vbLf) & vbLf
    WriteResults = "Results: " & nPN & " rows on " & ws.Name & ", " & nInit & " node directions with y ~ 0 (initial x Pm); k_eq file " & fn & "." & vbCrLf
End Function

Private Function SonucRow() As Range
    Set SonucRow = McAnchor(ws, N_SONUC, A_SONUC, True).Rows(1)
    Set SonucRow = SonucRow.Resize(1, NRC)
End Function

Private Function ResultCount(r0 As Range) As Long
    Dim last As Long
    last = ws.Cells(ws.Rows.Count, r0.Column).End(-4162).Row
    If last >= r0.Row Then ResultCount = last - r0.Row + 1
End Function

Private Sub ClearResults(r0 As Range)
    Dim n As Long
    n = ResultCount(r0)
    If n > 0 Then r0.Resize(n, NRC).ClearContents
End Sub

Private Function SliceRows(a() As Variant, ByVal n As Long) As Variant
    Dim o() As Variant, i As Long, j As Long
    ReDim o(1 To n, 1 To NRC)
    For i = 1 To n
        For j = 1 To NRC: o(i, j) = a(i, j): Next j
    Next i
    SliceRows = o
End Function

' ============================================================================
'  helpers
' ============================================================================
Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Api = McApi(method, ep, body, resp)
    If McStatus() = 404 And Left$(ep, 4) = "doc/" Then McForgetKey
End Function

Private Function GetKey() As Boolean
    GetKey = McGetKey(ThisWorkbook, askUser, MSG_TITLE)
End Function

Private Sub ProgReset(ByVal total As Long)
    progStep = 0
    progTotal = IIf(total < 1, 1, total)
End Sub

Private Sub Prog(ByVal stepName As String)
    Dim pct As Long
    progStep = progStep + 1
    pct = CLng((progStep - 1) * 100 / progTotal)
    If pct > 100 Then pct = 100
    UiProgress pct, stepName
    On Error Resume Next
    Application.StatusBar = MSG_TITLE & "  " & pct & "%  " & stepName
    On Error GoTo 0
    DoEvents
End Sub

Private Sub Warn(ByVal t As String)
    If InStr(1, warnText, "- " & t & vbCrLf, vbBinaryCompare) = 0 Then warnText = warnText & "- " & t & vbCrLf
End Sub

Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "\u")
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u")
    Loop
    U = s
End Function

Private Function CellTxt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    CellTxt = Trim$(CStr(v))
End Function

Private Function Fold(ByVal s As String) As String
    s = UCase$(Trim$(s))
    s = Replace(s, ChrW(220), "U"): s = Replace(s, ChrW(252), "U")
    s = Replace(s, ChrW(304), "I"): s = Replace(s, ChrW(305), "I")
    s = Replace(s, ChrW(350), "S"): s = Replace(s, ChrW(351), "S")
    s = Replace(s, ChrW(286), "G"): s = Replace(s, ChrW(287), "G")
    s = Replace(s, ChrW(199), "C"): s = Replace(s, ChrW(231), "C")
    s = Replace(s, ChrW(214), "O"): s = Replace(s, ChrW(246), "O")
    Fold = s
End Function

Private Function SafeName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|", " ")
        s = Replace(s, c, "_")
    Next c
    SafeName = s
End Function

Private Sub MakeDirs(ByVal p As String)
    Dim parts As Variant, i As Long, cur As String, ok As Boolean
    parts = Split(p, "\")
    cur = parts(0)
    On Error Resume Next
    For i = 1 To UBound(parts)
        cur = cur & "\" & parts(i)
        MkDir cur
        Err.Clear
    Next i
    ok = ((GetAttr(p) And vbDirectory) <> 0)
    If Err.Number <> 0 Then ok = False
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 43, , "Folder " & p & " could not be made."
End Sub

' value of a text key ("KEY":"value") anywhere in a JSON text
Private Function JsonStr(ByVal s As String, ByVal key As String) As String
    Dim p As Long, q As Long
    s = Compact(s)
    p = InStr(1, s, """" & key & """:""", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = p + Len(key) + 4
    q = p
    Do While q <= Len(s)
        If Mid$(s, q, 1) = "\" Then
            q = q + 2
        ElseIf Mid$(s, q, 1) = """" Then
            Exit Do
        Else
            q = q + 1
        End If
    Loop
    JsonStr = Replace(Replace(Mid$(s, p, q - p), "\\", "\"), "\/", "/")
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

' JSON without line breaks and blanks around the separators
Private Function Compact(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCr, ""), vbLf, ""), vbTab, "")
    Do While InStr(1, s, "  ", vbBinaryCompare) > 0: s = Replace(s, "  ", " "): Loop
    s = Replace(Replace(Replace(Replace(s, """: ", """:"), ", """, ","""), "{ ", "{"), " }", "}")
    s = Replace(Replace(Replace(Replace(s, "[ ", "["), " ]", "]"), ", ", ","), " :", ":")
    Compact = s
End Function

' rows of a post/TABLE answer, columns picked by header name (MIDAS_RTI)
Private Function TableData(ByRef resp As String, ByVal want As Variant, ByRef nRows As Long) As Variant
    Dim pH As Long, pE As Long, pD As Long, head As Variant, nC As Long, colTo() As Long, j As Long, c As Long
    Dim p As Long, q1 As Long, q2 As Long, r As Long, out() As String, found As Boolean, pEnd As Long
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
    pEnd = InStr(p, resp, "]]", vbBinaryCompare)
    If pEnd = 0 Then pEnd = Len(resp)
    nRows = 1
    q1 = p
    Do
        q1 = InStr(q1, resp, "],[", vbBinaryCompare)
        If q1 = 0 Or q1 > pEnd Then Exit Do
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

' UTF-8 without the byte-order mark (the Python tools and the k_eq reader refuse a BOM)
Private Sub WriteUtf8NoBom(ByVal path As String, ByVal txt As String)
    Dim st As Object, bs As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText txt
    st.Position = 0: st.Type = 1: st.Position = 3
    Set bs = CreateObject("ADODB.Stream")
    bs.Type = 1: bs.Open
    st.CopyTo bs
    bs.SaveToFile path, 2
    bs.Close: st.Close
End Sub

' EK-2 report pages of the workbook follow the new data (gates, print areas), when the group tool is there
Private Sub RefreshPages()
    On Error Resume Next
    Application.Run "KKZE_GRUP.KKZE_GATE_RUN"
    Err.Clear
End Sub
